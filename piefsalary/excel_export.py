"""기존 통합문서의 스타일/시트 구조를 보존하여 계산 결과를 기록한다."""
from copy import deepcopy
from decimal import Decimal
from pathlib import Path
from tempfile import mkstemp
from zipfile import ZipFile
import os
import re
from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string
from .calculation import PAY_FIELDS,INS_FIELDS
from .transfers import allocate
from .payroll import overtime_allowance, won_down_10
from .excel_attention import apply_attention

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
X='{'+NS+'}'
N={'x':NS}


def _xmlpaths(z):
    workbook=etree.fromstring(z.read('xl/workbook.xml'))
    rels=etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    targets={r.get('Id'):r.get('Target') for r in rels}
    out={}
    for sheet in workbook.xpath('//x:sheet',namespaces=N):
        target=targets[sheet.get('{'+REL+'}id')].lstrip('/')
        out[sheet.get('name')]=target if target.startswith('xl/') else 'xl/'+target
    return out


def _cell(root,address):
    match=re.fullmatch(r'([A-Z]+)([0-9]+)',address)
    if not match:raise ValueError('잘못된 셀 주소')
    number=int(match[2]);data=root.find(X+'sheetData')
    row=data.find(f"{X}row[@r='{number}']")
    if row is None:
        row=etree.Element(X+'row',r=str(number))
        later=next((r for r in data if int(r.get('r','0'))>number),None)
        if later is None:data.append(row)
        else:later.addprevious(row)
    cell=row.find(f"{X}c[@r='{address}']")
    if cell is None:
        cell=etree.SubElement(row,X+'c',r=address)
        # A pre-existing row's nearest cell is the best available style for a
        # new value; normal template cells already have their own style.
        if len(row)>1 and row[-2].get('s'):cell.set('s',row[-2].get('s'))
    return cell


def _set(root,address,value,formula=None):
    cell=_cell(root,address)
    for child in list(cell):
        if child.tag in (X+'f',X+'v',X+'is'):cell.remove(child)
    if isinstance(value,str):
        cell.set('t','inlineStr');node=etree.SubElement(cell,X+'is');etree.SubElement(node,X+'t').text=value
    elif value is None:
        cell.attrib.pop('t',None)
    else:
        cell.set('t','n')
        if formula is not None:etree.SubElement(cell,X+'f').text=formula.lstrip('=')
        etree.SubElement(cell,X+'v').text=str(value)


def _template_names(path,sheet,start,end,column):
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        ws=wb[sheet]
        found={}
        for i,r in enumerate(ws.iter_rows(min_row=start,max_row=end,max_col=column,values_only=True),start):
            if not r[column-1]:continue
            name=str(r[column-1]).strip()
            if name in found:raise ValueError(f'{sheet}: 중복된 직원명이 있습니다: {name}')
            found[name]=i
        return found
    finally:wb.close()


def _replace_transfer_rows(root,employees,accounts):
    data=root.find(X+'sheetData');existing={int(r.get('r')):r for r in data if r.get('r')}
    base=existing.get(4)
    if base is None:raise ValueError('채주별 지급내역 서식을 찾지 못했습니다.')
    base=deepcopy(base)
    for cell in list(base):
        column=re.match(r'[A-Z]+',cell.get('r',''))
        if column and column_index_from_string(column.group())>7:base.remove(cell)
    for row in list(data):
        if int(row.get('r','0'))>=4:data.remove(row)
    merges=root.find(X+'mergeCells')
    if merges is not None:
        for merge in list(merges):
            coords=[int(n) for n in re.findall(r'\d+',merge.get('ref',''))]
            if coords and max(coords)>=4:merges.remove(merge)
        merges.set('count',str(len(merges)))
    records=[]
    for e in employees:
        parts=allocate(e['net'],accounts.get(e['name'],[]))
        for i,p in enumerate(parts):
            records.append((e['name'],e['gross'] if i==0 else 0,e['deduct'] if i==0 else 0,p['amount'],p['bank'],p['number']))
    for num,record in enumerate(records,4):
        row=deepcopy(base);row.set('r',str(num))
        for cell in list(row):
            letter=re.match(r'[A-Z]+',cell.get('r','')).group(0)
            cell.set('r',letter+str(num))
            for child in list(cell):cell.remove(child)
            cell.attrib.pop('t',None)
        data.append(row)
        for letter,value in zip('ABCDEF',record):_set(root,letter+str(num),value)
        _set(root,'G'+str(num),'')
    totalrow=4+len(records);row=deepcopy(base);row.set('r',str(totalrow))
    for cell in list(row):
        letter=re.match(r'[A-Z]+',cell.get('r','')).group(0);cell.set('r',letter+str(totalrow))
        for child in list(cell):cell.remove(child)
        cell.attrib.pop('t',None)
    data.append(row);_set(root,'A'+str(totalrow),'합계')
    for col,index in [('B',1),('C',2),('D',3)]:
        total=sum(r[index] for r in records);_set(root,col+str(totalrow),total,f'SUM({col}4:{col}{totalrow-1})')
    dimension=root.find(X+'dimension')
    if dimension is not None:dimension.set('ref',f'A1:G{totalrow}')
    return records


def export_payroll(template,destination,result,accounts):
    """확인되지 않은 결과는 출력하지 않으며 템플릿 원본을 변경하지 않는다."""
    if not result.get('ready'):raise ValueError('급여 검토가 완료되지 않아 출력할 수 없습니다.')
    template=Path(template);dest=Path(destination)
    if not template.is_file():raise ValueError('급여 기본값 원본이 없습니다.')
    if template.resolve()==dest.resolve():raise ValueError('원본 파일과 다른 위치에 저장하세요.')
    employees=result['employees'];names=[e['name'] for e in employees]
    if len(set(names))!=len(names):raise ValueError('동명이인은 자동 출력할 수 없습니다.')
    for e in employees:allocate(e['net'],accounts.get(e['name'],[]))
    otrows=_template_names(template,'정액시간외 계산',4,45,3)
    for e in employees:
        if e['name'] not in otrows and e['earnings']['시간외근무수당']:
            raise ValueError(f"{e['name']}: 시간외 계산 시트에 직원이 없습니다.")
    dest.parent.mkdir(parents=True,exist_ok=True)
    fd,tmp=mkstemp(prefix='.payroll-',suffix='.xlsx',dir=dest.parent);os.close(fd)
    try:
        with ZipFile(template,'r') as zin:
            paths=_xmlpaths(zin)
            required=['급여 지급현황','급여 상세내역(최종)','정액시간외 계산','붙임5. 채주별급여지급내역']
            if any(k not in paths for k in required):raise ValueError('필요한 급여 시트를 찾지 못했습니다.')
            def compact_blanks(xml, max_col):
                # This source workbook styles tens of thousands of empty columns
                # on every row. Keep all nonempty cells and visible layout, while
                # omitting only blank cells far beyond the actual table.
                pattern=rb'<c\b(?=[^>]*\br="([A-Z]+)[0-9]+")([^>]*)/>'
                def trim(match):
                    return b'' if column_index_from_string(match.group(1).decode())>max_col else match.group(0)
                return re.sub(pattern,trim,xml)
            limits={'급여 지급현황':9,'급여 상세내역(최종)':40,'정액시간외 계산':25,'붙임5. 채주별급여지급내역':7}
            roots={k:etree.fromstring(compact_blanks(zin.read(paths[k]),limits[k])) for k in required}
            main=roots['급여 상세내역(최종)'];ot=roots['정액시간외 계산'];summary=roots['급여 지급현황'];transfer=roots['붙임5. 채주별급여지급내역']
            by_class={'정규직':[],'기타직':[],'공무직':[],'계약직':[]}
            wb=load_workbook(template,read_only=True,data_only=True)
            try:
                s=wb['급여 상세내역(최종)']
                base_rows={i:r for i,r in enumerate(s.iter_rows(min_row=3,max_row=49,max_col=11,values_only=True),3)}
            finally:wb.close()
            auxiliary={}
            for stale,stale_row in otrows.items():
                if stale in names:continue
                for col in ('B','C'):_set(ot,f'{col}{stale_row}','')
                for col in ('D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X'):_set(ot,f'{col}{stale_row}',0)
            for e in employees:
                r=e['row'];base=base_rows.get(r);kind=base[0] if base else None
                if not base or str(base[2]).strip()!=e['name']:
                    raise ValueError(f"{e['name']}: 급여 기본값의 행과 이름이 일치하지 않습니다.")
                annual=base[3];previous=base[7];current=e['earnings']['기본급']
                retro=current-previous if isinstance(previous,(int,float)) and not isinstance(previous,bool) else None
                difference=annual-current*12 if isinstance(annual,(int,float)) and not isinstance(annual,bool) else None
                adjustment=retro+difference if retro is not None and difference is not None else None
                auxiliary[e['name']]={'F':retro,'G':difference,'K':adjustment}
                _set(main,f'F{r}',retro,f'J{r}-H{r}' if retro is not None else None)
                _set(main,f'G{r}',difference,f'D{r}-J{r}*12' if difference is not None else None)
                _set(main,f'K{r}',adjustment,f'F{r}+G{r}' if adjustment is not None else None)
                if kind not in by_class:raise ValueError(f"{e['name']}: 직군을 확인하세요.")
                by_class[kind].append(e);earned=e['earnings'];ded=e['deductions']
                for label,index in PAY_FIELDS:
                    col={9:'J',11:'L',12:'M',13:'N',14:'O',16:'Q',17:'R',18:'S'}[index]
                    formula=f'ROUNDDOWN(T{r}*0.09,-1)' if label=='관리수당' and kind=='기타직' and earned[label]==won_down_10(Decimal(e['ordinary_salary'])*Decimal('.09')) else None
                    _set(main,col+str(r),earned[label],formula)
                _set(main,f'P{r}',earned['시간외근무수당'],f"'정액시간외 계산'!X{otrows[e['name']]}" if e['name'] in otrows else None)
                ordinary=e['ordinary_salary']
                meal_formula=str(e['ordinary_meal']) if e['ordinary_meal_custom'] else f'MIN(L{r},160000)'
                for col,val,formula in [('T',ordinary,f'J{r}+{meal_formula}+M{r}+N{r}'),('U',ordinary/209,f'T{r}/209'),('V',ordinary/209/60,f'U{r}/60'),('W',e['gross'],f'SUM(J{r},L{r}:S{r})')]:_set(main,f'{col}{r}',val,formula)
                for label,index in INS_FIELDS:_set(main,{24:'Y',25:'Z',26:'AA',27:'AB'}[index]+str(r),ded[label])
                for col,label in [('AC','소득세'),('AD','지방소득세')]:_set(main,col+str(r),ded[label])
                _set(main,f'AE{r}',e['deduct'],f'SUM(Y{r}:AD{r})');_set(main,f'AF{r}',e['net'],f'W{r}-AE{r}')
                if e['name'] in otrows:
                    t=otrows[e['name']];b=e['buckets'];val=e['ordinary']
                    for col,amount,source in [('D',earned['기본급'],'J'),('F',earned['직급보조비'],'M'),('G',earned['특정업무수행경비'],'N')]:_set(ot,f'{col}{t}',amount,f"'급여 상세내역(최종)'!{source}{r}")
                    _set(ot,f'E{t}',e['ordinary_meal'],None if e['ordinary_meal_custom'] else f"MIN('급여 상세내역(최종)'!L{r},160000)")
                    for col,amount,formula in [('H',ordinary,f'SUM(D{t}:G{t})'),('I',ordinary/209,f'H{t}/209'),('J',ordinary/209/60,f'I{t}/60')]:_set(ot,f'{col}{t}',amount,formula)
                    for col,amount in [('K',b.get(100,0)),('M',b.get(150,0)),('O',b.get(200,0)),('Q',b.get(250,0)),('U',e.get('fixed_minutes',600))]:_set(ot,f'{col}{t}',amount)
                    leave_minutes=val.get('leave_minutes',0)
                    computed=overtime_allowance(earned['기본급'],e['ordinary_meal'],earned['직급보조비'],earned['특정업무수행경비'],b,e.get('fixed_minutes',600),leave_minutes=leave_minutes)
                    actual_formula=f'ROUNDDOWN(J{t}*(K{t}+M{t}*1.5+O{t}*2+Q{t}*2.5-{leave_minutes}),-1)' if val['actual']==computed['actual'] else None
                    fixed_formula=f'ROUNDDOWN(J{t}*U{t}*1.5,-1)' if val['fixed']==computed['fixed'] else None
                    _set(ot,f'T{t}',val['actual'],actual_formula);_set(ot,f'W{t}',val['fixed'],fixed_formula)
                    _set(ot,f'X{t}',earned['시간외근무수당'],f'T{t}+W{t}')
                    for col,source in [('L','K'),('N','M'),('P','O'),('R','Q'),('V','U')]:_set(ot,f'{col}{t}',(b.get({'K':100,'M':150,'O':200,'Q':250}.get(source),0) if source!='U' else e.get('fixed_minutes',600))/1440,f'{source}{t}/1440')
                    _set(ot,f'S{t}',sum(b.values())/1440,f'SUM(L{t},N{t},P{t},R{t})')
            if by_class['계약직']:raise ValueError('계약직의 지급현황 분류를 확인해야 합니다.')
            _set(ot,'X46',sum(e['earnings']['시간외근무수당'] for e in employees),'SUM(X4:X45)')
            field_columns={label:{9:'J',11:'L',12:'M',13:'N',14:'O',16:'Q',17:'R',18:'S'}[index] for label,index in PAY_FIELDS}
            field_columns['시간외근무수당']='P'
            groups=[(4,by_class['기타직'],3,3),(46,by_class['정규직'],5,45),(48,by_class['계약직'],47,47),(50,by_class['공무직'],49,49)]
            for target,group,lo,hi in groups:
                for col in ('F','G','K'):
                    _set(main,f'{col}{target}',sum(auxiliary[e['name']][col] or 0 for e in group),f'SUM({col}{lo}:{col}{hi})')
                for label,col in field_columns.items():
                    _set(main,f'{col}{target}',sum(e['earnings'][label] for e in group),f'SUM({col}{lo}:{col}{hi})')
                for label,index in INS_FIELDS:
                    col={24:'Y',25:'Z',26:'AA',27:'AB'}[index]
                    _set(main,f'{col}{target}',sum(e['deductions'][label] for e in group),f'SUM({col}{lo}:{col}{hi})')
                for col,label in [('AC','소득세'),('AD','지방소득세')]:
                    _set(main,f'{col}{target}',sum(e['deductions'][label] for e in group),f'SUM({col}{lo}:{col}{hi})')
                for col,key in [('W','gross'),('AE','deduct'),('AF','net')]:
                    _set(main,f'{col}{target}',sum(e[key] for e in group),f'SUM({col}{lo}:{col}{hi})')
                for col,div in [('T',1),('U',209),('V',12540)]:
                    total=sum(e['ordinary_salary']/div for e in group)
                    _set(main,f'{col}{target}',total,f'SUM({col}{lo}:{col}{hi})')
            for col in ['F','G','K']+list(field_columns.values())+['T','U','V','W','Y','Z','AA','AB','AC','AD','AE','AF']:
                _set(main,f'{col}51',sum(float(main.find(f".//{X}c[@r='{col}{row}']/{X}v").text) for row,_,_,_ in groups),f'SUM({col}4,{col}46,{col}48,{col}50)')
            _set(main,'AE52',result['net'],'W51-AE51')
            # Category totals in the existing cover; salaries and supplements are
            # split to avoid counting position/duty allowances twice.
            def sumfield(items,*keys):return sum(sum(e['earnings'][k] for k in keys) for e in items)
            reg,other,public=by_class['정규직'],by_class['기타직'],by_class['공무직']
            fields={7:sumfield(reg,'기본급','상여금','관리수당'),8:sumfield(reg,'시간외근무수당'),9:sumfield(reg,'정액급식비'),10:sumfield(reg,'가족수당'),11:sumfield(reg,'연가보상비'),13:sumfield(other,'기본급','시간외근무수당','연가보상비','상여금'),14:sumfield(other,'정액급식비'),15:sumfield(other,'가족수당'),16:sumfield(other,'관리수당'),18:sumfield(public,'기본급','상여금','관리수당'),19:sumfield(public,'시간외근무수당'),20:sumfield(public,'연가보상비'),21:sumfield(public,'정액급식비'),22:sumfield(public,'가족수당'),24:sumfield(employees,'직급보조비'),25:sumfield(employees,'특정업무수행경비')}
            sheet="'급여 상세내역(최종)'!"
            refs={7:['J46','Q46','S46'],8:['P46'],9:['L46'],10:['O46'],11:['R46'],13:['J4','P4','R4','S4'],14:['L4'],15:['O4'],16:['Q4'],18:['J50','Q50','S50'],19:['P50'],20:['R50'],21:['L50'],22:['O50'],24:['M51'],25:['N51']}
            for row,value in fields.items():
                _set(summary,f'D{row}',value,'SUM('+','.join(sheet+cell for cell in refs[row])+')');_set(summary,f'E{row}','')
            _set(summary,'B24','직급보조비')
            sums={6:sum(fields[i] for i in range(7,12)),12:sum(fields[i] for i in range(13,17)),17:sum(fields[i] for i in range(18,23)),23:fields[24]+fields[25]}
            for row,value in sums.items():
                ranges={6:'SUM(D7:D11)',12:'SUM(D13:D16)',17:'SUM(D18:D22)',23:'SUM(D24:D25)'}
                _set(summary,f'D{row}',value,ranges[row])
            for row,label,col in [(27,'국민연금','AA'),(28,'건강보험','Y'),(29,'고용보험','AB'),(30,'장기요양보험','Z'),(31,'소득세','AC'),(32,'지방소득세','AD')]:_set(summary,f'D{row}',sum(e['deductions'][label] for e in employees),sheet+col+'51')
            _set(summary,'D5',result['gross'],'SUM(D6,D12,D17,D23)');_set(summary,'D26',result['deduct'],'SUM(D27:D32)');_set(summary,'D33',result['net'],'D5-D26')
            year,month=result['period'].split('-');_set(summary,'A1',f'{year}년 {int(month)}월 급여 지급 현황')
            for row in (35,36,39,40,41):_set(summary,f'A{row}','')
            _set(transfer,'A1',f'{year}년 {int(month)}월 채주별 급여 지급 내역')
            transfer_rows=_replace_transfer_rows(transfer,employees,accounts)
            if sum(r[3] for r in transfer_rows)!=result['net']:raise ValueError('전체 이체금액과 차인지급액이 일치하지 않습니다.')
            if sum(sums.values())!=result['gross']:raise ValueError('표지 지급총계가 급여대장과 일치하지 않습니다.')
            updates={}
            book=etree.fromstring(zin.read('xl/workbook.xml'));calc=book.find(X+'calcPr')
            if calc is None:calc=etree.SubElement(book,X+'calcPr')
            calc.set('calcMode','auto');calc.set('fullCalcOnLoad','1');calc.set('forceFullCalc','1')
            apply_attention(zin,updates,paths,main,book,result)
            updates.update({paths[k]:etree.tostring(v,xml_declaration=True,encoding='utf-8',standalone=True) for k,v in roots.items()})
            updates['xl/workbook.xml']=etree.tostring(book,xml_declaration=True,encoding='utf-8',standalone=True)
            with ZipFile(tmp,'w') as zout:
                for item in zin.infolist():
                    zout.writestr(item,updates.get(item.filename,zin.read(item.filename)))
                for name,data in updates.items():
                    if name not in zin.namelist():zout.writestr(name,data)
        os.replace(tmp,dest)
    except Exception:
        try:os.unlink(tmp)
        except OSError:pass
        raise
    return dest
