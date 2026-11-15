"""기존 XLSX 부품과 서식을 보존하며 시간외 주의사항을 추가한다."""
from copy import deepcopy
import posixpath
import re
from lxml import etree
from openpyxl.comments.shape_writer import ShapeWriter, _shape_factory

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG='http://schemas.openxmlformats.org/package/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
VML='urn:schemas-microsoft-com:vml'
X='{'+NS+'}'
XML='{http://www.w3.org/XML/1998/namespace}'

def xml(root):return etree.tostring(root,xml_declaration=True,encoding='utf-8',standalone=True)

def next_name(used,pattern):
    n=1
    while pattern.format(n) in used:n+=1
    name=pattern.format(n);used.add(name);return name

def target_path(source,target):
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(source),target))

def relation_id(root):
    used={r.get('Id') for r in root};n=1
    while f'rId{n}' in used:n+=1
    return f'rId{n}'

def set_override(types,path,mime):
    name='/'+path
    for node in types.findall('{%s}Override'%CT):
        if node.get('PartName')==name:
            node.set('ContentType',mime);return
    etree.SubElement(types,'{%s}Override'%CT,PartName=name,ContentType=mime)

def worksheet_report(rows):
    root=etree.Element(X+'worksheet',nsmap={None:NS})
    cols=etree.SubElement(root,X+'cols')
    for i,width in enumerate((18,16,76,15),1):etree.SubElement(cols,X+'col',min=str(i),max=str(i),width=str(width),customWidth='1')
    data=etree.SubElement(root,X+'sheetData')
    for idx,values in enumerate([('직원','근무일','주의 사유 및 처리','담당자 확인')]+rows,1):
        row=etree.SubElement(data,X+'row',r=str(idx))
        for col,value in zip('ABCD',values):
            c=etree.SubElement(row,X+'c',r=f'{col}{idx}',t='inlineStr')
            is_=etree.SubElement(c,X+'is');t=etree.SubElement(is_,X+'t');t.text=str(value)
    return xml(root)

def apply_attention(zin,updates,paths,main,book,result):
    entries=[(e['name'],e['row'],a) for e in result['employees'] for a in e.get('attention',[])]
    if not entries:return
    used=set(zin.namelist())|set(updates)
    styles=etree.fromstring(zin.read('xl/styles.xml'))
    fills=styles.find(X+'fills');xfs=styles.find(X+'cellXfs')
    if fills is None or xfs is None:raise ValueError('급여대장 서식 정보를 찾을 수 없습니다.')
    fill_id=len(fills);fill=etree.SubElement(fills,X+'fill');pattern=etree.SubElement(fill,X+'patternFill',patternType='solid')
    etree.SubElement(pattern,X+'fgColor',rgb='FFFFE699');etree.SubElement(pattern,X+'bgColor',indexed='64')
    fills.set('count',str(len(fills)));mapped={}
    by_cell={}
    for name,row,a in entries:by_cell.setdefault(f'P{row}',[]).append((name,a))
    for address in by_cell:
        cell=main.find(f".//{X}c[@r='{address}']")
        if cell is None:raise ValueError('주의사항을 표시할 시간외수당 셀이 없습니다.')
        base=int(cell.get('s','0'))
        if base not in mapped:
            if base>=len(xfs):raise ValueError('급여대장 셀 서식을 확인하세요.')
            clone=deepcopy(xfs[base]);clone.set('fillId',str(fill_id));clone.set('applyFill','1')
            mapped[base]=len(xfs);xfs.append(clone)
        cell.set('s',str(mapped[base]))
    xfs.set('count',str(len(xfs)));updates['xl/styles.xml']=xml(styles)

    sheet=paths['급여 상세내역(최종)']
    rel_path=posixpath.join(posixpath.dirname(sheet),'_rels',posixpath.basename(sheet)+'.rels')
    rels=etree.fromstring(zin.read(rel_path)) if rel_path in zin.namelist() else etree.Element('{%s}Relationships'%PKG,nsmap={None:PKG})
    types=etree.fromstring(zin.read('[Content_Types].xml'))
    comment_rel=next((r for r in rels if r.get('Type','').endswith('/comments')),None)
    if comment_rel is not None:
        comment_path=target_path(sheet,comment_rel.get('Target'));comments=etree.fromstring(zin.read(comment_path))
    else:
        comment_path=next_name(used,'xl/pief-comments{}.xml')
        comment_rel=etree.SubElement(rels,'{%s}Relationship'%PKG,Id=relation_id(rels),Type=REL+'/comments',Target=posixpath.relpath(comment_path,posixpath.dirname(sheet)))
        comments=etree.Element(X+'comments',nsmap={None:NS});etree.SubElement(comments,X+'authors');etree.SubElement(comments,X+'commentList')
        set_override(types,comment_path,'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml')
    authors=comments.find(X+'authors');comment_list=comments.find(X+'commentList')
    if authors is None or comment_list is None:raise ValueError('기존 셀 메모를 읽을 수 없습니다.')
    author_id=len(authors);etree.SubElement(authors,X+'author').text='급여 업무 도구'
    existing={c.get('ref'):c for c in comment_list.findall(X+'comment')};new_shapes=[]
    for address,items in by_cell.items():
        content='시간외 검토 주의사항\n'+'\n'.join(f"{a['day']} {a['message']}"+(' (확인됨)' if a.get('reviewed') else ' (미확인)') for _,a in items)
        c=existing.get(address)
        if c is None:
            c=etree.SubElement(comment_list,X+'comment',ref=address,authorId=str(author_id));text=etree.SubElement(c,X+'text');etree.SubElement(text,X+'t').text=content
            new_shapes.append(address)
        else:
            text=c.find(X+'text')
            if text is None:text=etree.SubElement(c,X+'text')
            plain=text.find(X+'t')
            if plain is not None:plain.text=(plain.text or '')+'\n\n'+content;plain.set(XML+'space','preserve')
            else:
                run=etree.SubElement(text,X+'r');t=etree.SubElement(run,X+'t');t.set(XML+'space','preserve');t.text='\n\n'+content
    updates[comment_path]=xml(comments)
    if new_shapes:
        legacy=main.find(X+'legacyDrawing')
        drawing_rel=next((r for r in rels if legacy is not None and r.get('Id')==legacy.get('{%s}id'%REL)),None)
        if legacy is not None and drawing_rel is None:raise ValueError('기존 메모 도형 연결을 찾을 수 없습니다.')
        if drawing_rel is not None:
            vml_path=target_path(sheet,drawing_rel.get('Target'));vml=etree.fromstring(zin.read(vml_path))
        else:
            vml_path=next_name(used,'xl/drawings/pief-comments{}.vml')
            drawing_rel=etree.SubElement(rels,'{%s}Relationship'%PKG,Id=relation_id(rels),Type=REL+'/vmlDrawing',Target=posixpath.relpath(vml_path,posixpath.dirname(sheet)))
            legacy=etree.Element(X+'legacyDrawing');legacy.set('{%s}id'%REL,drawing_rel.get('Id'))
            after={'legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'}
            following=next((child for child in main if etree.QName(child).localname in after),None)
            if following is None:main.append(legacy)
            else:following.addprevious(legacy)
            vml=etree.Element('xml')
            if not any(x.get('Extension')=='vml' for x in types.findall('{%s}Default'%CT)):
                etree.SubElement(types,'{%s}Default'%CT,Extension='vml',ContentType='application/vnd.openxmlformats-officedocument.vmlDrawing')
        if vml.find('{%s}shapetype[@id="_x0000_t202"]'%VML) is None:
            ShapeWriter([]).add_comment_shapetype(vml)
        ids=[int(m.group(1)) for s in vml.xpath('//*[local-name()="shape"]/@id') if (m:=re.fullmatch(r'_x0000_s(\d+)',s))]
        next_id=max([1025,*ids])+1
        for address in new_shapes:
            from openpyxl.utils.cell import coordinate_to_tuple
            row,col=coordinate_to_tuple(address);shape=_shape_factory(row-1,col-1,140,360);shape.set('id',f'_x0000_s{next_id}');vml.append(shape);next_id+=1
        updates[vml_path]=xml(vml)
    updates[rel_path]=xml(rels)

    report_name='시간외 주의사항';existing_names=set(paths)
    for i in range(2,1000):
        if report_name not in existing_names:break
        report_name=f'시간외 주의사항 ({i})'
    else:raise ValueError('주의사항 시트 이름을 만들 수 없습니다.')
    report_path=next_name(used,'xl/worksheets/pief-attention{}.xml')
    rows=[(name,a['day'],a['message'],'확인됨' if a.get('reviewed') else '미확인') for name,_,a in entries]
    updates[report_path]=worksheet_report(rows)
    book_rels_path='xl/_rels/workbook.xml.rels';book_rels=etree.fromstring(zin.read(book_rels_path))
    rid=relation_id(book_rels)
    etree.SubElement(book_rels,'{%s}Relationship'%PKG,Id=rid,Type=REL+'/worksheet',Target=posixpath.relpath(report_path,'xl'))
    sheets=book.find(X+'sheets');sheet_id=max(int(s.get('sheetId')) for s in sheets)+1
    node=etree.SubElement(sheets,X+'sheet',name=report_name,sheetId=str(sheet_id));node.set('{%s}id'%REL,rid)
    set_override(types,report_path,'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
    updates[book_rels_path]=xml(book_rels);updates['[Content_Types].xml']=xml(types)
