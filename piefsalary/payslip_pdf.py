"""기관 제공 PDF의 표 구성을 따르는 암호화 급여명세서 생성기.

급여 계산의 정확성이나 발송 준비 여부는 호출자가 별도로 확정해야 한다.
"""
import os
import re
import secrets
import tempfile
import io
from pathlib import Path
import fitz
from fontTools import subset
from fontTools.ttLib import TTFont

INK=(0.05, 0.29, 0.23)
DARK=(0.09, 0.41, 0.32)
PALE=(0.91, 0.95, 0.93)
GRID=(0.73, 0.80, 0.77)
BLACK=(0.10, 0.19, 0.17)
WHITE=(1, 1, 1)


def _font_files():
    candidates=[
        (Path(os.environ.get('WINDIR','C:/Windows'))/'Fonts'/'malgun.ttf',
         Path(os.environ.get('WINDIR','C:/Windows'))/'Fonts'/'malgunbd.ttf'),
        (Path('/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc'),
         Path('/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc')),
    ]
    for regular,bold in candidates:
        if regular.exists() and bold.exists():return regular,bold
    raise RuntimeError('한글 글꼴을 찾을 수 없습니다. Windows 맑은 고딕이 필요합니다.')


def _short(text, maximum=80):
    if text is None:return ''
    result=str(text).strip()
    if any(c in result for c in '\r\n') or len(result)>maximum:
        raise ValueError('명세서 항목에 줄바꿈이 있거나 길이가 너무 깁니다.')
    return result


def _money(n):
    return f'{n:,}원'


def _subset_font(path, characters):
    font=TTFont(str(path),fontNumber=0)
    options=subset.Options()
    options.retain_gids=True
    subsetter=subset.Subsetter(options=options)
    subsetter.populate(text=characters)
    subsetter.subset(font)
    out=io.BytesIO();font.save(out);font.close()
    return out.getvalue()


def create_payslip_pdf(slip, destination, birth_yymmdd, *, department='', weekday='—', holiday='—', accepted='—', overtime_calculation='', note=''):
    """A4 PDF 생성; 생년월일 6자리 암호가 없는 경우 평문 파일을 만들지 않는다."""
    if not re.fullmatch(r'[0-9]{6}',str(birth_yymmdd)):
        raise ValueError('PDF 비밀번호로 사용할 생년월일 6자리가 필요합니다.')
    totals=slip.totals()
    department=_short(department,30)
    weekday,holiday,accepted=(_short(s,30) for s in (weekday,holiday,accepted))
    overtime_calculation=_short(overtime_calculation,68)
    note=_short(note,68)
    if slip.earnings.get('시간외근무수당',0) and not overtime_calculation:
        raise ValueError('시간외근무수당의 산출 근거를 입력하세요.')
    # Long dynamic data must not silently overflow or disappear.
    income=list(slip.earnings.items());deductions=list(slip.deductions.items())
    if max(len(income),len(deductions))>11:
        raise ValueError('지급·공제 항목이 양식 한 페이지의 최대 개수를 넘습니다.')
    if any(len(str(k))>19 for k,_ in income+deductions):
        raise ValueError('지급·공제 항목명이 너무 깁니다.')
    for _,value in income+deductions:
        if abs(value)>999_999_999:raise ValueError('금액이 명세서 표시 범위를 넘습니다.')
    regular,bold=_font_files()
    all_text=('급 여 명 세 서성명부서귀속월지급일차인지급액지급 항목지급액공제 항목공제액'
              '지급액 계공제액 계시간외근무수당 내역평일 시간외근무주말 시간외근무'
              '실제근무 인정시간지급 시간외근무수당산출 근거: (아래 참고)'
              '본 명세서는 최종 급여 엑셀의 확정값을 기준으로 작성되었습니다.'
              '0123456789,-원·' + str(slip.employee) + str(slip.period) + slip.pay_date.isoformat()
              + department + weekday + holiday + accepted + overtime_calculation + '비고' + note
              + ''.join(str(k) for k,_ in income+deductions)
              + ''.join(item.category + item.calculation + str(item.minutes) + '분' for item in slip.overtime))
    regular_bytes=_subset_font(regular,all_text)
    bold_bytes=_subset_font(bold,all_text)
    doc=fitz.open();page=doc.new_page(width=595.276,height=841.89)
    page.insert_font(fontname='kr',fontbuffer=regular_bytes)
    page.insert_font(fontname='krbold',fontbuffer=bold_bytes)
    fonts={'kr':fitz.Font(fontbuffer=regular_bytes), 'krbold':fitz.Font(fontbuffer=bold_bytes)}
    def box(x,y,w,h,fill=None):
        page.draw_rect(fitz.Rect(x,y,x+w,y+h),color=GRID,fill=fill,width=.45)
    def put(text,x,y,size=8.5,bold=False,color=BLACK,align='left',max_width=None):
        text=_short(text,100);font='krbold' if bold else 'kr'
        width=fonts[font].text_length(text,fontsize=size)
        if max_width is not None and width>max_width:
            raise ValueError(f'명세서 셀에 표시할 수 없는 긴 항목입니다: {text[:12]}')
        if align=='right':x-=width
        if align=='center':x-=width/2
        page.insert_text((x,y),text,fontname=font,fontsize=size,color=color)

    def wrap(text, width, size):
        lines=[];line=''
        for char in text:
            candidate=line+char
            if line and fonts['kr'].text_length(candidate,fontsize=size)>width:
                lines.append(line);line=char
            else:line=candidate
        if line:lines.append(line)
        return lines
    put('급 여 명 세 서',297.6,62,20,True,INK,'center')
    # Header block; third row merges all value columns, as in the reference.
    x0,x1,x2,x3,x4=68,139,303,374,527
    for top in (82,107.5):
        box(x0,top,x1-x0,25.5,PALE);box(x1,top,x2-x1,25.5)
        box(x2,top,x3-x2,25.5,PALE);box(x3,top,x4-x3,25.5)
    box(x0,133,x1-x0,25.5,PALE);box(x1,133,x4-x1,25.5)
    for label,y in [('성명',98),('귀속월',123.5),('차인지급액',149)]:put(label,75,y,10,True,INK)
    put('부서',310,98,10,True,INK);put('지급일',310,123.5,10,True,INK)
    put(slip.employee,146,98,max_width=150);put(department,381,98,max_width=140)
    put(slip.period,146,123.5,max_width=150);put(slip.pay_date.isoformat(),381,123.5,max_width=140)
    put(_money(totals['차인지급액']),520,149,9,True,INK,'right',max_width=365)
    # Item table follows the reference's four columns and a shaded total row.
    xx=[62,201,297,436,532]; top=172; header=23;row_h=18
    for i in range(4):
        box(xx[i],top,xx[i+1]-xx[i],header,DARK)
        put(('지급 항목','지급액','공제 항목','공제액')[i],xx[i]+7,top+15,10,True,WHITE)
    row_count=max(len(income),len(deductions),6)
    y=top+header
    for n in range(row_count):
        overtime_row=n<len(income) and income[n][0]=='시간외근무수당' and bool(overtime_calculation)
        calculation_lines=wrap(overtime_calculation,125,6.2) if overtime_row else []
        height=max(31,17+8*len(calculation_lines)) if overtime_row else row_h
        for i in range(4):box(xx[i],y,xx[i+1]-xx[i],height)
        if n<len(income):
            label,value=income[n];put(label,xx[0]+7,y+12,8.2,max_width=125);put(_money(value),xx[2]-7,y+(height/2+3 if overtime_row else 12),8.2,align='right',max_width=84)
            for i,line in enumerate(calculation_lines):
                put(line,xx[0]+7,y+22+i*8,6.2,color=(.45,.54,.50),max_width=125)
        if n<len(deductions):
            label,value=deductions[n];put(label,xx[2]+7,y+12,8.2,max_width=125);put(_money(value),xx[4]-7,y+(height/2+3 if overtime_row else 12),8.2,align='right',max_width=84)
        y+=height
    for i in range(4):box(xx[i],y,xx[i+1]-xx[i],23,PALE)
    for text,x in [('지급액 계',xx[0]+7),('공제액 계',xx[2]+7)]:put(text,x,y+15,9,True,INK)
    put(_money(totals['지급총액']),xx[2]-7,y+15,9,True,INK,'right',84)
    put(_money(totals['공제총액']),xx[4]-7,y+15,9,True,INK,'right',84)
    y+=45;put('시간외근무수당 내역',51,y,10,True,INK)
    ot_total=slip.earnings.get('시간외근무수당',0)
    vals=[('평일 시간외근무',weekday),('주말 시간외근무',holiday),('실제근무 인정시간',accepted)]
    vals.extend((item.category, f'{item.minutes}분 · {item.calculation}') for item in slip.overtime)
    vals.append(('지급 시간외근무수당',_money(ot_total)))
    if len(vals)>12:raise ValueError('시간외 세부 항목이 양식 한 페이지의 최대 개수를 넘습니다.')
    y+=8
    if y+20*(len(vals)+(1 if note else 0))>810:
        raise ValueError('항목이 한 페이지에 들어가지 않습니다. 내용을 확인하세요.')
    for i,(label,value) in enumerate(vals):
        is_total=i==len(vals)-1
        fill=PALE if is_total else None
        box(62,y,136,20,fill);box(198,y,334,20,fill)
        put(label,69,y+13,8.5,is_total,INK if is_total else BLACK,max_width=122)
        put(value,525,y+13,8.5,is_total,INK if is_total else BLACK,'right',320)
        y+=20
    if note:
        box(62,y,136,20);box(198,y,334,20)
        put('비고',69,y+13,8.5,max_width=122)
        put(note,205,y+13,8.5,max_width=320)
    payload=doc.tobytes(encryption=fitz.PDF_ENCRYPT_AES_256,owner_pw=secrets.token_hex(16),
                        user_pw=str(birth_yymmdd),permissions=fitz.PDF_PERM_PRINT)
    doc.close()
    dest=Path(destination);dest.parent.mkdir(parents=True,exist_ok=True)
    fd,temp=tempfile.mkstemp(prefix='.payslip-',suffix='.tmp',dir=dest.parent)
    try:
        with os.fdopen(fd,'wb') as f:f.write(payload)
        os.replace(temp,dest)
    except Exception:
        try:os.unlink(temp)
        except OSError:pass
        raise
    return dest
