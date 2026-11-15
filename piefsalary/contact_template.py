"""급여명세서 수신자 일괄 등록용 빈 엑셀 양식."""
from pathlib import Path
from tempfile import mkstemp
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def create_contact_template(destination):
    dest=Path(destination)
    if dest.suffix.lower()!='.xlsx':raise ValueError('엑셀 파일 형식(.xlsx)으로 저장하세요.')
    workbook=Workbook()
    try:
        sheet=workbook.active;sheet.title='수신자 입력'
        sheet.append(['성명','이메일','생년월일'])
        for cell in sheet[1]:
            cell.font=Font(bold=True,color='FFFFFFFF')
            cell.fill=PatternFill('solid',fgColor='14685B')
            cell.alignment=Alignment(horizontal='center',vertical='center')
        sheet.row_dimensions[1].height=26
        for index,width in enumerate((20,38,20),1):sheet.column_dimensions[get_column_letter(index)].width=width
        for row in sheet.iter_rows(min_row=2,max_row=101,min_col=3,max_col=3):row[0].number_format='@'
        sheet.freeze_panes='A2';sheet.auto_filter.ref='A1:C101'
        guide=workbook.create_sheet('작성 안내')
        guide.column_dimensions['A'].width=95
        lines=[
            '급여명세서 수신자 등록 양식 작성 안내',
            '1. 수신자 입력 시트의 두 번째 행부터 직원 정보를 작성합니다.',
            '2. 성명은 급여대장에 등록된 직원 이름과 정확히 같아야 합니다.',
            '3. 이메일과 생년월일 중 하나 이상을 입력합니다. 둘 다 입력해도 됩니다.',
            '4. 생년월일은 6자리(YYMMDD) 또는 8자리(YYYYMMDD)로 입력합니다.',
            '5. 생년월일이 0으로 시작하면 앞의 0을 포함해 텍스트로 입력합니다.',
            '6. 같은 이름을 한 파일에 두 번 넣지 않습니다. 동명이인은 별도 확인이 필요합니다.',
            '7. 빈칸인 이메일이나 생년월일은 기존에 저장된 값을 유지합니다.',
            '8. 작성 후 수신자 엑셀 가져오기로 불러옵니다. 가져오기만으로 메일은 발송되지 않습니다.',
            '9. 예시: 성명 홍길동 / 이메일 example@example.com / 생년월일 19900101',
        ]
        for row,text in enumerate(lines,1):
            cell=guide.cell(row,1,text);cell.alignment=Alignment(wrap_text=True,vertical='center')
            if row==1:cell.font=Font(size=14,bold=True,color='14685B');guide.row_dimensions[row].height=28
            else:guide.row_dimensions[row].height=23
        workbook.active=0
        dest.parent.mkdir(parents=True,exist_ok=True)
        fd,tmp=mkstemp(prefix='.contact-template-',suffix='.xlsx',dir=dest.parent);os.close(fd)
        try:workbook.save(tmp);os.replace(tmp,dest)
        except Exception:
            try:os.unlink(tmp)
            except OSError:pass
            raise
    finally:workbook.close()
