import os
from pathlib import Path
os.environ['PIEF_POLICY_FILE']=str(Path(__file__).resolve().parent/'fake-policy.json')
"""가상 자료만 사용하는 월별 급여 전체 흐름 테스트."""
import tempfile
from contextlib import ExitStack
import unittest
from datetime import date
from pathlib import Path
from openpyxl import Workbook,load_workbook
from piefsalary.storage import Store
from piefsalary.contacts import ContactBook
from piefsalary.calculation import calculate_month
from piefsalary.excel_export import export_payroll
from piefsalary.delivery import GmailSettings,make_payslip,send_one
from piefsalary.backup import create_backup,restore_backup


class TestProtector:
    def protect(self,data):return b'test:' + data[::-1]
    def unprotect(self,data):return data[5:][::-1]


class MockSMTP:
    sent=[]
    def __init__(self,*args,**kwargs):pass
    def __enter__(self):return self
    def __exit__(self,*args):pass
    def login(self,*args):pass
    def send_message(self,message,from_addr,to_addrs):
        self.sent.append((message,from_addr,to_addrs));return {}


def make_template(path):
    wb=Workbook();cover=wb.active;cover.title='급여 지급현황';cover['A1']='기존 표지'
    main=wb.create_sheet('급여 상세내역(최종)')
    vals={1:'정규직',2:'가상팀',3:'가상직원',10:3000000,12:160000,13:175000,14:0,15:0,17:0,18:0,19:0,25:100000,26:10000,27:130000,28:30000}
    for col,val in vals.items():main.cell(5,col,val)
    ot=wb.create_sheet('정액시간외 계산');ot['C4']='가상직원'
    wb.create_sheet('시간외근무상세현황');wb.create_sheet('연가보상비 계산')
    sheet=wb.create_sheet('붙임5. 채주별급여지급내역');sheet['A4']='이전 행';sheet['E4']='은행';sheet['F4']='111-222'
    for name in ('급여 상세내역 (2)','승진자 급여내역','일할계산 참고','9월 4시간 미만 근로자 30분 공제'):wb.create_sheet(name)
    wb.save(path)


class FullWorkflowTests(unittest.TestCase):
    def test_synthetic_month_import_through_encrypted_delivery_and_backup(self):
        MockSMTP.sent=[]
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            root=Path(tmp);master=root/'기본값.xlsx';make_template(master)
            s=Store(root/'app');stack.callback(s.db.close);s.set_period('2026-11',carry_payroll=False)
            self.assertEqual(s.import_file('payroll',master),1)
            wb=Workbook();ws=wb.active
            ws.append(['No','이름','부서','직급','근무일자','근무구분','신청시작시간','신청종료시간','출근시간','퇴근시간','신청시간','공제','근무시간','인정시간','신청제목','신청사유'])
            ws.append([1,'가상직원','가상팀','4급','2026-10-12','연장근무','18:00','21:00','09:00','21:00','3시간','1시간','3시간','2시간','',''])
            overtime=root/'근무.xlsx';wb.save(overtime);self.assertEqual(s.import_file('overtime',overtime),1)
            health=[0]*35;health[6]='가상직원';health[17]=99000;health[26]=11000;health[34]=110000
            pension=[0]*17;pension[2]='가상직원';pension[16]=125000
            employment=[0]*26;employment[2]='가상직원';employment[22]=-5000
            s.replace('health','health.xlsx',[(2,health)]);s.replace('pension','pension.xlsx',[(4,pension)]);s.replace('employment','employment.xlsx',[(3,employment)])
            result=calculate_month(s,date(2026,11,20));self.assertTrue(result['ready'],result)
            employee=result['employees'][0]
            self.assertEqual(employee['deductions']['고용보험'],-5000)
            book=ContactBook(s,TestProtector());book.save('가상직원',email='employee@example.org',birth='900101')
            accounts=[{'bank':'은행A','number':'111-222','amount':None},{'bank':'은행B','number':'333-444','amount':200000}]
            book.save_accounts('가상직원',accounts)
            xlsx=root/'완성.xlsx';export_payroll(master,xlsx,result,{'가상직원':accounts})
            output=load_workbook(xlsx,data_only=True);stack.callback(output.close)
            self.assertEqual(output['급여 지급현황']['D33'].value,employee['net'])
            self.assertEqual(output['붙임5. 채주별급여지급내역']['D6'].value,employee['net'])
            pdf=root/'명세서.pdf';make_payslip(result,employee,date(2026,11,20),'900101',pdf)
            gmail=GmailSettings(s,TestProtector());gmail.save('sender@example.org','abcdefghijklmnop')
            send_one(gmail,'2026-11','가상직원','employee@example.org','900101',pdf,smtp_factory=MockSMTP)
            self.assertEqual(MockSMTP.sent[0][2],['employee@example.org'])
            backup=create_backup(s,root/'backup.pief','backup-password-123')
            s.set_period('2026-12');self.assertEqual(len(s.rows('payroll')),1)
            s=restore_backup(s,backup,'backup-password-123',protector=TestProtector());stack.callback(s.db.close)
            self.assertEqual(s.period,'2026-11');self.assertEqual(s.rows('payroll')[0][1][2],'가상직원')
