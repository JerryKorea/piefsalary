import os
from pathlib import Path
os.environ['PIEF_POLICY_FILE']=str(Path(__file__).resolve().parent/'fake-policy.json')
import tempfile
from contextlib import ExitStack
import unittest
from datetime import date
from pathlib import Path
from piefsalary.overtime import Record, calculate_day, minute, duration_text
from piefsalary.storage import Store


def managed_store(path,stack):
    store=Store(path)
    stack.callback(store.db.close)
    return store


def rec(no, start, end, *, kind='휴일근무', name='테스트', raw=60, day=date(2026,10,17), cin=None, cout=None):
    return Record(no,name,day,kind,minute(start),minute(end,end=True),minute(cin or start),minute(cout or end,end=True),raw)


class OvertimeTests(unittest.TestCase):
    def test_weekday_meal_break_covers_first_four_hour_threshold(self):
        result=calculate_day([rec(1,'18:00','22:00',kind='연장근무',day=date(2026,10,12))])
        self.assertEqual(result['break_intervals'],[(1080,1140)])
        self.assertEqual(result['break'],60)
        self.assertEqual(result['buckets'],{150:180})
        result=calculate_day([rec(1,'18:00','23:00',kind='연장근무',day=date(2026,10,12))])
        self.assertEqual(result['break_intervals'],[(1080,1140)])
        self.assertEqual(result['break'],60)
        self.assertEqual(result['buckets'],{150:180,200:60})
        for end, accepted in [('22:59',239),('23:01',241)]:
            result=calculate_day([rec(1,'18:00',end,kind='연장근무',day=date(2026,10,12))])
            self.assertEqual((result['break'],sum(result['buckets'].values())),(60,accepted))
        result=calculate_day([rec(1,'09:00','18:00',kind='연장근무',day=date(2026,10,12))])
        self.assertEqual(result['break_intervals'],[(540,600),(1050,1080)])
        self.assertEqual((result['break'],sum(result['buckets'].values())),(90,450))

    def test_exact_thresholds(self):
        for end,gross,deduct,paid in [('12:59',239,0,239),('13:00',240,30,210),('17:00',480,60,420)]:
            r=calculate_day([rec(1,'09:00',end)])
            self.assertEqual((r['gross'],r['break'],sum(r['buckets'].values())),(gross,deduct,paid))
        result=calculate_day([rec(1,'09:00','21:00')],breaks=[(12*60,13*60),(16*60,16*60+30)])
        self.assertEqual((result['gross'],result['break'],result['buckets']), (720,90,{150:480,200:150}))
    def test_split_application_daily(self):
        result=calculate_day([rec(1,'10:00','12:00'),rec(2,'12:00','21:00')],breaks=[(12*60,13*60)])
        self.assertEqual(result['buckets'],{150:480,200:120})
    def test_weekday_automatic_break_and_night_rate(self):
        rows=[rec(1,'18:00','22:00',kind='연장근무',day=date(2026,10,12)),rec(2,'22:00','23:54',kind='연장근무',day=date(2026,10,12))]
        result=calculate_day(rows)
        self.assertFalse(result['blocked'])
        self.assertEqual(result['break_intervals'],[(18*60,19*60)])
        self.assertEqual(result['buckets'],{150:180,200:114})
        self.assertEqual(calculate_day(rows,breaks=[(18*60,19*60)])['buckets'],{150:180,200:114})
    def test_break_thresholds_apply_to_weekdays_and_holidays(self):
        for kind,day in [('연장근무',date(2026,10,12)),('휴일근무',date(2026,10,17))]:
            for end in ('09:30','10:00','12:59','13:00','13:59','14:00','17:00','18:00','21:00','22:00'):
                result=calculate_day([rec(1,'09:00',end,kind=kind,day=day)])
                gross=result['gross']
                base=min(gross,60) if kind=='연장근무' else 0
                deduction=base+max(0,(gross-base)//240-(kind=='연장근무'))*30
                self.assertEqual(result['break'],deduction)
                self.assertFalse(result['blocked'])
                self.assertEqual(sum(result['buckets'].values()),result['gross']-deduction)
    def test_gapped_intervals_automatically_allocate_daily_break(self):
        rows=[rec(1,'09:00','11:00'),rec(2,'12:00','15:00')]
        result=calculate_day(rows)
        self.assertFalse(result['blocked'])
        self.assertEqual(result['break_intervals'],[(13*60+30,14*60)])
        self.assertEqual(sum(result['buckets'].values()),270)
        self.assertFalse(calculate_day(rows,breaks=[(12*60,12*60+30)])['blocked'])
    def test_break_overlaps_night_boundary(self):
        result=calculate_day([rec(1,'17:15','22:15',kind='연장근무',day=date(2026,10,12))])
        self.assertEqual(result['break_intervals'],[(17*60+15,18*60+15)])
        self.assertEqual(result['buckets'],{150:225,200:15})
    def test_overlap_does_not_double_count(self):
        self.assertTrue(calculate_day([rec(1,'09:00','12:00'),rec(2,'11:00','13:00')])['blocked'])
    def test_missing_punch_and_exclusion(self):
        r=Record(1,'테스트',date(2026,10,12),'연장근무',1080,1260,None,None,60)
        x=calculate_day([r]);self.assertEqual(x['gross'],0);self.assertEqual(len(x['warnings']),2)
        self.assertEqual(calculate_day([rec(1,'09:00','17:00',name='가상대표')])['gross'],0)
    def test_zero_review(self):
        self.assertEqual(calculate_day([rec(1,'09:00','17:00',raw=0)])['gross'],0)
        self.assertEqual(calculate_day([rec(1,'09:00','17:00',raw=0)],include_zero=True)['gross'],480)
    def test_time(self):
        self.assertEqual(minute('00:00',end=True),1440)
        self.assertEqual(duration_text('3시간 30분'),210)
        with self.assertRaises(ValueError): minute('25:00')


class ImportTests(unittest.TestCase):
    def test_synthetic_workbooks(self):
        from openpyxl import Workbook
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            store=managed_store(tmp,stack)
            folder=Path(tmp)
            wb=Workbook();ws=wb.active;ws.title='급여 상세내역(최종)';ws['A3']='정규직';ws['C3']='가상직원'
            payroll=folder/'payroll.xlsx';wb.save(payroll)
            wb=Workbook();ws=wb.active;ws.append(['No','이름','부서']);ws.append([1,'가상직원','가상팀'])
            overtime=folder/'overtime.xlsx';wb.save(overtime)
            wb=Workbook();ws=wb.active;head=['고지년월']+[None]*5+['성명'];ws.append(head);ws.append(['202610']+[None]*5+['가상직원','가상번호'])
            health=folder/'health.xlsx';wb.save(health)
            wb=Workbook();ws=wb.active;ws.append(['통보서']);ws.append([]);ws.append(['고지년월',None,'성명']);ws.append(['2026-10',None,'가상직원','가상번호'])
            pension=folder/'pension.xlsx';wb.save(pension)
            wb=Workbook();ws=wb.active;ws.append(['머리글']);ws.append(['순번',None,'근로자명']);ws.append(['1',None,'가상직원','생년월일','원부번호'])
            employment=folder/'employment.xlsx';wb.save(employment)
            for kind,path in [('payroll',payroll),('overtime',overtime),('health',health),('pension',pension),('employment',employment)]:
                self.assertEqual(store.import_file(kind,path),1)
                self.assertEqual(len(store.rows(kind)),1)
            self.assertIsNone(store.rows('health')[0][1][7])
            self.assertIsNone(store.rows('pension')[0][1][3])
            self.assertIsNone(store.rows('employment')[0][1][3])
            store.set_pref('tax:test',80)
            store.db.close()
            store=managed_store(tmp,stack)
            self.assertEqual(store.get_pref('tax:test'),80)
            self.assertEqual(store.template_path().read_bytes(),payroll.read_bytes())

    def test_periods_preserve_history_and_carry_payroll_only(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=managed_store(tmp,stack);s.set_period('2040-10',carry_payroll=False)
            s.replace('payroll','master.xlsx',[(3,['정규직','팀','직원'])])
            s.replace('overtime','oct.xlsx',[(2,[1,'직원'])]);s.set_pref('day:2026-10-01:직원',{'holiday':True})
            s.set_pref('tax:직원',80);s.set_period('2040-11')
            self.assertEqual(len(s.rows('payroll')),1);self.assertEqual(s.rows('overtime'),[])
            self.assertIsNone(s.get_pref('day:2026-10-01:직원'))
            s.replace('overtime','nov.xlsx',[(2,[2,'직원'])]);s.db.close()
            s=managed_store(tmp,stack);self.assertEqual(s.period,'2040-11')
            s.set_period('2040-10');self.assertEqual(s.rows('overtime')[0][1][0],1)
            self.assertEqual(s.get_pref('day:2026-10-01:직원'),{'holiday':True})
            self.assertEqual(s.get_pref('tax:직원'),80)

class InsuranceTests(unittest.TestCase):
    def test_worker_only_and_adjustments(self):
        from piefsalary.insurance import extract
        row=[0]*35;row[6]='직원';row[17]=100;row[18]=-20;row[26]=12;row[27]=2;row[32]=3;row[33]=1;row[34]=98
        self.assertEqual(extract('health',row)[1], {'건강보험':83,'장기요양보험':15})
        row[34]=99
        with self.assertRaises(ValueError):extract('health',row)
        employment=[0]*26;employment[2]='직원';employment[22]=-100;employment[23]=5000
        self.assertEqual(extract('employment',employment)[1]['고용보험'],-100)
    def test_duplicate_not_matched(self):
        from piefsalary.insurance import reconcile
        payroll=[(1,['정규직','팀','직원']),(2,['정규직','팀','직원'])]
        row=[0]*26;row[2]='직원';row[22]=500
        result=reconcile(payroll,{'employment':[(1,row)]})
        self.assertFalse(result['직원']['금액'])
        self.assertTrue(result['직원']['상태'])

class AllowanceTests(unittest.TestCase):
    def test_compensatory_leave_uses_only_actual_premium(self):
        from piefsalary.payroll import overtime_allowance
        from decimal import Decimal
        buckets={150:1000,200:200,250:1}
        original=overtime_allowance(12540,0,0,0,buckets)
        converted=overtime_allowance(12540,0,0,0,buckets,leave_minutes=480)
        self.assertEqual(converted['premium_minutes'],Decimal('701.5'))
        self.assertEqual(converted['fixed'],original['fixed'])
        self.assertEqual(converted['actual'],1420)
        self.assertEqual(converted['leave_deduction'],480)
        self.assertEqual(converted['total'],original['total']-480)
        for invalid in (-480,1,960,True):
            with self.assertRaises(ValueError):overtime_allowance(12540,0,0,0,buckets,leave_minutes=invalid)
        with self.assertRaises(ValueError):overtime_allowance(12540,0,0,0,{150:959},leave_minutes=480)
        self.assertEqual(overtime_allowance(12540,0,0,0,{150:960},leave_minutes=480)['leave_minutes'],480)
    def test_daily_estimate_and_monthly_rounding(self):
        from decimal import Decimal
        from piefsalary.payroll import overtime_actual_estimate
        rate=Decimal('9')
        self.assertEqual(overtime_actual_estimate(rate,{150:1,200:1}),30)
        self.assertEqual(overtime_actual_estimate(rate,{150:1})*2,20)
        self.assertEqual(overtime_actual_estimate(rate,{150:2}),20)
        self.assertEqual(overtime_actual_estimate(rate,{150:1})*3,30)
        self.assertEqual(overtime_actual_estimate(rate,{150:3}),40)
        with self.assertRaises(ValueError):overtime_actual_estimate(rate,{150:-1})
    def test_separate_truncation_and_buckets(self):
        from piefsalary.payroll import overtime_allowance
        x=overtime_allowance(3135000,160000,175000,0,{150:180,200:114},600)
        self.assertEqual(x['ordinary_wage'],3470000)
        self.assertEqual(x['actual'],137800)
        self.assertEqual(x['fixed'],249040)
        self.assertEqual(x['total'],386840)
    def test_manual_fixed_and_validation(self):
        from piefsalary.payroll import overtime_allowance
        self.assertEqual(overtime_allowance(1000000,0,0,0,{},fixed_override=240630)['fixed'],240630)
        with self.assertRaises(ValueError):overtime_allowance(1000000,0,0,0,{150:-1})

class PayslipTests(unittest.TestCase):
    def test_totals_include_refund(self):
        from piefsalary.payslip import Payslip, OvertimeDetail
        slip=Payslip('직원',date(2026,11,25),'2026-11',{'기본급':3000000,'시간외근무수당':200000},{'고용보험':-10000,'소득세':100000},(OvertimeDetail('연장',120,'통상시급 × 1.5 × 2시간'),))
        self.assertEqual(slip.totals(),{'지급총액':3200000,'공제총액':90000,'차인지급액':3110000})
    def test_reject_invalid_inputs(self):
        from piefsalary.payslip import Payslip
        with self.assertRaises(ValueError):Payslip('',date(2026,11,25),'2026-11',{'기본급':2000000},{'소득세':1.5}).totals()

class PayslipPdfTests(unittest.TestCase):
    def test_encrypted_pdf_and_expected_values(self):
        import fitz
        from piefsalary.payslip import Payslip
        from piefsalary.payslip_pdf import create_payslip_pdf
        slip=Payslip('테스트 직원',date(2026,11,20),'2026년 11월',{'기본급':3000000,'시간외근무수당':200000},{'건강보험':100000,'소득세':50000})
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            path=Path(tmp)/'명세서.pdf'
            create_payslip_pdf(slip,path,'900101',department='기획팀',weekday='2일 / 3시간',accepted='3시간',overtime_calculation='통상임금 기준 시간외수당')
            self.assertLess(path.stat().st_size,2_000_000)
            doc=fitz.open(path)
            self.assertTrue(doc.needs_pass)
            self.assertFalse(doc.authenticate('111111'))
            self.assertTrue(doc.authenticate('900101'))
            text=doc[0].get_text()
            for expected in ('테스트 직원','3,200,000원','3,050,000원','시간외근무수당 내역','통상임금 기준 시간외수당'):
                self.assertIn(expected,text)
            self.assertNotIn('산출 근거:',text)
            self.assertNotIn('본 명세서는 최종 급여 엑셀의 확정값을 기준으로 작성되었습니다.',text)
            self.assertNotIn('아래 참고',text)
            doc.close()
    def test_missing_password_or_overtime_formula_is_rejected(self):
        from piefsalary.payslip import Payslip
        from piefsalary.payslip_pdf import create_payslip_pdf
        slip=Payslip('직원',date(2026,11,20),'2026년 11월',{'시간외근무수당':1000},{})
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            p=Path(tmp)/'x.pdf'
            with self.assertRaises(ValueError):create_payslip_pdf(slip,p,'123')
            with self.assertRaises(ValueError):create_payslip_pdf(slip,p,'900101')
            self.assertFalse(p.exists())

class ContactsTests(unittest.TestCase):
    class FakeProtector:
        def protect(self,data):return b'test:' + data[::-1]
        def unprotect(self,data):
            if not data.startswith(b'test:'):raise ValueError('invalid test blob')
            return data[5:][::-1]
    def test_birth_formats_and_validation(self):
        from piefsalary.contacts import birth_six, validate_email
        self.assertEqual(birth_six(date(2001,2,3)),'010203')
        self.assertEqual(birth_six(10203),'010203')
        self.assertEqual(birth_six('1999-12-31'),'991231')
        with self.assertRaises(ValueError):birth_six('991332')
        with self.assertRaises(ValueError):validate_email('broken address')
    def test_import_merge_and_duplicate_atomicity(self):
        from openpyxl import Workbook
        from piefsalary.contacts import ContactBook
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            store=managed_store(tmp,stack);store.replace('payroll','base',[(1,['정규직','팀','직원A']),(2,['정규직','팀','직원B'])])
            book=ContactBook(store,self.FakeProtector());book.save('직원A',birth='010203')
            wb=Workbook();ws=wb.active;ws.append(['성명','이메일']);ws.append(['직원A','worker@example.org']);p=Path(tmp)/'contacts.xlsx';wb.save(p)
            self.assertEqual(book.import_excel(p),1)
            self.assertEqual(book.read('직원A'),{'birth':'010203','email':'worker@example.org'})
            ws.append(['직원A','different@example.org']);wb.save(p)
            with self.assertRaises(ValueError):book.import_excel(p)
            self.assertEqual(book.read('직원A')['email'],'worker@example.org')
            self.assertNotIn(b'010203',store.db.execute('SELECT secret FROM contacts').fetchone()[0])

class TaxTests(unittest.TestCase):
    def test_legal_table_and_percentages(self):
        from piefsalary.tax import withholding,tax_table
        self.assertEqual(len(tax_table()),646)
        dt=date(2026,11,20)
        self.assertEqual(withholding(3_500_000,dt)['소득세'],127220)
        self.assertEqual(withholding(4_000_000,dt,80),{'소득세':156760,'지방소득세':15670})
        self.assertEqual(withholding(4_000_000,dt,120)['소득세'],235150)
        self.assertEqual(withholding(1_060_000,dt,80)['소득세'],0)
        self.assertEqual(withholding(9_999_999,dt)['소득세'],1503990)
        self.assertEqual(withholding(10_000_000,dt)['소득세'],1507400)
        self.assertEqual(withholding(12_000_000,dt)['소득세'],2218400)
    def test_not_guess_future_year(self):
        from piefsalary.tax import withholding
        with self.assertRaises(ValueError):withholding(4_000_000,date(2027,1,20))

class MonthCalculationTests(unittest.TestCase):
    def _store(self,tmp,stack):
        s=managed_store(tmp,stack);s.set_period('2026-11',carry_payroll=False)
        row=[None]*32
        row[0:3]=['정규직','가상팀','가상직원']
        for index,value in {9:3000000,11:160000,12:175000,13:0,14:0,16:0,17:0,18:0,24:100000,25:10000,26:130000,27:30000}.items():row[index]=value
        s.replace('payroll','synthetic.xlsx',[(3,row)])
        ot=[1,'가상직원','가상팀','4급','2026-10-12','연장근무','18:00','21:00','09:00','21:00','3시간','1시간','3시간','2시간','','']
        s.replace('overtime','synthetic.xlsx',[(2,ot)])
        return s
    def test_batch_confirmation_preserves_each_days_other_settings(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=self._store(tmp,stack);s.set_pref('day:2026-10-12:가상직원',{'deduction_override':60,'include_zero':True})
            calls=[];s.on_change=lambda:calls.append(True)
            s.confirm_overtime_days([('2026-10-12','가상직원'),('2026-10-13','가상직원')])
            self.assertEqual(s.get_pref('day:2026-10-12:가상직원'),{'deduction_override':60,'include_zero':True,'reviewed':True})
            self.assertTrue(s.get_pref('day:2026-10-13:가상직원')['reviewed']);self.assertEqual(len(calls),1)
            s.set_period('2026-12',carry_payroll=False)
            self.assertEqual(s.get_pref('day:2026-10-12:가상직원',{}),{})
    def test_calculate_and_retain_existing_insurance(self):
        from piefsalary.calculation import calculate_month,component_totals
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=self._store(tmp,stack);result=calculate_month(s,date(2026,11,20));self.assertTrue(result['ready'],result)
            r=result['employees'][0]
            self.assertEqual(r['buckets'],{150:120})
            self.assertEqual(r['deductions']['국민연금'],130000)
            self.assertEqual(r['gross']-r['deduct'],r['net'])
            self.assertEqual(r['gross'],result['gross'])
            earned,deducted=component_totals(result)
            self.assertEqual(sum(earned.values()),result['gross'])
            self.assertEqual(sum(deducted.values()),result['deduct'])
            self.assertIn('시간외근무수당',earned)
            self.assertIn('소득세',deducted)
    def test_compensatory_leave_monthly_payroll_payslip_and_reset(self):
        import fitz
        from openpyxl import load_workbook
        from test_workflow import make_template
        from piefsalary.calculation import calculate_month
        from piefsalary.delivery import make_payslip
        from piefsalary.excel_export import export_payroll
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            root=Path(tmp);s=self._store(tmp,stack)
            payroll=s.rows('payroll')[0][1];s.replace('payroll','synthetic.xlsx',[(5,payroll)])
            row=s.rows('overtime')[0][1];rows=[]
            for i,day in enumerate(('2026-10-17','2026-10-18','2026-10-24'),1):
                r=list(row);r[0]=i;r[4]=day;r[5]='휴일근무';r[6:10]=['09:00','17:00','09:00','17:00'];rows.append((i,r))
            s.replace('overtime','synthetic.xlsx',rows)
            before=calculate_month(s,date(2026,11,20));self.assertTrue(before['ready'],before)
            s.set_pref('comp_leave:2026-11:가상직원',480)
            after=calculate_month(s,date(2026,11,20));self.assertTrue(after['ready'],after)
            employee=after['employees'][0];original=before['employees'][0]
            self.assertEqual(employee['buckets'],original['buckets'])
            self.assertEqual(employee['ordinary']['premium_minutes'],630)
            self.assertEqual(employee['ordinary']['leave_minutes'],480)
            self.assertEqual(employee['ordinary']['fixed'],original['ordinary']['fixed'])
            self.assertEqual(original['gross']-employee['gross'],employee['ordinary']['leave_deduction'])
            pdf=root/'slip.pdf';make_payslip(after,employee,date(2026,11,20),'900101',pdf)
            doc=fitz.open(pdf);stack.callback(doc.close);self.assertTrue(doc.authenticate('900101'))
            text=doc[0].get_text();self.assertIn('비고',text);self.assertIn('보상휴가 전환 480분',text)
            self.assertIn(f"{employee['ordinary']['leave_deduction']:,}원",text)
            template=root/'template.xlsx';make_template(template)
            output=root/'result.xlsx';export_payroll(template,output,after,{'가상직원':[{'bank':'은행','number':'123-456','amount':None}]})
            wb=load_workbook(output,data_only=False);stack.callback(wb.close)
            self.assertIn('-480',wb['정액시간외 계산']['T4'].value)
            self.assertEqual(wb['급여 상세내역(최종)']['P5'].value,"='정액시간외 계산'!X4")
            s.set_pref('day:2026-10-17:가상직원',{'buckets_override':{'150':0}})
            stale=calculate_month(s,date(2026,11,20));self.assertFalse(stale['ready'])
            self.assertTrue(any('가산분을 초과' in issue for issue in stale['employees'][0]['issues']))
            s.set_pref('day:2026-10-17:가상직원',{})
            s.set_pref('payedit:2026-11:가상직원',{'시간외근무수당':123456})
            self.assertFalse(calculate_month(s,date(2026,11,20))['ready'])
            s.set_pref('payedit:2026-11:가상직원',{})
            s.set_period('2026-12');self.assertEqual(s.get_pref('comp_leave:2026-12:가상직원',0),0)
            s.set_period('2026-11');self.assertEqual(s.get_pref('comp_leave:2026-11:가상직원'),480)
            self.assertTrue(s.has_relevant_adjustments('overtime'))
            s.replace('overtime','synthetic.xlsx',rows);self.assertEqual(s.get_pref('comp_leave:2026-11:가상직원',0),0)
    def test_attention_is_exportable_and_variable_meal_is_allowed(self):
        from piefsalary.calculation import calculate_month
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=self._store(tmp,stack);row=s.rows('overtime')[0][1];row[8]=None
            s.replace('overtime','synthetic.xlsx',[(2,row)])
            result=calculate_month(s,date(2026,11,20));self.assertTrue(result['ready'])
            self.assertTrue(any('출근기록 누락' in e['message'] for e in result['employees'][0]['attention']))
            s.set_pref('day:2026-10-12:가상직원',{'reviewed':True})
            self.assertTrue(calculate_month(s,date(2026,11,20))['ready'])
            s.set_pref('payedit:2026-11:가상직원',{'정액급식비':200000})
            self.assertTrue(calculate_month(s,date(2026,11,20))['ready'])
            s.set_pref('payedit:2026-11:가상직원',{'정액급식비':200000,'비과세급식비':200000})
            result=calculate_month(s,date(2026,11,20))
            self.assertTrue(result['ready']);self.assertEqual(result['employees'][0]['ordinary_meal'],160000)
    def test_prorated_meal_uses_actual_amount_for_tax_exemption(self):
        from piefsalary.calculation import calculate_month
        from piefsalary.tax import withholding
        for meal in (0,80000,160000,180000,200000,220000):
            with self.subTest(meal=meal), tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
                s=self._store(tmp,stack);s.set_pref('payedit:2026-11:가상직원',{'정액급식비':meal})
                result=calculate_month(s,date(2026,11,20));self.assertTrue(result['ready'],result)
                employee=result['employees'][0];self.assertEqual(employee['earnings']['정액급식비'],meal)
                expected=withholding(employee['gross']-min(meal,200000),date(2026,11,20))
                self.assertEqual(employee['deductions']['소득세'],expected['소득세'])
                self.assertEqual(employee['deductions']['지방소득세'],expected['지방소득세'])
    def test_invalid_manual_meal_exemption_still_blocks(self):
        from piefsalary.calculation import calculate_month
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=self._store(tmp,stack);s.set_pref('payedit:2026-11:가상직원',{'정액급식비':80000,'비과세급식비':160000})
            result=calculate_month(s,date(2026,11,20));self.assertFalse(result['ready'])
            self.assertTrue(any('비과세 급식비는 지급액 이하' in issue for issue in result['employees'][0]['issues']))
    def test_cautions_and_blocking_discrepancies(self):
        from piefsalary.calculation import calculate_month
        from piefsalary.delivery import make_payslip
        for index,value,expected in [(13,'0분','원본 인정 0분'),(8,None,'출근기록 누락'),(9,None,'퇴근기록 누락')]:
            with self.subTest(expected=expected), tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
                s=self._store(tmp,stack);row=s.rows('overtime')[0][1];row[index]=value;s.replace('overtime','synthetic.xlsx',[(2,row)])
                result=calculate_month(s,date(2026,11,20));self.assertTrue(result['ready'],result)
                self.assertTrue(any(expected in a['message'] for a in result['employees'][0]['attention']))
                with self.assertRaisesRegex(ValueError,'주의사항'):
                    make_payslip(result,result['employees'][0],date(2026,11,20),'900101',Path(tmp)/'slip.pdf')
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=self._store(tmp,stack);row=s.rows('overtime')[0][1];row[9]='17:00';s.replace('overtime','synthetic.xlsx',[(2,row)])
            result=calculate_month(s,date(2026,11,20));self.assertFalse(result['ready'])
            self.assertTrue(any('퇴근시각' in x for x in result['employees'][0]['issues']))
    def test_labour_day_requires_explicit_classification(self):
        from piefsalary.calculation import calculate_month
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=self._store(tmp,stack);row=s.rows('overtime')[0][1];row[4]='2026-05-01';s.replace('overtime','synthetic.xlsx',[(2,row)])
            result=calculate_month(s,date(2026,11,20));self.assertFalse(result['ready'])
            s.set_pref('day:2026-05-01:가상직원',{'holiday_override':'holiday'})
            self.assertTrue(calculate_month(s,date(2026,11,20))['ready'])

class TransferTests(unittest.TestCase):
    def test_split_and_guards(self):
        from piefsalary.transfers import allocate
        accounts=[{'bank':'은행A','number':'123-456','amount':None},{'bank':'은행B','number':'987-654','amount':200000}]
        parts=allocate(1000000,accounts)
        self.assertEqual([p['amount'] for p in parts],[800000,200000])
        self.assertEqual(sum(p['amount'] for p in parts),1000000)
        with self.assertRaises(ValueError):allocate(199999,accounts)
        with self.assertRaises(ValueError):allocate(1000000,accounts+[accounts[0]])
        with self.assertRaises(ValueError):allocate(-1,accounts)

class WorkbookExportTests(unittest.TestCase):
    def test_attention_cells_comments_and_report_preserve_template(self):
        from openpyxl import load_workbook
        from openpyxl.comments import Comment
        from openpyxl.styles import Font
        from test_workflow import make_template
        from piefsalary.calculation import calculate_month
        from piefsalary.excel_export import export_payroll
        for existing in (False,True):
            with self.subTest(existing=existing), tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
                root=Path(tmp);s=MonthCalculationTests()._store(tmp,stack)
                payroll=s.rows('payroll')[0][1];s.replace('payroll','synthetic.xlsx',[(5,payroll)])
                record=s.rows('overtime')[0][1];record[9]=None
                s.replace('overtime','synthetic.xlsx',[(2,record)])
                template=root/'template.xlsx';make_template(template)
                wb=load_workbook(template);main=wb['급여 상세내역(최종)'];main['P5'].font=Font(bold=True)
                if existing:
                    main['P5'].comment=Comment('기존 메모','원저자');main['J5'].comment=Comment('다른 기존 메모','원저자')
                wb.save(template);wb.close()
                result=calculate_month(s,date(2026,11,20));self.assertTrue(result['ready'],result)
                path=root/'output.xlsx';export_payroll(template,path,result,{'가상직원':[{'bank':'은행','number':'123-456','amount':None}]})
                out=load_workbook(path);stack.callback(out.close)
                cell=out['급여 상세내역(최종)']['P5']
                self.assertEqual(cell.fill.fgColor.rgb,'FFFFE699');self.assertTrue(cell.font.bold)
                self.assertIn('퇴근기록 누락',cell.comment.text)
                if existing:
                    self.assertIn('기존 메모',cell.comment.text)
                    self.assertEqual(out['급여 상세내역(최종)']['J5'].comment.text,'다른 기존 메모')
                sheet=out['시간외 주의사항']
                self.assertEqual(sheet['A2'].value,'가상직원');self.assertEqual(sheet['B2'].value,'2026-10-12')
                self.assertIn('퇴근기록 누락',sheet['C2'].value)
                self.assertEqual(sheet['D2'].value,'미확인')
    def test_preserves_template_and_reconciles_synthetic_output(self):
        from hashlib import sha256
        from openpyxl import Workbook,load_workbook
        from openpyxl.styles import PatternFill
        from piefsalary.calculation import calculate_month
        from piefsalary.excel_export import export_payroll
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            temp=Path(tmp);s=MonthCalculationTests()._store(tmp,stack)
            payroll=s.rows('payroll')[0][1];s.replace('payroll','synthetic.xlsx',[(5,payroll)])
            wb=Workbook();cover=wb.active;cover.title='급여 지급현황';cover['A1']='old';cover['D5']=0
            main=wb.create_sheet('급여 상세내역(최종)');main['A5']='정규직';main['C5']='가상직원';main['J5']=3000000
            main['G5']=-36000000;main['K5']=-36000000
            main['J5'].fill=PatternFill(fill_type='solid',fgColor='33AA55')
            ot=wb.create_sheet('정액시간외 계산');ot['C4']='가상직원';ot['C5']='이전 직원';ot['X5']=999999
            wb.create_sheet('시간외근무상세현황');wb.create_sheet('연가보상비 계산')
            trans=wb.create_sheet('붙임5. 채주별급여지급내역');trans['A4']='오래된 직원';trans['F4']='111111';trans.merge_cells('A2:A3')
            for name in ['급여 상세내역 (2)','승진자 급여내역','일할계산 참고','9월 4시간 미만 근로자 30분 공제']:wb.create_sheet(name)
            template=temp/'template.xlsx';wb.save(template);before=sha256(template.read_bytes()).hexdigest()
            result=calculate_month(s,date(2026,11,20));self.assertTrue(result['ready'],result)
            accounts={'가상직원':[{'bank':'은행A','number':'123-456','amount':None},{'bank':'은행B','number':'987-654','amount':200000}]}
            out=temp/'output.xlsx';export_payroll(template,out,result,accounts)
            self.assertEqual(sha256(template.read_bytes()).hexdigest(),before)
            saved=load_workbook(out,data_only=True);stack.callback(saved.close)
            self.assertEqual(len(saved.sheetnames),10)
            self.assertEqual(saved['급여 상세내역(최종)']['W5'].value,result['gross'])
            self.assertEqual(saved['급여 상세내역(최종)']['J5'].fill.fgColor.rgb,'0033AA55')
            self.assertIsNone(saved['급여 상세내역(최종)']['G5'].value)
            self.assertIsNone(saved['급여 상세내역(최종)']['K5'].value)
            self.assertEqual(saved['급여 상세내역(최종)']['G51'].value,0)
            self.assertEqual(saved['급여 상세내역(최종)']['AF51'].value,result['net'])
            self.assertEqual(saved['급여 지급현황']['D5'].value,result['gross'])
            self.assertEqual(saved['급여 지급현황']['D33'].value,result['net'])
            self.assertEqual(saved['정액시간외 계산']['X5'].value,0)
            self.assertEqual(saved['정액시간외 계산']['X46'].value,result['employees'][0]['earnings']['시간외근무수당'])
            self.assertEqual(saved['붙임5. 채주별급여지급내역']['D4'].value+saved['붙임5. 채주별급여지급내역']['D5'].value,result['net'])
            self.assertEqual(saved['붙임5. 채주별급여지급내역']['D6'].value,result['net'])
            self.assertEqual(saved['붙임5. 채주별급여지급내역']['F4'].value,'123-456')
            formula=load_workbook(out,data_only=False);stack.callback(formula.close)
            self.assertEqual(formula['급여 상세내역(최종)']['AF5'].value,'=W5-AE5')
            self.assertEqual(formula['급여 상세내역(최종)']['P5'].value,"='정액시간외 계산'!X4")
            self.assertIn("'급여 상세내역(최종)'!J46",formula['급여 지급현황']['D7'].value)
    def test_unreviewed_result_cannot_export(self):
        from piefsalary.excel_export import export_payroll
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            p=Path(tmp)/'out.xlsx'
            with self.assertRaises(ValueError):export_payroll('none.xlsx',p,{'ready':False},{})
            self.assertFalse(p.exists())

class DeliveryTests(unittest.TestCase):
    def test_mail_template_customization_validation_and_snapshot(self):
        from piefsalary.calculation import calculate_month
        from piefsalary.delivery import GmailSettings,make_payslip,send_one,render_mail_template
        class MockSMTP:
            sent=[]
            def __init__(self,*args,**kwargs):pass
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def login(self,user,password):pass
            def send_message(self,message,from_addr,to_addrs):self.sent.append(message);return {}
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=MonthCalculationTests()._store(tmp,stack);result=calculate_month(s,date(2026,11,20))
            settings=GmailSettings(s,ContactsTests.FakeProtector());settings.save('sender@example.org','abcdefghijklmnop')
            settings.save_template('{급여월} 안내 · {직원명}','{직원명}님\n{급여월} 확인 부탁드립니다.')
            snapshot=settings.read_template()
            self.assertNotIn('확인 부탁드립니다'.encode(),s.db.execute("SELECT secret FROM protected_settings WHERE key='mail_template'").fetchone()[0])
            self.assertEqual(render_mail_template(snapshot,'2026-11','직원A'),('2026-11 안내 · 직원A','직원A님\n2026-11 확인 부탁드립니다.'))
            settings.save_template('변경된 제목','새 내용')
            path=Path(tmp)/'slip.pdf';make_payslip(result,result['employees'][0],date(2026,11,20),'900101',path)
            send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=MockSMTP,test=True,template=snapshot)
            self.assertEqual(str(MockSMTP.sent[0]['Subject']),'[테스트] 2026-11 안내 · 가상직원')
            self.assertIn('가상직원님\n2026-11 확인 부탁드립니다.',MockSMTP.sent[0].get_body().get_content())
            self.assertIn('[테스트 발송]',MockSMTP.sent[0].get_body().get_content())
            send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=MockSMTP)
            self.assertEqual(str(MockSMTP.sent[1]['Subject']),'변경된 제목')
            for subject,body in [('', '본문'),('제목\n다른 제목','본문'),('{직원명.__class__}','본문'),('제목','{알수없음}'),('제목','{직원명!r}'),('제목','{직원명')]:
                with self.subTest(subject=subject,body=body),self.assertRaises(ValueError):settings.save_template(subject,body)
            self.assertEqual(settings.read_template()['subject'],'변경된 제목')

    def test_test_delivery_is_single_recipient_and_does_not_mark_official_sent(self):
        from piefsalary.calculation import calculate_month
        from piefsalary.delivery import GmailSettings,make_payslip,send_one
        class MockSMTP:
            sent=[]
            def __init__(self,*args,**kwargs):pass
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def login(self,user,password):pass
            def send_message(self,message,from_addr,to_addrs):
                self.sent.append((message,from_addr,to_addrs));return {}
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=MonthCalculationTests()._store(tmp,stack);result=calculate_month(s,date(2026,11,20))
            settings=GmailSettings(s,ContactsTests.FakeProtector());settings.save('sender@example.org','abcdefghijklmnop')
            path=Path(tmp)/'slip.pdf';make_payslip(result,result['employees'][0],date(2026,11,20),'900101',path)
            send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=MockSMTP,test=True)
            message,sender,recipients=MockSMTP.sent[0]
            self.assertEqual(recipients,['worker@example.org']);self.assertEqual(sender,'sender@example.org')
            self.assertIn('[테스트]',message['Subject'])
            self.assertEqual([row[2] for row in settings.history_list('2026-11')],['test_sent'])
            self.assertFalse(settings.already_sent('2026-11','가상직원'))
            send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=MockSMTP)
            self.assertTrue(settings.already_sent('2026-11','가상직원'))
            send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=MockSMTP,test=True)
            self.assertTrue(settings.already_sent('2026-11','가상직원'))
            self.assertEqual([row[2] for row in settings.history_list('2026-11')],['test_sent','sent','test_sent'])
            with self.assertRaises(ValueError):send_one(settings,'2026-11','다른직원','worker@example.org','900101',path,smtp_factory=MockSMTP,test=True)
            with self.assertRaises(ValueError):send_one(settings,'2026-11','가상직원','worker@example.org','900102',path,smtp_factory=MockSMTP,test=True)
            self.assertEqual(len(MockSMTP.sent),3)

    def test_failed_test_delivery_does_not_log_success(self):
        from piefsalary.calculation import calculate_month
        from piefsalary.delivery import GmailSettings,make_payslip,send_one
        class RefusingSMTP:
            def __init__(self,*args,**kwargs):pass
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def login(self,user,password):pass
            def send_message(self,message,from_addr,to_addrs):return {'worker@example.org':(550,b'refused')}
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=MonthCalculationTests()._store(tmp,stack);result=calculate_month(s,date(2026,11,20))
            settings=GmailSettings(s,ContactsTests.FakeProtector());settings.save('sender@example.org','abcdefghijklmnop')
            path=Path(tmp)/'slip.pdf';make_payslip(result,result['employees'][0],date(2026,11,20),'900101',path)
            with self.assertRaises(RuntimeError):send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=RefusingSMTP,test=True)
            self.assertEqual(settings.history_list('2026-11'),[])
            self.assertFalse(settings.already_sent('2026-11','가상직원'))

    def test_encrypted_pdf_single_recipient_and_duplicate_guard(self):
        from piefsalary.calculation import calculate_month
        from piefsalary.delivery import GmailSettings,make_payslip,send_one
        class MockSMTP:
            sent=[]
            def __init__(self,host,port,**kwargs):self.host=host;self.port=port
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def login(self,user,password):self.user=user
            def send_message(self,message,from_addr,to_addrs):
                self.sent.append((message,from_addr,to_addrs));return {}
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            store=MonthCalculationTests()._store(tmp,stack)
            result=calculate_month(store,date(2026,11,20));employee=result['employees'][0]
            settings=GmailSettings(store,ContactsTests.FakeProtector());settings.save('sender@example.org','abcdefghijklmnop')
            path=Path(tmp)/'stub.pdf';make_payslip(result,employee,date(2026,11,20),'900101',path)
            send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=MockSMTP)
            msg,sender,recipients=MockSMTP.sent[0]
            self.assertEqual(recipients,['worker@example.org']);self.assertIsNone(msg.get('Cc'));self.assertIsNone(msg.get('Bcc'))
            self.assertEqual(msg.get_content_type(),'multipart/mixed')
            self.assertTrue(settings.already_sent('2026-11','가상직원'))
            stored=store.db.execute('SELECT recipient FROM delivery_log').fetchone()[0]
            self.assertNotEqual(stored,'worker@example.org')
            self.assertEqual(settings.history_list('2026-11')[0][1],'worker@example.org')
            with self.assertRaises(ValueError):send_one(settings,'2026-11','가상직원','worker@example.org','900101',path,smtp_factory=MockSMTP)
            self.assertEqual(len(MockSMTP.sent),1)
            settings.allow_resend('2026-11','가상직원')
            self.assertFalse(settings.already_sent('2026-11','가상직원'))
            self.assertEqual([row[2] for row in settings.history_list('2026-11')],['resend_enabled','sent'])
    def test_wrong_employee_or_password_never_sends(self):
        from piefsalary.calculation import calculate_month
        from piefsalary.delivery import GmailSettings,make_payslip,send_one
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=MonthCalculationTests()._store(tmp,stack);result=calculate_month(s,date(2026,11,20));settings=GmailSettings(s,ContactsTests.FakeProtector());settings.save('sender@example.org','abcdefghijklmnop')
            path=Path(tmp)/'stub.pdf';make_payslip(result,result['employees'][0],date(2026,11,20),'900101',path)
            with self.assertRaises(ValueError):send_one(settings,'2026-11','다른직원','worker@example.org','900101',path)
            with self.assertRaises(ValueError):send_one(settings,'2026-11','가상직원','worker@example.org','900102',path)

class BackupTests(unittest.TestCase):
    def test_encrypted_backup_restores_periods_and_rejects_wrong_password(self):
        from piefsalary.backup import create_backup,restore_backup
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=managed_store(Path(tmp)/'data',stack);s.set_period('2042-01');s.replace('payroll','demo.xlsx',[(3,['정규직','가상팀','직원'])]);s.set_pref('tax:직원',80)
            policy=s.path/'policy.json';policy.write_text('{"excluded_names":["가상대표"],"manager_name":"가상대표"}',encoding='utf-8')
            backup=create_backup(s,Path(tmp)/'backup.pief','long-test-password')
            self.assertNotIn('가상팀'.encode(),backup.read_bytes())
            s.replace('payroll','changed.xlsx',[(3,['정규직','바뀐팀','직원'])])
            policy.write_text('changed',encoding='utf-8')
            with self.assertRaises(ValueError):restore_backup(s,backup,'wrong-password')
            self.assertEqual(s.rows('payroll')[0][1][1],'바뀐팀')
            s=restore_backup(s,backup,'long-test-password',protector=ContactsTests.FakeProtector());stack.callback(s.db.close)
            self.assertEqual(s.rows('payroll')[0][1][1],'가상팀')
            self.assertEqual(s.get_pref('tax:직원'),80)
            self.assertIn('가상대표',policy.read_text(encoding='utf-8'))

class CalendarTests(unittest.TestCase):
    def test_official_holiday_and_manual_override(self):
        from piefsalary.overtime import calculate_day
        for day in (date(2026,10,9),date(2026,7,17)):
            row=rec(1,'09:00','13:00',kind='연장근무',day=day)
            automatic=calculate_day([row]);self.assertEqual(automatic['break'],30);self.assertTrue(automatic['is_holiday'])
            manual=calculate_day([row],holiday=False);self.assertEqual(manual['break'],60);self.assertFalse(manual['is_holiday'])
    def test_unknown_year_needs_classification(self):
        row=rec(1,'09:00','13:00',kind='연장근무',day=date(2027,1,4))
        self.assertTrue(calculate_day([row])['blocked'])
        self.assertFalse(calculate_day([row],holiday=False)['blocked'])

class OvertimeOverridesTests(unittest.TestCase):
    def test_manual_deduction_and_minutes_are_auditable_and_bounded(self):
        item=rec(1,'18:00','21:00',kind='연장근무',day=date(2026,10,12))
        result=calculate_day([item],deduction_override=30,buckets_override={'150':140})
        self.assertEqual(result['break'],30);self.assertEqual(result['buckets'],{150:140});self.assertEqual(len(result['warnings']),2)
        bad=calculate_day([item],deduction_override=30,buckets_override={'150':151})
        self.assertTrue(bad['blocked']);self.assertFalse(bad['buckets'])

class AccountImportTests(unittest.TestCase):
    def test_imports_multiple_accounts_and_preserves_conflicts(self):
        from openpyxl import Workbook
        from piefsalary.contacts import ContactBook
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=managed_store(tmp,stack);s.replace('payroll','demo.xlsx',[(3,['정규직','팀','직원A']),(4,['정규직','팀','직원B']),(5,['정규직','팀','직원C'])])
            wb=Workbook();ws=wb.active;ws.title='붙임5. 채주별급여지급내역'
            for row,name,bank,num in [(4,'직원A','은행A','111-222'),(5,'직원B','은행B','333-444'),(6,'직원B','은행C','555-666'),(7,'직원C','은행A','777-888')]:
                ws.cell(row,1,name);ws.cell(row,5,bank);ws.cell(row,6,num)
            ws.cell(6,4,200000)
            s.template_path().parent.mkdir(parents=True,exist_ok=True);wb.save(s.template_path())
            book=ContactBook(s,ContactsTests.FakeProtector());book.save_accounts('직원C',[{'bank':'은행A','number':'999-000','amount':None}])
            result=book.import_template_accounts()
            self.assertEqual(result['created'],2);self.assertIn('직원C',result['issues'])
            self.assertEqual(book.read('직원A')['accounts'][0]['number'],'111-222')
            self.assertEqual([a['amount'] for a in book.read('직원B')['accounts']],[None,200000])
            from piefsalary.transfers import allocate
            self.assertEqual([a['amount'] for a in allocate(1000000,book.read('직원B')['accounts'])],[800000,200000])
            self.assertEqual(book.read('직원C')['accounts'][0]['number'],'999-000')
    def test_merge_new_account_and_preserve_edited_amounts(self):
        from openpyxl import Workbook
        from piefsalary.contacts import ContactBook
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=managed_store(tmp,stack);s.replace('payroll','demo.xlsx',[(3,['정규직','팀','직원A'])])
            wb=Workbook();ws=wb.active;ws.title='붙임5. 채주별급여지급내역'
            for row,name,amount,bank,num in [(4,'직원A',800000,'은행A','111-222'),(5,None,200000,'은행B','333-444')]:
                ws.cell(row,1,name);ws.cell(row,4,amount);ws.cell(row,5,bank);ws.cell(row,6,num)
            s.template_path().parent.mkdir(parents=True,exist_ok=True);wb.save(s.template_path());wb.close()
            book=ContactBook(s,ContactsTests.FakeProtector());book.save_accounts('직원A',[{'bank':'은행A','number':'111-222','amount':None}])
            result=book.import_template_accounts();self.assertEqual(result['merged'],1)
            self.assertEqual(book.read('직원A')['accounts'][1]['amount'],200000)
            original_period=s.period;s.set_period('2030-01' if original_period!='2030-01' else '2030-02',carry_payroll=False)
            self.assertEqual(book.read('직원A')['accounts'][1]['amount'],200000)
            s.set_period(original_period,carry_payroll=False)
            book.save_accounts('직원A',[{'bank':'은행A','number':'111-222','amount':None},{'bank':'은행B','number':'333-444','amount':100000}])
            result=book.import_template_accounts();self.assertEqual(result['unchanged'],1)
            self.assertEqual(book.read('직원A')['accounts'][1]['amount'],100000)

class ReimportSafetyTests(unittest.TestCase):
    def test_reimport_discards_old_review_and_only_relevant_insurance_edits(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=managed_store(tmp,stack);s.set_period('2026-11',carry_payroll=False)
            s.set_pref('day:2026-10-12:직원',{'reviewed':True})
            s.set_pref('record:2026-10-12:직원:1',{'kind':'연장근무'})
            self.assertTrue(s.has_relevant_adjustments('overtime'))
            s.replace('overtime','new.xlsx',[(2,[1,'직원'])])
            self.assertIsNone(s.get_pref('day:2026-10-12:직원'))
            self.assertIsNone(s.get_pref('record:2026-10-12:직원:1'))
            s.set_pref('payedit:2026-11:직원',{'건강보험':1,'고용보험':2,'소득세':3})
            self.assertTrue(s.has_relevant_adjustments('health'))
            s.replace('health','health.xlsx',[(2,[])])
            self.assertEqual(s.get_pref('payedit:2026-11:직원'),{'고용보험':2,'소득세':3})

class OvernightTests(unittest.TestCase):
    def test_midnight_work_requires_explicit_premium_review(self):
        from piefsalary.overtime import from_row
        row=[1,'가상직원','팀','직급','2026-10-12','연장근무','22:00','02:00','09:00','01:00','4시간','1시간','3시간','2시간','','']
        item=from_row(row);self.assertEqual(item.end,1560);self.assertEqual(item.clock_out,1500)
        preliminary=calculate_day([item]);self.assertTrue(preliminary['blocked'])
        result=calculate_day([item],breaks=[(1320,1380)],deduction_override=60,buckets_override={'200':120})
        self.assertFalse(result['blocked']);self.assertEqual(result['buckets'],{200:120})
        self.assertTrue(any('자정' in message for message in result['warnings']))
    def test_overlapping_next_date_is_blocked(self):
        from piefsalary.calculation import calculate_month
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=MonthCalculationTests()._store(tmp,stack)
            rows=[(2,[1,'가상직원','팀','직급','2026-10-12','연장근무','22:00','02:00','09:00','02:00','','','4시간','3시간','','']),
                  (3,[2,'가상직원','팀','직급','2026-10-13','연장근무','01:00','03:00','01:00','03:00','','','2시간','1시간','',''])]
            s.replace('overtime','synthetic.xlsx',rows)
            result=calculate_month(s,date(2026,11,20))
            self.assertTrue(any('날짜가 다른' in issue for issue in result['issues']))
            self.assertFalse(result['ready'])

class PunchDateTests(unittest.TestCase):
    def test_explicit_dates_resolve_overnight_attendance(self):
        from piefsalary.overtime import parse_times
        start,end,arrive,leave=parse_times('22:00','02:00','05:55','01:00',in_next=False,out_next=True)
        self.assertEqual((start,end,arrive,leave),(1320,1560,355,1500))
        record=Record(1,'가상직원',date(2026,10,12),'연장근무',start,end,arrive,leave,120)
        self.assertEqual(record.interval()[0],(1320,1500))
        self.assertTrue(any('날짜' in msg for msg in record.interval()[1]))
        start,end,arrive,leave=parse_times('18:00','22:00','09:00','00:30',out_next=True)
        self.assertEqual(leave,1470)
        self.assertEqual(Record(1,'가상직원',date(2026,10,12),'연장근무',start,end,arrive,leave,180).interval()[0],(1080,1320))
    def test_early_checkout_is_flagged(self):
        from piefsalary.overtime import parse_times
        times=parse_times('18:00','22:00','09:00','00:30')
        interval,warnings=Record(1,'가상직원',date(2026,10,12),'연장근무',*times,180).interval()
        self.assertIsNone(interval)
        self.assertTrue(any('날짜' in w for w in warnings))
