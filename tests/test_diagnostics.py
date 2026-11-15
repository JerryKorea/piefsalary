import json
import tempfile
import unittest
from pathlib import Path
from contextlib import ExitStack
from datetime import date
import test_core
from piefsalary.diagnostics import Diagnostics, reason_code

class DiagnosticTests(unittest.TestCase):
    def test_events_persist_only_allowlisted_codes(self):
        with tempfile.TemporaryDirectory() as tmp:
            d=Diagnostics(tmp);d.record('payroll_export',ValueError('개인 이름 123456789 계좌 111-222'))
            state=Path(tmp)/'diagnostic-events.json';text=state.read_text(encoding='utf-8')
            self.assertNotIn('개인 이름',text);self.assertNotIn('123456789',text);self.assertNotIn('111-222',text)
            self.assertEqual(Diagnostics(tmp).events[0]['reason'],'ACCOUNT_REVIEW')
            state.write_text(json.dumps([{'stage':'민감 이름','reason':'secret','exception_type':'ValueError','time_utc':'2026-11-15T01:00:00+00:00'}]),encoding='utf-8')
            self.assertFalse(Diagnostics(tmp).events)
    def test_anonymous_report_contains_codes_but_no_private_data(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=test_core.MonthCalculationTests()._store(tmp,stack)
            payroll=s.rows('payroll')[0][1];payroll[2]='민감직원이름ABC';payroll[9]=93171739
            s.replace('payroll','민감한파일명ABC.xlsx',[(3,payroll)])
            record=s.rows('overtime')[0][1];record[1]='민감직원이름ABC';record[9]=None
            s.replace('overtime','민감한시간외파일ABC.xlsx',[(2,record)])
            diagnostic=Diagnostics()
            diagnostic.record('payroll_export',ValueError('민감직원이름ABC: 계좌 123-456-789 이메일 secret@example.org'))
            diagnostic.record('update_check','GitHub가 접근을 거부했습니다. github_pat_PRIVATESECRET')
            target=Path(tmp)/'report.json';diagnostic.write(target,s,'2026-11-20')
            text=target.read_text(encoding='utf-8');report=json.loads(text)
            for secret in ('민감직원이름ABC','민감한파일명ABC','민감한시간외파일ABC','93171739','123-456-789','secret@example.org','github_pat_PRIVATESECRET',tmp,'2026-11-20'):
                self.assertNotIn(secret,text)
            self.assertEqual(report['calculation']['state'],'ready')
            self.assertEqual(report['calculation']['warning_codes']['CLOCK_OUT_MISSING'],1)
            self.assertEqual(report['events'][0]['reason'],'ACCOUNT_REVIEW')
            self.assertEqual(report['events'][1]['reason'],'UPDATE_ACCESS_DENIED')
    def test_invalid_or_wrong_month_date_is_reported_without_date(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=test_core.MonthCalculationTests()._store(tmp,stack);d=Diagnostics()
            self.assertEqual(d.snapshot(s,'')['calculation']['state'],'pay_date_missing_or_invalid')
            report=d.snapshot(s,'2026-10-20')
            self.assertEqual(report['calculation']['state'],'pay_date_period_mismatch')
            self.assertNotIn('2026-10-20',json.dumps(report))
            (Path(tmp)/'update-install-result.txt').write_text('UPDATE_INSTALL_FAILED',encoding='ascii')
            self.assertEqual(d.snapshot(s,'2026-11-20')['update_install_result'],'UPDATE_INSTALL_FAILED')
            (Path(tmp)/'update-install-result.txt').write_text('민감직원이름',encoding='utf-8')
            self.assertNotIn('update_install_result',d.snapshot(s,'2026-11-20'))
    def test_blocked_reason_is_classified_without_name(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            s=test_core.MonthCalculationTests()._store(tmp,stack)
            row=s.rows('overtime')[0][1];row[9]='17:00';s.replace('overtime','x.xlsx',[(2,row)])
            state=Diagnostics().snapshot(s,'2026-11-20')['calculation']
            self.assertEqual(state['state'],'blocked')
            self.assertEqual(state['employee_issue_codes']['CLOCK_OUT_BEFORE_START'],1)
            self.assertEqual(reason_code('알 수 없는 개인 내용'),'UNCLASSIFIED')
