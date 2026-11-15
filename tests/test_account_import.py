import unittest
from piefsalary.account_import import parse_account_rows

class AccountImportParsingTests(unittest.TestCase):
    def test_single_and_split_account_rows(self):
        rows=[(4,['직원A',None,None,800000,'은행A','111-222']),
              (5,[None,None,None,200000,'은행B','333-444']),
              (6,['직원B',None,None,1500000,'은행C','555-666'])]
        candidates,issues=parse_account_rows(rows,['직원A','직원B'])
        self.assertFalse(issues)
        self.assertEqual(candidates['직원A'],[{'bank':'은행A','number':'111-222','amount':None},{'bank':'은행B','number':'333-444','amount':200000}])
        self.assertEqual(candidates['직원B'],[{'bank':'은행C','number':'555-666','amount':None}])
    def test_reject_ambiguous_split_without_partial_import(self):
        for bad in (None,0,-100,1.5,'200000'):
            with self.subTest(bad=bad):
                rows=[(4,['직원A',None,None,800000,'은행A','111-222']),(5,[None,None,None,bad,'은행B','333-444'])]
                candidates,issues=parse_account_rows(rows,['직원A'])
                self.assertNotIn('직원A',candidates);self.assertIn('직원A',issues)
    def test_duplicate_accounts_and_disjoint_blocks_are_rejected(self):
        rows=[(4,['직원A',None,None,800000,'은행A','111-222']),(5,[None,None,None,200000,'은행A','111222'])]
        self.assertIn('직원A',parse_account_rows(rows,['직원A'])[1])
        rows=[(4,['직원A',None,None,800000,'은행A','111-222']),(5,['직원B',None,None,800000,'은행B','333-444']),(6,['직원A',None,None,200000,'은행C','555-666'])]
        self.assertIn('직원A',parse_account_rows(rows,['직원A','직원B'])[1])
    def test_duplicate_employee_name_never_matched(self):
        rows=[(4,['직원A',None,None,800000,'은행A','111-222'])]
        self.assertNotIn('직원A',parse_account_rows(rows,['직원A','직원A'])[0])
