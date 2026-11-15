import tempfile
import unittest
from contextlib import ExitStack
from pathlib import Path
from openpyxl import load_workbook
from piefsalary.contact_template import create_contact_template
from piefsalary.contacts import ContactBook
from piefsalary.storage import Store

class Protector:
    def protect(self,value):return b'test:'+value[::-1]
    def unprotect(self,value):return value[5:][::-1]

class ContactTemplateTests(unittest.TestCase):
    def test_template_is_blank_and_imports_completed_rows(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            path=Path(tmp)/'template.xlsx';create_contact_template(path)
            wb=load_workbook(path);self.assertEqual(wb.active.title,'수신자 입력')
            self.assertEqual([wb.active.cell(1,c).value for c in range(1,4)],['성명','이메일','생년월일'])
            self.assertTrue(all(wb.active.cell(2,c).value is None for c in range(1,4)))
            self.assertEqual(wb.active['C2'].number_format,'@')
            self.assertIn('작성 안내',wb.sheetnames)
            for col,value in enumerate(('가상직원','worker@example.org','010203'),1):wb.active.cell(2,col,value)
            wb.save(path);wb.close()
            s=Store(Path(tmp)/'app');stack.callback(s.db.close)
            s.replace('payroll','fake.xlsx',[(3,['정규직','팀','가상직원'])])
            book=ContactBook(s,Protector());self.assertEqual(book.import_excel(path),1)
            self.assertEqual(book.read('가상직원'),{'email':'worker@example.org','birth':'010203'})
    def test_invalid_extension_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError):create_contact_template(Path(tmp)/'template.txt')
