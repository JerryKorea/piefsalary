import os
from pathlib import Path
os.environ['PIEF_POLICY_FILE']=str(Path(__file__).resolve().parent/'fake-policy.json')
"""가상 급여만 사용하는 데스크톱 검토 화면 회귀 테스트."""
import os
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch


@unittest.skipUnless(os.name=='nt' or os.environ.get('DISPLAY'),'화면 환경이 없습니다')
class GuiTests(unittest.TestCase):
    def setUp(self):
        import tkinter as tk
        from piefsalary.app import App
        from piefsalary.storage import Store
        self.tmp=tempfile.TemporaryDirectory();self.env=patch.dict(os.environ,{'LOCALAPPDATA':self.tmp.name});self.env.start()
        try:self.app=App()
        except tk.TclError as e:
            self.env.stop();self.tmp.cleanup();self.skipTest(str(e))
        s=self.app.store;s.set_period('2026-11',carry_payroll=False)
        row=[None]*32;row[:3]=['정규직','가상팀','가상직원']
        for i,v in {9:3000000,11:160000,12:175000,13:0,14:0,16:0,17:0,18:0,24:100000,25:10000,26:130000,27:30000}.items():row[i]=v
        s.replace('payroll','synthetic.xlsx',[(5,row)])
        overtime=[1,'가상직원','가상팀','4급','2026-10-12','연장근무','18:00','21:00','09:00','21:00','3시간','1시간','3시간','2시간','','']
        s.replace('overtime','synthetic.xlsx',[(2,overtime)])
        self.app.geometry('900x620');self.app.refresh();self.app.pay_date.set('2026-11-20');self.app.refresh_calculation();self.app.update()
    def tearDown(self):
        self.app.destroy();self.app.store.db.close();self.env.stop();self.tmp.cleanup()

    def test_mail_template_editor_saves_without_invalidating_payroll(self):
        from piefsalary.delivery import GmailSettings
        class Protector:
            def protect(self,value):return b'test:'+value[::-1]
            def unprotect(self,value):return value[5:][::-1]
        self.app.gmail=GmailSettings(self.app.store,Protector())
        win=self.app.edit_mail_template();self.app.update();widgets=[]
        def visit(widget):
            widgets.append(widget)
            for child in widget.winfo_children():visit(child)
        visit(win)
        subject=next(w for w in widgets if w.winfo_class()=='TEntry')
        body=next(w for w in widgets if w.winfo_class()=='Text')
        subject.delete(0,'end');subject.insert(0,'{직원명} 급여 안내')
        body.delete('1.0','end');body.insert('1.0','{급여월} 내역을 확인해 주세요.')
        with patch('piefsalary.app.messagebox.showinfo') as preview:
            next(w for w in widgets if w.winfo_class()=='TButton' and w.cget('text')=='미리보기').invoke()
            self.assertIn('예시 직원',preview.call_args.args[1]);self.assertIn('2026-11',preview.call_args.args[1])
        next(w for w in widgets if w.winfo_class()=='TButton' and w.cget('text')=='저장').invoke()
        self.assertEqual(self.app.gmail.read_template(),{'subject':'{직원명} 급여 안내','body':'{급여월} 내역을 확인해 주세요.'})
        self.assertTrue(self.app._ready_result()[0]['ready'])

    def test_bulk_confirm_selected_employee_preserves_overrides_and_skips_blocked(self):
        s=self.app.store;row=s.rows('overtime')[0][1];rows=[]
        for i,day in enumerate(('2026-10-12','2026-10-13','2026-10-14'),1):
            record=list(row);record[0]=i;record[4]=day;record[8]=None
            if i==3:record[9]='17:00'
            rows.append((i,record))
        s.replace('overtime','test.xlsx',rows)
        s.set_pref('day:2026-10-12:가상직원',{'deduction_override':60})
        self.app.refresh_review();self.app.update()
        self.app.tree.item('2026-10-12|가상직원',text='☑')
        with patch('piefsalary.app.messagebox.askyesno',return_value=False),patch('piefsalary.app.messagebox.showinfo'):
            self.app.confirm_checked_employees()
        self.assertFalse(s.get_pref('day:2026-10-12:가상직원')['reviewed'] if 'reviewed' in s.get_pref('day:2026-10-12:가상직원') else False)
        with patch('piefsalary.app.messagebox.askyesno',return_value=True) as confirm,patch('piefsalary.app.messagebox.showinfo'):
            self.app.confirm_checked_employees()
        self.assertIn('차단 1건',confirm.call_args.args[1])
        self.assertTrue(s.get_pref('day:2026-10-12:가상직원')['reviewed'])
        self.assertEqual(s.get_pref('day:2026-10-12:가상직원')['deduction_override'],60)
        self.assertTrue(s.get_pref('day:2026-10-13:가상직원')['reviewed'])
        self.assertFalse(s.get_pref('day:2026-10-14:가상직원',{}).get('reviewed',False))
        self.assertIn('확인 완료',self.app.tree.item('2026-10-12|가상직원','values')[-1])

    def test_delivery_preview_sends_only_checked_after_confirmation(self):
        result,_=self.app._ready_result();employee=result['employees'][0]
        other=dict(employee);other['name']='다른직원'
        items=[(employee,'a@example.org','900101',Path('a.pdf')),(other,'b@example.org','900101',Path('b.pdf'))]
        class Temp:
            cleaned=False
            def cleanup(self):self.cleaned=True
        temp=Temp();self.app.delivery_preview(result,items,temp);self.app.update()
        win=self.app.winfo_children()[-1];widgets=[]
        def visit(widget):
            widgets.append(widget)
            for child in widget.winfo_children():visit(child)
        visit(win)
        tree=next(w for w in widgets if w.winfo_class()=='Treeview')
        tree.item('1',text='☐')
        send=next(w for w in widgets if w.winfo_class()=='TButton' and w.cget('text')=='체크 직원 전송')
        with patch('piefsalary.app.send_one') as deliver,patch('piefsalary.app.messagebox.askyesno',return_value=False):
            send.invoke();self.app.update();deliver.assert_not_called()
        with patch('piefsalary.app.send_one') as deliver,patch('piefsalary.app.messagebox.askyesno',return_value=True) as confirm,patch('piefsalary.app.messagebox.showinfo'):
            import time
            send.invoke();deadline=time.monotonic()+3
            while not temp.cleaned and time.monotonic()<deadline:
                self.app.update();time.sleep(.01)
            deliver.assert_called_once()
            self.assertEqual(deliver.call_args.args[2:4],('가상직원','a@example.org'))
            self.assertIn('1명',confirm.call_args.args[1]);self.assertNotIn('b@example.org',confirm.call_args.args[1])
            self.assertTrue(temp.cleaned)

    def test_prepare_checked_recipients_does_not_require_unchecked_contact(self):
        from piefsalary.contacts import ContactBook
        from piefsalary.delivery import GmailSettings
        class Protector:
            def protect(self,value):return b'test:'+value[::-1]
            def unprotect(self,value):return value[5:][::-1]
        s=self.app.store;row=s.rows('payroll')[0][1];other=list(row);other[2]='다른직원'
        s.replace('payroll','synthetic.xlsx',[(5,row),(6,other)])
        self.app.contacts=ContactBook(s,Protector());self.app.gmail=GmailSettings(s,Protector())
        self.app.contacts.save('가상직원',email='a@example.org',birth='900101')
        self.app.gmail.save('sender@example.org','abcdefghijklmnop')
        self.app.refresh_contacts();self.app.refresh_calculation();self.app.update()
        for iid in self.app.contact_tree.get_children():
            if self.app.contact_tree.item(iid,'values')[0]=='가상직원':self.app.contact_tree.item(iid,text='☑')
        with patch.object(self.app,'generate_delivery_pdfs') as generate,patch('piefsalary.app.messagebox.showerror') as error:
            self.app.prepare_delivery()
            error.assert_not_called();generate.assert_called_once()
            pending=generate.call_args.args[2]
            self.assertEqual([employee['name'] for employee,_,_ in pending],['가상직원'])
            generate.call_args.args[3].cleanup()
        with patch.object(self.app,'generate_delivery_pdfs') as generate,patch('piefsalary.app.messagebox.showerror') as error:
            self.app.prepare_delivery(all_staff=True)
            generate.assert_not_called();error.assert_called_once()
    def test_changed_inputs_invalidate_reviewed_result(self):
        self.assertTrue(self.app._ready_result()[0]['ready'])
        self.assertTrue(all(tree.get_children() for tree in self.app.component_trees))
        self.app.store.set_pref('tax:가상직원',80)
        self.assertFalse(self.app.pay_tree.get_children())
        self.assertTrue(all(not tree.get_children() for tree in self.app.component_trees))
        with self.assertRaises(ValueError):self.app._ready_result()
        self.app.refresh_calculation();self.assertTrue(self.app._ready_result()[0]['ready'])
        self.app.pay_date.set('2026-11-21')
        with self.assertRaises(ValueError):self.app._ready_result()
    def test_home_and_employee_lists_have_scroll_controls(self):
        self.app.tabs.select(0);self.app.update()
        canvases=[w for w in self.app.home.winfo_children() if w.winfo_class()=='Canvas']
        self.assertEqual(len(canvases),1);self.assertLess(canvases[0].yview()[1],1)
        self.assertTrue(self.app.staff_tree.cget('yscrollcommand'))

    def test_employee_review_displays_sorted_days_and_holiday(self):
        s=self.app.store
        row=s.rows('overtime')[0][1]
        other=list(row);other[0]=2;other[4]='2026-10-17';other[5]='휴일근무';other[6]='09:00';other[7]='13:00';other[8]='09:00';other[9]='13:00'
        s.replace('overtime','synthetic.xlsx',[(2,row),(3,other)])
        self.app.refresh_review();self.app.update()
        day='2026-10-17|가상직원'
        self.assertIn('(토)',self.app.tree.item(day,'values')[0])
        self.assertIn('holiday',self.app.tree.item(day,'tags'))
        self.app.tree.selection_set(day);self.app.employee_review();self.app.update()
        win=self.app.winfo_children()[-1]
        trees=[]
        def visit(widget):
            if widget.winfo_class()=='Treeview':trees.append(widget)
            for child in widget.winfo_children():visit(child)
        visit(win)
        self.assertEqual(len(trees),1)
        self.assertEqual(list(trees[0].get_children()),['2026-10-12|가상직원',day])
        self.assertEqual(trees[0].heading('amount','text'),'해당일 수당 추정')
        from piefsalary.calculation import calculate_month
        from piefsalary.payroll import overtime_actual_estimate
        employee=calculate_month(s,date(2026,11,20))['employees'][0]
        for workday,result in employee['days']:
            expected=overtime_actual_estimate(employee['ordinary']['per_minute'],result['buckets'])
            self.assertEqual(trees[0].set(workday+'|가상직원','amount'),f'{expected:,}원')
        win.destroy()

    def test_compensatory_leave_selection_is_monthly_and_optional(self):
        s=self.app.store;row=s.rows('overtime')[0][1];rows=[]
        for i,day in enumerate(('2026-10-17','2026-10-18','2026-10-24'),1):
            r=list(row);r[0]=i;r[4]=day;r[5]='휴일근무';r[6:10]=['09:00','17:00','09:00','17:00'];rows.append((i,r))
        s.replace('overtime','synthetic.xlsx',rows);self.app.refresh()
        dialog=self.app.edit_comp_leave('가상직원');self.app.update()
        widgets=[]
        def visit(widget):
            widgets.append(widget)
            for child in widget.winfo_children():visit(child)
        visit(dialog)
        combo=next(w for w in widgets if w.winfo_class()=='TCombobox')
        self.assertEqual(combo.get(),'전환 안 함')
        self.assertEqual(combo.cget('values'),('전환 안 함','480분'))
        combo.set('480분')
        next(w for w in widgets if w.winfo_class()=='TButton' and w.cget('text')=='전환 선택 저장').invoke()
        self.assertEqual(s.get_pref('comp_leave:2026-11:가상직원'),480)
        self.app.refresh_calculation()
        self.assertEqual(self.app.calculation['employees'][0]['ordinary']['leave_minutes'],480)

    def test_test_delivery_requires_confirmation_and_targets_selected_employee(self):
        from piefsalary.contacts import ContactBook
        from piefsalary.delivery import GmailSettings
        class Protector:
            def protect(self,value):return b'test:'+value[::-1]
            def unprotect(self,value):return value[5:][::-1]
        self.app.contacts=ContactBook(self.app.store,Protector())
        self.app.gmail=GmailSettings(self.app.store,Protector())
        self.app.contacts.save('가상직원',email='worker@example.org',birth='900101')
        self.app.gmail.save('sender@example.org','abcdefghijklmnop')
        self.app.refresh_contacts();self.app.refresh_calculation();self.app.update()
        item=self.app.contact_tree.get_children()[0];self.app.contact_tree.selection_set(item)
        with patch('piefsalary.app.send_one') as send, patch('piefsalary.app.messagebox.askyesno',return_value=False) as confirm, patch('piefsalary.app.messagebox.showerror') as error:
            self.app.send_test_payslip()
            confirm.assert_called_once();send.assert_not_called();error.assert_not_called()
        def check_send(settings,period,name,email,birth,path,*,test,template):
            self.assertEqual((period,name,email,birth,test),('2026-11','가상직원','worker@example.org','900101',True))
            self.assertEqual(template['subject'],'{급여월} 급여명세서')
            self.assertTrue(Path(path).exists())
        with patch('piefsalary.app.send_one',side_effect=check_send) as send, patch('piefsalary.app.messagebox.askyesno',return_value=True) as confirm, patch('piefsalary.app.messagebox.showinfo') as info, patch('piefsalary.app.messagebox.showerror') as error:
            self.app.send_test_payslip()
            send.assert_called_once();info.assert_called_once();error.assert_not_called()
            prompt=confirm.call_args.args[1]
            for expected in ('2026-11','가상직원','worker@example.org','sender@example.org'):self.assertIn(expected,prompt)
        other=self.app.contact_tree.insert('','end',values=('다른직원','other@example.org','',''))
        self.app.contact_tree.selection_set((item,other))
        with patch('piefsalary.app.send_one') as send, patch('piefsalary.app.messagebox.showinfo') as info:
            self.app.send_test_payslip()
            send.assert_not_called();info.assert_called_once()

    def test_review_filter_shows_only_needing_attention(self):
        self.app.refresh_review()
        self.assertIn('정상',self.app.tree.item('2026-10-12|가상직원','values')[-1])
        self.app.review_filter.set('주의');self.app.refresh_review()
        self.assertFalse(self.app.tree.get_children())
        self.app.review_filter.set('전체');self.app.refresh_review()
        self.assertEqual(len(self.app.tree.get_children()),1)

    def test_review_shows_requested_and_attendance_times(self):
        self.app.refresh_review()
        item='2026-10-12|가상직원';row=self.app.tree.item(item,'values')
        self.assertEqual(row[2:6],('18:00','21:00','09:00','21:00'))
        self.assertEqual(row[8],'120분')
        self.assertEqual(row[9],'+50% 120분')
        for column in ('day','name','start','end','clock_in','clock_out','gross','break','accepted','time'):
            self.assertEqual(self.app.tree.column(column,'anchor'),self.app.tree.heading(column,'anchor'))
        s=self.app.store;first=s.rows('overtime')[0][1];second=list(first)
        second[0]=2;second[6]='21:00';second[7]='22:00';second[9]=None
        s.replace('overtime','synthetic.xlsx',[(2,first),(3,second)])
        self.app.refresh_review();row=self.app.tree.item(item,'values')
        self.assertEqual(row[2],'1: 18:00 / 2: 21:00')
        self.assertEqual(row[5],'1: 21:00 / 2: 누락')
        self.assertIn('주의',row[-1])

    def test_premium_labels_describe_only_extra_percentage(self):
        from piefsalary.app import premium_label
        self.assertEqual([premium_label(rate) for rate in (100,150,200,250)],['+0%','+50%','+100%','+150%'])

    def test_existing_accounts_import_immediately_and_show_count(self):
        from openpyxl import Workbook
        from piefsalary.contacts import ContactBook
        class Protector:
            def protect(self,value):return b'test:'+value[::-1]
            def unprotect(self,value):return value[5:][::-1]
        store=self.app.store;self.app.contacts=ContactBook(store,Protector())
        wb=Workbook();ws=wb.active;ws.title='붙임5. 채주별급여지급내역'
        for row,name,amount,bank,number in [(4,'가상직원',800000,'은행A','111-222'),(5,None,200000,'은행B','333-444')]:
            ws.cell(row,1,name);ws.cell(row,4,amount);ws.cell(row,5,bank);ws.cell(row,6,number)
        store.template_path().parent.mkdir(parents=True,exist_ok=True);wb.save(store.template_path());wb.close()
        with patch('piefsalary.app.messagebox.showinfo') as info, patch('piefsalary.app.messagebox.showwarning') as warning:
            self.app.preview_accounts()
        info.assert_called_once();warning.assert_not_called()
        self.assertEqual(self.app.contacts.read('가상직원')['accounts'][1]['amount'],200000)
        self.assertEqual(self.app.contact_tree.item(self.app.contact_tree.get_children()[0],'values')[3],'2개')

    def test_record_inclusion_checkbox_matches_effect(self):
        import tkinter as tk
        s=self.app.store;row=s.rows('overtime')[0][1]
        for raw_zero in (False,True):
            row[13]='0분' if raw_zero else '2시간';s.replace('overtime','synthetic.xlsx',[(2,row)])
            self.app.refresh_review();record=self.app.groups[('2026-10-12','가상직원')][0]
            parent=tk.Toplevel(self.app);self.app.edit_record(parent,record);self.app.update()
            win=parent.winfo_children()[-1];checks=[]
            def visit(widget):
                if widget.winfo_class()=='TCheckbutton':checks.append(widget)
                for child in widget.winfo_children():visit(child)
            visit(win);self.assertEqual(len(checks),1)
            checkbox=checks[0];self.assertEqual(checkbox.cget('text'),'이 기록을 시간외수당 계산에 포함')
            self.assertEqual('disabled' in checkbox.state(),not raw_zero)
            self.assertEqual(str(self.app.getvar(checkbox.cget('variable'))),'0' if raw_zero else '1')
            win.destroy();parent.destroy()

    def test_update_check_shows_progress_then_current_or_unavailable(self):
        import sys,types
        for release,which in [({'run_number':5},'info'),(None,'warning')]:
            with self.subTest(release=release), patch('piefsalary.app.os',types.SimpleNamespace(name='nt')), patch.object(sys,'frozen',True,create=True), patch('piefsalary.app.UpdateSettings') as settings, patch('piefsalary.app.GithubUpdates') as client, patch('piefsalary.app.current_build',return_value=5), patch('piefsalary.app.messagebox.showinfo') as info, patch('piefsalary.app.messagebox.showwarning') as warning:
                settings.return_value.read.return_value='token'
                def latest(progress):
                    progress('연결 확인 중',None,None)
                    return release
                client.return_value.latest.side_effect=latest
                self.app.check_updates();self.app.update()
                dialogs=[w for w in self.app.winfo_children() if w.winfo_class()=='Toplevel']
                self.assertTrue(dialogs)
                self.app.after(400,self.app.quit);self.app.mainloop()
                if which=='info':self.assertIn('최신 버전',info.call_args.args[1])
                else:self.assertIn('찾지 못했습니다',warning.call_args.args[1])

    def test_bundled_noto_font_is_used_for_interface(self):
        import tkinter.font as font
        from piefsalary.app import UI_FONT
        self.assertTrue((Path(__file__).resolve().parents[1]/'piefsalary'/'data'/'fonts'/'NotoSansKR-VF.ttf').is_file())
        self.assertEqual(font.nametofont('TkDefaultFont').cget('family'), UI_FONT)
        if os.name == 'nt':
            self.assertEqual(font.nametofont('TkDefaultFont').actual('family'), UI_FONT)

    def test_save_diagnostic_without_personal_details(self):
        import json
        path=Path(self.tmp.name)/'diagnostics.json'
        self.app.diagnostics.record('payroll_export',ValueError('가상직원: 계좌 111-222'))
        with patch('piefsalary.app.filedialog.asksaveasfilename',return_value=str(path)), patch('piefsalary.app.messagebox.showinfo') as info:
            self.app.export_diagnostics()
        text=path.read_text(encoding='utf-8');report=json.loads(text)
        self.assertNotIn('가상직원',text);self.assertNotIn('111-222',text)
        self.assertEqual(report['events'][-1]['reason'],'ACCOUNT_REVIEW')
        self.assertEqual(report['calculation']['state'],'ready')
        info.assert_called_once()

    def test_save_contact_template_from_application(self):
        from openpyxl import load_workbook
        path=Path(self.tmp.name)/'recipient-template.xlsx'
        with patch('piefsalary.app.filedialog.asksaveasfilename',return_value=str(path)), patch('piefsalary.app.messagebox.showinfo') as info:
            self.app.save_contact_template()
        wb=load_workbook(path,read_only=True)
        try:self.assertEqual(wb.active.title,'수신자 입력');self.assertEqual(wb.active['A1'].value,'성명')
        finally:wb.close()
        info.assert_called_once()
