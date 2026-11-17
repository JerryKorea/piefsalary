"""설치형 급여 검토 도구의 첫 개발 버전."""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import shutil
import tempfile
import os
import ctypes
import tkinter.font as tkfont
import queue
import threading
from pathlib import Path
from collections import Counter
from datetime import date
from decimal import Decimal
from .storage import Store
from .overtime import calculate_day, minute, parse_times, EXCLUDED
from .insurance import reconcile, extract
from .contacts import ContactBook,validate_email,birth_six
from .contact_template import create_contact_template
from .calculation import calculate_month, component_totals, overtime_records, warning_level, PAY_FIELDS, INS_FIELDS
from .transfers import allocate
from .excel_export import export_payroll
from .delivery import GmailSettings,make_payslip,send_one,render_mail_template,DEFAULT_MAIL_TEMPLATE
from .backup import create_backup,restore_backup
from .calendar_kr import override_from_config, holiday_name
from .update import UpdateSettings, GithubUpdates, current_build, launch_installer
from .diagnostics import Diagnostics
from .payroll import overtime_actual_estimate

LABELS={'payroll':'급여 기본값','overtime':'시간외근무','health':'건강·장기요양보험','pension':'국민연금','employment':'고용보험'}

# The bundled Korean family is loaded privately: no system font installation
# or administrator rights are needed by the Windows installer.
UI_FONT = 'Noto Sans KR'
CANVAS = '#f3f6f8'
SURFACE = '#ffffff'
INK = '#172c35'
MUTED = '#526873'
ACCENT = '#14685b'

def premium_label(rate):
    return f'+{rate-100}%'

def checkbox_tree(tree):
    """Treeview의 체크 상태는 행 선택과 분리하고 스페이스 키도 지원한다."""
    tree.configure(show='tree headings')
    tree.heading('#0',text='체크',anchor='center')
    tree.column('#0',width=54,minwidth=54,stretch=False,anchor='center')
    def toggle(event):
        if tree.instate(['disabled']):return 'break'
        if tree.identify_column(event.x)!='#0':return
        row=tree.identify_row(event.y)
        if row:
            tree.selection_set(row);tree.focus(row)
            tree.item(row,text='☐' if tree.item(row,'text')=='☑' else '☑')
        return 'break'
    def key_toggle(event):
        if tree.instate(['disabled']):return 'break'
        row=tree.focus()
        if row:tree.item(row,text='☐' if tree.item(row,'text')=='☑' else '☑')
        return 'break'
    tree.bind('<Button-1>',toggle,add='+')
    tree.bind('<space>',key_toggle,add='+')

def checked_rows(tree):
    return [row for row in tree.get_children() if tree.item(row,'text')=='☑']

def check_all_rows(tree,checked):
    for row in tree.get_children():tree.item(row,text='☑' if checked else '☐')

def review_record_times(records):
    """신청이 여러 건이면 각 시각에 같은 신청 번호를 표시한다."""
    ordered=sorted(records,key=lambda record:(record.start,record.number))
    def fmt(value):
        if value is None:return '누락'
        return ('익일 ' if value>=1440 else '')+f'{(value%1440)//60:02}:{value%60:02}'
    def column(field):
        return ' / '.join((f'{record.number}: ' if len(ordered)>1 else '')+fmt(getattr(record,field)) for record in ordered)
    return tuple(column(field) for field in ('start','end','clock_in','clock_out'))

def widen_review_times(tree,values,offset):
    font=tkfont.nametofont('TkDefaultFont')
    for index,column in enumerate(('start','end','clock_in','clock_out')):
        width=font.measure(values[offset+index])+24
        if width>tree.column(column,'width'):tree.column(column,width=width)

def register_ui_font():
    if os.name != 'nt':
        return False
    font = Path(__file__).resolve().parent / 'data' / 'fonts' / 'NotoSansKR-VF.ttf'
    if not font.is_file():
        return False
    try:
        return bool(ctypes.windll.gdi32.AddFontResourceExW(str(font), 0x10, 0))
    except (AttributeError, OSError):
        return False

class App(tk.Tk):
    def __init__(self):
        register_ui_font()
        super().__init__()
        self.title('급여 업무 도구 · 개발 중')
        self.geometry('1180x760'); self.minsize(900, 620)
        self.store=Store(); self.contacts=ContactBook(self.store);self.gmail=GmailSettings(self.store);self.diagnostics=Diagnostics(self.store.path); self.groups={}; self.parse_errors=[];self.calculation=None;self.calculation_date=None
        self.configure(bg=CANVAS)
        self.create_style(); self.build();self.store.on_change=self.invalidate_calculation;self.refresh()
        self.after(3000,self.auto_check_updates)

    def create_style(self):
        s=ttk.Style(self)
        if 'clam' in s.theme_names(): s.theme_use('clam')
        family=UI_FONT
        for name in ('TkDefaultFont','TkTextFont','TkMenuFont','TkHeadingFont','TkFixedFont'):
            tkfont.nametofont(name).configure(family=family)
        self.option_add('*Font', (family, 10))
        s.configure('.', font=(family,10), background=SURFACE, foreground=INK)
        s.configure('Outer.TFrame',background=CANVAS)
        s.configure('TFrame',background=SURFACE)
        s.configure('TLabel',background=SURFACE,foreground=INK)
        s.configure('Title.TLabel',background=CANVAS,foreground=INK,font=(family,20,'bold'))
        s.configure('HeaderMuted.TLabel',background=CANVAS,foreground=MUTED,font=(family,10))
        s.configure('Period.TLabel',background=CANVAS,foreground=ACCENT,font=(family,10,'bold'))
        s.configure('Count.TLabel',background=SURFACE,foreground=ACCENT,font=(family,10,'bold'))
        s.configure('Heading.TLabel',font=(family,13,'bold'))
        s.configure('Muted.TLabel',foreground=MUTED)
        s.configure('Status.TLabel',background=CANVAS,foreground=MUTED,font=(family,9))
        s.configure('TNotebook',background=CANVAS,borderwidth=0,tabmargins=(0,0,0,0))
        s.configure('TNotebook.Tab',font=(family,10,'bold'),padding=(16,11),background='#e8eef0',foreground=MUTED,borderwidth=0)
        s.map('TNotebook.Tab',background=[('selected',SURFACE),('active','#dfeae8')],foreground=[('selected',ACCENT),('active',INK)])
        s.configure('Treeview',font=(family,10),rowheight=34,background=SURFACE,fieldbackground=SURFACE,foreground=INK,bordercolor='#d8e2e4',borderwidth=1,relief='solid')
        s.configure('Breakdown.Treeview',font=(family,9),rowheight=22)
        s.map('Treeview',background=[('selected','#dcefe9')],foreground=[('selected',INK)])
        s.configure('Treeview.Heading',font=(family,9,'bold'),background='#eef3f3',foreground='#3e5960',relief='flat',padding=(8,8))
        s.map('Treeview.Heading',background=[('active','#e5efed')])
        s.configure('TButton',font=(family,10,'bold'),padding=(12,8),background=SURFACE,foreground=INK,bordercolor='#cddbdc',borderwidth=1,relief='solid')
        s.map('TButton',background=[('disabled','#f1f4f4'),('pressed','#dceae7'),('active','#edf5f2')],foreground=[('disabled','#8a999d')],bordercolor=[('focus',ACCENT)])
        s.configure('Primary.TButton',font=(family,10,'bold'),padding=(14,8),background=ACCENT,foreground='white',bordercolor=ACCENT,borderwidth=1,relief='solid')
        s.map('Primary.TButton',background=[('disabled','#a6bab4'),('pressed','#0c5148'),('active','#0f594f')],foreground=[('disabled','#ffffff')])
        s.configure('TEntry',padding=(8,6),fieldbackground=SURFACE,bordercolor='#cddbdc',lightcolor='#cddbdc',darkcolor='#cddbdc')
        s.map('TEntry',bordercolor=[('focus',ACCENT)],lightcolor=[('focus',ACCENT)],darkcolor=[('focus',ACCENT)])
        s.configure('TCombobox',padding=(6,5),fieldbackground=SURFACE,bordercolor='#cddbdc')
        s.map('TCombobox',fieldbackground=[('readonly',SURFACE)])
        s.configure('TSeparator',background='#e1e9e9')
        s.configure('Update.Horizontal.TProgressbar',background=ACCENT,troughcolor='#dfeae8',borderwidth=0)

    def build(self):
        wrap=ttk.Frame(self,padding=(24,18),style='Outer.TFrame');wrap.pack(fill='both',expand=True)
        header=ttk.Frame(wrap,style='Outer.TFrame');header.pack(fill='x',pady=(0,18))
        identity=ttk.Frame(header,style='Outer.TFrame');identity.pack(side='left',fill='x',expand=True)
        ttk.Label(identity,text='급여 업무 도구',style='Title.TLabel').pack(anchor='w')
        ttk.Label(identity,text='자료 등록과 시간외 검토 · 저장된 내용은 이 PC에서 다시 불러옵니다',style='HeaderMuted.TLabel').pack(anchor='w',pady=(3,0))
        self.header_period=ttk.Label(header,text='',style='Period.TLabel');self.header_period.pack(side='right',anchor='s',pady=(0,3))
        ttk.Button(header,text='업데이트 확인',command=self.check_updates).pack(side='right',padx=(0,12))
        ttk.Button(header,text='진단 파일 저장',command=self.export_diagnostics).pack(side='right',padx=(0,8))
        self.tabs=ttk.Notebook(wrap);self.tabs.pack(fill='both',expand=True)
        self.home=ttk.Frame(self.tabs,padding=18);self.review=ttk.Frame(self.tabs,padding=18);self.insurance=ttk.Frame(self.tabs,padding=18);self.staff=ttk.Frame(self.tabs,padding=18);self.recipients=ttk.Frame(self.tabs,padding=18);self.summary=ttk.Frame(self.tabs,padding=18)
        self.tabs.add(self.home,text='자료 등록');self.tabs.add(self.review,text='시간외 검토');self.tabs.add(self.insurance,text='보험 대조');self.tabs.add(self.staff,text='직원 설정');self.tabs.add(self.summary,text='급여 계산');self.tabs.add(self.recipients,text='명세서 수신자')
        self.build_home();self.build_review();self.build_insurance();self.build_staff();self.build_summary();self.build_recipients()
        self.status=tk.StringVar(value='가상 데이터로 기능 검증 중입니다. 실제 지급 전 원자료 대조가 필요합니다.')
        self.tabs.pack_forget()
        ttk.Label(wrap,textvariable=self.status,style='Status.TLabel').pack(side='bottom',anchor='w',pady=(10,0))
        self.tabs.pack(fill='both',expand=True)

    def build_home(self):
        canvas=tk.Canvas(self.home,highlightthickness=0,background=SURFACE)
        bar=ttk.Scrollbar(self.home,orient='vertical',command=canvas.yview);canvas.configure(yscrollcommand=bar.set)
        canvas.pack(side='left',fill='both',expand=True);bar.pack(side='right',fill='y')
        panel=ttk.Frame(canvas);window=canvas.create_window((0,0),window=panel,anchor='nw')
        panel.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda e:canvas.itemconfigure(window,width=e.width))
        ttk.Label(panel,text='업무 자료',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(panel,text='자료는 선택한 급여월에 저장됩니다. 같은 달에 같은 종류를 다시 불러오면 해당 자료가 교체됩니다.',style='Muted.TLabel').pack(anchor='w',pady=(4,14))
        source_header=ttk.Frame(panel);source_header.pack(fill='x',pady=(0,8))
        self.period_label=ttk.Label(source_header,text='',style='Heading.TLabel');self.period_label.pack(side='left')
        self.source_count=ttk.Label(source_header,text='',style='Count.TLabel');self.source_count.pack(side='right')
        self.source_labels={}
        for kind,label in LABELS.items():
            line=ttk.Frame(panel);line.pack(fill='x',pady=5)
            ttk.Label(line,text=label,width=22,font=(UI_FONT,10,'bold')).pack(side='left')
            self.source_labels[kind]=ttk.Label(line,text='등록되지 않음',style='Muted.TLabel');self.source_labels[kind].pack(side='left',fill='x',expand=True)
            ttk.Button(line,text='파일 선택',command=lambda k=kind:self.import_file(k)).pack(side='right')
            ttk.Separator(panel).pack(fill='x')
        ttk.Separator(panel).pack(fill='x',pady=20)
        ttk.Label(panel,text='사용 순서',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(panel,text='급여월 선택 → 자료 등록 → 시간외 검토 → 보험 대조 → 급여 계산 → 명세서 준비',justify='left').pack(anchor='w',pady=(8,0))
        ttk.Label(panel,text=f'자료 저장 위치: {self.store.path}',style='Muted.TLabel').pack(anchor='w',pady=(20,0))
        backup=ttk.Frame(panel);backup.pack(fill='x',pady=(12,0))
        ttk.Button(backup,text='암호화 백업 만들기',command=self.backup_data).pack(side='left')
        ttk.Button(backup,text='백업에서 복원',command=self.restore_data).pack(side='left',padx=8)
        ttk.Button(backup,text='업데이트 연결 설정',command=self.configure_updates).pack(side='left')

    def configure_updates(self):
        settings=UpdateSettings(self.store)
        token=simpledialog.askstring('업데이트 연결 설정','GitHub의 읽기 전용 접근 토큰을 입력하세요.\n이 저장소의 Actions 읽기 권한이 필요합니다.\n토큰은 이 Windows 사용자 계정에 암호화해 저장됩니다.\n\n연결을 삭제하려면 빈칸으로 저장하세요.',show='*',parent=self)
        if token is None:return
        try:
            if token.strip():settings.save(token);messagebox.showinfo('설정 완료','업데이트 연결을 저장했습니다.',parent=self)
            else:settings.clear();messagebox.showinfo('설정 완료','업데이트 연결을 삭제했습니다.',parent=self)
        except Exception as e:self.diagnostics.record('update_check',e);messagebox.showerror('설정 확인',str(e),parent=self)

    def export_diagnostics(self):
        path=filedialog.asksaveasfilename(title='진단 파일 저장',defaultextension='.json',initialfile='급여프로그램_진단.json',filetypes=[('진단 파일','*.json')],parent=self)
        if not path:return
        try:
            self.diagnostics.write(path,self.store,self.pay_date.get())
            messagebox.showinfo('진단 파일 저장','진단 파일을 저장했습니다. 직원 이름, 급여액, 계좌, 이메일, 생년월일과 토큰은 포함하지 않습니다. 저장한 파일을 확인을 도와줄 사람에게 직접 전달하세요.',parent=self)
        except Exception:
            messagebox.showerror('진단 파일 저장 실패','파일을 저장하지 못했습니다. 저장 위치의 권한과 남은 공간을 확인하세요.',parent=self)

    def auto_check_updates(self):
        if os.name!='nt' or not getattr(__import__('sys'),'frozen',False):return
        try:
            if UpdateSettings(self.store).read():self.check_updates(quiet=True)
        except Exception:pass

    def _update_progress_window(self,title,description):
        win=tk.Toplevel(self);win.title(title);win.transient(self);win.resizable(False,False)
        frame=ttk.Frame(win,padding=20);frame.pack(fill='both',expand=True)
        ttk.Label(frame,text=title,style='Heading.TLabel').pack(anchor='w')
        text=tk.StringVar(value=description)
        ttk.Label(frame,textvariable=text,wraplength=460).pack(anchor='w',pady=(10,10))
        bar=ttk.Progressbar(frame,mode='indeterminate',length=440,style='Update.Horizontal.TProgressbar');bar.pack(fill='x');bar.start(12)
        ttk.Label(frame,text='창을 닫으면 작업은 백그라운드에서 마무리되며 설치는 시작하지 않습니다.',style='Muted.TLabel',wraplength=460).pack(anchor='w',pady=(10,4))
        ttk.Button(frame,text='닫기',command=win.destroy).pack(anchor='e',pady=(8,0))
        win.update_idletasks()
        x=max(0,self.winfo_rootx()+(self.winfo_width()-win.winfo_reqwidth())//2)
        y=max(0,self.winfo_rooty()+(self.winfo_height()-win.winfo_reqheight())//2)
        win.geometry(f'+{x}+{y}')
        def progress(message,count,total):
            if not win.winfo_exists():return
            if count is not None:
                if total:
                    bar.stop();bar.configure(mode='determinate',maximum=total,value=min(count,total))
                    text.set(f'{message}  {count/1048576:.1f} / {total/1048576:.1f} MB ({min(100,count*100//total)}%)')
                else:text.set(f'{message}  {count/1048576:.1f} MB')
            else:
                if str(bar.cget('mode'))!='indeterminate':bar.configure(mode='indeterminate');bar.start(12)
                text.set(message)
        return win,progress

    def _update_worker(self,work,done,progress=None):
        if getattr(self,'_updating',False):return
        self._updating=True;result=queue.Queue()
        def report(message,count=None,total=None):result.put(('progress',(message,count,total)))
        def run():
            try:result.put(('done',(True,work(report))))
            except ValueError as e:result.put(('done',(False,str(e))))
            except Exception:result.put(('done',(False,'업데이트 작업에 실패했습니다. 네트워크와 연결 설정을 확인하세요.')))
        def poll():
            while True:
                try:kind,value=result.get_nowait()
                except queue.Empty:self.after(150,poll);return
                if kind=='progress':
                    if progress:progress(*value)
                else:
                    self._updating=False;done(*value);return
        threading.Thread(target=run,daemon=True).start();self.after(150,poll)

    def check_updates(self,quiet=False):
        if os.name!='nt' or not getattr(__import__('sys'),'frozen',False):
            if not quiet:messagebox.showinfo('업데이트 확인','설치된 Windows 프로그램에서 사용할 수 있습니다.',parent=self)
            return
        try:token=UpdateSettings(self.store).read()
        except Exception:
            self.diagnostics.record('update_check','업데이트 연결 설정 오류')
            if not quiet:messagebox.showerror('업데이트 확인','업데이트 연결을 읽지 못했습니다. 연결 설정을 다시 입력하세요.',parent=self)
            return
        if not token:
            if not quiet:self.diagnostics.record('update_check','업데이트 연결 설정 없음')
            if not quiet:messagebox.showinfo('업데이트 확인','자료 등록 화면에서 업데이트 연결 설정을 먼저 완료하세요.',parent=self)
            return
        if getattr(self,'_updating',False):
            if not quiet:messagebox.showinfo('업데이트 확인','이미 업데이트 작업이 진행 중입니다. 잠시 기다려 주세요.',parent=self)
            return
        dialog,progress=self._update_progress_window('업데이트 확인','새 버전을 확인하고 있습니다…') if not quiet else (None,None)
        def checked(ok,value):
            if not ok:self.diagnostics.record('update_check',value)
            if dialog:
                if not dialog.winfo_exists():return
                dialog.destroy()
            if not ok:
                if not quiet:messagebox.showerror('업데이트 확인',value,parent=self)
                return
            if value is None:
                if not quiet:self.diagnostics.record('update_check','설치 파일을 찾지 못했습니다')
                if not quiet:messagebox.showwarning('업데이트 확인','사용 가능한 설치 파일을 찾지 못했습니다. 나중에 다시 확인하거나 관리자에게 문의하세요.',parent=self)
                return
            if value['run_number']<=current_build():
                if not quiet:messagebox.showinfo('업데이트 확인','최신 버전을 사용하고 있습니다. 업데이트가 필요하지 않습니다.',parent=self)
                return
            if not messagebox.askyesno('업데이트','새 버전이 있습니다. 지금 내려받아 설치할까요?\n진행 중인 입력을 저장한 뒤 프로그램이 종료되고 다시 실행됩니다.',parent=self):return
            downloading,download_progress=self._update_progress_window('업데이트 다운로드','설치 파일을 준비하고 있습니다…')
            def downloaded(ok,path):
                if not ok:self.diagnostics.record('update_download',path)
                if not downloading.winfo_exists():return
                downloading.destroy()
                if not ok:messagebox.showerror('업데이트 실패',path,parent=self);return
                try:
                    messagebox.showinfo('업데이트 설치','설치 준비가 완료되었습니다. 확인을 누르면 프로그램이 종료되고 설치 진행 창이 열립니다.',parent=self)
                    launch_installer(path);self.store.db.close();self.destroy()
                except Exception as e:self.diagnostics.record('update_install',e);messagebox.showerror('업데이트 실패',str(e),parent=self)
            self._update_worker(lambda report:GithubUpdates(token).download(value,tempfile.mkdtemp(prefix='pief-download-'),progress=report),downloaded,download_progress)
        self._update_worker(lambda report:GithubUpdates(token).latest(progress=report),checked,progress)

    def backup_data(self):
        path=filedialog.asksaveasfilename(title='암호화 백업 저장',defaultextension='.pief',initialfile=f'급여자료_{date.today().isoformat()}.pief',filetypes=[('급여자료 백업','*.pief')])
        if not path:return
        password=simpledialog.askstring('백업 비밀번호','백업 비밀번호를 입력하세요 (10자 이상).',show='*',parent=self)
        if password is None:return
        again=simpledialog.askstring('백업 비밀번호 확인','같은 비밀번호를 다시 입력하세요.',show='*',parent=self)
        if again is None:return
        if password!=again:messagebox.showerror('백업 확인','두 비밀번호가 다릅니다.');return
        try:create_backup(self.store,path,password);messagebox.showinfo('백업 완료','암호화 백업을 저장했습니다. 비밀번호를 안전한 곳에 보관하세요.')
        except Exception as e:self.diagnostics.record('backup',e);messagebox.showerror('백업 실패',str(e))

    def restore_data(self):
        path=filedialog.askopenfilename(title='백업 파일 선택',filetypes=[('급여자료 백업','*.pief')])
        if not path:return
        password=simpledialog.askstring('백업 비밀번호','백업 비밀번호를 입력하세요.',show='*',parent=self)
        if password is None:return
        if not messagebox.askyesno('백업 복원','현재 저장된 월별 자료와 설정을 선택한 백업으로 교체합니다. 복원하시겠습니까?'):
            return
        folder=self.store.path
        try:
            self.store=restore_backup(self.store,path,password)
            self.contacts=ContactBook(self.store);self.gmail=GmailSettings(self.store)
            self.store.on_change=self.invalidate_calculation
            messagebox.showinfo('복원 완료','백업 자료를 복원했습니다. 기관별 설정을 적용하려면 프로그램을 다시 실행하세요.')
            self.store.db.close();self.destroy()
        except Exception as e:
            self.diagnostics.record('restore',e)
            try:self.store.db.execute('SELECT 1')
            except Exception:
                self.store=Store(folder);self.contacts=ContactBook(self.store);self.gmail=GmailSettings(self.store);self.store.on_change=self.invalidate_calculation
            messagebox.showerror('복원 실패',str(e))

    def import_file(self,kind):
        path=filedialog.askopenfilename(title=f'{LABELS[kind]} 선택',filetypes=[('Excel 통합 문서','*.xlsx')])
        if not path:return
        if self.store.rows(kind) or self.store.has_relevant_adjustments(kind):
            reset={'payroll':'이 달의 급여·정액시간외 수동 수정값이 초기화됩니다.',
                   'overtime':'이 달의 시간외 검토·수동 수정값과 보상휴가 전환 선택이 초기화됩니다.',
                   'health':'이 달의 건강·장기요양보험 수동 수정값이 초기화됩니다.',
                   'pension':'이 달의 국민연금 수동 수정값이 초기화됩니다.',
                   'employment':'이 달의 고용보험 수동 수정값이 초기화됩니다.'}[kind]
            if not messagebox.askyesno('자료 교체',f'현재 저장된 {LABELS[kind]} 자료를 교체합니다.\n{reset}\n계속하시겠습니까?'):return
        try:
            count=self.store.import_file(kind,path)
            self.status.set(f'{LABELS[kind]} {count}건을 저장했습니다.')
            self.refresh()
        except Exception as e:self.diagnostics.record('import_'+kind,e);messagebox.showerror('파일을 읽을 수 없습니다',str(e))

    def build_review(self):
        top=ttk.Frame(self.review);top.pack(fill='x')
        ttk.Label(top,text='직원별 근무일 검토',style='Heading.TLabel').pack(side='left')
        ttk.Button(top,text='선택한 날짜 검토',command=self.edit_day).pack(side='right')
        ttk.Button(top,text='선택 직원 전체 검토',command=self.employee_review).pack(side='right',padx=(0,8))
        ttk.Label(self.review,text='차단은 수정이 필요합니다. 주의·안내는 산출할 수 있습니다. 필터를 변경하면 체크가 초기화됩니다.',style='Muted.TLabel').pack(anchor='w',pady=(5,8))
        filters=ttk.Frame(self.review);filters.pack(fill='x',pady=(0,8))
        ttk.Label(filters,text='직원').pack(side='left')
        self.review_employee=tk.StringVar(value='전체 직원')
        self.review_employee_box=ttk.Combobox(filters,textvariable=self.review_employee,state='readonly',width=16)
        self.review_employee_box.pack(side='left',padx=(6,18))
        ttk.Label(filters,text='검토 상태').pack(side='left')
        self.review_filter=tk.StringVar(value='전체')
        self.review_filter_box=ttk.Combobox(filters,textvariable=self.review_filter,values=('전체','차단','주의','안내·정상'),state='readonly',width=16)
        self.review_filter_box.pack(side='left',padx=(6,12))
        self.review_count=tk.StringVar(value='자료를 등록해 주세요.')
        ttk.Label(filters,textvariable=self.review_count,style='Muted.TLabel').pack(side='left')
        self.review_employee_box.bind('<<ComboboxSelected>>',lambda e:self.refresh_review())
        self.review_filter_box.bind('<<ComboboxSelected>>',lambda e:self.refresh_review())
        choices=ttk.Frame(self.review);choices.pack(fill='x',pady=(0,8))
        ttk.Button(choices,text='표시 행 전체 체크',command=lambda:check_all_rows(self.tree,True)).pack(side='left')
        ttk.Button(choices,text='체크 해제',command=lambda:check_all_rows(self.tree,False)).pack(side='left',padx=6)
        ttk.Button(choices,text='체크 근무일 확인',command=self.confirm_checked_days).pack(side='left')
        ttk.Button(choices,text='체크 직원 전체 확인',command=self.confirm_checked_employees).pack(side='left',padx=6)
        ttk.Button(choices,text='표시 주의 일괄 확인',command=self.confirm_visible_days).pack(side='left')
        box=ttk.Frame(self.review);box.pack(fill='both',expand=True)
        self.tree=ttk.Treeview(box,columns=('day','name','start','end','clock_in','clock_out','gross','break','accepted','time','state'),show='headings',selectmode='browse')
        checkbox_tree(self.tree)
        for c,t,w in [('day','근무일',170),('name','직원',100),('start','신청 시작',120),('end','신청 종료',120),('clock_in','출근',120),('clock_out','퇴근',120),('gross','인정 전',80),('break','자동 공제',85),('accepted','인정시간',85),('time','가산율별 인정시간',190),('state','검토 상태',260)]:
            align='w' if c=='state' else 'center'
            self.tree.heading(c,text=t,anchor=align);self.tree.column(c,width=w,stretch=False,anchor=align)
        bar=ttk.Scrollbar(box,orient='vertical',command=self.tree.yview)
        horizontal=ttk.Scrollbar(box,orient='horizontal',command=self.tree.xview)
        self.tree.configure(yscrollcommand=bar.set,xscrollcommand=horizontal.set)
        horizontal.pack(side='bottom',fill='x');bar.pack(side='right',fill='y');self.tree.pack(side='left',fill='both',expand=True)
        self.tree.tag_configure('holiday',foreground='#b42318')
        self.tree.bind('<Double-1>',lambda e:self.edit_day() if self.tree.identify_column(e.x)!='#0' else 'break')

    def build_staff(self):
        ttk.Label(self.staff,text='직원별 기본 설정',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(self.staff,text='세액 비율은 직원별로 유지됩니다. 정액시간외는 급여월마다 600분으로 시작합니다.',style='Muted.TLabel').pack(anchor='w',pady=(5,12))
        monthrow=ttk.Frame(self.staff);monthrow.pack(anchor='w',pady=(0,10))
        ttk.Label(monthrow,text='급여월 (YYYY-MM)').pack(side='left',padx=(0,8))
        self.pay_month=tk.StringVar(value=self.store.get_pref('pay_month',date.today().strftime('%Y-%m')))
        ttk.Entry(monthrow,textvariable=self.pay_month,width=12).pack(side='left')
        ttk.Button(monthrow,text='급여월 적용',command=self.set_month).pack(side='left',padx=(8,0))
        box=ttk.Frame(self.staff)
        self.staff_tree=ttk.Treeview(box,columns=('name','unit','fixed','leave','ratio'),show='headings')
        for c,t in [('name','성명'),('unit','부서'),('fixed','정액시간외'),('leave','보상휴가 전환'),('ratio','소득세 적용 비율')]:
            self.staff_tree.heading(c,text=t);self.staff_tree.column(c,width=150,anchor='w')
        scroll=ttk.Scrollbar(box,orient='vertical',command=self.staff_tree.yview);self.staff_tree.configure(yscrollcommand=scroll.set)
        self.staff_tree.pack(side='left',fill='both',expand=True);scroll.pack(side='right',fill='y')
        actions=ttk.Frame(self.staff);actions.pack(side='bottom',fill='x',pady=(10,0))
        ttk.Button(actions,text='정액시간외 조정',command=self.edit_fixed).pack(side='left')
        ttk.Button(actions,text='소득세 비율 변경',command=self.edit_ratio).pack(side='left',padx=8)
        ttk.Button(actions,text='보상휴가 전환',command=self.edit_comp_leave).pack(side='left')
        box.pack(fill='both',expand=True)

    def set_month(self):
        try:
            month=self.pay_month.get().strip()
            if len(month)!=7 or date.fromisoformat(month+'-01').strftime('%Y-%m') != month:
                raise ValueError
            self.store.set_period(month);self.refresh()
            self.status.set(f'{month} 급여월을 불러왔습니다.')
        except ValueError:messagebox.showerror('급여월 확인','급여월을 YYYY-MM 형식으로 입력하세요.')

    def edit_fixed(self):
        choice=self.staff_tree.selection()
        if not choice:return
        name=self.staff_tree.item(choice[0],'values')[0]
        if name in EXCLUDED:
            messagebox.showinfo('시간외수당 제외','이 직원은 시간외수당 제외 대상입니다.');return
        month=self.store.get_pref('pay_month',date.today().strftime('%Y-%m'))
        win=tk.Toplevel(self);win.title('정액시간외 조정');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=20);p.pack()
        ttk.Label(p,text=f'{month} · {name} 정액시간외 분수').pack(anchor='w')
        val=tk.StringVar(value=str(self.store.get_pref('fixed:'+month+':'+name,600)))
        ttk.Entry(p,textvariable=val).pack(anchor='w',pady=10)
        def save():
            try:
                n=int(val.get())
                if n<0 or n>10000:raise ValueError
                self.store.set_pref('fixed:'+month+':'+name,n);win.destroy();self.refresh_staff()
            except ValueError:messagebox.showerror('입력 확인','0 이상의 정수 분을 입력하세요.',parent=win)
        ttk.Button(p,text='저장',command=save).pack(anchor='e')

    def edit_comp_leave(self, name=None, on_saved=None):
        if name is None:
            choice=self.staff_tree.selection()
            if not choice:
                messagebox.showinfo('직원 선택','직원을 먼저 선택하세요.',parent=self);return
            name=self.staff_tree.item(choice[0],'values')[0]
        try:
            try:paydate=date.fromisoformat(self.pay_date.get().strip())
            except ValueError:paydate=date.fromisoformat(self.store.period+'-01')
            result=calculate_month(self.store,paydate)
            matches=[e for e in result['employees'] if e['name']==name]
            if len(matches)!=1:raise ValueError('급여 기본값에서 직원을 유일하게 찾을 수 없습니다.')
            employee=matches[0]
            premium=sum((Decimal(n)*Decimal(rate-100)/100 for rate,n in employee['buckets'].items()),Decimal(0))
            options=[n*480 for n in range(int(premium//480)+1)]
        except (ValueError,KeyError,TypeError) as exc:
            messagebox.showerror('보상휴가 확인',str(exc),parent=self);return
        current=self.store.get_pref('comp_leave:'+self.store.period+':'+name,0)
        win=tk.Toplevel(self);win.title('보상휴가 전환');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=20);p.pack(fill='both',expand=True)
        ttk.Label(p,text=f'{self.store.period} · {name}',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(p,text=f'실제 시간외 가산분 {premium:,.1f}분 · 최대 {options[-1]:,}분 전환',wraplength=480).pack(anchor='w',pady=(10,4))
        explanation='시간외수당 제외 대상은 전환할 수 없습니다.' if name in EXCLUDED else '정액시간외는 제외합니다. 전환하지 않은 가산분은 이번 달 수당으로 지급합니다.'
        ttk.Label(p,text=explanation,style='Muted.TLabel',wraplength=480).pack(anchor='w',pady=(0,10))
        labels={('전환 안 함' if n==0 else f'{n:,}분'):n for n in options}
        selected=tk.StringVar(value=next((label for label,n in labels.items() if n==current),'전환 안 함'))
        ttk.Combobox(p,textvariable=selected,values=tuple(labels),state='readonly',width=22).pack(anchor='w')
        if current not in options:
            ttk.Label(p,text='기존 전환시간이 현재 가산분을 초과합니다. 다시 선택해 주세요.',wraplength=480).pack(anchor='w',pady=(8,0))
        def save():
            if selected.get() not in labels:return
            self.store.set_pref('comp_leave:'+self.store.period+':'+name,labels[selected.get()])
            win.destroy();self.refresh_staff()
            if on_saved:on_saved()
        ttk.Button(p,text='전환 선택 저장',command=save).pack(anchor='e',pady=(15,0))
        return win

    def build_insurance(self):
        ttk.Label(self.insurance,text='보험 고지액 대조',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(self.insurance,text='고지 파일에 없는 직원은 기존 급여대장 금액을 표시합니다. 이름 중복과 금액 오류는 검토가 필요합니다.',style='Muted.TLabel').pack(anchor='w',pady=(5,12))
        box=ttk.Frame(self.insurance);box.pack(fill='both',expand=True)
        self.ins_tree=ttk.Treeview(box,columns=('name','health','care','pension','employment','state'),show='headings')
        for c,t,w in [('name','성명',90),('health','건강보험',95),('care','장기요양',95),('pension','국민연금',95),('employment','고용보험',95),('state','고지 대조 상태',280)]:
            self.ins_tree.heading(c,text=t);self.ins_tree.column(c,width=w,stretch=c=='state')
        bar=ttk.Scrollbar(box,orient='vertical',command=self.ins_tree.yview);self.ins_tree.configure(yscrollcommand=bar.set)
        self.ins_tree.pack(side='left',fill='both',expand=True);bar.pack(side='right',fill='y')

    def build_recipients(self):
        heading=ttk.Frame(self.recipients);heading.pack(fill='x')
        ttk.Label(heading,text='급여명세서 수신자',style='Heading.TLabel').pack(side='left')
        ttk.Button(heading,text='수신자 엑셀 양식 다운로드',command=self.save_contact_template).pack(side='right')
        ttk.Label(self.recipients,text='양식을 내려받아 성명과 이메일 또는 생년월일을 작성한 후 가져오세요. 생년월일은 화면에 표시하지 않습니다.',style='Muted.TLabel',wraplength=800).pack(anchor='w',pady=(5,12))
        choices=ttk.Frame(self.recipients);choices.pack(fill='x',pady=(0,6))
        ttk.Button(choices,text='전체 직원 체크',command=lambda:check_all_rows(self.contact_tree,True)).pack(side='left')
        ttk.Button(choices,text='체크 해제',command=lambda:check_all_rows(self.contact_tree,False)).pack(side='left',padx=6)
        ttk.Label(choices,text='발송할 직원을 체크한 뒤 발송을 준비하세요.',style='Muted.TLabel').pack(side='left',padx=6)
        ttk.Button(choices,text='메일 제목·본문 설정',command=self.edit_mail_template).pack(side='right')
        box=ttk.Frame(self.recipients)
        self.contact_tree=ttk.Treeview(box,columns=('name','email','birth','accounts'),show='headings')
        checkbox_tree(self.contact_tree)
        for c,t,w in [('name','성명',150),('email','이메일 주소',300),('birth','생년월일',140),('accounts','지급 계좌',140)]:
            self.contact_tree.heading(c,text=t);self.contact_tree.column(c,width=w,stretch=c=='email')
        bar=ttk.Scrollbar(box,orient='vertical',command=self.contact_tree.yview);self.contact_tree.configure(yscrollcommand=bar.set)
        self.contact_tree.pack(side='left',fill='both',expand=True);bar.pack(side='right',fill='y')
        buttons=ttk.Frame(self.recipients)
        ttk.Button(buttons,text='수신자 엑셀 가져오기',command=self.import_contacts).pack(side='left')
        ttk.Button(buttons,text='선택 직원 정보 수정',command=self.edit_contact).pack(side='left',padx=8)
        ttk.Button(buttons,text='선택 직원 지급 계좌',command=self.edit_accounts).pack(side='left')
        ttk.Button(buttons,text='기존 대장 계좌 가져오기',command=self.preview_accounts).pack(side='left',padx=8)
        delivery=ttk.Frame(self.recipients)
        ttk.Button(delivery,text='Gmail 설정',command=self.edit_gmail).pack(side='left')
        ttk.Button(delivery,text='발송 이력',command=self.delivery_history).pack(side='left',padx=8)
        ttk.Button(delivery,text='체크 직원 발송 준비',command=self.prepare_delivery).pack(side='right')
        ttk.Button(delivery,text='전체 직원 발송 준비',command=lambda:self.prepare_delivery(all_staff=True)).pack(side='right',padx=8)
        ttk.Button(delivery,text='선택 직원 PDF 저장',command=self.export_individual_pdf).pack(side='right',padx=8)
        ttk.Button(delivery,text='선택 직원 테스트 발송',command=self.send_test_payslip).pack(side='right')
        ttk.Label(self.recipients,text='발송 준비 후 수신자와 명세서를 검토하고 직접 발송합니다.',style='Muted.TLabel').pack(side='bottom',anchor='w',pady=(8,0))
        delivery.pack(side='bottom',fill='x',pady=(8,0));buttons.pack(side='bottom',fill='x',pady=(10,0))
        box.pack(fill='both',expand=True)

    def _ready_result(self):
        try:paydate=date.fromisoformat(self.pay_date.get().strip())
        except ValueError:raise ValueError('급여 계산 탭에 올바른 지급일을 먼저 입력하세요.') from None
        if self.calculation is None or self.calculation_date!=paydate:
            raise ValueError('급여 자료가 변경되었습니다. 급여 계산 탭에서 다시 계산하고 확인하세요.')
        result=calculate_month(self.store,paydate)
        if result!=self.calculation:
            self.invalidate_calculation()
            raise ValueError('급여 자료가 변경되었습니다. 급여 계산 탭에서 다시 계산하고 확인하세요.')
        if not result['ready']:raise ValueError('급여 검토가 완료되지 않았습니다. 급여 계산 탭의 검토 사항을 확인하세요.')
        return result,paydate

    def invalidate_calculation(self,*_):
        self.calculation=None;self.calculation_date=None
        if hasattr(self,'pay_tree'):self.pay_tree.delete(*self.pay_tree.get_children())
        if hasattr(self,'component_trees'):
            for tree in self.component_trees:tree.delete(*tree.get_children())
        if hasattr(self,'summary_status'):self.summary_status.set('자료가 변경되었습니다. 다시 계산하고 결과를 확인하세요.')

    def edit_gmail(self):
        try:current=self.gmail.read()
        except Exception:current={}
        win=tk.Toplevel(self);win.title('Gmail 발송 계정');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=20);p.pack()
        ttk.Label(p,text='Gmail 발송 계정',style='Heading.TLabel').grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,12))
        sender=tk.StringVar(value=current.get('sender',''));password=tk.StringVar()
        ttk.Label(p,text='이메일 주소').grid(row=1,column=0,sticky='w',padx=(0,12),pady=6)
        ttk.Entry(p,textvariable=sender,width=36).grid(row=1,column=1,sticky='w')
        ttk.Label(p,text='앱 비밀번호').grid(row=2,column=0,sticky='w',pady=6)
        ttk.Entry(p,textvariable=password,show='*',width=36).grid(row=2,column=1,sticky='w')
        ttk.Label(p,text='앱 비밀번호는 이 Windows 사용자 계정에 암호화하여 저장합니다.',style='Muted.TLabel').grid(row=3,column=0,columnspan=2,sticky='w')
        def save():
            try:
                self.gmail.save(sender.get(),password.get() or current.get('password',''))
                win.destroy();self.status.set('Gmail 발송 계정을 저장했습니다.')
            except Exception as e:messagebox.showerror('Gmail 설정 확인',str(e),parent=win)
        ttk.Button(p,text='저장',command=save).grid(row=4,column=1,sticky='e',pady=(14,0))

    def edit_mail_template(self, parent=None):
        parent=parent or self
        try:current=self.gmail.read_template()
        except ValueError as e:
            messagebox.showwarning('메일 문구 확인',str(e)+'\n기본 문구를 불러왔습니다. 수정 후 저장해 주세요.',parent=parent)
            current=dict(DEFAULT_MAIL_TEMPLATE)
        win=tk.Toplevel(parent);win.title('메일 제목·본문 설정');win.transient(parent);win.grab_set()
        win.geometry(f'{min(700,win.winfo_screenwidth()-40)}x{min(540,win.winfo_screenheight()-100)}')
        p=ttk.Frame(win,padding=18);p.pack(fill='both',expand=True)
        ttk.Label(p,text='급여명세서 메일 문구',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(p,text='공통 문구를 저장합니다. {직원명}과 {급여월}은 각 직원의 값으로 자동 입력됩니다.',style='Muted.TLabel',wraplength=620).pack(anchor='w',pady=(5,12))
        ttk.Label(p,text='제목').pack(anchor='w')
        subject=tk.StringVar(value=current['subject']);ttk.Entry(p,textvariable=subject).pack(fill='x',pady=(3,10))
        ttk.Label(p,text='본문').pack(anchor='w')
        body=tk.Text(p,height=10,wrap='word');body.insert('1.0',current['body']);body.pack(fill='both',expand=True,pady=(3,8))
        ttk.Label(p,text='테스트 발송에는 제목과 본문에 테스트 표시가 자동으로 추가됩니다.',style='Muted.TLabel',wraplength=620).pack(anchor='w')
        def values():return {'subject':subject.get(),'body':body.get('1.0','end-1c')}
        def close():
            win.destroy()
            if parent is not self and parent.winfo_exists():parent.grab_set()
        def restore():
            subject.set(DEFAULT_MAIL_TEMPLATE['subject']);body.delete('1.0','end');body.insert('1.0',DEFAULT_MAIL_TEMPLATE['body'])
        def preview():
            try:
                title,text=render_mail_template(values(),self.store.period,'예시 직원')
                messagebox.showinfo('메일 문구 미리보기',f'제목: {title}\n\n{text}',parent=win)
            except Exception as e:messagebox.showerror('메일 문구 확인',str(e),parent=win)
        def save():
            try:
                template=values();self.gmail.save_template(template['subject'],template['body']);close()
            except Exception as e:messagebox.showerror('메일 문구 확인',str(e),parent=win)
        buttons=ttk.Frame(p);buttons.pack(fill='x',pady=(12,0))
        ttk.Button(buttons,text='기본 문구 불러오기',command=restore).pack(side='left')
        ttk.Button(buttons,text='미리보기',command=preview).pack(side='left',padx=6)
        ttk.Button(buttons,text='저장',command=save).pack(side='right')
        ttk.Button(buttons,text='취소',command=close).pack(side='right',padx=6)
        win.protocol('WM_DELETE_WINDOW',close)
        return win

    def delivery_history(self):
        try:rows=self.gmail.history_list(self.store.period)
        except Exception as e:messagebox.showerror('발송 이력',str(e));return
        win=tk.Toplevel(self);win.title('명세서 발송 이력');win.geometry('700x420');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=18);p.pack(fill='both',expand=True)
        ttk.Label(p,text=f'{self.store.period} 발송 이력',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(p,text='재발송이 필요하면 기존 발송 내용을 먼저 확인한 뒤 재발송을 허용하세요.',style='Muted.TLabel').pack(anchor='w',pady=(5,12))
        tree=ttk.Treeview(p,columns=('name','recipient','event','date'),show='headings')
        for col,title in [('name','성명'),('recipient','수신 주소'),('event','상태'),('date','시각')]:tree.heading(col,text=title)
        labels={'sent':'정식 발송','test_sent':'테스트 발송','resend_enabled':'재발송 허용'}
        for name,address,event,sent in rows:tree.insert('','end',values=(name,address,labels.get(event,'알 수 없음'),sent))
        tree.pack(fill='both',expand=True)
        def allow():
            selected=tree.selection()
            if not selected:return
            if tree.item(selected[0],'values')[2]!='정식 발송':
                messagebox.showinfo('재발송 설정','정식 발송 이력을 선택해 주세요. 테스트 발송은 정식 발송을 제한하지 않습니다.',parent=win);return
            name=tree.item(selected[0],'values')[0]
            if not messagebox.askyesno('재발송 허용',f'{name} 직원에게 명세서를 다시 발송할 수 있게 합니다. 기존 메일을 확인하셨습니까?',parent=win):return
            try:self.gmail.allow_resend(self.store.period,name);win.destroy();self.delivery_history()
            except Exception as e:messagebox.showerror('재발송 설정 실패',str(e),parent=win)
        tree.pack_forget()
        ttk.Button(p,text='선택 직원 재발송 허용',command=allow).pack(side='bottom',anchor='e',pady=(12,0))
        tree.pack(fill='both',expand=True)

    def export_individual_pdf(self):
        selected=self.contact_tree.selection()
        if not selected:return
        name=self.contact_tree.item(selected[0],'values')[0]
        try:
            result,paydate=self._ready_result();employee=next(e for e in result['employees'] if e['name']==name)
            birth=self.contacts.read(name).get('birth')
            if not birth:raise ValueError('생년월일이 등록되지 않았습니다.')
            path=filedialog.asksaveasfilename(title='개인 명세서 저장',defaultextension='.pdf',initialfile=f'{result["period"]}_급여명세서.pdf',filetypes=[('PDF 문서','*.pdf')])
            if path:make_payslip(result,employee,paydate,birth,path);self.status.set('암호화된 개인 명세서를 저장했습니다.')
        except (ValueError,StopIteration) as e:self.diagnostics.record('payslip',e);messagebox.showerror('명세서 생성 확인',str(e) or '직원을 찾을 수 없습니다.')
        except Exception as e:self.diagnostics.record('payslip',e);messagebox.showerror('명세서 생성 실패',str(e))

    def send_test_payslip(self):
        selected=self.contact_tree.selection()
        if len(selected)!=1:
            messagebox.showinfo('직원 선택','테스트할 직원 한 명을 선택하세요.',parent=self);return
        name=self.contact_tree.item(selected[0],'values')[0]
        try:
            result,paydate=self._ready_result()
            matches=[e for e in result['employees'] if e['name']==name]
            if len(matches)!=1:raise ValueError('급여 기본값에서 직원을 유일하게 찾을 수 없습니다.')
            contact=self.contacts.read(name)
            email=validate_email(contact.get('email'));birth=birth_six(contact.get('birth'))
            for employee in result['employees']:
                if employee['name']==name:continue
                other=self.contacts.read(employee['name']).get('email')
                if other and other.strip().casefold()==email.casefold():
                    raise ValueError('같은 이메일 주소가 여러 직원에게 등록되어 있습니다. 수신자를 확인하세요.')
            sender=self.gmail.read()['sender'];template=self.gmail.read_template()
            mail_subject,_=render_mail_template(template,result['period'],name,test=True)
            with tempfile.TemporaryDirectory(prefix='pief-test-payslip-') as folder:
                pdf=Path(folder)/'payslip.pdf'
                make_payslip(result,matches[0],paydate,birth,pdf)
                confirmed=messagebox.askyesno('테스트 발송 확인',
                    f"실제 급여명세서를 선택한 직원 한 명에게 보냅니다.\n\n급여월: {result['period']}\n직원: {name}\n받는 주소: {email}\n보내는 주소: {sender}\n메일 제목: {mail_subject}\n\n테스트 메일을 발송하시겠습니까?",
                    parent=self)
                if not confirmed:return
                self.status.set('선택 직원에게 테스트 명세서를 보내고 있습니다…');self.update_idletasks()
                send_one(self.gmail,result['period'],name,email,birth,pdf,test=True,template=template)
            self.status.set('테스트 명세서를 메일 서버에 전달했습니다.')
            messagebox.showinfo('테스트 발송 완료','선택 직원의 테스트 명세서를 메일 서버에 전달했습니다.\n발송 이력에서 확인할 수 있으며 정식 발송 기록에는 포함되지 않습니다.',parent=self)
        except Exception as e:
            self.diagnostics.record('delivery',e)
            self.status.set('테스트 발송을 완료하지 못했습니다. 발송 여부를 확인하세요.')
            messagebox.showerror('테스트 발송 확인',f'{e}\n\n오류가 발생한 경우 재시도 전에 Gmail 보낸편지함과 발송 이력을 확인하세요.',parent=self)

    def prepare_delivery(self, *, all_staff=False):
        try:
            chosen=None if all_staff else {self.contact_tree.item(i,'values')[0] for i in checked_rows(self.contact_tree)}
            if chosen is not None and not chosen:raise ValueError('발송할 직원을 체크하세요.')
            result,paydate=self._ready_result();self.gmail.read()
            pending=[];problems=[];all_addresses=[]
            for employee in result['employees']:
                name=employee['name']
                contact=self.contacts.read(name)
                if contact.get('email'):
                    try:all_addresses.append(validate_email(contact['email']).casefold())
                    except ValueError:pass
                if chosen is not None and name not in chosen:continue
                if self.gmail.already_sent(result['period'],name):continue
                try:
                    email=validate_email(contact.get('email'));birth=birth_six(contact.get('birth'))
                    pending.append((employee,email,birth))
                except ValueError as e:problems.append(f'{name}: {e}')
            if problems:raise ValueError('수신자 정보를 확인하세요.\n'+'\n'.join(problems[:12]))
            if not pending:raise ValueError('발송할 미발송 명세서가 없습니다.')
            addresses=Counter(all_addresses)
            if any(addresses[email.casefold()]>1 for _,email,_ in pending):raise ValueError('발송 대상과 같은 이메일 주소가 여러 직원에게 등록되어 있습니다. 수신자를 확인하세요.')
            temp=tempfile.TemporaryDirectory(prefix='pief-payslips-')
            self.generate_delivery_pdfs(result,paydate,pending,temp)
        except Exception as e:self.diagnostics.record('delivery',e);messagebox.showerror('발송 준비 확인',str(e))

    def generate_delivery_pdfs(self,result,paydate,pending,temp):
        win=tk.Toplevel(self);win.title('명세서 준비');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=24);p.pack()
        info=tk.StringVar(value='암호화 명세서를 준비하고 있습니다.')
        ttk.Label(p,textvariable=info).pack(anchor='w')
        state={'cancelled':False};items=[]
        def cancel():state['cancelled']=True
        ttk.Button(p,text='준비 취소',command=cancel).pack(anchor='e',pady=(16,0))
        win.protocol('WM_DELETE_WINDOW',cancel)
        def step(i):
            if state['cancelled']:
                temp.cleanup();win.destroy();return
            if i==len(pending):
                win.destroy();self.delivery_preview(result,items,temp);return
            try:
                employee,email,birth=pending[i];path=Path(temp.name)/f'{i:04d}.pdf'
                info.set(f'명세서 준비 중  {i+1} / {len(pending)}');win.update_idletasks()
                make_payslip(result,employee,paydate,birth,path);items.append((employee,email,birth,path))
                win.after(1,lambda:step(i+1))
            except Exception as e:
                self.diagnostics.record('delivery',e);temp.cleanup();win.destroy();messagebox.showerror('명세서 준비 실패',f'{employee["name"]}: {e}')
        win.after(1,lambda:step(0))

    def delivery_preview(self,result,items,temp):
        win=tk.Toplevel(self);win.title('급여명세서 발송 준비');win.geometry('720x500');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=18);p.pack(fill='both',expand=True)
        ttk.Label(p,text=f'{result["period"]} 명세서 발송 대상 {len(items)}명',style='Heading.TLabel').pack(anchor='w')
        ttk.Label(p,text='직원과 수신 주소를 확인하세요. 이미 발송된 직원은 제외했습니다.',style='Muted.TLabel').pack(anchor='w',pady=(5,12))
        choices=ttk.Frame(p);choices.pack(fill='x',pady=(0,6))
        tree=ttk.Treeview(p,columns=('name','email','net'),show='headings',selectmode='browse')
        checkbox_tree(tree)
        check_button=ttk.Button(choices,text='전체 체크',command=lambda:check_all_rows(tree,True));check_button.pack(side='left')
        clear_button=ttk.Button(choices,text='체크 해제',command=lambda:check_all_rows(tree,False));clear_button.pack(side='left',padx=6)
        mail_button=ttk.Button(choices,text='메일 제목·본문 설정',command=lambda:self.edit_mail_template(win));mail_button.pack(side='right')
        for col,title in [('name','성명'),('email','수신 이메일'),('net','차인지급액')]:tree.heading(col,text=title)
        for i,(e,email,birth,path) in enumerate(items):tree.insert('','end',iid=str(i),text='☑',values=(e['name'],email,f"{e['net']:,}원"))
        tree.pack(fill='both',expand=True)
        def close():temp.cleanup();win.destroy()
        def preview():
            selected=tree.selection()
            if not selected:return
            i=int(selected[0]);path=filedialog.asksaveasfilename(parent=win,title='명세서 저장',defaultextension='.pdf',initialfile=f'{result["period"]}_급여명세서.pdf',filetypes=[('PDF 문서','*.pdf')])
            if path:shutil.copyfile(items[i][3],path)
        state={'sending':False,'cancelled':False,'done':0}
        def selected_items(all_items=False):
            ids=tree.get_children() if all_items else checked_rows(tree)
            return [items[int(i)] for i in ids]
        def show_checked():
            active=selected_items()
            if not active:
                messagebox.showinfo('체크 명단','체크한 직원이 없습니다.',parent=win);return
            lines='\n'.join(f"{e['name']} · {email}" for e,email,_,_ in active)
            messagebox.showinfo('체크 명단',f'체크된 직원 {len(active)}명\n\n{lines}',parent=win)
        def send(all_items=False):
            if state['sending']:return
            active=selected_items(all_items)
            if not active:
                messagebox.showinfo('발송 대상 확인','발송할 직원을 체크하세요.',parent=win);return
            try:
                current,_=self._ready_result()
                if current!=result:raise ValueError('급여 자료가 변경되었습니다. 다시 발송을 준비하세요.')
                template=self.gmail.read_template()
                for employee,_,_,_ in active:render_mail_template(template,result['period'],employee['name'])
                subject,_=render_mail_template(template,result['period'],active[0][0]['name'])
            except ValueError as e:
                messagebox.showerror('발송 대상 확인',str(e),parent=win);return
            lines='\n'.join(f"{e['name']} · {email}" for e,email,_,_ in active[:20])
            if len(active)>20:lines+=f'\n외 {len(active)-20}명'
            scope='표시된 전체 직원' if all_items else '체크한 직원'
            if not messagebox.askyesno('명세서 발송 확인',f'{scope} {len(active)}명에게 실제 급여명세서를 발송합니다.\n첫 직원의 메일 제목: {subject}\n\n{lines}\n\n발송하시겠습니까?',parent=win):return
            state['sending']=True;send_button.configure(state='disabled');all_button.configure(state='disabled');preview_button.configure(state='disabled');check_button.configure(state='disabled');clear_button.configure(state='disabled');mail_button.configure(state='disabled');tree.state(['disabled'])
            def step(i):
                if state['cancelled']:
                    messagebox.showinfo('발송 중단',f'{state["done"]}명 발송 후 중단했습니다.',parent=win);close();return
                if i==len(active):
                    messagebox.showinfo('발송 완료',f'{state["done"]}명의 명세서를 메일 서버에 전달했습니다.',parent=win);close();return
                try:
                    employee,email,birth,path=active[i]
                    win.title(f'급여명세서 발송 중 {i+1} / {len(active)}');win.update_idletasks()
                    send_one(self.gmail,result['period'],employee['name'],email,birth,path,template=template);state['done']+=1
                    win.after(1,lambda:step(i+1))
                except Exception as e:
                    self.diagnostics.record('delivery',e);messagebox.showerror('발송 중단',f'{state["done"]}명 발송 후 중단했습니다. 자동 재시도하지 않습니다.\n메일 서버의 실제 발송 내역을 확인하세요.\n{e}',parent=win);close()
            win.after(1,lambda:step(0))
        def cancel():
            if state['sending']:state['cancelled']=True
            else:close()
        buttons=ttk.Frame(p);buttons.pack(fill='x',pady=(12,0))
        preview_button=ttk.Button(buttons,text='선택 명세서 저장',command=preview);preview_button.pack(side='left')
        ttk.Button(buttons,text='체크 명단 확인',command=show_checked).pack(side='left',padx=6)
        ttk.Button(buttons,text='취소',command=cancel).pack(side='right')
        all_button=ttk.Button(buttons,text='표시된 전체 전송',command=lambda:send(True));all_button.pack(side='right',padx=6)
        send_button=ttk.Button(buttons,text='체크 직원 전송',command=send);send_button.pack(side='right')
        win.protocol('WM_DELETE_WINDOW',cancel)

    def build_summary(self):
        top=ttk.Frame(self.summary);top.pack(fill='x')
        ttk.Label(top,text='직원별 급여 계산',style='Heading.TLabel').pack(side='left')
        ttk.Label(top,text='지급일  YYYY-MM-DD').pack(side='left',padx=(24,6))
        self.pay_date=tk.StringVar();ttk.Entry(top,textvariable=self.pay_date,width=14).pack(side='left')
        self.pay_date.trace_add('write',self.invalidate_calculation)
        ttk.Button(top,text='계산·검토',style='Primary.TButton',command=self.refresh_calculation).pack(side='left',padx=8)
        self.summary_status=tk.StringVar(value='지급일을 입력한 후 계산하세요.')
        ttk.Label(self.summary,textvariable=self.summary_status,style='Muted.TLabel').pack(anchor='w',pady=(8,12))
        components=ttk.Frame(self.summary);components.pack(fill='x',pady=(0,8))
        self.component_trees=[]
        for title in ('전체 지급 항목','전체 공제 항목'):
            section=ttk.LabelFrame(components,text=title,padding=4);section.pack(side='left',fill='both',expand=True,padx=(0,8))
            tree=ttk.Treeview(section,columns=('item','amount'),show='headings',height=5,style='Breakdown.Treeview')
            tree.heading('item',text='항목');tree.heading('amount',text='합계 (원)')
            tree.column('item',width=150,stretch=True);tree.column('amount',width=125,anchor='e',stretch=True)
            bar=ttk.Scrollbar(section,orient='vertical',command=tree.yview);tree.configure(yscrollcommand=bar.set)
            tree.pack(side='left',fill='both',expand=True);bar.pack(side='right',fill='y');self.component_trees.append(tree)
        box=ttk.Frame(self.summary)
        self.pay_tree=ttk.Treeview(box,columns=('name','gross','deduct','net','status'),show='headings')
        for c,t,w in [('name','성명',90),('gross','총지급액',110),('deduct','총공제액',110),('net','차인지급액',110),('status','검토 사항',330)]:
            self.pay_tree.heading(c,text=t);self.pay_tree.column(c,width=w,stretch=c=='status')
        bar=ttk.Scrollbar(box,orient='vertical',command=self.pay_tree.yview);self.pay_tree.configure(yscrollcommand=bar.set)
        self.pay_tree.pack(side='left',fill='both',expand=True);bar.pack(side='right',fill='y')
        actions=ttk.Frame(self.summary);actions.pack(side='bottom',fill='x',pady=(10,0))
        ttk.Button(actions,text='선택 직원 급여 수정',command=self.edit_pay).pack(side='left')
        ttk.Button(actions,text='검토 사항 상세',command=self.show_issues).pack(side='left',padx=8)
        ttk.Button(actions,text='급여대장 엑셀 저장',command=self.export_workbook).pack(side='right')
        box.pack(fill='both',expand=True)

    def show_issues(self):
        if not self.calculation:
            messagebox.showinfo('검토 사항','먼저 급여를 계산하세요.');return
        selected=self.pay_tree.selection()
        name=self.pay_tree.item(selected[0],'values')[0] if selected else None
        lines=['전체 검토 사항']
        lines.extend('• '+item for item in self.calculation['issues'])
        if not self.calculation['issues']:lines.append('없음')
        for e in self.calculation['employees']:
            if name and e['name']!=name:continue
            if not name and not e['issues'] and not e['warnings']:continue
            lines.append('\n'+e['name'])
            details=e['issues']+e['warnings']
            lines.extend('• '+item for item in details)
            if not details:lines.append('검토 사항 없음')
        win=tk.Toplevel(self);win.title('급여 검토 사항');win.geometry('720x500');win.transient(self)
        frame=ttk.Frame(win,padding=16);frame.pack(fill='both',expand=True)
        scroll=ttk.Scrollbar(frame,orient='vertical');scroll.pack(side='right',fill='y')
        text=tk.Text(frame,wrap='word',yscrollcommand=scroll.set,padx=12,pady=12)
        scroll.configure(command=text.yview);text.pack(fill='both',expand=True)
        text.insert('1.0','\n'.join(lines));text.configure(state='disabled')

    def export_workbook(self):
        try:
            result,paydate=self._ready_result()
            accounts={}
            for employee in result['employees']:
                name=employee['name'];accounts[name]=self.contacts.read(name).get('accounts',[])
                try:allocate(employee['net'],accounts[name])
                except ValueError as e:raise ValueError(f'{name}: {e}') from None
            path=filedialog.asksaveasfilename(title='급여대장 저장',defaultextension='.xlsx',
                initialfile=f'{self.store.period}_급여대장.xlsx',filetypes=[('Excel 통합 문서','*.xlsx')])
            if not path:return
            export_payroll(self.store.template_path(),path,result,accounts)
            self.status.set('급여대장을 저장했습니다. 실제 지급 전 결과 검증이 필요합니다.')
            messagebox.showinfo('저장 완료','급여대장을 저장했습니다. 실제 지급 전 결과를 검증하세요.')
        except Exception as e:self.diagnostics.record('payroll_export',e);messagebox.showerror('급여대장 저장 실패',str(e))

    def refresh_calculation(self):
        try:
            pay_date=date.fromisoformat(self.pay_date.get().strip())
            self.store.set_pref('paydate:'+self.store.period,pay_date.isoformat())
            result=calculate_month(self.store,pay_date);self.calculation=result;self.calculation_date=pay_date
            components=component_totals(result)
            priorities=(('기본급','시간외근무수당','정액급식비'),('국민연금','건강보험','장기요양보험','고용보험','소득세','지방소득세'))
            for tree,items,priority in zip(self.component_trees,components,priorities):
                tree.delete(*tree.get_children())
                order=[k for k in priority if k in items]+[k for k in items if k not in priority]
                for label in order:tree.insert('','end',values=(label,f'{items[label]:,}'))
            self.pay_tree.delete(*self.pay_tree.get_children())
            for employee in result['employees']:
                detail=' / '.join(employee['issues']) or (f"주의 {len(employee['attention'])}건" if employee['attention'] else '계산됨')
                self.pay_tree.insert('','end',values=(employee['name'],f"{employee['gross']:,}",f"{employee['deduct']:,}",f"{employee['net']:,}",detail))
            msg='검토 필요' if not result['ready'] else '계산 완료 · 결과 검증 필요'
            attention_count=sum(len(e['attention']) for e in result['employees'])
            if attention_count:msg+=f' · 시간외 주의 {attention_count}건'
            if result['issues']:msg+=' / '+' / '.join(result['issues'][:2])
            self.summary_status.set(f"{msg}   지급 {result['gross']:,}원 · 공제 {result['deduct']:,}원 · 차인 {result['net']:,}원")
        except ValueError as e:self.diagnostics.record('calculation',e);messagebox.showerror('급여 계산 확인',str(e))
        except Exception as e:self.diagnostics.record('calculation',e);messagebox.showerror('급여 계산 실패','급여 계산을 완료하지 못했습니다. 진단 파일을 저장해 확인하세요.')

    def edit_pay(self):
        selected=self.pay_tree.selection()
        if not selected:return
        name=self.pay_tree.item(selected[0],'values')[0]
        cfg=self.store.get_pref('payedit:'+self.store.period+':'+name,{})
        win=tk.Toplevel(self);win.title('급여 항목 수정');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=18);p.pack(fill='both',expand=True)
        ttk.Label(p,text=f'{name} · {self.store.period}',style='Heading.TLabel').grid(row=0,column=0,columnspan=4,sticky='w')
        ttk.Label(p,text='직접 수정할 항목만 원 단위로 입력합니다. 빈칸은 원래 계산값을 사용합니다.',style='Muted.TLabel').grid(row=1,column=0,columnspan=4,sticky='w',pady=(4,10))
        labels=[x for x,_ in PAY_FIELDS]+['비과세급식비','통상급식비','정액시간외금액','시간외근무수당']+[x for x,_ in INS_FIELDS]+['소득세','지방소득세']
        fields={}
        for i,label in enumerate(labels):
            r=2+i//2;c=(i%2)*2
            ttk.Label(p,text=label).grid(row=r,column=c,sticky='w',padx=(0,10),pady=4)
            fields[label]=tk.StringVar(value=str(cfg[label]) if label in cfg else '')
            ttk.Entry(p,textvariable=fields[label],width=16).grid(row=r,column=c+1,padx=(0,18),pady=4)
        def save():
            try:
                edits={k:int(v.get().strip().replace(',','')) for k,v in fields.items() if v.get().strip()}
                self.store.set_pref('payedit:'+self.store.period+':'+name,edits)
                win.destroy();self.refresh_calculation()
            except ValueError:messagebox.showerror('급여 항목 확인','금액은 정수 원 단위로 입력하세요.',parent=win)
        ttk.Button(p,text='저장',command=save).grid(row=2+(len(labels)+1)//2,column=3,sticky='e',pady=(14,0))

    def save_contact_template(self):
        path=filedialog.asksaveasfilename(title='수신자 등록 양식 저장',defaultextension='.xlsx',initialfile='급여명세서_수신자_등록_양식.xlsx',filetypes=[('Excel 통합 문서','*.xlsx')],parent=self)
        if not path:return
        try:
            if Path(path).resolve()==self.store.template_path().resolve():raise ValueError('급여 기본자료와 다른 파일로 저장하세요.')
            create_contact_template(path)
            messagebox.showinfo('양식 저장 완료','빈 수신자 등록 양식을 저장했습니다. 파일의 작성 안내를 참고해 입력한 뒤 수신자 엑셀 가져오기를 눌러 주세요.',parent=self)
        except Exception as e:messagebox.showerror('양식 저장 실패',str(e),parent=self)

    def import_contacts(self):
        path=filedialog.askopenfilename(title='수신자 엑셀 선택',filetypes=[('Excel 통합 문서','*.xlsx')])
        if not path:return
        try:
            count=self.contacts.import_excel(path);self.status.set(f'수신자 정보 {count}건을 저장했습니다.');self.refresh_contacts()
        except Exception as e:messagebox.showerror('수신자 자료 확인',str(e))

    def preview_accounts(self):
        try:
            result=self.contacts.import_template_accounts();self.refresh_contacts()
            text=(f"신규 등록 {result['created']}명 · 추가 계좌 등록 {result['merged']}명 · 기존 설정 유지 {result['unchanged']}명\n"
                  '분할 지급액은 기존 대장의 금액으로 등록되며, 선택 직원 지급 계좌에서 변경할 수 있습니다.')
            if result['issues']:
                details='\n'.join(f'{name}: {reason}' for name,reason in sorted(result['issues'].items()))
                text+='\n\n직접 확인이 필요한 직원\n'+details
                messagebox.showwarning('계좌 가져오기 완료',text,parent=self)
            else:messagebox.showinfo('계좌 가져오기 완료',text,parent=self)
            self.status.set('기존 급여대장의 계좌 가져오기를 완료했습니다.')
        except Exception as e:messagebox.showerror('계좌 가져오기 실패',str(e))

    def edit_contact(self):
        selected=self.contact_tree.selection()
        if not selected:return
        name=self.contact_tree.item(selected[0],'values')[0]
        try:current=self.contacts.read(name)
        except Exception as e:messagebox.showerror('수신자 정보 확인',str(e));return
        win=tk.Toplevel(self);win.title('수신자 정보 수정');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=20);p.pack()
        ttk.Label(p,text=name,style='Heading.TLabel').grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,12))
        email=tk.StringVar(value=current.get('email',''));birth=tk.StringVar()
        ttk.Label(p,text='이메일').grid(row=1,column=0,sticky='w',padx=(0,12),pady=6)
        ttk.Entry(p,textvariable=email,width=36).grid(row=1,column=1,sticky='w',pady=6)
        ttk.Label(p,text='생년월일 6자리').grid(row=2,column=0,sticky='w',padx=(0,12),pady=6)
        ttk.Entry(p,textvariable=birth,show='*',width=20).grid(row=2,column=1,sticky='w',pady=6)
        ttk.Label(p,text='생년월일을 변경하지 않으려면 비워 두세요.',style='Muted.TLabel').grid(row=3,column=0,columnspan=2,sticky='w')
        def save():
            try:
                self.contacts.save(name,email=email.get(),birth=birth.get() or None)
                win.destroy();self.refresh_contacts()
            except Exception as e:messagebox.showerror('입력 확인',str(e),parent=win)
        ttk.Button(p,text='저장',command=save).grid(row=4,column=1,sticky='e',pady=(14,0))

    def edit_accounts(self):
        selected=self.contact_tree.selection()
        if not selected:return
        name=self.contact_tree.item(selected[0],'values')[0]
        try:accounts=sorted(self.contacts.read(name).get('accounts',[]),key=lambda a:a.get('amount') is not None)
        except Exception as e:messagebox.showerror('계좌 확인',str(e));return
        if len(accounts)>3:
            messagebox.showerror('계좌 확인','현재 화면에서 표시할 수 있는 계좌 수를 초과했습니다.');return
        win=tk.Toplevel(self);win.title('지급 계좌');win.transient(self);win.grab_set()
        p=ttk.Frame(win,padding=20);p.pack()
        ttk.Label(p,text=f'{name} 지급 계좌',style='Heading.TLabel').grid(row=0,column=0,columnspan=4,sticky='w')
        ttk.Label(p,text='주계좌에 잔액을 지급하고, 추가 계좌에는 입력한 금액을 지급합니다.',style='Muted.TLabel').grid(row=1,column=0,columnspan=4,sticky='w',pady=(5,12))
        for c,title in enumerate(('구분','은행','계좌번호','분할 금액(원)')):ttk.Label(p,text=title).grid(row=2,column=c,sticky='w')
        fields=[]
        for i in range(3):
            a=accounts[i] if i<len(accounts) else {}
            bank=tk.StringVar(value=a.get('bank',''));number=tk.StringVar(value=a.get('number',''))
            amount=tk.StringVar(value=str(a['amount']) if a.get('amount') is not None else '')
            ttk.Label(p,text='주계좌' if i==0 else f'추가 {i}').grid(row=i+3,column=0,sticky='w',pady=5)
            ttk.Entry(p,textvariable=bank,width=14).grid(row=i+3,column=1,padx=4)
            ttk.Entry(p,textvariable=number,width=24).grid(row=i+3,column=2,padx=4)
            if i==0:ttk.Label(p,text='잔액').grid(row=i+3,column=3)
            else:ttk.Entry(p,textvariable=amount,width=15).grid(row=i+3,column=3,padx=4)
            fields.append((bank,number,amount))
        def save():
            try:
                out=[]
                for i,(bank,number,amount) in enumerate(fields):
                    b,n,v=bank.get().strip(),number.get().strip(),amount.get().strip()
                    if i and not any((b,n,v)):continue
                    out.append({'bank':b,'number':n,'amount':None if i==0 else int(v.replace(',',''))})
                self.contacts.save_accounts(name,out);win.destroy();self.refresh_contacts()
            except ValueError as e:messagebox.showerror('계좌 입력 확인',str(e),parent=win)
        ttk.Button(p,text='저장',command=save).grid(row=6,column=3,sticky='e',pady=(12,0))

    def refresh_contacts(self):
        self.contact_tree.delete(*self.contact_tree.get_children())
        for _,row in self.store.rows('payroll'):
            name=str(row[2]).strip()
            try:
                contact=self.contacts.read(name)
                accounts=contact.get('accounts') or []
                self.contact_tree.insert('','end',text='☐',values=(name,contact.get('email') or '미등록','등록됨' if contact.get('birth') else '미등록',f'{len(accounts)}개' if accounts else '미등록'))
            except Exception:
                self.contact_tree.insert('','end',text='☐',values=(name,'읽기 실패','읽기 실패','읽기 실패'))

    def edit_ratio(self):
        choice=self.staff_tree.selection()
        if not choice:return
        name=self.staff_tree.item(choice[0],'values')[0]
        win=tk.Toplevel(self);win.title('소득세 적용 비율');win.transient(self);win.grab_set()
        ttk.Label(win,text=f'{name} 직원의 소득세 적용 비율',padding=15).pack(anchor='w')
        val=tk.StringVar(value=str(self.store.get_pref('tax:'+name,100)))
        for ratio in ('80','100','120'):ttk.Radiobutton(win,text=ratio+'%',variable=val,value=ratio).pack(anchor='w',padx=18)
        def save():
            self.store.set_pref('tax:'+name,int(val.get()));win.destroy();self.refresh_staff()
        ttk.Button(win,text='저장',command=save).pack(pady=15)

    def refresh(self):
        self.period_label.configure(text=f'현재 급여월  {self.store.period}')
        self.header_period.configure(text=f'급여월  {self.store.period}')
        self.pay_date.set(self.store.get_pref('paydate:'+self.store.period,''))
        self.pay_tree.delete(*self.pay_tree.get_children())
        self.summary_status.set('지급일을 입력한 후 계산하세요.')
        sources={k:(n,d) for k,n,d in self.store.sources()}
        self.source_count.configure(text=f'등록한 자료  {sum(kind in sources for kind in LABELS)} / {len(LABELS)}')
        for kind,label in self.source_labels.items():
            label.configure(text=f'{sources[kind][0]} · {len(self.store.rows(kind))}건' if kind in sources else '등록되지 않음')
        self.refresh_staff();self.refresh_review();self.refresh_insurance();self.refresh_contacts()

    def refresh_insurance(self):
        self.ins_tree.delete(*self.ins_tree.get_children())
        payroll=self.store.rows('payroll');sources={kind:self.store.rows(kind) for kind in ('health','pension','employment')}
        matched=reconcile(payroll,sources)
        invalid=[]
        for kind,rows in sources.items():
            for rowno,row in rows:
                try:extract(kind,row)
                except (ValueError,IndexError,TypeError) as exc:invalid.append(f'{LABELS[kind]} {rowno}행: {exc}')
        for _,row in payroll:
            name=str(row[2]).strip();entry=matched[name];values=entry['금액'];numbers=[];missing=[]
            for key,index in [('건강보험',24),('장기요양보험',25),('국민연금',26),('고용보험',27)]:
                if key in values:numbers.append(f'{values[key]:,}')
                else:
                    old=row[index]
                    numbers.append(f'{old:,}' if isinstance(old,(int,float)) else '미입력')
                    missing.append(key)
            status=' / '.join(entry['상태']) if entry['상태'] else ('기존값 유지: '+', '.join(missing) if missing else '고지액 대조됨')
            self.ins_tree.insert('','end',values=(name,*numbers,status))
        if invalid:self.status.set(f'보험 고지 {len(invalid)}건에 오류가 있습니다. 첫 오류: {invalid[0]}')

    def refresh_staff(self):
        self.staff_tree.delete(*self.staff_tree.get_children())
        month=self.store.get_pref('pay_month',date.today().strftime('%Y-%m'))
        for _,row in self.store.rows('payroll'):
            name=str(row[2]);fixed=self.store.get_pref('fixed:'+month+':'+name,600)
            leave=self.store.get_pref('comp_leave:'+month+':'+name,0)
            self.staff_tree.insert('', 'end',values=(name,row[1] or '', '시간외 제외' if name in EXCLUDED else f'{fixed}분',f'{leave:,}분' if leave else '전환 안 함',str(self.store.get_pref('tax:'+name,100))+'%'))

    def refresh_review(self):
        self.tree.delete(*self.tree.get_children());self.groups,self.parse_errors=overtime_records(self.store)
        self.review_rows={};blocked_count=0;attention_count=0
        names=sorted({name for _,name in self.groups})
        self.review_employee_box['values']=('전체 직원',*names)
        if self.review_employee.get() not in ('전체 직원',*names):self.review_employee.set('전체 직원')
        for key,records in sorted(self.groups.items()):
            cfg=self.store.get_pref('day:'+key[0]+':'+key[1],{})
            times=review_record_times(records)
            d=date.fromisoformat(key[0]);special=d.weekday()>=5 or bool(holiday_name(d))
            label=key[0]+' ('+'월화수목금토일'[d.weekday()]+')'+(' · '+holiday_name(d) if holiday_name(d) else '')
            try:
                breaks=[(minute(a),minute(b,end=True)) for a,b in cfg.get('breaks',[])] if cfg.get('breaks') else None
                result=calculate_day(records,holiday=override_from_config(cfg),breaks=breaks,include_zero=cfg.get('include_zero',False),deduction_override=cfg.get('deduction_override'),buckets_override=cfg.get('buckets_override'))
                unknown=[w for w in result['warnings'] if warning_level(w)=='미분류']
                caution=[w for w in result['warnings'] if warning_level(w)=='주의']
                info=[w for w in result['warnings'] if warning_level(w)=='안내']
                category='차단' if result['blocked'] or unknown else ('주의' if caution else ('안내' if info else '정상'))
                details=result['blocked'] or unknown or caution or info
                state=category+(' · 확인 완료' if caution and cfg.get('reviewed',False) and category=='주의' else '')+(' · '+' / '.join(details) if details else '')
                if key[1] in EXCLUDED:category='안내';state='수당 지급 제외'
                t=' · '.join(f'{premium_label(x)} {n}분' for x,n in sorted(result['buckets'].items())) or '—'
                accepted='미확정' if result['blocked'] else f"{sum(result['buckets'].values())}분"
                values=(label,key[1],*times,f"{result['gross']}분",f"{result['break']}분",accepted,t,state)
            except Exception as e:category='차단';values=(label,key[1],*times,'—','—','미확정','—',f'차단: {e}')
            iid=key[0]+'|'+key[1];tags=('holiday',) if special else ()
            self.review_rows[iid]=(values,tags)
            blocked_count+=int(category=='차단');attention_count+=int(category=='주의')
            if self.review_employee.get() not in ('전체 직원',key[1]):continue
            if self.review_filter.get() in ('차단','주의') and self.review_filter.get()!=category:continue
            if self.review_filter.get()=='안내·정상' and category not in ('안내','정상'):continue
            self.tree.insert('', 'end',iid=iid,text='☐',values=values,tags=tags)
            widen_review_times(self.tree,values,2)
        self.review_count.set(f'전체 {len(self.groups)}건 · 차단 {blocked_count}건 · 주의 {attention_count}건 · 표시 {len(self.tree.get_children())}건')
        if self.parse_errors:self.status.set(f'시간외 자료 {len(self.parse_errors)}건을 읽지 못했습니다. 원본을 확인하세요. 첫 오류: {self.parse_errors[0]}')

    def confirm_checked_days(self):
        self._confirm_review_days(checked_rows(self.tree),'체크한 근무일')

    def confirm_checked_employees(self):
        selected=checked_rows(self.tree)
        if not selected:
            messagebox.showinfo('체크 확인','직원의 근무일을 체크해 주세요.',parent=self);return
        names={row.split('|',1)[1] for row in selected}
        rows=[iid for iid in self.review_rows if iid.split('|',1)[1] in names]
        self._confirm_review_days(rows,'체크한 직원의 모든 근무일 (현재 화면에 없는 날짜 포함)')

    def confirm_visible_days(self):
        self._confirm_review_days(list(self.tree.get_children()),'현재 표시된 근무일')

    def _confirm_review_days(self, rows, scope):
        if not rows:
            messagebox.showinfo('체크 확인','확인할 근무일이 없습니다.',parent=self);return
        pending=[];blocked=0
        for iid in rows:
            status=self.review_rows[iid][0][-1]
            if status.startswith('차단'):blocked+=1;continue
            if not status.startswith('주의'):continue
            day,name=iid.split('|',1)
            if not self.store.get_pref(f'day:{day}:{name}',{}).get('reviewed',False):pending.append((day,name))
        if not pending:
            messagebox.showinfo('확인할 주의 없음',f'미확인 주의 근무일이 없습니다. 차단 {blocked}건은 별도 수정이 필요합니다.',parent=self);return
        lines='\n'.join(f'{day} · {name}' for day,name in pending[:20])
        if len(pending)>20:lines+=f'\n외 {len(pending)-20}건'
        prompt=f'{scope} 중 미확인 주의 {len(pending)}건을 확인 처리합니다.\n차단 {blocked}건은 처리하지 않습니다.\n\n{lines}\n\n각 기록의 내용을 검토하셨습니까?'
        if not messagebox.askyesno('시간외 일괄 확인',prompt,parent=self):return
        self.store.confirm_overtime_days(pending)
        self.refresh_review()
        messagebox.showinfo('확인 완료',f'{len(pending)}건의 주의사항을 확인 처리했습니다. 급여 계산을 다시 실행해 주세요.',parent=self)

    def employee_review(self):
        selection=self.tree.selection()
        if not selection:
            messagebox.showinfo('직원 선택','목록에서 직원의 근무일을 먼저 선택하세요.',parent=self);return
        name=selection[0].split('|',1)[1]
        win=tk.Toplevel(self);win.title(name+' · 시간외 전체 검토')
        win.geometry(f'{min(1050,win.winfo_screenwidth()-40)}x{min(700,win.winfo_screenheight()-100)}');win.transient(self)
        panel=ttk.Frame(win,padding=18);panel.pack(fill='both',expand=True)
        ttk.Label(panel,text=name+' · 시간외 전체 검토',style='Heading.TLabel').pack(anchor='w')
        summary=tk.StringVar();note=tk.StringVar()
        ttk.Label(panel,textvariable=summary,wraplength=950,justify='left').pack(anchor='w',pady=(12,4))
        ttk.Label(panel,textvariable=note,style='Muted.TLabel',wraplength=950).pack(anchor='w',pady=(0,10))
        box=ttk.Frame(panel);box.pack(fill='both',expand=True)
        columns=('day','amount','start','end','clock_in','clock_out','gross','break','accepted','time','state')
        tree=ttk.Treeview(box,columns=columns,show='headings',selectmode='browse')
        for c,t,w in [('day','근무일',170),('amount','해당일 수당 추정',130),('start','신청 시작',120),('end','신청 종료',120),('clock_in','출근',120),('clock_out','퇴근',120),('gross','인정 전',80),('break','자동 공제',85),('accepted','인정시간',85),('time','가산율별 인정시간',190),('state','검토 상태',260)]:
            align='w' if c=='state' else 'center'
            tree.heading(c,text=t,anchor=align);tree.column(c,width=w,stretch=False,anchor=align)
        tree.tag_configure('holiday',foreground='#b42318')
        bar=ttk.Scrollbar(box,orient='vertical',command=tree.yview)
        horizontal=ttk.Scrollbar(box,orient='horizontal',command=tree.xview)
        tree.configure(yscrollcommand=bar.set,xscrollcommand=horizontal.set)
        horizontal.pack(side='bottom',fill='x');bar.pack(side='right',fill='y');tree.pack(side='left',fill='both',expand=True)
        reverse=[False]
        def populate():
            tree.delete(*tree.get_children())
            day_amounts={};excluded=name in EXCLUDED
            try:
                try: paydate=date.fromisoformat(self.pay_date.get().strip())
                except ValueError: paydate=date.fromisoformat(self.store.period+'-01')
                result=calculate_month(self.store,paydate)
                matches=[e for e in result['employees'] if e['name']==name]
                if len(matches)!=1:raise ValueError('급여 기본값에서 직원을 유일하게 찾을 수 없습니다.')
                e=matches[0];value=e['ordinary'];minutes=sum(e['buckets'].values())
                invalid_rate=any(any(field in issue for field in ('기본급','정액급식비','통상급식비','직급보조비','특정업무수행경비')) for issue in e['issues'])
                rate=f"{value['per_minute']:,.2f}원" if 'per_minute' in value and not invalid_rate else ('수당 제외' if excluded else '확인 필요')
                if 'per_minute' in value and not invalid_rate:
                    day_amounts={day:overtime_actual_estimate(value['per_minute'],details['buckets']) for day,details in e['days']}
                label='월 시간외수당 (미확정)' if result['issues'] or e['issues'] else '월 시간외수당'
                conversion=f"\n보상휴가 {value['leave_minutes']:,}분 전환 · 수당 {value['leave_deduction']:,}원 차감" if value.get('leave_minutes') else ''
                summary.set(f"분당 통상임금 {rate}   ·   실적 인정 {minutes:,}분   ·   정액 {e['fixed_minutes']:,}분\n정액분 {value['fixed']:,}원   +   실적분 {value['actual']:,}원   =   {label} {e['earnings']['시간외근무수당']:,}원"+conversion)
                issues=result['issues']+e['issues']
                explanation='일별 추정액은 정액분을 제외하고 일별로 절사하며 보상휴가 차감은 반영하지 않습니다. 월 실적분은 합산 후 절사하고 직접 수정도 가능해 차이가 날 수 있습니다.'
                if issues:note.set('산출 차단 · 확인 필요: '+' / '.join(issues)+'\n'+explanation)
                elif e['attention']:note.set(f"주의 {len(e['attention'])}건 · 급여대장에 표시됩니다.\n"+explanation)
                else:note.set(explanation)
            except (ValueError,KeyError,TypeError) as exc:
                summary.set('수당 계산을 표시할 수 없습니다.');note.set(str(exc))
            for iid,(values,tags) in self.review_rows.items():
                day,employee=iid.split('|',1)
                if employee!=name:continue
                amount='수당 제외' if excluded else (f'{day_amounts[day]:,}원' if day in day_amounts else '미확정')
                row=(values[0],amount,*values[2:]);tree.insert('', 'end',iid=iid,values=row,tags=tags)
                widen_review_times(tree,row,2)
        def sort_days():
            reverse[0]=not reverse[0]
            for index,iid in enumerate(sorted(tree.get_children(),reverse=reverse[0])):tree.move(iid,'',index)
        tree.heading('day',text='근무일 ↕',command=sort_days)
        def open_day(event=None):
            chosen=tree.selection()
            if not chosen:return
            key=tuple(chosen[0].split('|',1));dialog=self.edit_day(key)
            if dialog:self.wait_window(dialog)
            populate()
        tree.bind('<Double-1>',open_day)
        actions=ttk.Frame(panel);actions.pack(fill='x',pady=(10,0))
        ttk.Button(actions,text='보상휴가 전환',command=lambda:self.edit_comp_leave(name,populate)).pack(side='left')
        ttk.Button(actions,text='선택한 근무일 검토',command=open_day).pack(side='right')
        populate()

    def edit_day(self, key=None):
        if key is None:
            selection=self.tree.selection()
            if not selection:return
            key=tuple(selection[0].split('|',1))
        day,name=key;records=self.groups[key]
        cfg=self.store.get_pref('day:'+day+':'+name,{})
        win=tk.Toplevel(self);win.title('근무일 검토')
        win.geometry(f'{min(850,win.winfo_screenwidth()-40)}x{min(720,win.winfo_screenheight()-100)}');win.transient(self);win.grab_set()
        shell=ttk.Frame(win);shell.pack(fill='both',expand=True)
        canvas=tk.Canvas(shell,highlightthickness=0,background=SURFACE)
        bar=ttk.Scrollbar(shell,orient='vertical',command=canvas.yview);canvas.configure(yscrollcommand=bar.set)
        canvas.pack(side='left',fill='both',expand=True);bar.pack(side='right',fill='y')
        p=ttk.Frame(canvas,padding=20);window=canvas.create_window((0,0),window=p,anchor='nw')
        p.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda e:canvas.itemconfigure(window,width=e.width))
        ttk.Label(p,text=f'{day}  {name}',style='Heading.TLabel').pack(anchor='w')
        for r in records:
            def fmt(x):return '누락' if x is None else ('익일 ' if x>=1440 else '')+f'{(x%1440)//60:02}:{x%60:02}'
            line=ttk.Frame(p);line.pack(fill='x',pady=2)
            ttk.Label(line,text=f'No.{r.number}  {r.kind}  신청 {fmt(r.start)}–{fmt(r.end)}  출퇴근 {fmt(r.clock_in)}–{fmt(r.clock_out)}  원본 인정 {r.raw_accepted}분').pack(side='left')
            ttk.Button(line,text='기록 수정',command=lambda item=r:self.edit_record(win,item)).pack(side='right')
        override=cfg.get('holiday_override','holiday' if cfg.get('holiday') else 'auto')
        is_holiday=tk.StringVar(value=override);include_zero=tk.BooleanVar(value=cfg.get('include_zero',False))
        reviewed=tk.BooleanVar(value=cfg.get('reviewed',False))
        dayname=holiday_name(date.fromisoformat(day))
        ttk.Label(p,text='근무일 분류'+(f' · {dayname}' if dayname else '')).pack(anchor='w',pady=(10,0))
        choices=ttk.Frame(p);choices.pack(anchor='w')
        for label,value in [('자동','auto'),('휴일','holiday'),('평일','workday')]:ttk.Radiobutton(choices,text=label,variable=is_holiday,value=value).pack(side='left',padx=(0,10))
        ttk.Checkbutton(p,text='원본 인정 0분 기록도 계산에 포함',variable=include_zero).pack(anchor='w')
        ttk.Checkbutton(p,text='이 날짜의 경고와 기록을 확인했습니다',variable=reviewed).pack(anchor='w')
        ttk.Label(p,text='휴게 자동 공제와 예외 수정',style='Heading.TLabel').pack(anchor='w',pady=(18,4))
        ttk.Label(p,text='평일은 처음 1시간을 공제하며 첫 추가 30분은 공제하지 않습니다. 휴일은 인정 대상 4시간마다 30분을 공제합니다. 아래는 예외를 직접 수정할 때만 입력하세요.',style='Muted.TLabel',wraplength=700).pack(anchor='w')
        if not cfg.get('breaks'):
            preview=calculate_day(records,holiday=override_from_config(cfg),include_zero=cfg.get('include_zero',False),deduction_override=cfg.get('deduction_override'),buckets_override=cfg.get('buckets_override'))
            def display_minute(value):
                return ('익일 ' if value>=1440 else '')+f'{(value%1440)//60:02}:{value%60:02}'
            spans=preview.get('break_intervals',[])
            label=', '.join(f'{display_minute(a)}–{display_minute(b)}' for a,b in spans) if spans else '없음 또는 직접 확인 필요'
            ttk.Label(p,text='행정상 자동 공제 구간: '+label,style='Muted.TLabel',wraplength=700).pack(anchor='w')
        entries=[]
        for i in range(8):
            row=ttk.Frame(p);row.pack(anchor='w',pady=3)
            a=tk.StringVar(value=(cfg.get('breaks',[])[i][0] if i<len(cfg.get('breaks',[])) else ''))
            b=tk.StringVar(value=(cfg.get('breaks',[])[i][1] if i<len(cfg.get('breaks',[])) else ''))
            ttk.Entry(row,textvariable=a,width=10).pack(side='left');ttk.Label(row,text='  ~  ').pack(side='left');ttk.Entry(row,textvariable=b,width=10).pack(side='left');entries.append((a,b))
        overrides=ttk.Frame(p);overrides.pack(anchor='w',pady=(10,0))
        ttk.Label(overrides,text='공제분 직접 수정').grid(row=0,column=0,sticky='w',padx=(0,8))
        deduct=tk.StringVar(value=str(cfg['deduction_override']) if cfg.get('deduction_override') is not None else '')
        ttk.Entry(overrides,textvariable=deduct,width=8).grid(row=0,column=1,sticky='w')
        ttk.Label(overrides,text='인정분 직접 수정 (비우면 자동 · 가산율은 기본 100%에 더하는 비율)').grid(row=1,column=0,columnspan=8,sticky='w',pady=(8,2))
        manual_values={}
        for i,rate in enumerate((100,150,200,250)):
            old=cfg.get('buckets_override') or {}
            manual_values[rate]=tk.StringVar(value=str(old[str(rate)]) if str(rate) in old else '')
            ttk.Label(overrides,text=premium_label(rate)).grid(row=2,column=i*2,sticky='w')
            ttk.Entry(overrides,textvariable=manual_values[rate],width=7).grid(row=2,column=i*2+1,padx=(3,10))
        def save():
            try:
                rests=[]
                for a,b in entries:
                    if not a.get().strip() and not b.get().strip():continue
                    minute(a.get());minute(b.get(),end=True);rests.append([a.get().strip(),b.get().strip()])
                value=deduct.get().strip();deduction=int(value) if value else None
                if deduction is not None and deduction<0:raise ValueError('공제분은 0 이상의 정수여야 합니다.')
                manual={str(rate):int(var.get().strip() or '0') for rate,var in manual_values.items()} if any(v.get().strip() for v in manual_values.values()) else None
                if manual and any(v<0 for v in manual.values()):raise ValueError('인정분은 0 이상의 정수여야 합니다.')
                self.store.set_pref('day:'+day+':'+name,{'holiday_override':is_holiday.get(),'include_zero':include_zero.get(),'breaks':rests,'reviewed':reviewed.get(),'deduction_override':deduction,'buckets_override':manual})
                win.destroy();self.refresh_review()
            except ValueError as e:messagebox.showerror('입력 확인',str(e),parent=win)
        ttk.Button(p,text='검토 내용 저장',command=save).pack(anchor='e',pady=(15,0))
        return win

    def edit_record(self, parent, record):
        win=tk.Toplevel(parent);win.title(f'기록 수정 · No.{record.number}');win.transient(parent);win.grab_set()
        p=ttk.Frame(win,padding=20);p.pack(fill='both',expand=True)
        ttk.Label(p,text='신청과 출퇴근 기록 수정',style='Heading.TLabel').grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,12))
        recordkey=f'record:{record.day.isoformat()}:{record.name}:{record.number}'
        saved=self.store.get_pref(recordkey,{})
        def fmt(n):return '' if n is None else f'{(n%1440)//60:02}:{n%60:02}'
        values={'kind':tk.StringVar(value=record.kind),'start':tk.StringVar(value=fmt(record.start)),
                'end':tk.StringVar(value=fmt(record.end)),'clock_in':tk.StringVar(value=fmt(record.clock_in)),
                'clock_out':tk.StringVar(value=fmt(record.clock_out))}
        labels=[('kind','근무구분'),('start','신청 시작'),('end','신청 종료'),('clock_in','출근시간'),('clock_out','퇴근시간')]
        for i,(k,label) in enumerate(labels,1):
            ttk.Label(p,text=label).grid(row=i,column=0,sticky='w',pady=5,padx=(0,20))
            if k=='kind':widget=ttk.Combobox(p,textvariable=values[k],values=('연장근무','휴일근무','새벽근무','제외'),state='readonly',width=18)
            else:widget=ttk.Entry(p,textvariable=values[k],width=20)
            widget.grid(row=i,column=1,sticky='w',pady=5)
        day_labels={'auto':'자동','same':'신청일','next':'다음 날'}
        in_day=tk.StringVar(value=day_labels.get(saved.get('in_day'),'자동'))
        out_day=tk.StringVar(value=day_labels.get(saved.get('out_day'),'자동'))
        for i,(label,var) in enumerate((('출근 날짜',in_day),('퇴근 날짜',out_day)),6):
            ttk.Label(p,text=label).grid(row=i,column=0,sticky='w',pady=5,padx=(0,20))
            ttk.Combobox(p,textvariable=var,values=('자동','신청일','다음 날'),state='readonly',width=18).grid(row=i,column=1,sticky='w',pady=5)
        can_toggle=record.raw_accepted==0 or bool(saved.get('include_zero'))
        include=tk.BooleanVar(value=bool(saved.get('include_zero')) if can_toggle else True)
        include_box=ttk.Checkbutton(p,text='이 기록을 시간외수당 계산에 포함',variable=include)
        include_box.grid(row=8,column=0,columnspan=2,sticky='w',pady=(10,0))
        if not can_toggle:include_box.state(['disabled'])
        ttk.Label(p,text='원본 인정 0분 기록에서만 선택합니다. 지급 제외는 근무구분에서 지정합니다.',style='Muted.TLabel',wraplength=400).grid(row=9,column=0,columnspan=2,sticky='w',pady=(0,8))
        def save():
            try:
                data={k:v.get().strip() for k,v in values.items()}
                days={'자동':'auto','신청일':'same','다음 날':'next'}
                data['in_day']=days[in_day.get()];data['out_day']=days[out_day.get()]
                choice={'same':False,'next':True}
                parse_times(data['start'],data['end'],data['clock_in'],data['clock_out'],in_next=choice.get(data['in_day']),out_next=choice.get(data['out_day']))
                data['include_zero']=include.get() if can_toggle else False
                self.store.set_pref(recordkey,data)
                daykey=f'day:{record.day.isoformat()}:{record.name}'
                daycfg=self.store.get_pref(daykey,{})
                daycfg['reviewed']=False;self.store.set_pref(daykey,daycfg)
                win.destroy();parent.destroy();self.refresh_review()
            except ValueError as e:messagebox.showerror('입력 확인',str(e),parent=win)
        ttk.Button(p,text='저장',command=save).grid(row=10,column=1,sticky='e',pady=(10,0))


def main():App().mainloop()
if __name__ == '__main__':main()
