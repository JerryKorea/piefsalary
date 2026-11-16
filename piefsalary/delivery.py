"""확정된 급여의 개인 명세서 생성 및 Gmail 전송 기능."""
from datetime import date
from email.message import EmailMessage
from pathlib import Path
from tempfile import TemporaryDirectory
import hashlib
import base64
import json
import re
import smtplib
import ssl
import fitz
from .contacts import WindowsProtector,validate_email,birth_six
from .payslip import Payslip,OvertimeDetail
from .payslip_pdf import create_payslip_pdf


class GmailSettings:
    def __init__(self,store,protector=None):
        self.store=store;self.protector=protector or WindowsProtector()
        store.db.execute('CREATE TABLE IF NOT EXISTS protected_settings (key TEXT PRIMARY KEY, secret BLOB NOT NULL)')
        store.db.execute('CREATE TABLE IF NOT EXISTS delivery_log (period TEXT NOT NULL, name TEXT NOT NULL, recipient TEXT NOT NULL, pdf_hash TEXT NOT NULL, sent_at TEXT NOT NULL, PRIMARY KEY(period,name))')
        store.db.execute('CREATE TABLE IF NOT EXISTS delivery_history (period TEXT NOT NULL, name TEXT NOT NULL, recipient TEXT NOT NULL, pdf_hash TEXT NOT NULL, event TEXT NOT NULL, occurred_at TEXT NOT NULL)')
        store.db.commit()
    def save(self,sender,password):
        sender=validate_email(sender);password=re.sub(r'\s+','',password)
        if not re.fullmatch(r'[A-Za-z0-9]{16}',password):raise ValueError('Gmail 앱 비밀번호 16자리를 확인하세요.')
        data=json.dumps({'sender':sender,'password':password}).encode()
        protected=self.protector.protect(data)
        with self.store.db:self.store.db.execute('INSERT OR REPLACE INTO protected_settings VALUES (?,?)',('gmail',protected))
    def read(self):
        row=self.store.db.execute('SELECT secret FROM protected_settings WHERE key=?',('gmail',)).fetchone()
        if not row:raise ValueError('Gmail 발송 계정을 등록하세요.')
        return json.loads(self.protector.unprotect(row[0]).decode())
    def already_sent(self,period,name):
        return bool(self.store.db.execute('SELECT 1 FROM delivery_log WHERE period=? AND name=?',(period,name)).fetchone())
    def record_sent(self,period,name,recipient,pdf_hash):
        from datetime import datetime
        secured='dpapi:'+base64.b64encode(self.protector.protect(recipient.encode('utf-8'))).decode('ascii')
        now=datetime.now().isoformat(timespec='seconds')
        with self.store.db:
            self.store.db.execute('INSERT INTO delivery_log VALUES (?,?,?,?,?)',(period,name,secured,pdf_hash,now))
            self.store.db.execute('INSERT INTO delivery_history VALUES (?,?,?,?,?,?)',(period,name,secured,pdf_hash,'sent',now))
    def record_test_sent(self,period,name,recipient,pdf_hash):
        from datetime import datetime
        secured='dpapi:'+base64.b64encode(self.protector.protect(recipient.encode('utf-8'))).decode('ascii')
        now=datetime.now().isoformat(timespec='seconds')
        with self.store.db:
            self.store.db.execute('INSERT INTO delivery_history VALUES (?,?,?,?,?,?)',(period,name,secured,pdf_hash,'test_sent',now))
    def sent_list(self,period):
        rows=self.store.db.execute('SELECT name,recipient,pdf_hash,sent_at FROM delivery_log WHERE period=? ORDER BY name',(period,)).fetchall()
        out=[]
        for name,recipient,pdf_hash,sent_at in rows:
            try:address=self.protector.unprotect(base64.b64decode(recipient[6:])).decode() if recipient.startswith('dpapi:') else '확인 불가'
            except Exception:address='확인 불가'
            out.append((name,address,pdf_hash,sent_at))
        return out
    def history_list(self,period):
        rows=self.store.db.execute('SELECT name,recipient,event,occurred_at FROM delivery_history WHERE period=? ORDER BY rowid DESC',(period,)).fetchall()
        out=[]
        for name,recipient,event,occurred in rows:
            try:address=self.protector.unprotect(base64.b64decode(recipient[6:])).decode() if recipient.startswith('dpapi:') else '확인 불가'
            except Exception:address='확인 불가'
            out.append((name,address,event,occurred))
        return out
    def allow_resend(self,period,name):
        from datetime import datetime
        with self.store.db:
            row=self.store.db.execute('SELECT recipient,pdf_hash FROM delivery_log WHERE period=? AND name=?',(period,name)).fetchone()
            if not row:raise ValueError('발송 기록을 찾을 수 없습니다.')
            self.store.db.execute('INSERT INTO delivery_history VALUES (?,?,?,?,?,?)',(period,name,row[0],row[1],'resend_enabled',datetime.now().isoformat(timespec='seconds')))
            self.store.db.execute('DELETE FROM delivery_log WHERE period=? AND name=?',(period,name))


def _duration(n):
    return f'{n//60}시간 {n%60}분'


def make_payslip(result,employee,pay_date,birth,destination):
    if not result.get('ready') or employee not in result['employees'] or employee['issues']:
        raise ValueError('급여 검토가 완료된 직원만 명세서를 생성할 수 있습니다.')
    if any(not item.get('reviewed') for item in employee.get('attention',[])):
        raise ValueError('이 직원의 시간외 주의사항을 확인한 후 명세서를 생성하세요.')
    password=birth_six(birth)
    detail=[]
    for rate,minutes in sorted(employee['buckets'].items()):
        if minutes:detail.append(OvertimeDetail(f'{rate/100:g}배 적용',minutes,f'통상분단가 × {rate/100:g}'))
    slip=Payslip(employee['name'],pay_date,result['period'].replace('-','년 ')+'월',employee['earnings'],employee['deductions'],tuple(detail))
    def daily(is_holiday):
        days=[d for _,d in employee['days'] if d.get('is_holiday')==is_holiday and sum(d['buckets'].values())]
        return f"{len(days)}일 / {_duration(sum(sum(d['buckets'].values()) for d in days))}"
    total=sum(employee['buckets'].values())
    overtime=(f"정액 {employee['ordinary']['fixed']:,}원 + 실적 {employee['ordinary']['actual']:,}원"
              if employee['earnings'].get('시간외근무수당',0) else '')
    ordinary=employee['ordinary'];leave=ordinary.get('leave_minutes',0)
    note=f"보상휴가 전환 {leave:,}분 · 수당 차감 {ordinary['leave_deduction']:,}원" if leave else ''
    return create_payslip_pdf(slip,destination,password,department=employee['department'],weekday=daily(False),holiday=daily(True),accepted=_duration(total),overtime_calculation=overtime,note=note)


def send_one(settings,period,name,recipient,birth,pdf_path,*,smtp_factory=None,test=False):
    """단일 수신자에게만 전송. 실패 후 자동 재시도하지 않는다."""
    recipient=validate_email(recipient);password=birth_six(birth)
    if not test and settings.already_sent(period,name):raise ValueError('이 직원의 급여명세서는 이미 발송 기록이 있습니다.')
    if not re.fullmatch(r'\d{4}-\d{2}',period):raise ValueError('급여월 형식을 확인하세요.')
    path=Path(pdf_path)
    with fitz.open(path) as pdf:
        if not pdf.needs_pass or not pdf.authenticate(password):raise ValueError('명세서 PDF 암호를 확인하세요.')
        if len(pdf)!=1:raise ValueError('명세서가 한 페이지가 아닙니다.')
        # Normalize whitespace because PDF text extraction may use NBSP.
        if re.sub(r'\s+','',name) not in re.sub(r'\s+','',pdf[0].get_text()):
            raise ValueError('명세서의 직원 이름이 수신자와 일치하지 않습니다.')
    data=path.read_bytes();digest=hashlib.sha256(data).hexdigest()
    cfg=settings.read();sender=validate_email(cfg['sender'])
    message=EmailMessage();message['From']=sender;message['To']=recipient
    message['Subject']=f'{"[테스트] " if test else ""}{period} 급여명세서'
    message.set_content(f'{name}님, 안녕하세요.\n\n{period} 급여명세서{" 테스트 발송입니다." if test else "를 첨부합니다."}\n')
    message.add_attachment(data,maintype='application',subtype='pdf',filename=f'급여명세서_{period}.pdf')
    factory=smtp_factory or smtplib.SMTP_SSL
    with factory('smtp.gmail.com',465,timeout=30,context=ssl.create_default_context()) as smtp:
        smtp.login(sender,cfg['password'])
        refused=smtp.send_message(message,from_addr=sender,to_addrs=[recipient])
        if refused:raise RuntimeError('메일 서버가 수신자를 거부했습니다.')
    if test:settings.record_test_sent(period,name,recipient,digest)
    else:settings.record_sent(period,name,recipient,digest)
    return digest
