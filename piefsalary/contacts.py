"""명세서 수신자 정보 입력과 Windows 사용자 단위 암호화."""
import ctypes
import json
import os
import re
from collections import Counter
from datetime import date, datetime
from openpyxl import load_workbook
from .transfers import validate_accounts
from .account_import import parse_account_rows


def validate_email(value):
    value=str(value or '').strip()
    if len(value)>254 or not re.fullmatch(r'[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+',value):
        raise ValueError('이메일 주소를 확인하세요.')
    return value


def birth_six(value):
    if isinstance(value,(date,datetime)):return value.strftime('%y%m%d')
    if isinstance(value,float) and value.is_integer():value=int(value)
    if isinstance(value,int):
        if value<0:raise ValueError('생년월일을 확인하세요.')
        s=str(value).zfill(6)
    else:s=str(value or '').strip().replace('-','').replace('.','').replace('/','')
    if len(s)==8 and s.isdigit():
        try:return datetime.strptime(s,'%Y%m%d').strftime('%y%m%d')
        except ValueError:raise ValueError('생년월일이 유효한 날짜가 아닙니다.') from None
    if not re.fullmatch(r'\d{6}',s):raise ValueError('생년월일은 6자리 또는 8자리여야 합니다.')
    try:datetime.strptime(s,'%y%m%d')
    except ValueError:raise ValueError('생년월일이 유효한 날짜가 아닙니다.') from None
    return s


class WindowsProtector:
    """Windows DPAPI; 다른 시스템에는 평문 대체 경로를 제공하지 않는다."""
    def _crypt(self,payload,encrypt):
        if os.name!='nt':raise RuntimeError('Windows에서만 수신자 정보를 저장할 수 있습니다.')
        from ctypes import wintypes
        class Blob(ctypes.Structure):
            _fields_=[('cbData',wintypes.DWORD),('pbData',ctypes.POINTER(ctypes.c_ubyte))]
        data=ctypes.create_string_buffer(payload,len(payload))
        inp=Blob(len(payload),ctypes.cast(data,ctypes.POINTER(ctypes.c_ubyte)))
        out=Blob();crypt=ctypes.WinDLL('crypt32',use_last_error=True);kernel=ctypes.WinDLL('kernel32',use_last_error=True)
        kernel.LocalFree.argtypes=[ctypes.c_void_p];kernel.LocalFree.restype=ctypes.c_void_p
        if encrypt:
            fn=crypt.CryptProtectData
            fn.argtypes=[ctypes.POINTER(Blob),wintypes.LPCWSTR,ctypes.c_void_p,ctypes.c_void_p,ctypes.c_void_p,wintypes.DWORD,ctypes.POINTER(Blob)]
            ok=fn(ctypes.byref(inp),None,None,None,None,1,ctypes.byref(out))
        else:
            fn=crypt.CryptUnprotectData
            fn.argtypes=[ctypes.POINTER(Blob),ctypes.c_void_p,ctypes.c_void_p,ctypes.c_void_p,ctypes.c_void_p,wintypes.DWORD,ctypes.POINTER(Blob)]
            ok=fn(ctypes.byref(inp),None,None,None,None,1,ctypes.byref(out))
        if not ok:raise ctypes.WinError(ctypes.get_last_error())
        try:return ctypes.string_at(out.pbData,out.cbData)
        finally:kernel.LocalFree(out.pbData)
    def protect(self,data):return self._crypt(data,True)
    def unprotect(self,data):return self._crypt(data,False)


class ContactBook:
    def __init__(self,store,protector=None):
        self.store=store;self.protector=protector or WindowsProtector()
        store.db.execute('CREATE TABLE IF NOT EXISTS contacts (name TEXT PRIMARY KEY, secret BLOB NOT NULL)')
        store.db.commit()
    def read(self,name):
        row=self.store.db.execute('SELECT secret FROM contacts WHERE name=?',(name,)).fetchone()
        return json.loads(self.protector.unprotect(row[0]).decode('utf-8')) if row else {}
    def save(self,name,*,email=None,birth=None):
        name=str(name).strip()
        if not name:raise ValueError('성명이 필요합니다.')
        contact=self.read(name)
        if email is not None:contact['email']=validate_email(email) if email else ''
        if birth is not None:contact['birth']=birth_six(birth) if birth else ''
        secret=self.protector.protect(json.dumps(contact,ensure_ascii=False).encode('utf-8'))
        with self.store.db:self.store.db.execute('INSERT OR REPLACE INTO contacts VALUES (?,?)',(name,secret))

    def save_accounts(self,name,accounts):
        name=str(name).strip()
        if not name:raise ValueError('성명이 필요합니다.')
        contact=self.read(name);contact['accounts']=validate_accounts(accounts)
        secret=self.protector.protect(json.dumps(contact,ensure_ascii=False).encode('utf-8'))
        with self.store.db:self.store.db.execute('INSERT OR REPLACE INTO contacts VALUES (?,?)',(name,secret))

    def import_template_accounts(self):
        """기존 계좌를 보존하면서 식별 가능한 대장 계좌와 분할액을 저장한다."""
        path=self.store.template_path()
        if not path.exists():raise ValueError('현재 급여월의 급여 기본값 파일이 없습니다.')
        payroll=[str(row[2]).strip() for _,row in self.store.rows('payroll')]
        workbook=load_workbook(path,read_only=True,data_only=True)
        try:
            if '붙임5. 채주별급여지급내역' not in workbook.sheetnames:
                raise ValueError('채주별 급여 지급내역 시트를 찾을 수 없습니다.')
            ws=workbook['붙임5. 채주별급여지급내역']
            candidates,issues=parse_account_rows(enumerate(ws.iter_rows(min_row=4,max_row=10000,max_col=7,values_only=True),4),payroll)
        finally:workbook.close()
        pending=[];created=0;merged=0;unchanged=0
        def identity(account):return (account['bank'].strip(),account['number'].replace('-',''))
        for name,source in candidates.items():
            contact=self.read(name)
            prior=contact.get('accounts') or []
            if prior:
                try:prior=validate_accounts(prior)
                except ValueError:issues[name]='저장된 계좌 설정 확인';continue
                old={identity(a):a for a in prior};incoming={identity(a):a for a in source}
                prior_primary=next(a for a in prior if a['amount'] is None)
                if identity(prior_primary)!=identity(source[0]) or not set(old).issubset(incoming):
                    issues[name]='기존 계좌와 대장 계좌가 일치하지 않음';continue
                additions=[a for a in source if identity(a) not in old]
                if not additions:unchanged+=1;continue
                combined=[prior_primary]+[a for a in prior if a is not prior_primary]+additions
                if len(combined)>3:issues[name]='계좌가 세 개를 초과함';continue
                contact['accounts']=validate_accounts(combined);merged+=1
            else:
                contact['accounts']=validate_accounts(source);created+=1
            payload=self.protector.protect(json.dumps(contact,ensure_ascii=False).encode('utf-8'))
            pending.append((name,payload))
        with self.store.db:self.store.db.executemany('INSERT OR REPLACE INTO contacts VALUES (?,?)',pending)
        return {'created':created,'merged':merged,'unchanged':unchanged,'issues':issues}
    def import_excel(self,path):
        workbook=load_workbook(path,read_only=True,data_only=True)
        try:
            sheet=workbook.active;sheet.reset_dimensions();rows=sheet.iter_rows(values_only=True)
            headers=next(rows,None)
            if not headers:raise ValueError('헤더가 없습니다.')
            norm=lambda x:re.sub(r'\s+','',str(x or '')).lower()
            keys=[norm(x) for x in headers]
            def column(names):return next((i for i,v in enumerate(keys) if v in names),None)
            name_i=column({'이름','성명','직원명','사원명'})
            email_i=column({'이메일','이메일주소','메일주소','email'})
            birth_i=column({'생년월일','생일','생년월일6자리'})
            if name_i is None or (email_i is None and birth_i is None):
                raise ValueError('첫 행에 성명과 이메일 또는 생년월일 열이 필요합니다.')
            payroll=[str(r[2]).strip() for _,r in self.store.rows('payroll')]
            existing=Counter(payroll);pending=[];seen=set()
            for line,row in enumerate(rows,2):
                if name_i>=len(row) or row[name_i] is None:continue
                name=str(row[name_i]).strip()
                if name in seen:raise ValueError(f'{line}행: 같은 이름이 파일에 중복됩니다.')
                seen.add(name)
                if existing[name]!=1:raise ValueError(f'{line}행: 급여대장에 이름이 없거나 중복됩니다.')
                try:
                    email=validate_email(row[email_i]) if email_i is not None and email_i<len(row) and row[email_i] not in (None,'') else None
                    birth=birth_six(row[birth_i]) if birth_i is not None and birth_i<len(row) and row[birth_i] not in (None,'') else None
                except ValueError as e:raise ValueError(f'{line}행: {e}') from None
                if email is None and birth is None:continue
                prior=self.read(name)
                if email is not None:prior['email']=email
                if birth is not None:prior['birth']=birth
                payload=self.protector.protect(json.dumps(prior,ensure_ascii=False).encode('utf-8'))
                pending.append((name,payload))
            if not pending:raise ValueError('가져올 수신자 정보가 없습니다.')
            with self.store.db:self.store.db.executemany('INSERT OR REPLACE INTO contacts VALUES (?,?)',pending)
            return len(pending)
        finally:workbook.close()
