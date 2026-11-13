"""급여 데이터의 암호화 백업 및 검증 후 복원."""
import io
import json
import os
import re
import shutil
import sqlite3
import tempfile
import zipfile
from pathlib import Path
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.scrypt import Scrypt
from cryptography.exceptions import InvalidTag
from .storage import Store
from .contacts import WindowsProtector

MAGIC=b'PIEFBK01'
LIMIT=256*1024*1024


def _key(password,salt):
    if not isinstance(password,str) or len(password)<10:raise ValueError('백업 비밀번호는 10자 이상이어야 합니다.')
    return Scrypt(salt=salt,length=32,n=2**14,r=8,p=1).derive(password.encode('utf-8'))


def create_backup(store,destination,password):
    salt=os.urandom(16);nonce=os.urandom(12);key=_key(password,salt)
    with tempfile.TemporaryDirectory(prefix='pief-backup-') as tmp:
        dbpath=Path(tmp)/'snapshot.sqlite3';snapshot=sqlite3.connect(dbpath)
        try:store.db.backup(snapshot)
        finally:snapshot.close()
        output=io.BytesIO()
        with zipfile.ZipFile(output,'w',compression=zipfile.ZIP_DEFLATED) as z:
            z.writestr('manifest.json',json.dumps({'format':1},ensure_ascii=False))
            z.write(dbpath,'work.sqlite3')
            policy=store.path/'policy.json'
            if policy.exists():z.write(policy,'policy.json')
            folder=store.path/'templates'
            if folder.exists():
                for file in sorted(folder.glob('*.xlsx')):
                    if re.fullmatch(r'\d{4}-\d{2}\.xlsx',file.name):z.write(file,'templates/'+file.name)
        content=output.getvalue()
    if len(content)>LIMIT:raise ValueError('백업 자료가 크기 제한을 초과합니다.')
    encrypted=MAGIC+salt+nonce+AESGCM(key).encrypt(nonce,content,MAGIC)
    destination=Path(destination);destination.parent.mkdir(parents=True,exist_ok=True)
    fd,temp=tempfile.mkstemp(prefix='.pief-backup-',dir=destination.parent)
    try:
        with os.fdopen(fd,'wb') as out:out.write(encrypted)
        os.replace(temp,destination)
    except Exception:
        try:os.unlink(temp)
        except OSError:pass
        raise
    return destination


def restore_backup(store,source,password,protector=None):
    source=Path(source)
    if source.stat().st_size>LIMIT+1024:raise ValueError('백업 파일이 너무 큽니다.')
    data=source.read_bytes()
    if len(data)<52 or data[:8]!=MAGIC:raise ValueError('지원하지 않는 백업 파일입니다.')
    salt,nonce=data[8:24],data[24:36]
    try:plaintext=AESGCM(_key(password,salt)).decrypt(nonce,data[36:],MAGIC)
    except InvalidTag:raise ValueError('백업 비밀번호가 다르거나 파일이 손상되었습니다.') from None
    with tempfile.TemporaryDirectory(prefix='.pief-restore-',dir=store.path) as tmp:
        temp=Path(tmp);templates=temp/'templates';templates.mkdir()
        try:
            with zipfile.ZipFile(io.BytesIO(plaintext)) as z:
                names=z.namelist()
                if len(names)!=len(set(names)) or 'work.sqlite3' not in names or 'manifest.json' not in names:
                    raise ValueError('백업의 파일 구성을 확인하세요.')
                if any(n not in ('manifest.json','work.sqlite3','policy.json') and not re.fullmatch(r'templates/\d{4}-\d{2}\.xlsx',n) for n in names):
                    raise ValueError('백업에 예상하지 못한 파일이 있습니다.')
                if sum(i.file_size for i in z.infolist())>LIMIT:raise ValueError('백업의 압축 해제 크기가 너무 큽니다.')
                if json.loads(z.read('manifest.json')).get('format')!=1:raise ValueError('지원하지 않는 백업 형식입니다.')
                (temp/'work.sqlite3').write_bytes(z.read('work.sqlite3'))
                if 'policy.json' in names:
                    raw_policy=z.read('policy.json');policy=json.loads(raw_policy)
                    if not isinstance(policy,dict):raise ValueError('백업의 기관별 정책을 확인하세요.')
                    excluded=policy.get('excluded_names');manager=policy.get('manager_name')
                    if not isinstance(excluded,list) or not excluded or not all(isinstance(v,str) and v.strip() for v in excluded) or manager not in excluded:
                        raise ValueError('백업의 기관별 정책을 확인하세요.')
                    (temp/'policy.json').write_bytes(raw_policy)
                for n in names:
                    if n.startswith('templates/'): (templates/Path(n).name).write_bytes(z.read(n))
        except (zipfile.BadZipFile,KeyError,json.JSONDecodeError):raise ValueError('백업 파일을 읽을 수 없습니다.') from None
        check=sqlite3.connect((temp/'work.sqlite3').resolve().as_uri()+'?mode=ro',uri=True)
        try:
            if check.execute('PRAGMA integrity_check').fetchone()[0]!='ok':raise ValueError('백업 데이터베이스가 손상되었습니다.')
            required={'periods','period_records','period_sources','preferences'}
            tables={r[0] for r in check.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            if not required<=tables:raise ValueError('필요한 급여 자료가 없는 백업입니다.')
            crypt=protector or WindowsProtector()
            for table,column in [('contacts','secret'),('protected_settings','secret')]:
                if table in tables:
                    sample=check.execute(f'SELECT {column} FROM {table} LIMIT 1').fetchone()
                    if sample:
                        try:crypt.unprotect(sample[0])
                        except Exception:raise ValueError('수신자 또는 계정 정보를 복호화할 수 없습니다. 백업한 Windows 사용자 계정에서 복원하세요.') from None
        finally:check.close()
        old_db=store.path/'work.sqlite3';old_templates=store.path/'templates'
        rollback_db=store.path/'.restore-original.sqlite3';rollback_templates=store.path/'.restore-original.templates'
        old_policy=store.path/'policy.json';rollback_policy=store.path/'.restore-original.policy.json'
        if rollback_db.exists() or rollback_templates.exists() or rollback_policy.exists():raise ValueError('이전 복원 임시 파일이 있습니다. 관리자에게 확인하세요.')
        store.db.close()
        moved_db=moved_templates=moved_policy=installed_db=installed_templates=installed_policy=False
        try:
            os.replace(old_db,rollback_db);moved_db=True
            if old_templates.exists():os.replace(old_templates,rollback_templates);moved_templates=True
            os.replace(temp/'work.sqlite3',old_db);installed_db=True
            os.replace(templates,old_templates);installed_templates=True
            if (temp/'policy.json').exists():
                if old_policy.exists():os.replace(old_policy,rollback_policy);moved_policy=True
                os.replace(temp/'policy.json',old_policy);installed_policy=True
            restored=Store(store.path)
        except Exception:
            if installed_db and old_db.exists():old_db.unlink()
            if installed_templates and old_templates.exists():shutil.rmtree(old_templates)
            if installed_policy and old_policy.exists():old_policy.unlink()
            if moved_db:os.replace(rollback_db,old_db)
            if moved_templates:os.replace(rollback_templates,old_templates)
            if moved_policy:os.replace(rollback_policy,old_policy)
            raise
        if rollback_db.exists():rollback_db.unlink()
        if rollback_templates.exists():shutil.rmtree(rollback_templates)
        if rollback_policy.exists():rollback_policy.unlink()
        return restored
