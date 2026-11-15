"""Authenticated, opt-in updater for private GitHub Actions artifacts."""
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from .contacts import WindowsProtector

API='https://api.github.com/repos/JerryKorea/piefsalary'
BRANCH='codex/pief-windows-build-20261113'
MAX_ARCHIVE=150*1024*1024

class SafeRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self,req,fp,code,msg,headers,newurl):
        u=urllib.parse.urlparse(newurl)
        if u.scheme!='https' or not u.hostname:
            raise ValueError('안전하지 않은 업데이트 주소입니다.')
        nxt=super().redirect_request(req,fp,code,msg,headers,newurl)
        if nxt and u.hostname.lower() != urllib.parse.urlparse(req.full_url).hostname.lower():
            nxt.remove_header('Authorization')
        return nxt

class UpdateSettings:
    def __init__(self,store,protector=None):
        self.store=store;self.protector=protector or WindowsProtector()
        store.db.execute('CREATE TABLE IF NOT EXISTS protected_settings (key TEXT PRIMARY KEY, secret BLOB NOT NULL)')
    def save(self,token):
        token=token.strip()
        if not re.fullmatch(r'[A-Za-z0-9_]{20,255}',token):raise ValueError('GitHub 접근 토큰을 확인하세요.')
        data=self.protector.protect(token.encode())
        with self.store.db:self.store.db.execute('INSERT OR REPLACE INTO protected_settings VALUES (?,?)',('update_token',data))
    def read(self):
        row=self.store.db.execute('SELECT secret FROM protected_settings WHERE key=?',('update_token',)).fetchone()
        return self.protector.unprotect(row[0]).decode() if row else None
    def clear(self):
        with self.store.db:self.store.db.execute('DELETE FROM protected_settings WHERE key=?',('update_token',))

def current_build():
    try:
        obj=json.loads((Path(__file__).resolve().parent/'data'/'build.json').read_text(encoding='utf-8'))
        return int(obj['run_number'])
    except (OSError,ValueError,KeyError,TypeError):return 0

class GithubUpdates:
    def __init__(self,token,opener=None):
        self.token=token;self.opener=opener or urllib.request.build_opener(SafeRedirect())
    def _open(self,url,accept='application/vnd.github+json'):
        parsed=urllib.parse.urlparse(url)
        if parsed.scheme!='https' or parsed.hostname!='api.github.com' or not parsed.path.startswith('/repos/JerryKorea/piefsalary/'):
            raise ValueError('업데이트 주소가 올바르지 않습니다.')
        req=urllib.request.Request(url,headers={'Authorization':'Bearer '+self.token,'Accept':accept,'User-Agent':'PIEFSalary-Updater','X-GitHub-Api-Version':'2022-11-28'})
        try:return self.opener.open(req,timeout=20)
        except urllib.error.HTTPError as e:
            if e.code==401:raise ValueError('GitHub 토큰이 유효하지 않거나 만료됐습니다. 새 토큰을 등록하세요.') from None
            if e.code==403:raise ValueError('GitHub가 접근을 거부했습니다. 저장소 접근 권한과 토큰의 Actions 읽기 권한을 확인하세요.') from None
            if e.code==404:raise ValueError('업데이트 저장소 또는 파일을 찾을 수 없습니다. 토큰의 저장소 선택과 Actions 읽기 권한을 확인하세요.') from None
            raise ValueError(f'업데이트 서버 오류 ({e.code})') from None
        except urllib.error.URLError:raise ValueError('업데이트 서버에 연결할 수 없습니다. 인터넷 연결을 확인하세요.') from None
    def _json(self,url):
        with self._open(url) as response:
            return json.loads(response.read(2*1024*1024))
    def latest(self,progress=None):
        report=progress or (lambda *_:None)
        report('저장소에 연결하고 있습니다…',None,None)
        query=urllib.parse.urlencode({'branch':BRANCH,'status':'success','per_page':20})
        # The workflow may exist only on the build branch, not the default
        # branch. Listing repository runs avoids workflow-name resolution via
        # the default branch while still selecting only our installer workflow.
        data=self._json(API+'/actions/runs?'+query)
        candidates=[run for run in data.get('workflow_runs',[]) if run.get('path')=='.github/workflows/windows-build.yml' and run.get('head_branch')==BRANCH and run.get('conclusion')=='success' and run.get('event') in ('push','workflow_dispatch')][:5]
        for index,run in enumerate(candidates,1):
            report(f'설치 파일을 확인하고 있습니다 ({index}/{len(candidates)})…',None,None)
            run_id=int(run['id']);number=int(run['run_number'])
            items=self._json(f'{API}/actions/runs/{run_id}/artifacts').get('artifacts',[])
            for item in items:
                digest=item.get('digest') or ''
                if item.get('name')=='pief-windows-installer' and not item.get('expired') and re.fullmatch(r'sha256:[0-9a-f]{64}',digest):
                    return {'run_id':run_id,'run_number':number,'sha':run.get('head_sha',''), 'artifact_id':int(item['id']),'digest':digest[7:]}
        return None
    def download(self,release,directory,progress=None):
        report=progress or (lambda *_:None)
        folder=Path(directory);folder.mkdir(parents=True,exist_ok=True)
        archive=folder/'update.zip';installer=folder/'PIEFSalary-Setup.exe'
        h=hashlib.sha256();count=0
        try:
            report('설치 파일에 연결하고 있습니다…',None,None)
            with self._open(f"{API}/actions/artifacts/{int(release['artifact_id'])}/zip",'application/vnd.github+json') as response, archive.open('wb') as out:
                try:total=int(response.headers.get('Content-Length','0')) or None
                except (AttributeError,ValueError,TypeError):total=None
                while True:
                    data=response.read(1024*1024)
                    if not data:break
                    count+=len(data)
                    if count>MAX_ARCHIVE:raise ValueError('업데이트 파일이 너무 큽니다.')
                    h.update(data);out.write(data);report('설치 파일을 내려받고 있습니다…',count,total)
            report('파일의 무결성을 확인하고 있습니다…',None,None)
            if h.hexdigest()!=release['digest']:raise ValueError('업데이트 파일의 무결성 확인에 실패했습니다.')
            with zipfile.ZipFile(archive) as z:
                entries=z.infolist()
                if len(entries)!=1 or entries[0].filename!='PIEFSalary-Setup.exe' or entries[0].file_size>MAX_ARCHIVE:raise ValueError('업데이트 파일 구성이 올바르지 않습니다.')
                with z.open(entries[0]) as src,installer.open('wb') as dst:shutil.copyfileobj(src,dst)
            with installer.open('rb') as f:
                if f.read(2)!=b'MZ':raise ValueError('Windows 설치 파일이 아닙니다.')
            return installer
        except (OSError,zipfile.BadZipFile) as e:raise ValueError('업데이트 파일을 읽을 수 없습니다.') from e
        finally:archive.unlink(missing_ok=True)

# This script runs after the main process exits. Payroll data is stored separately.
UPDATER_SCRIPT=r'''
param([int]$ParentPid,[string]$Setup,[string]$AppExe,[string]$Backup,[switch]$NoDialog)
$ErrorActionPreference = 'Stop'
$marker = Join-Path $env:LOCALAPPDATA 'PIEFSalary/update-install-result.txt'
try {
  Wait-Process -Id $ParentPid -ErrorAction SilentlyContinue
  $appDir = Split-Path -Parent $AppExe
  Copy-Item -LiteralPath $appDir -Destination $Backup -Recurse -Force
  $mode = if ($NoDialog) { '/VERYSILENT' } else { '/SILENT' }
  $p = Start-Process -FilePath $Setup -ArgumentList $mode,'/SUPPRESSMSGBOXES','/NORESTART','/SP-' -PassThru -Wait
  if ($p.ExitCode -ne 0) { throw "Installer exit code: $($p.ExitCode)" }
  Start-Process -FilePath $AppExe
  Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue
  Remove-Item -LiteralPath $Backup -Recurse -Force -ErrorAction SilentlyContinue
} catch {
  if (Test-Path -LiteralPath $Backup) {
    Copy-Item -Path (Join-Path $Backup '*') -Destination (Split-Path -Parent $AppExe) -Recurse -Force -ErrorAction SilentlyContinue
  }
  Set-Content -LiteralPath $marker -Value 'UPDATE_INSTALL_FAILED' -Encoding ASCII -ErrorAction SilentlyContinue
  if (!$NoDialog) {
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show('업데이트하지 못했습니다. 기존 프로그램을 다시 실행해 주세요.','급여 업무 도구') | Out-Null
  }
  exit 1
}
'''

def launch_installer(installer):
    if os.name!='nt' or not getattr(sys,'frozen',False):raise ValueError('설치된 Windows 프로그램에서만 업데이트할 수 있습니다.')
    app=Path(sys.executable).resolve();folder=Path(tempfile.mkdtemp(prefix='pief-updater-'))
    script=folder/'update.ps1';script.write_text(UPDATER_SCRIPT,encoding='utf-8-sig')
    backup=folder/'previous'
    subprocess.Popen(['powershell.exe','-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',str(script),'-ParentPid',str(os.getpid()),'-Setup',str(installer),'-AppExe',str(app),'-Backup',str(backup)],creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0),close_fds=True)
