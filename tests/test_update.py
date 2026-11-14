import hashlib
import io
import json
import tempfile
import unittest
import urllib.request
import zipfile
from contextlib import ExitStack
from pathlib import Path
from piefsalary.update import GithubUpdates, SafeRedirect, UpdateSettings
from piefsalary.storage import Store

class Protector:
    def protect(self,data):return b'protected:'+data[::-1]
    def unprotect(self,data):return data[len(b'protected:'):][::-1]

class Opener:
    def __init__(self,responses):self.responses=iter(responses);self.requests=[]
    def open(self,request,timeout):self.requests.append(request);return io.BytesIO(next(self.responses))

def archive(name='PIEFSalary-Setup.exe',body=b'MZtest'):
    data=io.BytesIO()
    with zipfile.ZipFile(data,'w') as z:z.writestr(name,body)
    return data.getvalue()

class UpdateTests(unittest.TestCase):
    def test_token_encrypted_and_removable(self):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            store=Store(tmp);stack.callback(store.db.close)
            settings=UpdateSettings(store,Protector());token='github_pat_'+('x'*40)
            settings.save(token);self.assertEqual(settings.read(),token)
            self.assertNotIn(token.encode(),store.db.execute('SELECT secret FROM protected_settings').fetchone()[0])
            settings.clear();self.assertIsNone(settings.read())
    def test_latest_and_verified_download(self):
        data=archive();digest=hashlib.sha256(data).hexdigest()
        runs={'workflow_runs':[{'id':11,'path':'.github/workflows/other.yml','run_number':9,'head_branch':'codex/pief-windows-build-20261113','conclusion':'success','event':'push'},{'id':12,'path':'.github/workflows/windows-build.yml','run_number':8,'head_branch':'codex/pief-windows-build-20261113','head_sha':'abc','conclusion':'success','event':'push'}]}
        arts={'artifacts':[{'id':30,'name':'pief-windows-installer','expired':False,'digest':'sha256:'+digest}]}
        op=Opener([json.dumps(runs).encode(),json.dumps(arts).encode(),data]);client=GithubUpdates('test',op)
        progress=[]
        release=client.latest(progress=lambda *args:progress.append(args));self.assertEqual(release['run_number'],8)
        self.assertTrue(any('설치 파일' in step[0] for step in progress))
        self.assertIn('/actions/runs?',op.requests[0].full_url)
        with tempfile.TemporaryDirectory() as tmp:
            progress=[]
            self.assertEqual(client.download(release,tmp,progress=lambda *args:progress.append(args)).read_bytes(),b'MZtest')
            self.assertTrue(any(step[1]==len(data) for step in progress))
            self.assertTrue(any('무결성' in step[0] for step in progress))
    def test_rejects_modified_or_unsafe_archive(self):
        for data,digest in [(archive(),'0'*64),(archive('../evil.exe'),hashlib.sha256(archive('../evil.exe')).hexdigest())]:
            with tempfile.TemporaryDirectory() as tmp:
                with self.assertRaises(ValueError):GithubUpdates('test',Opener([data])).download({'artifact_id':1,'digest':digest},tmp)
                self.assertFalse((Path(tmp)/'PIEFSalary-Setup.exe').exists())
    def test_token_removed_on_redirect_to_other_host(self):
        req=urllib.request.Request('https://api.github.com/repos/JerryKorea/piefsalary/actions/artifacts/1/zip',headers={'Authorization':'Bearer secret'})
        nxt=SafeRedirect().redirect_request(req,None,302,'',{},'https://artifact.example.com/file')
        self.assertFalse(nxt.has_header('Authorization'))
        with self.assertRaises(ValueError):SafeRedirect().redirect_request(req,None,302,'',{},'http://example.com/file')
