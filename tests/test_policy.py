"""기관별 정책이 없으면 급여를 확정할 수 없어야 한다."""
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

class PolicyTests(unittest.TestCase):
    def test_missing_policy_fails_closed(self):
        with tempfile.TemporaryDirectory() as tmp:
            env=os.environ.copy();env['PIEF_POLICY_FILE']=str(Path(tmp)/'missing.json')
            source='from piefsalary.policy import POLICY; assert not POLICY["configured"]; assert not POLICY["excluded_names"]'
            subprocess.run([sys.executable,'-c',source],env=env,check=True,capture_output=True)

@unittest.skipUnless(os.name=='nt','Windows DPAPI 검증')
class WindowsProtectionTests(unittest.TestCase):
    def test_dpapi_roundtrip(self):
        from piefsalary.contacts import WindowsProtector
        protector=WindowsProtector();plain='가상 정보 010203'.encode('utf-8')
        cipher=protector.protect(plain)
        self.assertNotIn(plain,cipher)
        self.assertEqual(protector.unprotect(cipher),plain)
