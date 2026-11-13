"""기관별 직원 예외는 코드가 아닌 로컬 정책 파일에서 읽는다."""
import json
import os
from pathlib import Path


def _path():
    if os.environ.get('PIEF_POLICY_FILE'):
        return Path(os.environ['PIEF_POLICY_FILE'])
    if os.environ.get('LOCALAPPDATA'):
        return Path(os.environ['LOCALAPPDATA'])/'PIEFSalary'/'policy.json'
    return Path(__file__).resolve().parent.parent/'payroll-policy.local.json'


def _load():
    try:
        data=json.loads(_path().read_text(encoding='utf-8-sig'))
        names=data['excluded_names'];manager=data['manager_name']
        if not isinstance(names,list) or not names or any(not isinstance(n,str) or not n.strip() for n in names):raise ValueError
        if not isinstance(manager,str) or manager not in names:raise ValueError
        return {'excluded_names':frozenset(n.strip() for n in names),'manager_name':manager.strip(),'configured':True}
    except (OSError,ValueError,KeyError,TypeError,json.JSONDecodeError):
        return {'excluded_names':frozenset(),'manager_name':'','configured':False}


POLICY=_load()
