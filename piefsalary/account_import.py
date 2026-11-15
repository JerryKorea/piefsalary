"""기존 급여대장의 채주별 계좌 행을 안전하게 묶는다."""
from collections import Counter
from .transfers import validate_accounts


def parse_account_rows(rows,payroll_names):
    """이름별 연속 행을 분석한다. 지급 규칙 저장 여부는 호출자가 결정한다.

    반환: 직원별 계좌 목록(첫 계좌는 잔액, 나머지는 원본 지급액)과
    자동 처리가 불가능한 직원별 사유. 이름이나 계좌는 외부로 전송하지 않는다.
    """
    names=Counter(payroll_names);groups={};issues={};last_name=None;last_row=None
    for row_number,row in rows:
        row=list(row)+[None]*max(0,7-len(row))
        explicit=str(row[0]).strip() if row[0] is not None else ''
        if explicit:
            last_name=explicit if explicit in names and names[explicit]==1 else None
            last_row=row_number if last_name else None
            if explicit in names and names[explicit]!=1:issues[explicit]='동명이인'
        elif not (last_name and last_row is not None and row_number==last_row+1 and (row[4] or row[5])):
            last_name=None;last_row=None
        if not last_name:continue
        name=last_name;last_row=row_number
        if not row[4] and not row[5]:
            issues[name]='은행 또는 계좌번호 누락';continue
        try:
            if not isinstance(row[5],str):raise ValueError('계좌번호 형식')
            account=validate_accounts([{'bank':str(row[4] or ''),'number':row[5],'amount':None}])[0]
        except ValueError:
            issues[name]='은행 또는 계좌번호 확인';continue
        block=groups.setdefault(name,[])
        if block and row_number!=block[-1]['source_row']+1:
            issues[name]='동일 직원의 계좌 행이 분리됨'
        amount=row[3]
        if block:
            if isinstance(amount,bool) or not isinstance(amount,(int,float)) or not float(amount).is_integer() or amount<=0:
                issues[name]='추가 계좌의 지급액 확인'
            else:account['amount']=int(amount)
        account['source_row']=row_number;block.append(account)
    candidates={}
    for name,accounts in groups.items():
        if name in issues:continue
        if len(accounts)>3:issues[name]='계좌가 세 개를 초과함';continue
        clean=[{k:a[k] for k in ('bank','number','amount')} for a in accounts]
        try:validate_accounts(clean)
        except ValueError:issues[name]='계좌 또는 분할 금액 중복·오류';continue
        candidates[name]=clean
    return candidates,issues
