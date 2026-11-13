"""직원별 차인지급액을 계좌별로 배분한다."""
import re


def validate_accounts(accounts):
    if not isinstance(accounts,list) or not accounts:raise ValueError('지급 계좌를 등록하세요.')
    if len(accounts)>10:raise ValueError('계좌는 직원별 최대 10개까지 등록할 수 있습니다.')
    normalized=[];seen=set();remainders=0
    for a in accounts:
        bank=str(a.get('bank','')).strip();number=str(a.get('number','')).strip()
        if not bank or len(bank)>30:raise ValueError('은행명을 확인하세요.')
        if not re.fullmatch(r'[0-9-]{5,40}',number):raise ValueError('계좌번호는 숫자와 하이픈으로 입력하세요.')
        key=(bank,number.replace('-',''))
        if key in seen:raise ValueError('같은 계좌를 두 번 등록할 수 없습니다.')
        seen.add(key);fixed=a.get('amount')
        if fixed is None:remainders+=1
        elif not isinstance(fixed,int) or isinstance(fixed,bool) or fixed<=0:raise ValueError('분할 지급액은 0보다 큰 정수 원이어야 합니다.')
        normalized.append({'bank':bank,'number':number,'amount':fixed})
    if remainders!=1:raise ValueError('잔액을 받을 주계좌를 정확히 하나 지정하세요.')
    return normalized


def allocate(net,accounts):
    if not isinstance(net,int) or isinstance(net,bool) or net<0:raise ValueError('차인지급액을 확인하세요.')
    accounts=validate_accounts(accounts)
    total_fixed=sum(a['amount'] for a in accounts if a['amount'] is not None)
    if total_fixed>net:raise ValueError('분할 지급액이 차인지급액을 초과합니다.')
    return [{'bank':a['bank'],'number':a['number'],'amount':net-total_fixed if a['amount'] is None else a['amount']}
            for a in accounts]
