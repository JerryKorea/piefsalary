"""보험 고지서에서 본인 부담 최종 금액을 읽는다."""
from collections import Counter
from decimal import Decimal, InvalidOperation


def amount(v):
    if v is None or v == '':
        return 0
    try:
        n=Decimal(str(v).replace(',','').strip())
    except InvalidOperation:
        raise ValueError(f'금액을 읽을 수 없습니다: {v!r}') from None
    if not n.is_finite() or n != n.to_integral_value():
        raise ValueError(f'정수 원 금액이 아닙니다: {v!r}')
    return int(n)


def extract(kind, row):
    if kind == 'health':
        # 고지액 + 연말정산 + 환급금 이자를 각각의 보험 항목에 반영.
        health=sum(amount(row[i]) for i in (17,18,32))
        care=sum(amount(row[i]) for i in (26,27,33))
        if health + care != amount(row[34]):
            raise ValueError('건강·요양 항목과 가입자 총납부액이 일치하지 않습니다.')
        return str(row[6]).strip(), {'건강보험':health, '장기요양보험':care}
    if kind == 'pension':
        return str(row[2]).strip(), {'국민연금':amount(row[16])}
    if kind == 'employment':
        return str(row[2]).strip(), {'고용보험':amount(row[22])}
    raise ValueError('알 수 없는 보험 종류')


def reconcile(payroll_rows, sources):
    """이름 중복은 자동 매칭하지 않는다. 미등록자는 기존 공제 유지로 표시한다."""
    names=[str(row[2]).strip() for _,row in payroll_rows]
    count=Counter(names)
    result={name:{'금액':{},'상태':[]} for name in names}
    for name in names:
        if count[name] != 1:result[name]['상태'].append('급여대장 이름 중복: 본인 확인 필요')
    for kind,rows in sources.items():
        extracted=[]
        for number,row in rows:
            try:extracted.append((number,*extract(kind,row),None))
            except (ValueError,IndexError,TypeError) as e:
                index=6 if kind=='health' else 2
                name=str(row[index]).strip() if len(row)>index and row[index] else None
                extracted.append((number,name,None,str(e)))
        duplicates=Counter(name for _,name,_,error in extracted if name and not error)
        for number,name,values,error in extracted:
            if name not in result:continue
            if error:
                result[name]['상태'].append(f'{kind} {number}행: {error}')
                continue
            if count[name] != 1 or duplicates[name] != 1:
                result[name]['상태'].append(f'{kind}: 이름 중복으로 확인 필요')
                continue
            result[name]['금액'].update(values)
    return result
