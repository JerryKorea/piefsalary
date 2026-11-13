"""국가법령정보센터 별표 2, 2026.03.01 적용 1인 간이세액표."""
from bisect import bisect_right
from datetime import date
from decimal import Decimal, ROUND_DOWN
from functools import lru_cache
from pathlib import Path
import csv


@lru_cache(maxsize=1)
def tax_table():
    path=Path(__file__).parent/'data'/'tax_2026_one.csv'
    with path.open(encoding='utf-8',newline='') as file:
        rows=[(int(r['lower_thousand'])*1000,int(r['upper_thousand'])*1000,int(r['income_tax_won'])) for r in csv.DictReader(file)]
    if len(rows)!=646 or rows[0][0]!=770000 or rows[-1][1]!=10000000:
        raise ValueError('간이세액표 데이터가 완전하지 않습니다.')
    if any(rows[i][1]!=rows[i+1][0] for i in range(len(rows)-1)):
        raise ValueError('간이세액표 구간이 연속되지 않습니다.')
    return rows


def _truncate_10(value):
    return int((Decimal(value)/10).to_integral_value(rounding=ROUND_DOWN)*10)


def withholding(taxable_wage, pay_date, ratio=100):
    """본인 1명, 자녀 0명. 실제 지급일 적용 세액, 지방소득세를 반환."""
    if not isinstance(pay_date,date) or not date(2026,3,1)<=pay_date<=date(2026,12,31):
        raise ValueError('2026.03.01~2026.12.31 지급분의 검증된 간이세액표만 지원합니다.')
    if not isinstance(taxable_wage,int) or isinstance(taxable_wage,bool) or taxable_wage<0:
        raise ValueError('과세 월급여는 0 이상의 정수 원이어야 합니다.')
    if ratio not in (80,100,120):raise ValueError('세액 적용 비율은 80, 100, 120 중 하나여야 합니다.')
    wage=taxable_wage
    if wage<770000:base=Decimal(0)
    elif wage<10000000:
        table=tax_table();i=bisect_right([r[0] for r in table],wage)-1
        if i<0 or wage>=table[i][1]:raise ValueError('간이세액표 구간을 찾지 못했습니다.')
        base=Decimal(table[i][2])
    elif wage==10000000:base=Decimal(1507400)
    else:
        brackets=[(14000000,10000000,25000,Decimal('.98')*Decimal('.35')),
                  (28000000,14000000,1397000,Decimal('.98')*Decimal('.38')),
                  (30000000,28000000,6610600,Decimal('.98')*Decimal('.40')),
                  (45000000,30000000,7394600,Decimal('.40')),
                  (87000000,45000000,13394600,Decimal('.42')),
                  (None,87000000,31034600,Decimal('.45'))]
        limit,start,addition,rate=next(b for b in brackets if b[0] is None or wage<=b[0])
        base=Decimal(1507400+addition)+Decimal(wage-start)*rate
    income=_truncate_10(base*Decimal(ratio)/100)
    if income<1000:income=0
    local=_truncate_10(Decimal(income)/10)
    return {'소득세':income,'지방소득세':local}
