"""급여 산출의 검증 가능한 기초 수식. 전체 급여 확정 기능은 아니다."""
from decimal import Decimal, ROUND_DOWN


def decimal_amount(value):
    try:
        result=Decimal(str(value))
        if not result.is_finite() or result < 0:raise ValueError
        return result
    except Exception:
        raise ValueError('금액은 0 이상의 숫자여야 합니다.') from None


def won_down_10(value):
    return int((value / Decimal(10)).to_integral_value(rounding=ROUND_DOWN) * 10)


def overtime_actual_estimate(per_minute, buckets):
    """인정시간별 실적 수당. 일별 호출 결과의 합은 월별 절사액과 다를 수 있다."""
    rate=decimal_amount(per_minute)
    total=Decimal(0)
    for percentage,minutes in buckets.items():
        if percentage not in (100,150,200,250) or not isinstance(minutes,int) or isinstance(minutes,bool) or minutes<0:
            raise ValueError('가산율 또는 인정시간을 확인하세요.')
        total+=rate * minutes * Decimal(percentage) / 100
    return won_down_10(total)


def overtime_allowance(base, meal, position, duty, buckets, fixed_minutes=600, fixed_override=None, leave_minutes=0):
    """가산율별 월 합계와 정액분을 각각 합산 후 10원 단위 절사한다."""
    ordinary=sum((decimal_amount(v) for v in (base,meal,position,duty)),Decimal(0))
    per_minute=ordinary / Decimal(209) / Decimal(60)
    actual_before=overtime_actual_estimate(per_minute,buckets)
    premium_minutes=sum((Decimal(minutes)*Decimal(percentage-100)/100 for percentage,minutes in buckets.items()),Decimal(0))
    if not isinstance(leave_minutes,int) or isinstance(leave_minutes,bool) or leave_minutes<0 or leave_minutes%480:
        raise ValueError('보상휴가 전환시간은 480분 단위여야 합니다.')
    if Decimal(leave_minutes)>premium_minutes:
        raise ValueError('보상휴가 전환시간이 실제 시간외근무의 가산분을 초과합니다.')
    actual=won_down_10(sum((per_minute*minutes*Decimal(percentage)/100 for percentage,minutes in buckets.items()),Decimal(0))-per_minute*leave_minutes)
    if not isinstance(fixed_minutes,int) or isinstance(fixed_minutes,bool) or fixed_minutes<0:
        raise ValueError('정액시간외는 0 이상의 정수 분이어야 합니다.')
    fixed=won_down_10(per_minute * fixed_minutes * Decimal('1.5')) if fixed_override is None else int(decimal_amount(fixed_override))
    return {'ordinary_wage':ordinary, 'per_minute':per_minute, 'actual':actual, 'fixed':fixed, 'total':actual+fixed,
            'premium_minutes':premium_minutes,'leave_minutes':leave_minutes,'leave_deduction':actual_before-actual}
