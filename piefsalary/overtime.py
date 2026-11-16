"""근무 시간의 분 단위 계산. 결정되지 않은 사실은 추정하지 않는다."""
from dataclasses import dataclass
from datetime import date, time
from collections import defaultdict
from .calendar_kr import holiday_name
from .policy import POLICY

EXCLUDED = POLICY['excluded_names']


def minute(value, *, end=False):
    if isinstance(value, time):
        n = value.hour * 60 + value.minute
    elif isinstance(value, str):
        try:
            h, m = map(int, value.strip().split(':'))
        except (ValueError, TypeError):
            raise ValueError(f'시간을 HH:MM 형식으로 입력하세요: {value!r}') from None
        if h not in range(24) or m not in range(60):
            raise ValueError(f'올바르지 않은 시간입니다: {value!r}')
        n = h * 60 + m
    else:
        raise ValueError('시간이 없습니다')
    return 1440 if end and n == 0 else n


def duration_text(text):
    import re
    if text is None or not str(text).strip():
        return None
    s = str(text).strip()
    if not re.fullmatch(r'(?:(\d+)\s*시간)?\s*(?:(\d+)\s*분)?', s):
        raise ValueError(f'인정시간 형식을 읽을 수 없습니다: {s}')
    h = re.search(r'(\d+)\s*시간', s)
    m = re.search(r'(\d+)\s*분', s)
    return int(h.group(1) if h else 0) * 60 + int(m.group(1) if m else 0)


def parse_times(start,end,clock_in,clock_out,*,in_next=None,out_next=None):
    start=minute(start);end=minute(end,end=True)
    if end==start:raise ValueError('신청 시작과 종료가 같습니다. 근무일과 시간을 확인하세요.')
    if end<=start:end+=1440
    clock_in=minute(clock_in) if clock_in else None
    clock_out=minute(clock_out,end=True) if clock_out else None
    if clock_in is not None and (in_next is True or (in_next is None and end>1440 and clock_in<360)):
        clock_in+=1440
    if clock_out==1440 and out_next is False:clock_out=0
    if clock_out is not None and clock_out<1440 and (out_next is True or (out_next is None and end>1440 and clock_out<=start)):
        clock_out+=1440
    return start,end,clock_in,clock_out


@dataclass(frozen=True)
class Record:
    number: int
    name: str
    day: date
    kind: str
    start: int
    end: int
    clock_in: int | None
    clock_out: int | None
    raw_accepted: int | None

    def interval(self):
        warnings = []
        if self.end>1440:
            warnings.append('자정을 넘는 신청: 출퇴근 날짜를 확인하세요.')
        if self.clock_in is None:
            warnings.append('출근기록 누락: 신청 시작 적용')
        if self.clock_out is None:
            warnings.append('퇴근기록 누락: 0분')
            return None, warnings
        if self.clock_out<=self.start:
            warnings.append('퇴근시각이 신청 시작보다 이릅니다. 출퇴근 날짜를 확인하세요.')
        actual_in = self.start if self.clock_in is None else self.clock_in
        a, b = max(self.start, actual_in), min(self.end, self.clock_out)
        return ((a, b) if b > a else None), warnings


def break_minutes(kind, gross):
    base = min(60, gross) if kind != '휴일근무' else 0
    periods = (gross - base) // 240
    # 평일 저녁 휴게가 첫 4시간 기준을 충족하므로 그 회차는 추가 공제하지 않는다.
    return base + max(0, periods - (kind != '휴일근무')) * 30


def calculate_day(records, *, holiday=None, breaks=None, include_zero=False, deduction_override=None, buckets_override=None):
    """Returns time buckets or a review reason. breaks: absolute minute intervals.

    Break placement must be explicit when it can affect premium classification.
    Intervals on the same day cannot overlap: double-counting is blocked.
    """
    if not records:
        return {'gross': 0, 'break': 0, 'buckets': {}, 'warnings': [], 'blocked': [], 'is_holiday':False}
    names = {r.name for r in records}; days = {r.day for r in records}
    if len(names) != 1 or len(days) != 1:
        raise ValueError('동일 직원과 날짜의 기록만 함께 계산할 수 있습니다')
    warnings, blocked, intervals = [], [], []
    for r in records:
        if r.kind == '제외':
            warnings.append(f'{r.number}: 담당자가 지급 제외')
            continue
        if r.name in EXCLUDED:
            warnings.append(f'{r.number}: 시간외수당 제외 대상')
            continue
        if r.raw_accepted == 0 and not include_zero:
            warnings.append(f'{r.number}: 원본 인정 0분, 지급 제외')
            continue
        interval, notes = r.interval()
        for note in notes:
            target=blocked if note=='퇴근시각이 신청 시작보다 이릅니다. 출퇴근 날짜를 확인하세요.' else warnings
            target.append(f'{r.number}: {note}')
        if interval:
            intervals.append(interval)
    intervals.sort()
    if any(intervals[i][0] < intervals[i-1][1] for i in range(1, len(intervals))):
        blocked.append('같은 날 신청 구간이 겹칩니다. 중복 여부를 확인하세요.')
    kinds = {r.kind for r in records if r.kind != '제외'}
    if not kinds:
        return {'gross': 0, 'break': 0, 'buckets': {}, 'warnings': warnings, 'blocked': blocked, 'is_holiday':bool(holiday) or records[0].day.weekday()>=5}
    automatic=records[0].day.weekday()>=5 or bool(holiday_name(records[0].day)) or kinds=={'휴일근무'}
    is_holiday=automatic if holiday is None else holiday
    if holiday is None and records[0].day.year!=2026 and records[0].day.weekday()<5:
        blocked.append('해당 연도의 공휴일 자료가 없어 담당자가 근무일 구분을 확인해야 합니다.')
    if holiday is None and holiday_name(records[0].day)=='근로자의 날':
        blocked.append('근로자의 날 적용 여부를 확인하세요.')
    if '새벽근무' in kinds:
        blocked.append('새벽근무 구분을 담당자가 확인해야 합니다.')
    if '휴일근무' in kinds and not is_holiday:
        blocked.append('휴일근무 구분을 확인하세요.')
    if is_holiday and '연장근무' in kinds:
        warnings.append('휴일의 연장근무를 휴일근무로 분류')
    gross = sum(b-a for a,b in intervals)
    crosses_midnight=any(b>1440 for _,b in intervals)
    if crosses_midnight:
        warnings.append('자정을 넘는 근무: 출퇴근 날짜와 가산율을 확인하세요.')
        if buckets_override is None:blocked.append('자정을 넘는 근무의 가산율별 인정시간을 직접 입력하세요.')
    kind = '휴일근무' if is_holiday else '연장근무'
    deduction = break_minutes(kind, gross)
    if deduction_override is not None:
        if not isinstance(deduction_override,int) or isinstance(deduction_override,bool) or not 0<=deduction_override<=gross:
            blocked.append('직접 입력한 공제시간을 확인하세요.')
        else:
            deduction=deduction_override
            warnings.append('담당자가 공제시간을 직접 수정')
    # Apply the administrative rule to the ordered eligible minutes for the
    # whole employee/day, even when applications are separated by gaps.
    automatic_breaks = []
    if intervals and deduction == break_minutes(kind, gross):
        eligible = [t for a,b in intervals for t in range(a,b)]
        base = min(60, gross) if not is_holiday else 0
        rest = eligible[:base]
        for n in range(1,(gross-base)//240+1):
            if not is_holiday and n == 1:
                continue
            rest.extend(eligible[base+n*240-30:base+n*240])
        for t in rest:
            if automatic_breaks and automatic_breaks[-1][1]==t:
                automatic_breaks[-1]=(automatic_breaks[-1][0],t+1)
            else:automatic_breaks.append((t,t+1))
    if breaks is None and automatic_breaks:
        breaks = automatic_breaks
    # Exact placement matters at a premium boundary when a nonstandard
    # deduction is entered by the payroll administrator.
    potential_night = any(a < 360 or b > 1320 for a,b in intervals)
    placement_required = deduction > 0 and (potential_night or (is_holiday and gross-deduction > 480))
    active = {i for a,b in intervals for i in range(a,b)}
    if breaks is not None:
        rest = set()
        for a,b in breaks:
            if crosses_midnight:
                if a<360 and a not in active and a+1440 in active:a+=1440
                if b<=a:b+=1440
            if a < 0 or b > 2880 or b <= a:
                blocked.append('휴게시간 구간을 확인하세요.'); continue
            segment = set(range(a,b))
            if not segment <= active or rest & segment:
                blocked.append('휴게시간이 근무 구간 밖이거나 다른 휴게시간과 겹칩니다.')
            rest |= segment
        if len(rest) != deduction:
            blocked.append(f'휴게시간 합계는 {deduction}분이어야 합니다.')
        active -= rest
    elif placement_required:
        blocked.append('가산율 계산을 위해 담당자의 휴게시간 구간 입력이 필요합니다.')
    else:
        # With no rate boundary, only the count matters.
        active = set(sorted(active)[deduction:])
    buckets = defaultdict(int)
    if not blocked:
        for index, t in enumerate(sorted(active)):
            night = (t%1440) < 360 or (t%1440) >= 1320
            above_eight = is_holiday and index >= 480
            buckets[150 + 50*night + 50*above_eight] += 1
        if buckets_override is not None:
            try:
                manual={int(k):v for k,v in buckets_override.items()}
                if any(k not in (100,150,200,250) or not isinstance(v,int) or isinstance(v,bool) or v<0 for k,v in manual.items()):raise ValueError
                if sum(manual.values())>gross-deduction:raise ValueError
                buckets=defaultdict(int,{k:v for k,v in manual.items() if v})
                warnings.append('담당자가 가산율별 인정시간을 직접 수정')
            except (ValueError,TypeError,AttributeError):
                buckets=defaultdict(int);blocked.append('직접 입력한 인정시간이 공제 후 근무시간을 넘거나 형식이 올바르지 않습니다.')
    return {'gross': gross, 'break': deduction, 'break_intervals': breaks or [], 'buckets': dict(buckets),
            'warnings': warnings, 'blocked': blocked, 'is_holiday':is_holiday}


def from_row(row):
    """그룹웨어 열 순서를 분 단위 레코드로 변환한다."""
    d = row[4]
    if isinstance(d, str):
        d = date.fromisoformat(d[:10])
    elif hasattr(d, 'date'):
        d = d.date()
    if not isinstance(d, date):
        raise ValueError('근무일자를 확인하세요')
    start,end,clock_in,clock_out=parse_times(row[6],row[7],row[8],row[9])
    return Record(int(row[0]), str(row[1]).strip(), d, str(row[5]), start, end,
                  clock_in,clock_out,
                  duration_text(row[13]))
