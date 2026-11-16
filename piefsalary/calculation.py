"""자료와 검수 결정을 직원별 급여 계산으로 연결한다."""
from collections import Counter,defaultdict
from dataclasses import replace
from datetime import date
import math
from .overtime import EXCLUDED,from_row,minute,parse_times,calculate_day
from .insurance import reconcile
from .payroll import overtime_allowance, won_down_10
from decimal import Decimal
from .tax import withholding
from .calendar_kr import override_from_config
from .policy import POLICY

PAY_FIELDS=[('기본급',9),('정액급식비',11),('직급보조비',12),('특정업무수행경비',13),
            ('가족수당',14),('관리수당',16),('연가보상비',17),('상여금',18)]
INS_FIELDS=[('건강보험',24),('장기요양보험',25),('국민연금',26),('고용보험',27)]

ATTENTION_MARKERS=('원본 인정 0분, 지급 제외','출근기록 누락','퇴근기록 누락',
                   '자정을 넘는 신청','자정을 넘는 근무')
INFO_MARKERS=('담당자가 지급 제외','휴일의 연장근무를 휴일근무로 분류',
              '담당자가 공제시간을 직접 수정','담당자가 가산율별 인정시간을 직접 수정')

def warning_level(message):
    if any(marker in message for marker in ATTENTION_MARKERS):return '주의'
    if any(marker in message for marker in INFO_MARKERS):return '안내'
    return '미분류'


def component_totals(result):
    """월별 직원별 결과의 모든 지급·공제 항목을 합산한다."""
    earnings=defaultdict(int);deductions=defaultdict(int)
    for employee in result['employees']:
        for label,value in employee['earnings'].items():earnings[label]+=value
        for label,value in employee['deductions'].items():deductions[label]+=value
    return dict(earnings),dict(deductions)


def amount(value,label,issues,*,required=False):
    if value is None or value=='':
        if required:issues.append(f'{label} 금액이 없습니다.')
        return 0
    if isinstance(value,bool) or not isinstance(value,(int,float)) or not math.isfinite(value) or int(value)!=value:
        issues.append(f'{label} 금액을 확인하세요.');return 0
    return int(value)


def overtime_records(store):
    groups=defaultdict(list);errors=[]
    for rownum,row in store.rows('overtime'):
        try:
            rec=from_row(row)
            cfg=store.get_pref(f'record:{rec.day.isoformat()}:{rec.name}:{rec.number}',{})
            if cfg:
                choice={'same':False,'next':True}
                start,end,clock_in,clock_out=parse_times(cfg['start'],cfg['end'],cfg['clock_in'],cfg['clock_out'],
                                                        in_next=choice.get(cfg.get('in_day')),out_next=choice.get(cfg.get('out_day')))
                rec=replace(rec,kind=cfg['kind'],start=start,end=end,clock_in=clock_in,clock_out=clock_out,
                            raw_accepted=None if cfg.get('include_zero') else rec.raw_accepted)
            groups[(rec.day.isoformat(),rec.name)].append(rec)
        except (ValueError,TypeError,IndexError,KeyError) as e:errors.append(f'시간외 엑셀 {rownum}행: {e}')
    return groups,errors


def calculate_month(store,pay_date):
    payroll=store.rows('payroll');overtime=store.rows('overtime')
    issues=[]
    if not POLICY['configured']:issues.append('기관별 시간외수당 제외 정책이 설정되지 않았습니다.')
    if not payroll:issues.append('급여 기본값 파일을 등록하세요.')
    if not overtime:issues.append('당월 시간외근무 파일을 등록하세요.')
    names=Counter(str(r[2]).strip() for _,r in payroll)
    if any(v>1 for v in names.values()):issues.append('급여대장에 동명이인이 있습니다. 식별 정보를 확인하세요.')
    insured=reconcile(payroll,{k:store.rows(k) for k in ('health','pension','employment')})
    groups,parse_errors=overtime_records(store);issues.extend(parse_errors)
    for _,name in groups:
        if name not in names and name not in EXCLUDED:issues.append(f'급여대장에 없는 시간외근무자: {name}')
    absolute=defaultdict(list)
    for (day,name),records in groups.items():
        if name in EXCLUDED:continue
        cfg=store.get_pref('day:'+day+':'+name,{})
        for rec in records:
            if rec.kind=='제외' or (rec.raw_accepted==0 and not cfg.get('include_zero',False)):continue
            interval,_=rec.interval()
            if interval:
                origin=rec.day.toordinal()*1440
                absolute[name].append((origin+interval[0],origin+interval[1],day))
    for name,intervals in absolute.items():
        latest_end=-1;latest_day=None
        for start,end,day in sorted(intervals):
            if start<latest_end and day!=latest_day:
                issues.append(f'{name}: 날짜가 다른 시간외근무 기록이 겹칩니다.');break
            if end>latest_end:latest_end,latest_day=end,day
    out=[]
    for rownum,row in payroll:
        name=str(row[2]).strip();errors=[];warnings=[];attention=[]
        edits=store.get_pref('payedit:'+store.period+':'+name,{})
        earned={}
        for label,index in PAY_FIELDS:
            raw=edits.get(label,row[index]);earned[label]=amount(raw,label,errors,required=label in ('기본급','정액급식비'))
        meal_exempt=amount(edits.get('비과세급식비',min(earned['정액급식비'],200000)),'비과세 급식비',errors)
        if meal_exempt<0 or meal_exempt>earned['정액급식비'] or meal_exempt>200000:
            errors.append('비과세 급식비는 지급액 이하이며 200,000원을 넘을 수 없습니다.')
        meal_ordinary=amount(edits.get('통상급식비',min(160000,earned['정액급식비'])),'통상급식비',errors)
        if meal_ordinary<0 or meal_ordinary>earned['정액급식비']:
            errors.append('통상급식비는 급식비 지급액 이하의 양수여야 합니다.')
        ordinary_salary=earned['기본급']+meal_ordinary+earned['직급보조비']+earned['특정업무수행경비']
        if name==POLICY['manager_name'] and '관리수당' not in edits:
            earned['관리수당']=won_down_10(Decimal(ordinary_salary)*Decimal('.09'))
        buckets=defaultdict(int);day_details=[]
        leave_minutes=store.get_pref('comp_leave:'+store.period+':'+name,0)
        if name not in EXCLUDED:
            value={'fixed':0,'actual':0,'total':0}
            for (day,employee),records in groups.items():
                if employee!=name:continue
                cfg=store.get_pref('day:'+day+':'+name,{})
                try:
                    breaks=[(minute(a),minute(b,end=True)) for a,b in cfg.get('breaks',[])] if cfg.get('breaks') else None
                    result=calculate_day(records,holiday=override_from_config(cfg),breaks=breaks,include_zero=cfg.get('include_zero',False),deduction_override=cfg.get('deduction_override'),buckets_override=cfg.get('buckets_override'))
                except ValueError as e:errors.append(f'{day}: {e}');continue
                errors.extend(f'{day}: {e}' for e in result['blocked'])
                warnings.extend(f'{day}: {w}' for w in result['warnings'])
                for warning in result['warnings']:
                    level=warning_level(warning)
                    if level=='주의':attention.append({'day':day,'message':warning,'reviewed':bool(cfg.get('reviewed',False))})
                    elif level=='미분류':errors.append(f'{day}: 분류되지 않은 시간외 경고를 확인하세요: {warning}')
                if result['blocked']:continue
                for percent,mins in result['buckets'].items():buckets[percent]+=mins
                day_details.append((day,result))
            try:
                fixed=store.get_pref('fixed:'+store.period+':'+name,600)
                value=overtime_allowance(earned['기본급'],meal_ordinary,earned['직급보조비'],earned['특정업무수행경비'],
                                         dict(buckets),fixed_minutes=fixed,fixed_override=edits.get('정액시간외금액'),leave_minutes=leave_minutes)
                if leave_minutes and '시간외근무수당' in edits:
                    errors.append('보상휴가 전환과 시간외근무수당 직접 입력을 동시에 적용할 수 없습니다. 직접 입력을 해제하세요.')
                earned['시간외근무수당']=amount(value['total'] if leave_minutes else edits.get('시간외근무수당',value['total']),'시간외근무수당',errors)
                if earned['시간외근무수당']!=value['total']:
                    adjusted=earned['시간외근무수당']-value['fixed']
                    if adjusted<0:errors.append('시간외수당 직접 입력액이 정액시간외 금액보다 작습니다.')
                    else:value['actual']=adjusted;value['total']=earned['시간외근무수당']
            except ValueError as e:errors.append(str(e));earned['시간외근무수당']=0
        else:
            earned['시간외근무수당']=0;value={'fixed':0,'actual':0,'total':0};buckets={}
            if leave_minutes:errors.append('시간외수당 제외 대상은 보상휴가로 전환할 수 없습니다.')
        gross=sum(earned.values())
        ins=insured.get(name,{'금액':{},'상태':['보험 대조 오류']})
        errors.extend(ins['상태']);deductions={}
        for label,index in INS_FIELDS:
            val=edits.get(label,ins['금액'].get(label,row[index]))
            deductions[label]=amount(val,label,errors,required=True)
        try:
            if pay_date.strftime('%Y-%m')!=store.period:raise ValueError('급여 지급일과 급여월이 일치하지 않습니다.')
            if earned['상여금'] and ('소득세' not in edits or '지방소득세' not in edits):
                errors.append('상여금에 따른 원천징수액을 확인하고 소득세·지방소득세를 직접 입력하세요.')
            tax=withholding(max(0,gross-meal_exempt),pay_date,store.get_pref('tax:'+name,100))
            for label in ('소득세','지방소득세'):
                deductions[label]=amount(edits.get(label,tax[label]),label,errors,required=True)
        except (ValueError,AttributeError) as e:
            errors.append(str(e));deductions.update({'소득세':0,'지방소득세':0})
        out.append({'name':name,'department':row[1] or '', 'row':rownum,'earnings':earned,'deductions':deductions,
                    'gross':gross,'deduct':sum(deductions.values()),'net':gross-sum(deductions.values()),
                    'ordinary':value,'ordinary_salary':ordinary_salary,'ordinary_meal':meal_ordinary,
                    'ordinary_meal_custom':'통상급식비' in edits,'fixed_minutes':fixed if name not in EXCLUDED else 0,
                    'buckets':dict(buckets),'days':day_details,'warnings':warnings,'attention':attention,'issues':errors})
    return {'period':store.period,'employees':out,'issues':issues,
            'gross':sum(r['gross'] for r in out),'deduct':sum(r['deduct'] for r in out),'net':sum(r['net'] for r in out),
            'ready':bool(out) and not issues and not any(r['issues'] for r in out)}
