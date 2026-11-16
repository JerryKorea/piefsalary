"""Export an allowlisted diagnostic snapshot without employee or payroll data."""
from collections import Counter, deque
from datetime import date, datetime, timezone
import json
import platform
import re
from pathlib import Path
from .calculation import calculate_month,warning_level
from .policy import POLICY
from .update import current_build

# Codes only: never place source error text, filenames, paths or records in a report.
REASONS=(
    ('출근기록 누락','CLOCK_IN_MISSING'),('퇴근기록 누락','CLOCK_OUT_MISSING'),
    ('퇴근시각이 신청 시작보다','CLOCK_OUT_BEFORE_START'),('원본 인정 0분','SOURCE_ZERO_EXCLUDED'),
    ('날짜가 다른 시간외근무 기록이 겹칩니다','OVERTIME_OVERLAP_DATES'),('같은 날 신청 구간이 겹칩니다','OVERTIME_OVERLAP_DAY'),
    ('자정을 넘는 근무의 가산율별','OVERNIGHT_RATES_REQUIRED'),('자정을 넘는','OVERNIGHT_NOTICE'),
    ('근로자의 날 적용 여부','LABOUR_DAY_CLASSIFICATION_REQUIRED'),('새벽근무 구분','EARLY_MORNING_CLASSIFICATION_REQUIRED'),
    ('휴일근무 구분','HOLIDAY_CLASSIFICATION_CONFLICT'),('공휴일 자료가 없어','HOLIDAY_YEAR_UNSUPPORTED'),
    ('휴게시간 구간','BREAK_INTERVAL_INVALID'),('휴게시간이 근무 구간','BREAK_INTERVAL_INVALID'),
    ('휴게시간 합계','BREAK_TOTAL_MISMATCH'),('공제시간을 확인','BREAK_DEDUCTION_INVALID'),
    ('직접 입력한 인정시간','MANUAL_MINUTES_INVALID'),('가산율 계산을 위해','BREAK_INTERVAL_REQUIRED'),
    ('급여대장에 없는 시간외근무자','OVERTIME_EMPLOYEE_UNMATCHED'),('동명이인','EMPLOYEE_NAME_DUPLICATE'),('이름 중복','EMPLOYEE_NAME_DUPLICATE'),
    ('시간외 엑셀','OVERTIME_SOURCE_INVALID'),('근무일자를 확인','WORK_DATE_INVALID'),('신청 시작과 종료가 같습니다','APPLICATION_TIMES_EQUAL'),
    ('시간을 HH:MM','TIME_FORMAT_INVALID'),('올바르지 않은 시간','TIME_FORMAT_INVALID'),('인정시간 형식','ACCEPTED_TIME_FORMAT_INVALID'),
    ('보험','INSURANCE_REVIEW'),('국민연금','INSURANCE_REVIEW'),('건강','INSURANCE_REVIEW'),('고용','INSURANCE_REVIEW'),
    ('급식비','MEAL_AMOUNT_REVIEW'),('기본급','BASE_PAY_REVIEW'),('상여금','BONUS_TAX_REVIEW'),
    ('지급일','PAY_DATE_INVALID'),('간이세액','TAX_TABLE_UNAVAILABLE'),('세액표','TAX_TABLE_UNAVAILABLE'),
    ('세액 적용 비율','TAX_RATE_INVALID'),('과세 월급여','TAXABLE_PAY_INVALID'),
    ('보상휴가','COMPENSATORY_LEAVE_REVIEW'),('수당 직접 입력액','OVERTIME_PAY_OVERRIDE_INVALID'),('정액시간외','FIXED_OVERTIME_INVALID'),
    ('계좌','ACCOUNT_REVIEW'),('이체','ACCOUNT_REVIEW'),('채주별','ACCOUNT_REVIEW'),('분할 지급액','ACCOUNT_REVIEW'),('주계좌','ACCOUNT_REVIEW'),('차인지급액','ACCOUNT_REVIEW'),('은행명','ACCOUNT_REVIEW'),
    ('기관별 시간외수당 제외 정책','LOCAL_POLICY_MISSING'),('급여 기본값 파일','PAYROLL_SOURCE_MISSING'),('시간외근무 파일','OVERTIME_SOURCE_MISSING'),
    ('토큰이 유효하지 않거나','UPDATE_TOKEN_INVALID'),('GitHub가 접근을 거부','UPDATE_ACCESS_DENIED'),('업데이트 저장소 또는 파일','UPDATE_RESOURCE_NOT_FOUND'),
    ('업데이트 서버에 연결','UPDATE_CONNECTION_FAILED'),('업데이트 서버 오류','UPDATE_SERVER_ERROR'),('무결성','UPDATE_INTEGRITY_FAILED'),
    ('설치 파일을 찾지 못','UPDATE_ARTIFACT_UNAVAILABLE'),('업데이트 연결','UPDATE_SETTINGS_ERROR'),
    ('명세서','PAYSLIP_REVIEW'),('이메일','EMAIL_REVIEW'),('생년월일','BIRTH_DATE_REVIEW'),
    ('급여 자료가 변경','CALCULATION_STALE'),('급여 검토가 완료되지','PAYROLL_NOT_READY'),
    ('서식을 찾지 못','TEMPLATE_STRUCTURE_INVALID'),('시트를 찾지 못','TEMPLATE_STRUCTURE_INVALID'),('열 이름','SOURCE_COLUMNS_INVALID'),('읽을 수 있는 데이터가 없습니다','SOURCE_EMPTY'),('원본 파일','TEMPLATE_FILE_ERROR'),
)
STAGES={'import_payroll','import_overtime','import_health','import_pension','import_employment',
        'calculation','payroll_export','payslip','delivery','update_check','update_download','update_install','backup','restore'}
EXCEPTION_TYPES={'ValueError','TypeError','KeyError','IndexError','OSError','PermissionError','FileNotFoundError',
                 'RuntimeError','TimeoutError','BadZipFile','OperationalError','IntegrityError'}

def reason_code(value):
    text=str(value)
    for needle,code in REASONS:
        if needle in text:return code
    return 'UNCLASSIFIED'

def counts(values):
    return dict(sorted(Counter(reason_code(value) for value in values).items()))

class Diagnostics:
    def __init__(self,directory=None):
        self.events=deque(maxlen=30);self.path=Path(directory)/'diagnostic-events.json' if directory else None
        if self.path:
            try:
                data=json.loads(self.path.read_text(encoding='utf-8'))
                allowed_codes={code for _,code in REASONS}|{'UNCLASSIFIED'}
                for item in data[-30:]:
                    timestamp=item.get('time_utc','')
                    if (item.get('stage') in STAGES and item.get('reason') in allowed_codes and
                        item.get('exception_type') in EXCEPTION_TYPES|{'Message','Other'} and
                        re.fullmatch(r'\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\+00:00',timestamp)):
                        self.events.append({'stage':item['stage'],'reason':item['reason'],'exception_type':item['exception_type'],'time_utc':timestamp})
            except (OSError,ValueError,TypeError,AttributeError):pass
    def record(self,stage,error):
        if stage not in STAGES:raise ValueError('지원하지 않는 진단 단계입니다.')
        kind=type(error).__name__ if isinstance(error,BaseException) else 'Message'
        if kind not in EXCEPTION_TYPES and kind!='Message':kind='Other'
        self.events.append({'stage':stage,'reason':reason_code(error),'exception_type':kind,
                            'time_utc':datetime.now(timezone.utc).isoformat(timespec='seconds')})
        if self.path:
            try:self.path.write_text(json.dumps(list(self.events),ensure_ascii=True),encoding='utf-8')
            except OSError:pass
    def snapshot(self,store,pay_date_text):
        # Only explicit numeric counts, booleans and allowlisted codes cross this boundary.
        system=platform.system();system=system if system in ('Windows','Linux','Darwin') else 'Other'
        release=platform.release();release=release if re.fullmatch(r'[0-9.]{1,32}',release) else None
        report={'schema':'pief-diagnostic-v1','created_utc':datetime.now(timezone.utc).isoformat(timespec='seconds'),
                'build_number':current_build(),'platform':{'system':system,'release':release},
                'sources':{},'policy_configured':bool(POLICY.get('configured')),'events':list(self.events)}
        try:
            marker=(store.path/'update-install-result.txt').read_text(encoding='ascii').strip()
            if marker=='UPDATE_INSTALL_FAILED':report['update_install_result']='UPDATE_INSTALL_FAILED'
        except (OSError,UnicodeError):pass
        try:
            for kind in ('payroll','overtime','health','pension','employment'):
                report['sources'][kind]={'rows':len(store.rows(kind))}
            report['template_available']=store.template_path().is_file()
        except Exception as e:
            report['calculation']={'state':'source_snapshot_failed','exception_type':type(e).__name__ if type(e).__name__ in EXCEPTION_TYPES else 'Other'}
            return report
        try:pay_date=date.fromisoformat(pay_date_text.strip())
        except (ValueError,AttributeError,TypeError):
            report['calculation']={'state':'pay_date_missing_or_invalid'};return report
        if pay_date.strftime('%Y-%m')!=store.period:
            report['calculation']={'state':'pay_date_period_mismatch'};return report
        try:
            result=calculate_month(store,pay_date)
            employee_issues=[v for e in result['employees'] for v in e['issues']]
            warnings=[v for e in result['employees'] for v in e['warnings']]
            levels=Counter(warning_level(v) for v in warnings)
            report['calculation']={'state':'ready' if result['ready'] else 'blocked',
                'employee_count':len(result['employees']),'global_issue_codes':counts(result['issues']),
                'employee_issue_codes':counts(employee_issues),'warning_codes':counts(warnings),
                'attention_count':sum(len(e.get('attention',[])) for e in result['employees']),
                'unreviewed_attention_count':sum(not a.get('reviewed',False) for e in result['employees'] for a in e.get('attention',[])),
                'warning_levels':{'attention':levels.get('주의',0),'info':levels.get('안내',0),'unclassified':levels.get('미분류',0)}}
        except Exception as e:
            report['calculation']={'state':'snapshot_failed','reason':reason_code(e),'exception_type':type(e).__name__ if type(e).__name__ in EXCEPTION_TYPES else 'Other'}
        return report
    def write(self,path,store,pay_date_text):
        report=self.snapshot(store,pay_date_text)
        with open(path,'w',encoding='utf-8') as output:json.dump(report,output,ensure_ascii=True,indent=2)
