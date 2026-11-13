"""개인별 급여명세서 자료 검증. PDF 생성 및 전송은 아직 제공하지 않는다."""
from dataclasses import dataclass
from datetime import date
from typing import Mapping


@dataclass(frozen=True)
class OvertimeDetail:
    category: str
    minutes: int
    calculation: str


@dataclass(frozen=True)
class Payslip:
    employee: str
    pay_date: date
    period: str
    earnings: Mapping[str, int]
    deductions: Mapping[str, int]
    overtime: tuple[OvertimeDetail, ...] = ()

    def validate(self):
        problems=[]
        if not self.employee.strip():problems.append('직원 성명이 필요합니다.')
        if not isinstance(self.pay_date,date):problems.append('급여 지급일이 필요합니다.')
        if not self.period.strip():problems.append('급여 대상 기간이 필요합니다.')
        if not self.earnings:problems.append('지급 항목이 필요합니다.')
        for group,entries in [('지급',self.earnings),('공제',self.deductions)]:
            for name,value in entries.items():
                if not str(name).strip():problems.append(f'{group} 항목 이름이 필요합니다.')
                if not isinstance(value,int) or isinstance(value,bool):problems.append(f'{group} 항목은 정수 원 단위여야 합니다: {name}')
        for item in self.overtime:
            if not item.category.strip() or not item.calculation.strip():problems.append('시간외근무 종류와 산출 방법이 필요합니다.')
            if not isinstance(item.minutes,int) or isinstance(item.minutes,bool) or item.minutes<0:problems.append('시간외근무 인정시간을 확인하세요.')
        return problems

    def totals(self):
        problems=self.validate()
        if problems:raise ValueError(' / '.join(problems))
        gross=sum(self.earnings.values()); deductions=sum(self.deductions.values())
        return {'지급총액':gross,'공제총액':deductions,'차인지급액':gross-deductions}
