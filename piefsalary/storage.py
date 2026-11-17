"""로컬 자료 저장 및 엑셀 입력. 원본 파일을 변경하지 않는다."""
import json
import os
import shutil
import sqlite3
from datetime import datetime, date, time
from pathlib import Path
from openpyxl import load_workbook


def default_dir():
    base = os.environ.get('LOCALAPPDATA')
    return Path(base) / 'PIEFSalary' if base else Path.home() / '.piefsalary'


def json_value(v):
    if isinstance(v, (date, datetime, time)):
        return v.isoformat()
    return v


class Store:
    def __init__(self, path=None):
        self.on_change=None
        self.path = Path(path) if path else default_dir()
        self.path.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(self.path / 'work.sqlite3')
        self.db.executescript('''
          CREATE TABLE IF NOT EXISTS sources (
            kind TEXT PRIMARY KEY, filename TEXT NOT NULL, imported_at TEXT NOT NULL);
          CREATE TABLE IF NOT EXISTS records (
            kind TEXT NOT NULL, row_number INTEGER NOT NULL, payload TEXT NOT NULL,
            PRIMARY KEY(kind, row_number));
          CREATE TABLE IF NOT EXISTS preferences (key TEXT PRIMARY KEY, value TEXT NOT NULL);
          CREATE TABLE IF NOT EXISTS period_sources (
            period TEXT NOT NULL, kind TEXT NOT NULL, filename TEXT NOT NULL, imported_at TEXT NOT NULL,
            PRIMARY KEY(period,kind));
          CREATE TABLE IF NOT EXISTS period_records (
            period TEXT NOT NULL, kind TEXT NOT NULL, row_number INTEGER NOT NULL, payload TEXT NOT NULL,
            PRIMARY KEY(period,kind,row_number));
          CREATE TABLE IF NOT EXISTS periods (period TEXT PRIMARY KEY, created_at TEXT NOT NULL);
        ''')
        self.db.commit()
        self.period = self.get_pref('pay_month', date.today().strftime('%Y-%m'))
        self._validate_period(self.period)
        legacy_has_data=bool(self.db.execute('SELECT 1 FROM sources LIMIT 1').fetchone())
        # Migrate the prototype's single working set once, leaving settings and
        # contact data intact. Existing period data is never overwritten.
        with self.db:
            self.db.execute('INSERT OR IGNORE INTO periods VALUES (?,?)',(self.period,datetime.now().isoformat(timespec='seconds')))
            self.db.execute('INSERT OR IGNORE INTO period_sources SELECT ?,kind,filename,imported_at FROM sources',(self.period,))
            self.db.execute('INSERT OR IGNORE INTO period_records SELECT ?,kind,row_number,payload FROM records',(self.period,))
            self.db.execute('DELETE FROM sources')
            self.db.execute('DELETE FROM records')
            self.db.execute("INSERT OR IGNORE INTO preferences SELECT 'period:' || ? || ':' || key,value FROM preferences WHERE key LIKE 'day:%' OR key LIKE 'record:%'",(self.period,))
        old=self.path/'template.xlsx'; new=self.template_path()
        if legacy_has_data and old.exists() and not new.exists():
            new.parent.mkdir(parents=True,exist_ok=True)
            shutil.copyfile(old,new)

    @staticmethod
    def _validate_period(period):
        try:
            if len(period)!=7 or date.fromisoformat(period+'-01').strftime('%Y-%m')!=period:raise ValueError
        except (ValueError,TypeError):raise ValueError('급여월은 YYYY-MM 형식이어야 합니다.') from None

    def template_path(self, period=None):
        return self.path/'templates'/f'{period or self.period}.xlsx'

    def set_period(self, period, carry_payroll=True):
        self._validate_period(period)
        if period==self.period:return
        old=self.period
        exists=self.db.execute('SELECT 1 FROM periods WHERE period=?',(period,)).fetchone()
        empty=not self.db.execute('SELECT 1 FROM period_sources WHERE period=? LIMIT 1',(period,)).fetchone()
        if empty and carry_payroll and self.template_path(old).exists() and not self.template_path(period).exists():
            self.template_path(period).parent.mkdir(parents=True,exist_ok=True)
            shutil.copyfile(self.template_path(old),self.template_path(period))
        with self.db:
            if not exists:
                self.db.execute('INSERT INTO periods VALUES (?,?)',(period,datetime.now().isoformat(timespec='seconds')))
            if empty and carry_payroll:
                self.db.execute("INSERT INTO period_sources SELECT ?,kind,filename,imported_at FROM period_sources WHERE period=? AND kind='payroll'",(period,old))
                self.db.execute("INSERT INTO period_records SELECT ?,kind,row_number,payload FROM period_records WHERE period=? AND kind='payroll'",(period,old))
            self.db.execute('INSERT OR REPLACE INTO preferences VALUES (?,?)',('pay_month',json.dumps(period)))
        self.period=period
        self._changed()

    def _changed(self):
        if self.on_change:self.on_change()

    def list_periods(self):
        return [r[0] for r in self.db.execute('SELECT period FROM periods ORDER BY period DESC')]

    def has_relevant_adjustments(self,kind):
        if kind in ('payroll','overtime'):
            prefixes=([f'payedit:{self.period}:',f'fixed:{self.period}:'] if kind=='payroll'
                      else [f'period:{self.period}:day:',f'period:{self.period}:record:',f'comp_leave:{self.period}:'])
            return any(self.db.execute('SELECT 1 FROM preferences WHERE substr(key,1,?)=? LIMIT 1',(len(p),p)).fetchone() for p in prefixes)
        labels={'health':('건강보험','장기요양보험'),'pension':('국민연금',),'employment':('고용보험',)}.get(kind,())
        prefix=f'payedit:{self.period}:'
        rows=self.db.execute('SELECT value FROM preferences WHERE substr(key,1,?)=?',(len(prefix),prefix)).fetchall()
        return any(any(label in json.loads(value) for label in labels) for value, in rows)

    def replace(self, kind, filename, rows):
        with self.db:
            if kind=='overtime':
                for prefix in (f'period:{self.period}:day:',f'period:{self.period}:record:',f'comp_leave:{self.period}:'):
                    self.db.execute('DELETE FROM preferences WHERE substr(key,1,?)=?',(len(prefix),prefix))
            if kind=='payroll':
                for prefix in (f'payedit:{self.period}:',f'fixed:{self.period}:'):
                    self.db.execute('DELETE FROM preferences WHERE substr(key,1,?)=?',(len(prefix),prefix))
            if kind in ('health','pension','employment'):
                labels={'health':('건강보험','장기요양보험'),'pension':('국민연금',),'employment':('고용보험',)}[kind]
                prefix=f'payedit:{self.period}:'
                previous=self.db.execute('SELECT key,value FROM preferences WHERE substr(key,1,?)=?',(len(prefix),prefix)).fetchall()
                for key,value in previous:
                    edits=json.loads(value)
                    for label in labels:edits.pop(label,None)
                    self.db.execute('UPDATE preferences SET value=? WHERE key=?',(json.dumps(edits,ensure_ascii=False),key))
            self.db.execute('DELETE FROM period_records WHERE period=? AND kind=?', (self.period,kind))
            self.db.executemany('INSERT INTO period_records VALUES (?, ?, ?, ?)',
                [(self.period,kind,i,json.dumps([json_value(v) for v in row],ensure_ascii=False)) for i,row in rows])
            self.db.execute('INSERT OR REPLACE INTO period_sources VALUES (?, ?, ?, ?)',
                            (self.period,kind,Path(filename).name,datetime.now().isoformat(timespec='seconds')))
        self._changed()

    def rows(self, kind):
        return [(i, json.loads(s)) for i,s in self.db.execute(
            'SELECT row_number,payload FROM period_records WHERE period=? AND kind=? ORDER BY row_number', (self.period,kind))]

    def sources(self):
        return self.db.execute('SELECT kind,filename,imported_at FROM period_sources WHERE period=? ORDER BY kind',(self.period,)).fetchall()

    def set_pref(self, key, value):
        if key.startswith(('day:','record:')):key=f'period:{self.period}:{key}'
        with self.db:
            self.db.execute('INSERT OR REPLACE INTO preferences VALUES (?,?)',
                            (key, json.dumps(value, ensure_ascii=False)))
        self._changed()

    def confirm_overtime_days(self, days):
        """기존 날짜별 수정값을 보존하며 선택한 검토 확인을 한 트랜잭션에 저장한다."""
        with self.db:
            for day,name in days:
                key=f'period:{self.period}:day:{day}:{name}'
                row=self.db.execute('SELECT value FROM preferences WHERE key=?',(key,)).fetchone()
                cfg=json.loads(row[0]) if row else {}
                cfg['reviewed']=True
                self.db.execute('INSERT OR REPLACE INTO preferences VALUES (?,?)',(key,json.dumps(cfg,ensure_ascii=False)))
        if days:self._changed()

    def get_pref(self, key, default=None):
        if key.startswith(('day:','record:')):key=f'period:{self.period}:{key}'
        row = self.db.execute('SELECT value FROM preferences WHERE key=?', (key,)).fetchone()
        return json.loads(row[0]) if row else default

    def import_file(self, kind, filename):
        if kind not in ('payroll', 'overtime', 'health', 'pension', 'employment'):
            raise ValueError('지원하지 않는 자료 종류입니다')
        wb = load_workbook(filename, read_only=True, data_only=True)
        try:
            if kind == 'payroll':
                if '급여 상세내역(최종)' not in wb.sheetnames:
                    raise ValueError('급여 상세내역(최종) 시트를 찾을 수 없습니다.')
                sheet = wb['급여 상세내역(최종)']
                rows = [(i, list(r)) for i,r in enumerate(sheet.iter_rows(min_row=3, max_row=49, max_col=32, values_only=True), 3)
                        if r[0] in ('정규직','기타직','공무직','계약직') and r[2]]
            elif kind == 'overtime':
                sheet = wb.active; sheet.reset_dimensions()
                data = list(sheet.iter_rows(max_col=16, values_only=True))
                if not data or tuple(data[0][:3]) != ('No','이름','부서'):
                    raise ValueError('시간외근무 파일의 열 이름을 확인하세요.')
                rows = [(i,r) for i,r in enumerate(data[1:], 2) if r[0] is not None and str(r[0]).isdigit()]
            else:
                sheet = wb.active; sheet.reset_dimensions()
                data = list(sheet.iter_rows(values_only=True))
                headers = {'health': (0, '고지년월', '성명'),
                           'pension': (2, '고지년월', '성명'),
                           'employment': (1, '순번', '근로자명')}
                head, a, b = headers[kind]
                if len(data) <= head or a not in data[head] or b not in data[head]:
                    raise ValueError('선택한 보험 종류와 파일 열 이름이 일치하지 않습니다.')
                if kind == 'health':
                    rows = [(i,r) for i,r in enumerate(data[1:],2) if len(r)>6 and r[0] and r[6]]
                elif kind == 'pension':
                    rows = [(i,r) for i,r in enumerate(data[3:],4) if len(r)>2 and r[0] and r[2]]
                else:
                    rows = [(i,r) for i,r in enumerate(data[2:],3) if r[0] is not None and str(r[0]).isdigit()]
            if not rows:
                raise ValueError('읽을 수 있는 데이터가 없습니다.')
            # 보험대조에 쓰지 않는 주민번호·생년월일·원부번호는 DB에 저장하지 않는다.
            sensitive = {'health': (5,7), 'pension': (3,), 'employment': (3,4)}
            if kind in sensitive:
                sanitized=[]
                for number, row in rows:
                    row=list(row)
                    for index in sensitive[kind]:
                        if index < len(row):row[index]=None
                    sanitized.append((number,row))
                rows=sanitized
        finally:
            wb.close()
        # Preserve the original file byte-for-byte. This copy is not used to
        # claim export is supported until workbook fidelity has been verified.
        if kind == 'payroll':
            dest=self.template_path();dest.parent.mkdir(parents=True,exist_ok=True)
            temp = dest.with_suffix('.tmp')
            shutil.copyfile(filename, temp)
            os.replace(temp, dest)
        self.replace(kind, filename, rows)
        return len(rows)
