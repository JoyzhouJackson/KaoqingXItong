import base64
import binascii
import hashlib
import io
import json
import os
import sqlite3
import tempfile
import threading
import zipfile
from collections import Counter, defaultdict
from contextlib import contextmanager
from datetime import date, datetime, time, timedelta
from pathlib import Path

from rules import audit, gate_group, gate_success
from workbooks import parse_workbook, write_workbook


KINDS = {
    'people': '人员名单', 'gates': '闸机基础表', 'punches': '2.1 原始打卡',
    'makeup': '3.1 补卡', 'overtime': '6.4 加班', 'leave': '请假',
    'outings': '飞书外出', 'reviews': '复核回填',
}
STATUSES = {'pending': '待核实', 'missing': '待补数据', 'excluded': '已排除', 'confirmed': '确认异常'}
STATUS_BY_LABEL = {label: status for status, label in STATUSES.items()}
DAY = timedelta(days=1)
PAGE_SIZE = 60
LIMIT_FILE = 36 * 1024 * 1024
LIMIT_BACKUP = 96 * 1024 * 1024

SCHEMA = '''
CREATE TABLE IF NOT EXISTS batches(
    id INTEGER PRIMARY KEY, stamp TEXT NOT NULL, start TEXT NOT NULL, end TEXT NOT NULL,
    signature TEXT NOT NULL UNIQUE, messages TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS files(
    id INTEGER PRIMARY KEY, batch_id INTEGER NOT NULL REFERENCES batches(id),
    name TEXT NOT NULL, sha256 TEXT NOT NULL, content BLOB NOT NULL
);
CREATE TABLE IF NOT EXISTS sheets(
    id INTEGER PRIMARY KEY, file_id INTEGER NOT NULL REFERENCES files(id),
    kind TEXT NOT NULL, name TEXT NOT NULL, errors TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS entries(
    id INTEGER PRIMARY KEY, sheet_id INTEGER NOT NULL REFERENCES sheets(id),
    row_no INTEGER NOT NULL, employee TEXT NOT NULL, day TEXT NOT NULL, last_day TEXT NOT NULL,
    value TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS sheet_kind ON sheets(kind);
CREATE INDEX IF NOT EXISTS entries_sheet ON entries(sheet_id, day, last_day);
CREATE TABLE IF NOT EXISTS runs(
    id INTEGER PRIMARY KEY, stamp TEXT NOT NULL, start TEXT NOT NULL, end TEXT NOT NULL,
    last_batch INTEGER NOT NULL, metrics TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS issues(
    id TEXT PRIMARY KEY, entry TEXT NOT NULL, fingerprint TEXT NOT NULL,
    day TEXT NOT NULL, kind TEXT NOT NULL, employee TEXT NOT NULL, active INTEGER NOT NULL,
    status TEXT NOT NULL, reviewer TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '',
    reviewed_at TEXT NOT NULL DEFAULT '', run_id INTEGER NOT NULL REFERENCES runs(id)
);
CREATE INDEX IF NOT EXISTS issues_active_day ON issues(active, day);
CREATE TABLE IF NOT EXISTS review_history(
    id INTEGER PRIMARY KEY, issue_id TEXT NOT NULL REFERENCES issues(id),
    stamp TEXT NOT NULL, fingerprint TEXT NOT NULL, status TEXT NOT NULL,
    reviewer TEXT NOT NULL, note TEXT NOT NULL, entry TEXT NOT NULL
);
PRAGMA user_version=1;
'''


def dump(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


def digest(value):
    return hashlib.sha256(value).hexdigest()


def iso_day(value):
    if not isinstance(value, str) or len(value) != 10:
        raise ValueError('请选择有效日期。')
    try:
        parsed = date.fromisoformat(value)
    except ValueError as error:
        raise ValueError('请选择有效日期。') from error
    if not 2000 <= parsed.year <= 2099:
        raise ValueError('日期年份应在 2000–2099 之间。')
    return parsed


def span(start, end):
    first, last = iso_day(start), iso_day(end)
    if first > last or (last - first).days > 365:
        raise ValueError('日期范围应为 1 至 366 天，结束日期不得早于开始日期。')
    return first, last


def month_span(month):
    first = iso_day(f'{month}-01')
    last = (first.replace(day=28) + timedelta(days=4)).replace(day=1) - DAY
    return first, last


def days(first, last):
    return (first + timedelta(days=index) for index in range((last - first).days + 1))


def ranges(values):
    result = []
    for day in sorted(values):
        if result and result[-1][1] + DAY == day:
            result[-1][1] = day
        else:
            result.append([day, day])
    return result


def now():
    return datetime.now().astimezone().isoformat(timespec='seconds')


def workbook_file(file):
    if not isinstance(file, dict):
        raise ValueError('文件上传格式错误。')
    name = Path(str(file.get('name', '')).replace('\\', '/')).name[:240]
    if Path(name).suffix.lower() not in {'.xlsx', '.xlsm'}:
        raise ValueError('请上传 Excel 工作簿（.xlsx 或 .xlsm）。')
    return name, decode_file(file.get('base64'), LIMIT_FILE)


def decode_file(raw, limit):
    if not isinstance(raw, str) or not raw or len(raw) > (limit + 2) // 3 * 4:
        raise ValueError('文件为空或超出大小限制。')
    try:
        result = base64.b64decode(raw, validate=True)
    except (ValueError, binascii.Error) as error:
        raise ValueError('无法读取上传的文件。') from error
    if len(result) > limit:
        raise ValueError('文件超出大小限制。')
    return result


def inspect_zip(content, limit):
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            entries = archive.infolist()
            if len(entries) > 5000 or sum(part.file_size for part in entries) > limit:
                raise ValueError('压缩文件展开后超出大小限制。')
    except zipfile.BadZipFile as error:
        raise ValueError('文件不是有效的 ZIP 或 Excel 工作簿。') from error


def row_span(row):
    start = str(row.get('day') or row.get('start') or row.get('at') or '')[:10]
    end = str(row.get('end') or start)[:10]
    return start, end


def overlaps(row, first, last):
    start, end = row_span(row)
    return start <= last and end >= first


def time_text(value):
    if isinstance(value, list):
        return '、'.join(time_text(item) for item in value)
    if isinstance(value, str) and value[10:11] == 'T' and value[:4].isdigit():
        return value[:10] + ' ' + value[11:]
    return str(value or '')


def row_description(row):
    values = []
    for key in ('at', 'start', 'end', 'day', 'times', 'shift', 'channel', 'direction', 'result', 'reason', 'notes'):
        value = row.get(key)
        if value:
            values.append({'in': '进门', 'out': '出门'}.get(str(value), time_text(value)))
    return '｜'.join(values)


class Store:
    def __init__(self, folder):
        self.folder = Path(folder)
        self.folder.mkdir(parents=True, exist_ok=True)
        self.db = self.folder / 'attendance.sqlite3'
        self.lock = threading.RLock()
        with self.connect() as connection:
            connection.executescript(SCHEMA)

    @contextmanager
    def connect(self):
        with self.lock:
            connection = sqlite3.connect(self.db)
            connection.row_factory = sqlite3.Row
            connection.execute('PRAGMA foreign_keys=ON')
            connection.execute('PRAGMA trusted_schema=OFF')
            try:
                with connection:
                    yield connection
            finally:
                connection.close()

    def imports(self, payload):
        kind = payload.get('kind') or None
        if kind == 'auto':
            kind = None
        if kind and kind not in KINDS:
            raise ValueError('请选择支持的数据类型。')
        files = payload.get('files')
        if not isinstance(files, list) or not 1 <= len(files) <= 25:
            raise ValueError('请选择 1 至 25 个 Excel 文件。')
        if kind == 'reviews':
            first = last = date.today()
        else:
            first, last = span(payload.get('start'), payload.get('end'))

        parsed = []
        messages = []
        seen = set()
        first_day, last_day = first.isoformat(), last.isoformat()
        for item in files:
            name, content = workbook_file(item)
            sha = digest(content)
            if sha in seen:
                messages.append(f'{name}：本批内重复文件，已跳过。')
                continue
            seen.add(sha)
            inspect_zip(content, 160 * 1024 * 1024)
            try:
                outcome = parse_workbook(content, force_kind=kind)
            except Exception as error:
                if isinstance(error, ValueError):
                    raise ValueError(f'{name}：{error}') from error
                raise ValueError(f'{name}：无法读取 Excel，请确认文件可以正常打开。') from error
            if not outcome['tables']:
                raise ValueError(f'{name}：未找到匹配表头的工作表。请检查首行表头或手动指定类型。')
            tables = outcome['tables']
            if kind is None and any(table['kind'] == 'punches' for table in tables):
                other = [table['sheet'] for table in tables if table['kind'] == 'overtime']
                if other:
                    messages.append(f'{name}：2.1 工作簿的附属加班页已跳过，审核以单独导入的 6.4 为准。')
                    tables = [table for table in tables if table['kind'] != 'overtime']
            for table in tables:
                if table['kind'] == 'reviews' and kind != 'reviews':
                    raise ValueError('请从「复核」页面导入复核回填表。')
                if table['errors'] and not table['rows']:
                    raise ValueError(f'{name}｜{table["sheet"]}：{table["errors"][0]}')
                if table['kind'] not in {'reviews', 'people'}:
                    outside = next((row for row in table['rows'] if not overlaps(row, first_day, last_day)), None)
                    if outside is not None:
                        raise ValueError(f'{name}｜{table["sheet"]}：第 {outside["_row"]} 行不在所选的日期范围内。请核对导出范围后重试。')
                messages.append(f'{name}｜{table["sheet"]} · {KINDS[table["kind"]]} · {len(table["rows"])} 条')
                if table['errors']:
                    messages.extend(f'{name}｜{table["sheet"]}：{error}' for error in table['errors'][:8])
                    messages.append(f'{name}｜{table["sheet"]}：有 {len(table["errors"])} 条解析问题，本批该类审核标记待补数据。')
            parsed.append((name, content, sha, tables))

        signature = digest(dump([kind, first_day, last_day, sorted(seen)]).encode('utf-8'))
        with self.connect() as connection:
            existing = connection.execute('SELECT id FROM batches WHERE signature=?', (signature,)).fetchone()
            if existing:
                return {'messages': ['相同文件和日期范围已导入，未重复计入。'], 'id': existing['id'], 'duplicate': True}
            if payload.get('preview') is True:
                return {'messages': messages, 'preview': True}
            if kind == 'reviews':
                applied = 0
                for name, _, _, tables in parsed:
                    for table in tables:
                        for row in table['rows']:
                            try:
                                self._review(connection, row)
                                applied += 1
                            except ValueError as error:
                                messages.append(f'{name} 第 {row["_row"]} 行：{error}')
                messages.insert(0, f'已回填 {applied} 条复核结果。')
            batch = connection.execute(
                'INSERT INTO batches(stamp,start,end,signature,messages) VALUES(?,?,?,?,?)',
                (now(), first_day, last_day, signature, dump(messages)),
            ).lastrowid
            for name, content, sha, tables in parsed:
                file_id = connection.execute('INSERT INTO files(batch_id,name,sha256,content) VALUES(?,?,?,?)', (batch, name, sha, content)).lastrowid
                for table in tables:
                    sheet_id = connection.execute('INSERT INTO sheets(file_id,kind,name,errors) VALUES(?,?,?,?)', (file_id, table['kind'], table['sheet'], dump(table['errors']))).lastrowid
                    rows = []
                    for data in table['rows']:
                        row = dict(data)
                        row_no = row.pop('_row')
                        start_day, end_day = row_span(row)
                        rows.append((sheet_id, row_no, row.get('employee', ''), start_day, end_day, dump(row)))
                    connection.executemany('INSERT INTO entries(sheet_id,row_no,employee,day,last_day,value) VALUES(?,?,?,?,?,?)', rows)
        return {'messages': messages, 'id': batch, 'duplicate': False}

    def _catalog(self, connection):
        return connection.execute('''
            SELECT s.*, f.name AS file, f.batch_id, b.start, b.end
            FROM sheets s JOIN files f ON s.file_id=f.id JOIN batches b ON f.batch_id=b.id
            WHERE s.kind!='reviews' ORDER BY b.id,s.id
        ''').fetchall()

    def _active(self, connection, first, last):
        groups = defaultdict(list)
        for item in self._catalog(connection):
            groups[item['kind'], item['batch_id']].append(item)
        calendar = defaultdict(dict)
        clean = {}
        for (kind, batch_id), sheets in groups.items():
            start = date.fromisoformat(sheets[0]['start'])
            end = date.fromisoformat(sheets[0]['end'])
            clean[kind, batch_id] = all(not json.loads(sheet['errors']) for sheet in sheets)
            if kind == 'people':
                # A roster is effective from the selected start until a newer effective roster.
                for day in days(max(first, start), last):
                    previous = calendar[kind].get(day)
                    if not previous or groups[kind, previous][0]['start'] <= sheets[0]['start']:
                        calendar[kind][day] = batch_id
            else:
                for day in days(max(first, start), min(last, end)):
                    calendar[kind][day] = batch_id

        active_days = defaultdict(set)
        for kind, selected in calendar.items():
            for day, batch_id in selected.items():
                active_days[kind, batch_id].add(day)
        data = defaultdict(list)
        roster = defaultdict(list)
        evidence = {}
        seen = defaultdict(set)
        for (kind, batch_id), scope in active_days.items():
            for sheet in groups[kind, batch_id]:
                for entry in connection.execute('SELECT * FROM entries WHERE sheet_id=? ORDER BY row_no', (sheet['id'],)):
                    row = json.loads(entry['value'])
                    ref = f'{sheet["file"]} · {sheet["name"]} 第 {entry["row_no"]} 行（批次 {batch_id}）'
                    row['_ref'] = ref
                    if kind == 'people':
                        if row['employee'] not in seen[kind, batch_id]:
                            seen[kind, batch_id].add(row['employee'])
                            roster[batch_id].append(row)
                            evidence[ref] = {key: value for key, value in row.items() if key != '_ref'}
                        continue
                    start = date.fromisoformat(entry['day'])
                    stop = date.fromisoformat(entry['last_day'])
                    if kind == 'leave':
                        selected = {day for day in scope if start <= day <= stop}
                        for left, right in ranges(selected):
                            part = dict(row)
                            if left > start:
                                part['start'] = datetime.combine(left, time.min).isoformat()
                            if right < stop:
                                part['end'] = datetime.combine(right + DAY, time.min).isoformat()
                            self._remember(data, evidence, seen, kind, part)
                    elif start in scope:
                        self._remember(data, evidence, seen, kind, row)
        coverage = {
            kind: [(left.isoformat(), right.isoformat()) for left, right in ranges(
                day for day, batch_id in selected.items() if clean[kind, batch_id]
            )] for kind, selected in calendar.items()
        }
        return data, calendar, coverage, roster, evidence

    @staticmethod
    def _remember(data, evidence, seen, kind, row):
        reference = row['_ref']
        payload = {key: value for key, value in row.items() if key != '_ref'}
        stable = dump(payload)
        if stable not in seen[kind]:
            seen[kind].add(stable)
            data[kind].append(row)
            evidence[reference] = payload

    def analysis(self, first, last):
        context_first = first.replace(day=1)
        _, context_last = month_span(last.strftime('%Y-%m'))
        with self.connect() as connection:
            data, calendar, coverage, roster, evidence = self._active(connection, context_first, context_last)
            segments = []
            for day in days(first, last):
                roster_id = calendar['people'].get(day)
                if segments and segments[-1][0] == roster_id:
                    segments[-1][2] = day
                else:
                    segments.append([roster_id, day, day])
            found = []
            names = {}
            eligible = set()
            for roster_id, start, stop in segments:
                people = roster.get(roster_id, [])
                names.update((row['employee'], row['name']) for row in people)
                if any(day.weekday() < 5 for day in days(start, stop)):
                    eligible.update(row['employee'] for row in people)
                found.extend(audit({**data, 'people': people}, start, stop, coverage))
            last_batch = connection.execute('SELECT COALESCE(max(f.batch_id),0) FROM sheets s JOIN files f ON f.id=s.file_id WHERE s.kind!=?', ('reviews',)).fetchone()[0]
            metrics = {'eligible': sorted(eligible), 'coverage': coverage}
            run_id = connection.execute('INSERT INTO runs(stamp,start,end,last_batch,metrics) VALUES(?,?,?,?,?)', (now(), first.isoformat(), last.isoformat(), last_batch, dump(metrics))).lastrowid
            connection.execute('UPDATE issues SET active=0 WHERE day BETWEEN ? AND ?', (first.isoformat(), last.isoformat()))
            for item in found:
                self._upsert_issue(connection, run_id, item, names, evidence)
            return {'id': run_id, 'issues': len(found), 'count': len(found), 'messages': [f'审核已完成，生成 {len(found)} 条需关注的记录。']}

    @staticmethod
    def _upsert_issue(connection, run_id, item, names, evidence):
        row = dict(item)
        row.setdefault('employee', '')
        row['name'] = names.get(row['employee'], row.get('name', ''))
        identity = [row['employee'], row['day'], row['kind'], row['code'], row.get('anchor', '')]
        issue_id = 'YC-' + digest(dump(identity).encode('utf-8'))[:16].upper()
        refs = row.get('evidence') or []
        backing = [dump(evidence[ref]) if isinstance(ref, str) and ref in evidence else dump(ref) for ref in refs]
        fingerprint = digest(dump([row['detail'], sorted(backing)]).encode('utf-8'))[:20]
        row['evidence'] = [f'{ref}｜{row_description(evidence[ref])}' if isinstance(ref, str) and ref in evidence else ref for ref in refs]
        row['id'] = issue_id
        row['fingerprint'] = fingerprint
        status = row.get('status', 'pending')
        previous = connection.execute('SELECT * FROM issues WHERE id=?', (issue_id,)).fetchone()
        if previous and previous['fingerprint'] == fingerprint:
            status = previous['status']
            reviewer, note, reviewed_at = (previous[key] for key in ('reviewer', 'note', 'reviewed_at'))
        else:
            reviewer, note, reviewed_at = '', '', ''
            if previous and previous['reviewed_at']:
                row['previous_review'] = f'依据有变化。原复核：{STATUSES.get(previous["status"], "")} · {previous["reviewer"]} · {previous["note"]}'
        connection.execute('''
            INSERT INTO issues(id,entry,fingerprint,day,kind,employee,active,status,reviewer,note,reviewed_at,run_id)
            VALUES(?,?,?,?,?,?,1,?,?,?,?,?)
            ON CONFLICT(id) DO UPDATE SET entry=excluded.entry,fingerprint=excluded.fingerprint,
            active=1,status=excluded.status,reviewer=excluded.reviewer,note=excluded.note,
            reviewed_at=excluded.reviewed_at,run_id=excluded.run_id
        ''', (issue_id, dump(row), fingerprint, row['day'], row['kind'], row['employee'], status, reviewer, note, reviewed_at, run_id))

    def _review(self, connection, row):
        issue_id = str(row.get('id') or row.get('issue_id') or '')
        status = str(row.get('status') or '').strip()
        status = STATUS_BY_LABEL.get(status, status)
        reviewer = str(row.get('reviewer') or '').strip()
        note = str(row.get('note') or '').strip()
        if status not in STATUSES:
            raise ValueError('请选择有效的复核状态。')
        if not reviewer or len(reviewer) > 80 or len(note) > 2500:
            raise ValueError('请填写复核人，备注最多 2500 个字符。')
        if status in {'confirmed', 'excluded'} and not note:
            raise ValueError('请填写确认或排除的依据。')
        issue = connection.execute('SELECT * FROM issues WHERE id=? AND active=1', (issue_id,)).fetchone()
        if not issue:
            raise ValueError('找不到当前异常，请重新导出复核表。')
        version = row.get('fingerprint')
        if version and version != issue['fingerprint']:
            raise ValueError('异常证据已变化，请重新查看或导出复核表。')
        stamp = now()
        connection.execute('UPDATE issues SET status=?,reviewer=?,note=?,reviewed_at=? WHERE id=?', (status, reviewer, note, stamp, issue_id))
        connection.execute('INSERT INTO review_history(issue_id,stamp,fingerprint,status,reviewer,note,entry) VALUES(?,?,?,?,?,?,?)',
                           (issue_id, stamp, issue['fingerprint'], status, reviewer, note, issue['entry']))
        return {'id': issue_id, 'status': status, 'reviewer': reviewer, 'note': note, 'reviewed_at': stamp}

    def review(self, row):
        with self.connect() as connection:
            return self._review(connection, row)

    @staticmethod
    def _issues(connection, first, last):
        result = []
        for stored in connection.execute('SELECT * FROM issues WHERE active=1 AND day BETWEEN ? AND ? ORDER BY day DESC,employee,kind,id', (first.isoformat(), last.isoformat())):
            row = json.loads(stored['entry'])
            row.update((key, stored[key]) for key in ('status', 'reviewer', 'note', 'reviewed_at', 'fingerprint'))
            result.append(row)
        return result

    @staticmethod
    def _page(rows, page):
        try:
            page = max(1, int(page or 1))
        except (ValueError, TypeError):
            page = 1
        offset = (page - 1) * PAGE_SIZE
        return {'rows': rows[offset:offset + PAGE_SIZE], 'total': len(rows), 'page': page, 'page_size': PAGE_SIZE}

    def issues(self, first, last, params):
        query = params.get('q', '').strip().casefold()
        with self.connect() as connection:
            rows = self._issues(connection, first, last)
            for row in rows:
                row['kind_label'] = KINDS.get(row['kind'], row['kind'])
            filtered = [row for row in rows if (not params.get('kind') or row['kind'] == params['kind'])
                        and (not params.get('status') or row['status'] == params['status'])
                        and (not query or query in f'{row["employee"]} {row["name"]} {row["title"]} {row["id"]}'.casefold())]
            return self._page(filtered, params.get('page'))

    def records(self, first, last, params):
        kind = params.get('kind') or 'gates'
        if kind not in KINDS or kind == 'reviews':
            raise ValueError('请选择有效的记录类型。')
        query = params.get('q', '').strip().casefold()
        with self.connect() as connection:
            data, calendar, _, roster, _ = self._active(connection, first, last)
            names = {}
            people = {}
            for batch_id in dict.fromkeys(calendar['people'].values()):
                people.update((row['employee'], row) for row in roster[batch_id])
                names.update((row['employee'], row['name']) for row in roster[batch_id])
            rows = list(people.values()) if kind == 'people' else data[kind]
            result = []
            for entry in rows:
                row = {**entry, 'name': entry.get('name') or names.get(entry['employee'], '')}
                if query and query not in f'{row["employee"]} {row["name"]}'.casefold():
                    continue
                result.append(row)
            result.sort(key=lambda row: (row.get('start') or row.get('at') or row.get('day') or '', row['employee']), reverse=True)
            return self._page(result, params.get('page'))

    def _summary(self, connection, first, last):
        data, calendar, coverage, roster, _ = self._active(connection, first, last)
        all_issues = self._issues(connection, first, last)
        counts = Counter(row['status'] for row in all_issues)
        people = {row['employee'] for batch_id in calendar['people'].values() for row in roster[batch_id]}
        checks = {kind: len(data[kind]) for kind in KINDS if kind not in {'people', 'reviews'}}
        runs = connection.execute('SELECT * FROM runs WHERE start<=? AND end>=? ORDER BY id', (last.isoformat(), first.isoformat())).fetchall()
        daily_run = {}
        for run in runs:
            for day in days(max(first, date.fromisoformat(run['start'])), min(last, date.fromisoformat(run['end']))):
                daily_run[day] = run
        current_days = {day for day, run in daily_run.items()
                        if max(sources.get(day, 0) for sources in calendar.values()) <= run['last_batch']}
        stale = len(current_days) != len(daily_run)
        weekday_scope = {day for day in days(first, last) if day.weekday() < 5}
        pending_dates = weekday_scope - current_days
        run_info = None
        if runs:
            run_info = {'start': min(daily_run).isoformat(), 'end': max(daily_run).isoformat(), 'at': runs[-1]['stamp'],
                        'ranges': [(left.isoformat(), right.isoformat()) for left, right in ranges(current_days)],
                        'pending_days': len(pending_dates)}
        gate_days = {day for left, right in coverage.get('gates', []) for day in days(date.fromisoformat(left), date.fromisoformat(right))}
        roles = {batch: {row['employee']: str(row['person_type']) for row in entries} for batch, entries in roster.items()}
        checked = set()
        for row in data['gates']:
            day = date.fromisoformat(row['at'][:10])
            role = roles.get(calendar['people'].get(day), {}).get(row['employee'])
            if day in current_days and day in gate_days and day.weekday() < 5 and role and row.get('direction') in {'in', 'out'}:
                if gate_success(row.get('result')) and gate_group(row['channel']) == ('shop' if role == '1' else 'main'):
                    checked.add(row['employee'])
        return {
            'people': len(people), 'checked_people': len(checked),
            'coverage_percent': round(len(checked) / len(people) * 100, 1) if people and gate_days & current_days & weekday_scope else None,
            'checks': checks, 'issues': {status: counts[status] for status in STATUSES},
        }, all_issues, coverage, run_info, stale

    def overview(self, first, last):
        with self.connect() as connection:
            stats, _, coverage, run, stale = self._summary(connection, first, last)
            batches = []
            for item in connection.execute('''SELECT b.id,b.stamp,b.start,b.end,b.messages,f.id AS file_id,f.name,
                group_concat(DISTINCT s.kind) AS kinds, count(e.id) AS rows
                FROM batches b JOIN files f ON f.batch_id=b.id JOIN sheets s ON s.file_id=f.id
                LEFT JOIN entries e ON e.sheet_id=s.id WHERE b.start<=? AND b.end>=?
                GROUP BY f.id ORDER BY b.id DESC,f.id LIMIT 70''', (last.isoformat(), first.isoformat())):
                batches.append({'id': item['id'], 'file_id': item['file_id'], 'filename': item['name'],
                                'created': item['stamp'], 'start': item['start'], 'end': item['end'],
                                'kinds': item['kinds'].split(','), 'rows': item['rows'], 'messages': json.loads(item['messages'])})
            return {'stats': stats, 'batches': batches, 'coverage': coverage, 'last_run': run, 'stale': stale}

    def original(self, file_id):
        with self.connect() as connection:
            row = connection.execute('SELECT name,content FROM files WHERE id=?', (file_id,)).fetchone()
            if not row:
                raise ValueError('未找到原始文件。')
            return row['name'], row['content']

    def history(self, issue_id):
        with self.connect() as connection:
            return {'rows': [dict(row) for row in connection.execute('''SELECT stamp,fingerprint,status,reviewer,note
                FROM review_history WHERE issue_id=? ORDER BY id DESC''', (issue_id,))]}

    def export(self, export_type, first, last):
        month = first.strftime('%Y-%m')
        with self.connect() as connection:
            stats, issues, coverage, run, _ = self._summary(connection, first, last)
        if export_type == 'review':
            columns = ['异常编号', '日期', '工号', '姓名', '类型', '异常提示', '当前状态', '复核状态', '复核人', '复核备注', '证据版本']
            rows = [[row['id'], row['day'], row['employee'], row['name'], KINDS.get(row['kind'], row['kind']), row['title'],
                     STATUSES[row['status']], '', '', '', row['fingerprint']] for row in issues]
            return f'{month} 考勤复核回填.xlsx', write_workbook({'复核回填': [columns, *rows]})
        actual_range = self._report_range(first, last, run)
        coverage_text = f'{stats["coverage_percent"]}%' if stats['coverage_percent'] is not None else '待完成审核'
        if export_type == 'email':
            text = f'{month} 考勤检查情况\n\n各位好，\n\n检查范围　{actual_range}\n'
            text += f'闸机核对　{stats["checked_people"]}/{stats["people"]} 人，覆盖率 {coverage_text}\n'
            text += '\n'.join(f'{KINDS[kind]}　{stats["checks"].get(kind,0)} 条有效导入记录' for kind in ('makeup', 'overtime', 'outings', 'leave'))
            text += '\n\n' + '，'.join(f'{label} {stats["issues"][status]} 条' for status, label in STATUSES.items()) + '。\n详情见考勤月报附件。\n'
            return f'{month} 考勤邮件正文.txt', text.encode('utf-8-sig')
        if export_type != 'monthly':
            raise ValueError('请选择有效的导出类型。')
        summary = [['考勤月报项目', '数值或口径'], ['月份', month], ['审核范围', actual_range],
                   ['纳入人员', stats['people']], ['有有效闸机佐证且在审核范围内的人数', stats['checked_people']], ['闸机覆盖率', coverage_text]]
        summary += [[f'{KINDS[kind]}有效导入记录', value] for kind, value in stats['checks'].items()]
        summary += [[label, stats['issues'][status]] for status, label in STATUSES.items()]
        details = [['异常编号', '日期', '工号', '姓名', '类型', '异常提示', '核对说明', '证据', '复核状态', '复核人', '复核备注', '复核时间']]
        details += [[row['id'], row['day'], row['employee'], row['name'], KINDS.get(row['kind'], row['kind']), row['title'], row['detail'],
                     '\n'.join(map(str, row.get('evidence', []))), STATUSES[row['status']], row['reviewer'], row['note'], row['reviewed_at']] for row in issues]
        source_range = [['数据类型', '覆盖开始', '覆盖结束']]
        for kind in KINDS:
            if kind == 'reviews':
                continue
            source_range.extend([[KINDS[kind], left, right] for left, right in coverage.get(kind, [])] or [[KINDS[kind], '暂无无错误的有效导入', '']])
        return f'{month} 考勤月报.xlsx', write_workbook({'检查汇总': summary, '异常及复核明细': details, '数据覆盖': source_range})

    @staticmethod
    def _report_range(first, last, run):
        if not run:
            return f'{first} 至 {last}（尚未运行审核）'
        processed = '、'.join(f'{left} 至 {right}' if left != right else left for left, right in run['ranges'])
        text = processed or '暂无已完成审核的日期'
        if run['pending_days']:
            text += f'（本期还有 {run["pending_days"]} 个工作日未审核或需重跑）'
        return text

    def backup(self):
        with tempfile.TemporaryDirectory(dir=self.folder) as temporary:
            frozen = Path(temporary) / 'attendance.sqlite3'
            with self.connect() as source, sqlite3.connect(frozen) as target:
                source.backup(target)
            target.close()
            result = io.BytesIO()
            with zipfile.ZipFile(result, 'w', zipfile.ZIP_DEFLATED) as archive:
                archive.writestr('manifest.json', dump({'format': 'attendance-local', 'version': 1, 'created': now()}))
                archive.write(frozen, frozen.name)
        return f'考勤本地备份-{date.today()}.zip', result.getvalue()

    def restore(self, payload):
        if payload.get('confirm') is not True:
            raise ValueError('请确认以备份恢复本地数据。')
        content = decode_file(payload.get('base64'), LIMIT_BACKUP)
        inspect_zip(content, 480 * 1024 * 1024)
        with self.lock, tempfile.TemporaryDirectory(dir=self.folder) as temporary:
            target = Path(temporary) / 'attendance.sqlite3'
            try:
                with zipfile.ZipFile(io.BytesIO(content)) as archive:
                    if sorted(archive.namelist()) != ['attendance.sqlite3', 'manifest.json']:
                        raise ValueError('备份的文件结构无效。')
                    manifest = json.loads(archive.read('manifest.json'))
                    if manifest.get('format') != 'attendance-local' or manifest.get('version') != 1:
                        raise ValueError('备份版本不受支持。')
                    target.write_bytes(archive.read('attendance.sqlite3'))
                self._validate_backup(target)
            except (OSError, sqlite3.Error, TypeError, AttributeError, json.JSONDecodeError) as error:
                raise ValueError('无法读取这份本地备份。') from error
            name, safety = self.backup()
            retained = self.folder / f'恢复前-{datetime.now():%Y%m%d-%H%M%S-%f}-{name}'
            retained.write_bytes(safety)
            os.replace(target, self.db)
        return {'messages': [f'已恢复本地备份。恢复前的备份保存在 {retained.name}。']}

    @staticmethod
    def _validate_backup(path):
        with sqlite3.connect(':memory:') as expected, sqlite3.connect(f'{path.as_uri()}?mode=ro', uri=True) as candidate:
            expected.executescript(SCHEMA)
            candidate.execute('PRAGMA trusted_schema=OFF')
            schema_query = "SELECT type,name,tbl_name,sql FROM sqlite_master WHERE name NOT LIKE 'sqlite_%' ORDER BY type,name"
            version = candidate.execute('PRAGMA user_version').fetchone()[0]
            if version != 1 or candidate.execute(schema_query).fetchall() != expected.execute(schema_query).fetchall():
                raise ValueError('备份数据库结构与当前版本不一致。')
            if candidate.execute('PRAGMA integrity_check').fetchone() != ('ok',) or candidate.execute('PRAGMA foreign_key_check').fetchone():
                raise ValueError('备份数据库校验失败。')
        expected.close()
        candidate.close()
