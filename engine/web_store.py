"""Browser worker service for the locally stored attendance database."""

import io
import json
import os
import re
import sqlite3
import tempfile
import uuid
import zipfile
from collections import defaultdict
from datetime import datetime, date, timedelta, timezone
from pathlib import Path

from rules import audit
from storage import (
    DAY, KINDS, SCHEMA, STATUS_BY_LABEL, Store,
    days, decode_file, digest, dump, inspect_zip, iso_day, month_span,
    ranges, row_description, row_span, span, workbook_file,
)
from workbooks import parse_workbook, write_workbook


WEB_SCHEMA = '''
CREATE TABLE IF NOT EXISTS web_sheets(
    sheet_id INTEGER PRIMARY KEY REFERENCES sheets(id), windows TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS web_imports(
    batch_id INTEGER PRIMARY KEY REFERENCES batches(id), merged INTEGER NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS web_runs(
    run_id INTEGER PRIMARY KEY REFERENCES runs(id), key TEXT NOT NULL UNIQUE,
    people INTEGER NOT NULL, with_attendance INTEGER NOT NULL, reconstructed INTEGER NOT NULL
);
CREATE TABLE IF NOT EXISTS web_run_files(
    run_id INTEGER NOT NULL REFERENCES web_runs(run_id), file_id INTEGER NOT NULL REFERENCES files(id),
    PRIMARY KEY(run_id,file_id)
);
CREATE TABLE IF NOT EXISTS web_run_records(
    run_id INTEGER NOT NULL REFERENCES web_runs(run_id), kind TEXT NOT NULL, ordinal INTEGER NOT NULL,
    entry TEXT NOT NULL, PRIMARY KEY(run_id,kind,ordinal)
);
CREATE TABLE IF NOT EXISTS web_run_issues(
    run_id INTEGER NOT NULL REFERENCES web_runs(run_id), id TEXT NOT NULL,
    entry TEXT NOT NULL, fingerprint TEXT NOT NULL,
    status TEXT NOT NULL, reviewer TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '',
    reviewed_at TEXT NOT NULL DEFAULT '', PRIMARY KEY(run_id,id)
);
CREATE TABLE IF NOT EXISTS web_reviews(
    run_id INTEGER NOT NULL, issue_id TEXT NOT NULL, stamp TEXT NOT NULL, status TEXT NOT NULL,
    reviewer TEXT NOT NULL, note TEXT NOT NULL, origin TEXT NOT NULL,
    PRIMARY KEY(run_id,issue_id,stamp,status,reviewer,note),
    FOREIGN KEY(run_id,issue_id) REFERENCES web_run_issues(run_id,id)
);
'''
FORMAT = 'attendance-web-local'
VERSION = 2
LIMIT_WEB_BACKUP = 256 * 1024 * 1024
LIMIT_DATABASE = 480 * 1024 * 1024
LOCAL_TIME = timezone(timedelta(hours=8))
READ_KINDS = tuple(kind for kind in KINDS if kind != 'reviews')
AUXILIARY_KINDS = {'makeup', 'overtime', 'leave', 'outings'}
WEB_LABELS = {'pending': '待核实', 'excluded': '已排除', 'confirmed': '确认异常'}
FILENAME_RANGE = re.compile(
    r'(?<!\d)(\d{4})[-.年](\d{1,2})[-.月](\d{1,2})日?\s*(?:至|到|~|～|–|—|_|-+)\s*'
    r'(\d{4})[-.年](\d{1,2})[-.月](\d{1,2})日?(?!\d)'
)
SHORT_FILENAME_RANGE = re.compile(
    r'(?<![\d.])(\d{1,2})\.(\d{1,2})\s*(?:至|到|~|～|–|—|_|-+)\s*'
    r'(\d{1,2})\.(\d{1,2})(?![\d.])'
)


def _normalized_status(value):
    value = STATUS_BY_LABEL.get(value, value)
    return 'pending' if value == 'missing' else value


def now():
    return datetime.now(LOCAL_TIME).isoformat(timespec='seconds')


def _sql_row(connection, table, fields, values, wanted_id):
    if connection.execute(f'SELECT 1 FROM {table} WHERE id=?', (wanted_id,)).fetchone() is None:
        columns = 'id,' + ','.join(fields)
        placeholders = ','.join('?' for _ in range(len(fields) + 1))
        return connection.execute(f'INSERT INTO {table}({columns}) VALUES({placeholders})',
                                  (wanted_id, *values)).lastrowid
    placeholders = ','.join('?' for _ in fields)
    return connection.execute(f'INSERT INTO {table}({",".join(fields)}) VALUES({placeholders})', values).lastrowid


def _ranges(values):
    return [(first.isoformat(), last.isoformat()) for first, last in ranges(values)]


def _explicit_dates(name, intervals):
    title = Path(name).stem
    full = FILENAME_RANGE.search(title)
    years = {day.year for interval in intervals for day in interval}
    short = list(SHORT_FILENAME_RANGE.finditer(title)) if len(years) == 1 else []
    if full:
        parts = full.groups()
    elif len(short) == 1:
        year = next(iter(years))
        fields = short[0].groups()
        parts = (year, *fields[:2], year, *fields[2:])
    else:
        return None
    try:
        first = date(*(int(value) for value in parts[:3]))
        last = date(*(int(value) for value in parts[3:]))
        span(first.isoformat(), last.isoformat())
    except ValueError:
        return None
    return first, last


def _read_day_span(row):
    start, end = row_span(row)
    try:
        first, last = iso_day(start), iso_day(end)
    except ValueError:
        return None
    return (first, last) if first <= last else None


def _known_windows(kind, name, rows):
    if kind == 'people':
        return [], False
    intervals = [interval for row in rows if (interval := _read_day_span(row))]
    explicit = _explicit_dates(name, intervals)
    if explicit:
        left, right = explicit
        known = all(first <= right and last >= left for first, last in intervals) if kind == 'leave' else all(
            left <= first <= right for first, _ in intervals
        )
        if known:
            return [(left.isoformat(), right.isoformat())], True
    observed = set()
    for interval in intervals:
        observed.update(days(*interval))
    return _ranges(observed), False


def _monthly_windows(known, full_month=False):
    by_month = defaultdict(list)
    for first, last in known:
        for day in days(iso_day(first), iso_day(last)):
            by_month[day.strftime('%Y-%m')].append(day)
    scoped = set()
    for month, observed in by_month.items():
        first, last = month_span(month) if full_month else (min(observed), max(observed))
        scoped.update(days(first, last))
    return _ranges(scoped)


def _window_metadata(table):
    if table['windows'] is None:
        return [(table['start'], table['end'])], True
    value = json.loads(table['windows'])
    return (value['ranges'], value['complete']) if isinstance(value, dict) else (value, False)


def _issue_entry(item, names, evidence):
    row = dict(item)
    employee = row.setdefault('employee', '')
    row['name'] = names.get(employee, row.get('name', ''))
    identity = [employee, row['day'], row['kind'], row['code'], row.get('anchor', '')]
    row['id'] = 'YC-' + digest(dump(identity).encode('utf-8'))[:16].upper()
    references = row.get('evidence') or []
    row['fingerprint'] = digest(dump([
        row['detail'], sorted(dump(evidence.get(ref, ref)) for ref in references),
    ]).encode('utf-8'))[:20]
    row['evidence'] = [
        f'{ref}｜{row_description(evidence[ref])}' if ref in evidence else ref for ref in references
    ]
    row['kind_label'] = KINDS.get(row['kind'], row['kind'])
    row.setdefault('status', 'pending')
    return row


class WebStore(Store):
    def __init__(self, folder):
        super().__init__(folder)
        with self.connect() as connection:
            connection.executescript(WEB_SCHEMA)
            self._migrate_runs(connection)

    def dispatch(self, route, params=None, body=None):
        params = params or {}
        if not isinstance(params, dict) or (body is not None and not isinstance(body, dict)):
            raise ValueError('请求格式无效。')
        route = str(route).strip('/').removeprefix('api/')
        if route == 'overview':
            return self.web_overview(params)
        if route in {'import', 'imports'}:
            return self.web_import(body or {})
        if route == 'audit':
            return self.web_audit(*span((body or {}).get('start'), (body or {}).get('end')))
        if route == 'records':
            return self.web_records(params)
        if route == 'issues':
            return self.web_issues(params)
        if route == 'review':
            return self.web_review(body or {})
        if route == 'export':
            return self.web_export(params)
        if route == 'source':
            return self.original(self._integer(params.get('id'), '文件'))
        if route == 'restore':
            return self.web_restore(body or {})
        raise ValueError('找不到该页面或操作。')

    @staticmethod
    def _integer(value, label):
        try:
            result = int(value)
        except (ValueError, TypeError, OverflowError) as error:
            raise ValueError(f'请选择有效的{label}。') from error
        if not 1 <= result <= 9223372036854775807:
            raise ValueError(f'请选择有效的{label}。')
        return result

    def web_import(self, payload):
        kind = payload.get('kind')
        if not kind or kind == 'auto':
            kind = None
        if kind is not None and kind not in READ_KINDS:
            raise ValueError('请选择可导入的数据类型。')
        files = payload.get('files')
        if not isinstance(files, list) or not 1 <= len(files) <= 25:
            raise ValueError('请选择 1 至 25 个 Excel 文件。')
        parsed, seen, messages = [], set(), []
        for item in files:
            name, content = workbook_file(item)
            sha = digest(content)
            if sha in seen:
                messages.append(f'{name}：本次上传中有重复文件，已跳过。')
                continue
            seen.add(sha)
            inspect_zip(content, 160 * 1024 * 1024)
            try:
                tables = parse_workbook(content, force_kind=kind)['tables']
            except Exception as error:
                raise ValueError(f'{name}：无法读取 Excel 工作簿。') from error
            if not tables or any(table['kind'] == 'reviews' for table in tables):
                raise ValueError(f'{name}：没有找到可导入的数据表，请检查表头或指定数据类型。')
            if kind is None and any(table['kind'] == 'punches' for table in tables):
                if any(table['kind'] == 'overtime' for table in tables):
                    messages.append(f'{name}：已跳过 2.1 中附带的加班工作表。请单独上传 6.4。')
                    tables = [table for table in tables if table['kind'] != 'overtime']
            for table in tables:
                if table['errors'] and not table['rows']:
                    raise ValueError(f'{name}｜{table["sheet"]}：{table["errors"][0]}')
                known, complete = _known_windows(table['kind'], name, table['rows'])
                table['known'], table['complete'] = known, complete
                if table['kind'] in AUXILIARY_KINDS and not complete:
                    table['windows'] = _monthly_windows(known, full_month=True)
                else:
                    table['windows'] = known
                messages.append(f'{name}｜{table["sheet"]} · {KINDS[table["kind"]]} · {len(table["rows"])} 条')
                if table['errors']:
                    messages.extend(f'{name}｜{table["sheet"]}：{error}' for error in table['errors'][:8])
                    messages.append(f'{name}：含解析错误，该工作表的数据覆盖待核实。')
            parsed.append((name, content, sha, tables))

        batch_windows = _monthly_windows([window for _, _, _, tables in parsed for table in tables
                                          if not table['errors'] for window in table['known']])
        for name, _, _, tables in parsed:
            for table in tables:
                if table['kind'] == 'people' or table['windows'] or table['errors']:
                    continue
                if table['kind'] in AUXILIARY_KINDS and not table['rows'] and batch_windows:
                    table['windows'] = batch_windows
                    messages.append(f'{name}｜{table["sheet"]}：空表的日期由同批已识别的业务日期推定。')
                else:
                    messages.append(f'{name}｜{table["sheet"]}：已归档空表，表内未提供可判断的日期。')

        signature = digest(dump(['web', kind, sorted(seen)]).encode('utf-8'))
        known = [value for _, _, _, tables in parsed for table in tables for window in table['windows'] for value in window]
        with self.connect() as connection:
            prior = connection.execute('SELECT id FROM batches WHERE signature=?', (signature,)).fetchone()
            if prior:
                return {'id': prior['id'], 'duplicate': True, 'messages': ['这些文件已按相同类型导入，已保留原导入记录。']}
            stamp = now()
            first, last = (min(known), max(known)) if known else (stamp[:10], stamp[:10])
            batch = connection.execute(
                'INSERT INTO batches(stamp,start,end,signature,messages) VALUES(?,?,?,?,?)',
                (stamp, first, last, signature, dump(messages)),
            ).lastrowid
            connection.execute('INSERT INTO web_imports(batch_id) VALUES(?)', (batch,))
            for name, content, sha, tables in parsed:
                file_id = connection.execute('INSERT INTO files(batch_id,name,sha256,content) VALUES(?,?,?,?)',
                                             (batch, name, sha, content)).lastrowid
                for table in tables:
                    sheet_id = connection.execute('INSERT INTO sheets(file_id,kind,name,errors) VALUES(?,?,?,?)',
                                                  (file_id, table['kind'], table['sheet'], dump(table['errors']))).lastrowid
                    connection.execute('INSERT INTO web_sheets VALUES(?,?)',
                                       (sheet_id, dump({'ranges': table['windows'], 'complete': table['complete']})))
                    for data in table['rows']:
                        row = dict(data)
                        row_no = row.pop('_row')
                        row_start, row_end = row_span(row)
                        connection.execute('INSERT INTO entries(sheet_id,row_no,employee,day,last_day,value) VALUES(?,?,?,?,?,?)',
                                           (sheet_id, row_no, row.get('employee', ''), row_start, row_end, dump(row)))
        return {'id': batch, 'duplicate': False, 'messages': messages}

    def _sources(self, connection, first, last, cutoff=None, report_start=None, report_end=None):
        sql = '''
            SELECT s.*,f.name AS file,b.id AS batch_id,b.stamp,b.start,b.end,
            ws.windows,COALESCE(wi.merged,0) AS merged
            FROM sheets s JOIN files f ON f.id=s.file_id JOIN batches b ON b.id=f.batch_id
            LEFT JOIN web_sheets ws ON ws.sheet_id=s.id LEFT JOIN web_imports wi ON wi.batch_id=b.id
            WHERE s.kind!='reviews' AND (? IS NULL OR b.id<=?)
            ORDER BY merged DESC,b.stamp,b.id,s.id
        '''
        tables = connection.execute(sql, (cutoff, cutoff)).fetchall()
        calendar = defaultdict(dict)
        providers, merged_batches = defaultdict(list), {}
        for table in tables:
            kind, batch = table['kind'], table['batch_id']
            calendar[kind]
            merged_batches[batch] = table['merged']
            if kind == 'people':
                start = first if table['windows'] is not None else max(first, iso_day(table['start']))
                for day in days(start, last):
                    calendar['people'][day] = batch
            else:
                windows, complete = _window_metadata(table)
                for left, right in windows:
                    for day in days(max(first, iso_day(left)), min(last, iso_day(right))):
                        current = providers[kind, day]
                        if current and current[-1] == batch:
                            continue
                        if complete or (current and merged_batches[current[-1]] and not table['merged']):
                            current.clear()
                        current.append(batch)
                        calendar[kind][day] = batch
        chosen, clean = defaultdict(set), {}
        for kind, assignments in calendar.items():
            for day, batch in assignments.items():
                for provider in providers[kind, day] or [batch]:
                    chosen[kind, provider].add(day)
        data, roster, evidence = defaultdict(list), defaultdict(list), {}
        latest = defaultdict(dict)
        file_ids = set()
        seen = defaultdict(set)
        for table in tables:
            kind, batch = table['kind'], table['batch_id']
            relevant_days = chosen[kind, batch]
            if not relevant_days:
                continue
            clean[kind, batch] = clean.get((kind, batch), True) and not json.loads(table['errors'])
            if kind == 'punches' or report_start is None or any(report_start <= day <= report_end for day in relevant_days):
                file_ids.add(table['file_id'])
            for entry in connection.execute('SELECT * FROM entries WHERE sheet_id=? ORDER BY row_no', (table['id'],)):
                row = json.loads(entry['value'])
                ref = f'{table["file"]} · {table["name"]} 第 {entry["row_no"]} 行（批次 {batch}）'
                row['_ref'] = ref
                if kind == 'people':
                    if row['employee'] not in seen[kind, batch]:
                        seen[kind, batch].add(row['employee'])
                        roster[batch].append(row)
                        evidence[ref] = {key: value for key, value in row.items() if key != '_ref'}
                    continue
                interval = _read_day_span(row)
                if not interval:
                    continue
                first_day, last_day = interval
                if kind == 'leave':
                    selected = {day for day in relevant_days if first_day <= day <= last_day}
                    for left, right in ranges(selected):
                        part = dict(row)
                        if left > first_day:
                            part['start'] = left.isoformat() + 'T00:00:00'
                        if right < last_day:
                            part['end'] = (right + DAY).isoformat() + 'T00:00:00'
                        Store._remember(data, evidence, seen, kind, part)
                elif first_day in relevant_days:
                    if kind == 'punches':
                        latest[kind][row['employee'], first_day] = row
                    elif kind == 'outings':
                        source_id = row.get('response_id') or row.get('submitted') or row['start']
                        latest[kind][row['employee'], source_id] = row
                    else:
                        Store._remember(data, evidence, seen, kind, row)
        for kind, records in latest.items():
            for row in records.values():
                Store._remember(data, evidence, seen, kind, row)
        coverage = {kind: _ranges(day for day, batch in assignments.items()
                                  if all(clean.get((kind, item)) for item in (providers[kind, day] or [batch])))
                    for kind, assignments in calendar.items()}
        return data, calendar, coverage, roster, evidence, sorted(file_ids)

    def _snapshot(self, connection, first, last, cutoff=None):
        context_first = first.replace(day=1)
        _, context_last = month_span(last.strftime('%Y-%m'))
        data, calendar, coverage, roster, evidence, files = self._sources(
            connection, context_first, context_last, cutoff, first, last
        )
        segments = []
        for day in days(first, last):
            roster_id = calendar['people'].get(day)
            if segments and segments[-1][0] == roster_id:
                segments[-1][2] = day
            else:
                segments.append([roster_id, day, day])
        selected_people, issues = {}, {}
        for roster_id, left, right in segments:
            people = roster.get(roster_id, [])
            selected_people.update((row['employee'], row) for row in people)
            names = {row['employee']: row['name'] for row in people}
            for issue in audit({**data, 'people': people}, left, right, coverage):
                row = _issue_entry(issue, names, evidence)
                issues[row['id']] = row
        names = {employee: row['name'] for employee, row in selected_people.items()}
        records = {'people': list(selected_people.values())}
        for kind, rows in data.items():
            records[kind] = [
                {**row, 'name': row.get('name') or names.get(row['employee'], '')}
                for row in rows if self._overlap(row, first, last)
            ]
        with_attendance = {
            row['employee'] for row in records.get('punches', [])
            if row.get('times') and row['employee'] in selected_people
        }
        clipped = {kind: _ranges(day for left, right in windows
                                  for day in days(max(first, iso_day(left)), min(last, iso_day(right))))
                   for kind, windows in coverage.items()}
        return records, issues, files, {'people': len(selected_people), 'with_attendance': len(with_attendance), 'coverage': clipped}

    @staticmethod
    def _save_snapshot(connection, run_id, key, records, issues, files, stats, reconstructed=False):
        connection.execute('INSERT INTO web_runs VALUES(?,?,?,?,?)',
                           (run_id, key, stats['people'], stats['with_attendance'], int(reconstructed)))
        connection.executemany('INSERT INTO web_run_files VALUES(?,?)', ((run_id, file_id) for file_id in files))
        connection.executemany('INSERT INTO web_run_records VALUES(?,?,?,?)',
                               ((run_id, kind, index, dump(row)) for kind, rows in records.items() for index, row in enumerate(rows)))
        for row in issues.values():
            connection.execute('INSERT INTO web_run_issues VALUES(?,?,?,?,?,?,?,?)',
                               (run_id, row['id'], dump(row), row['fingerprint'], _normalized_status(row['status']),
                                row.get('reviewer', ''), row.get('note', ''), row.get('reviewed_at', '')))

    def _migrate_runs(self, connection):
        pending = connection.execute('SELECT r.* FROM runs r LEFT JOIN web_runs w ON w.run_id=r.id WHERE w.run_id IS NULL').fetchall()
        for run in pending:
            records, issues, files, stats = self._snapshot(connection, iso_day(run['start']), iso_day(run['end']), run['last_batch'])
            for prior in connection.execute('SELECT * FROM issues WHERE run_id=?', (run['id'],)):
                row = json.loads(prior['entry'])
                row.update({key: prior[key] for key in ('id', 'status', 'fingerprint', 'reviewer', 'note', 'reviewed_at')})
                issues[prior['id']] = row
            key = digest(dump(['original', run['stamp'], run['start'], run['end'], run['last_batch']]).encode('utf-8'))
            self._save_snapshot(connection, run['id'], key, records, issues, files, stats, reconstructed=True)
            for event in connection.execute('''SELECT rh.* FROM review_history rh JOIN issues i ON i.id=rh.issue_id
                                                WHERE i.run_id=?''', (run['id'],)):
                connection.execute('INSERT OR IGNORE INTO web_reviews VALUES(?,?,?,?,?,?,?)',
                                   (run['id'], event['issue_id'], event['stamp'], _normalized_status(event['status']),
                                    event['reviewer'], event['note'], 'legacy'))

    def web_audit(self, first, last):
        with self.connect() as connection:
            records, issues, files, stats = self._snapshot(connection, first, last)
            stamp = now()
            batch = connection.execute('SELECT COALESCE(MAX(id),0) FROM batches').fetchone()[0]
            run_id = connection.execute('INSERT INTO runs(stamp,start,end,last_batch,metrics) VALUES(?,?,?,?,?)',
                                        (stamp, first.isoformat(), last.isoformat(), batch, dump(stats))).lastrowid
            self._save_snapshot(connection, run_id, uuid.uuid4().hex, records, issues, files, stats)
        return {'id': run_id, 'start': first.isoformat(), 'end': last.isoformat(), 'at': stamp,
                'count': len(issues), 'messages': [f'审核已完成，生成 {len(issues)} 条需关注的记录。']}

    @staticmethod
    def _run_payload(row):
        if row is None:
            return None
        return {'id': row['id'], 'start': row['start'], 'end': row['end'], 'at': row['stamp'],
                'reconstructed': bool(row['reconstructed'])}

    def _run(self, connection, value=None, required=False):
        query = 'SELECT r.*, w.people, w.with_attendance, w.reconstructed, w.key FROM runs r JOIN web_runs w ON w.run_id=r.id'
        if value:
            result = connection.execute(query + ' WHERE r.id=?', (self._integer(value, '审核记录'),)).fetchone()
        else:
            result = connection.execute(query + ' ORDER BY r.stamp DESC,r.id DESC LIMIT 1').fetchone()
        if result is None and (required or value):
            raise ValueError('找不到指定的审核记录。')
        return result

    @staticmethod
    def _stats(connection, run):
        issues = dict.fromkeys(WEB_LABELS, 0)
        if run is None:
            return {'people': 0, 'with_attendance': 0, 'issues': issues}
        issues.update(dict(connection.execute('SELECT status,COUNT(*) FROM web_run_issues WHERE run_id=? GROUP BY status', (run['id'],))))
        return {'people': run['people'], 'with_attendance': run['with_attendance'], 'issues': issues}

    def web_overview(self, params):
        with self.connect() as connection:
            run = self._run(connection, params.get('run_id'))
            runs = [self._run_payload(row) for row in connection.execute(
                'SELECT r.*,w.reconstructed FROM runs r JOIN web_runs w ON w.run_id=r.id ORDER BY r.stamp DESC,r.id DESC'
            )]
            uploads = connection.execute('''
                SELECT b.id,b.stamp,b.start,b.end,b.messages,f.id AS file_id,f.name,
                    group_concat(DISTINCT s.kind) AS kinds,count(e.id) AS rows
                FROM batches b JOIN files f ON f.batch_id=b.id JOIN sheets s ON s.file_id=f.id
                LEFT JOIN entries e ON e.sheet_id=s.id GROUP BY f.id ORDER BY b.stamp DESC,b.id DESC,f.id
            ''')
            batches = [{'id': row['id'], 'file_id': row['file_id'], 'filename': row['name'], 'created': row['stamp'],
                        'month': row['stamp'][:7], 'start': row['start'], 'end': row['end'],
                        'kinds': row['kinds'].split(','), 'rows': row['rows'], 'messages': json.loads(row['messages'])}
                       for row in uploads]
            stats = self._stats(connection, run)
            if run is None:
                latest = connection.execute('''
                    SELECT f.batch_id FROM files f JOIN sheets s ON s.file_id=f.id JOIN batches b ON b.id=f.batch_id
                    LEFT JOIN web_imports wi ON wi.batch_id=b.id WHERE s.kind='people'
                    ORDER BY COALESCE(wi.merged,0),b.stamp DESC,b.id DESC LIMIT 1
                ''').fetchone()
                if latest:
                    stats['people'] = connection.execute('''
                        SELECT count(DISTINCT e.employee) FROM entries e JOIN sheets s ON s.id=e.sheet_id
                        JOIN files f ON f.id=s.file_id WHERE s.kind='people' AND f.batch_id=?
                    ''', (latest['batch_id'],)).fetchone()[0]
            return {'runs': runs, 'run': self._run_payload(run), 'stats': stats, 'batches': batches}

    @staticmethod
    def _overlap(row, first, last):
        compared = _read_day_span(row)
        return compared is not None and compared[0] <= last and compared[1] >= first

    @staticmethod
    def _query_bounds(params, first, last):
        if params.get('start'):
            first = iso_day(params['start'])
        if params.get('end'):
            last = iso_day(params['end'])
        if last < first:
            raise ValueError('结束日期不得早于开始日期。')
        return first, last

    def web_records(self, params):
        kind = params.get('kind') or 'gates'
        if kind not in READ_KINDS:
            raise ValueError('请选择有效的记录类型。')
        query = str(params.get('q') or '').strip().casefold()
        with self.connect() as connection:
            if params.get('run_id'):
                run = self._run(connection, params['run_id'], required=True)
                first, last = self._query_bounds(params, iso_day(run['start']), iso_day(run['end']))
                rows = [json.loads(row['entry']) for row in connection.execute(
                    'SELECT entry FROM web_run_records WHERE run_id=? AND kind=? ORDER BY ordinal', (run['id'], kind)
                )]
            else:
                bounds = connection.execute('SELECT MIN(start),MAX(end) FROM batches').fetchone()
                if bounds[0] is None:
                    return self._page([], params.get('page'))
                first, last = self._query_bounds(params, iso_day(bounds[0]), iso_day(bounds[1]))
                data, calendar, _, roster, _, _ = self._sources(connection, first, last)
                people = {row['employee']: row for batch in dict.fromkeys(calendar['people'].values()) for row in roster[batch]}
                rows = list(people.values()) if kind == 'people' else [
                    {**row, 'name': row.get('name') or people.get(row['employee'], {}).get('name', '')} for row in data[kind]
                ]
            filtered = [row for row in rows if (kind == 'people' or self._overlap(row, first, last))
                        and (not query or query in f'{row["employee"]} {row.get("name", "")}'.casefold())]
            filtered.sort(key=lambda row: (row.get('start') or row.get('at') or row.get('day') or '', row['employee']), reverse=True)
            return self._page(filtered, params.get('page'))

    @staticmethod
    def _issue_payload(row):
        entry = json.loads(row['entry'])
        entry.update({key: row[key] for key in ('id', 'status', 'fingerprint', 'reviewer', 'note', 'reviewed_at')})
        entry['kind_label'] = KINDS.get(entry['kind'], entry['kind'])
        return entry

    def _all_issues(self, connection, run_id):
        rows = [self._issue_payload(row) for row in connection.execute('SELECT * FROM web_run_issues WHERE run_id=?', (run_id,))]
        history = defaultdict(list)
        for item in connection.execute('''
            SELECT issue_id,stamp,status,reviewer,note,origin FROM web_reviews
            WHERE run_id=? ORDER BY stamp DESC
        ''', (run_id,)):
            history[item['issue_id']].append({key: item[key] for key in ('stamp', 'status', 'reviewer', 'note', 'origin')})
        for row in rows:
            row['review_history'] = history[row['id']]
        return sorted(rows, key=lambda row: (row['day'], row.get('employee', ''), row['id']), reverse=True)

    def web_issues(self, params):
        query = str(params.get('q') or '').strip().casefold()
        with self.connect() as connection:
            run = self._run(connection, params.get('run_id'))
            if run is None:
                return self._page([], params.get('page'))
            first, last = self._query_bounds(params, iso_day(run['start']), iso_day(run['end']))
            rows = [row for row in self._all_issues(connection, run['id']) if first.isoformat() <= row['day'] <= last.isoformat()
                    and (not params.get('kind') or row['kind'] == params['kind'])
                    and (not params.get('status') or row['status'] == _normalized_status(params['status']))
                    and (not query or query in f'{row.get("employee", "")} {row.get("name", "")} {row["title"]} {row["id"]}'.casefold())]
            return self._page(rows, params.get('page'))

    def web_review(self, body):
        if not body.get('run_id'):
            raise ValueError('请先选择审核记录。')
        status = _normalized_status(str(body.get('status') or '').strip())
        reviewer = str(body.get('reviewer') or '本机审核').strip()
        note = str(body.get('note') or '').strip()
        issue_id = str(body.get('id') or '')
        if status not in WEB_LABELS or not reviewer or len(reviewer) > 80 or len(note) > 2500:
            raise ValueError('请选择有效的复核状态，备注最多 2500 字。')
        if status != 'pending' and not note:
            raise ValueError('请填写确认或排除的依据。')
        with self.connect() as connection:
            run = self._run(connection, body['run_id'], required=True)
            original = connection.execute('SELECT * FROM web_run_issues WHERE run_id=? AND id=?', (run['id'], issue_id)).fetchone()
            if original is None:
                raise ValueError('该次审核没有这条异常。')
            if body.get('fingerprint') and body['fingerprint'] != original['fingerprint']:
                raise ValueError('证据版本不一致，请重新查看该条记录。')
            stamp = now()
            connection.execute('UPDATE web_run_issues SET status=?,reviewer=?,note=?,reviewed_at=? WHERE run_id=? AND id=?',
                               (status, reviewer, note, stamp, run['id'], issue_id))
            connection.execute('INSERT OR IGNORE INTO web_reviews VALUES(?,?,?,?,?,?,?)',
                               (run['id'], issue_id, stamp, status, reviewer, note, 'local'))
            updated = connection.execute('SELECT * FROM web_run_issues WHERE run_id=? AND id=?', (run['id'], issue_id)).fetchone()
            return self._issue_payload(updated)

    def web_export(self, params):
        export_type = params.get('type')
        if export_type == 'backup':
            return self.backup()
        if export_type not in {'run', 'email'}:
            raise ValueError('请选择有效的导出类型。')
        with self.connect() as connection:
            run = self._run(connection, params.get('run_id'), required=True)
            stats = self._stats(connection, run)
            issues = self._all_issues(connection, run['id'])
            title = f'{run["start"]} 至 {run["end"]} 考勤审核'
            labels = '，'.join(f'{label} {stats["issues"][key]} 条' for key, label in WEB_LABELS.items())
            if export_type == 'email':
                text = f'{title}\n\n各位好，\n\n纳入人员 {stats["people"]} 人，其中 2.1 有原始打卡 {stats["with_attendance"]} 人。\n{labels}。\n详情见本次考勤审核附件。\n'
                return title + '邮件正文.txt', text.encode('utf-8-sig')
            sources = connection.execute('''
                SELECT f.id,f.name,f.content,b.stamp,b.id AS batch
                FROM web_run_files wf JOIN files f ON f.id=wf.file_id JOIN batches b ON b.id=f.batch_id
                WHERE wf.run_id=? ORDER BY b.id,f.id
            ''', (run['id'],)).fetchall()
            summary = [['项目', '口径或结果'], ['审核开始', run['start']], ['审核结束', run['end']], ['运行时间', run['stamp']],
                       ['纳入人员', stats['people']], ['2.1 有原始打卡的人数', stats['with_attendance']]]
            summary.extend([label, stats['issues'][key]] for key, label in WEB_LABELS.items())
            details = [['异常编号', '日期', '工号', '姓名', '类型', '异常提示', '核对说明', '证据', '复核状态', '复核人', '复核备注', '复核时间']]
            history = [['异常编号', '时间', '状态', '复核人', '备注', '来源']]
            for row in issues:
                details.append([row['id'], row['day'], row['employee'], row.get('name', ''), row['kind_label'], row['title'], row['detail'],
                                '\n'.join(map(str, row.get('evidence', []))), WEB_LABELS[row['status']], row['reviewer'], row['note'], row['reviewed_at']])
                history.extend([row['id'], entry['stamp'], WEB_LABELS.get(entry['status'], entry['status']), entry['reviewer'],
                                entry['note'], entry['origin']] for entry in row['review_history'])
            manifest = [['文件名', '导入时间', '本地批次'], *[[row['name'], row['stamp'], row['batch']] for row in sources]]
            workbook = write_workbook({'检查汇总': summary, '异常及复核明细': details, '复核历史': history, '数据来源': manifest})
            buffer = io.BytesIO()
            with zipfile.ZipFile(buffer, 'w', zipfile.ZIP_DEFLATED) as archive:
                archive.writestr('考勤审核结果.xlsx', workbook)
                for row in sources:
                    name = Path(str(row['name']).replace('\\', '/')).name
                    archive.writestr(f'本次使用的原始文件/{row["id"]}-{name}', row['content'])
            return title + '.zip', buffer.getvalue()

    def backup(self):
        with tempfile.TemporaryDirectory(dir=self.folder) as folder:
            snapshot = Path(folder) / self.db.name
            target = sqlite3.connect(snapshot)
            try:
                with self.connect() as source:
                    source.backup(target)
            finally:
                target.close()
            if snapshot.stat().st_size > LIMIT_DATABASE:
                raise ValueError('数据库超过本版本支持的备份大小。')
            buffer = io.BytesIO()
            with zipfile.ZipFile(buffer, 'w', zipfile.ZIP_DEFLATED) as archive:
                archive.writestr('manifest.json', dump({'format': FORMAT, 'version': VERSION, 'created': now()}))
                archive.write(snapshot, snapshot.name)
        if buffer.tell() > LIMIT_WEB_BACKUP:
            raise ValueError('备份文件超过本版本的恢复大小限制。')
        return f'考勤网页本地备份-{now()[:10]}.zip', buffer.getvalue()

    @staticmethod
    def _validate_web_backup(path, version):
        schema_query = "SELECT type,name,tbl_name,sql FROM sqlite_master WHERE name NOT LIKE 'sqlite_%' ORDER BY type,name"
        expected = sqlite3.connect(':memory:')
        candidate = sqlite3.connect(path.resolve().as_uri() + '?mode=ro', uri=True)
        try:
            expected.executescript(SCHEMA + (WEB_SCHEMA if version == VERSION else ''))
            candidate.execute('PRAGMA trusted_schema=OFF')
            if candidate.execute('PRAGMA user_version').fetchone() != (1,):
                raise ValueError('备份数据库版本不受支持。')
            if candidate.execute(schema_query).fetchall() != expected.execute(schema_query).fetchall():
                raise ValueError('备份数据库结构与当前版本不一致。')
            if candidate.execute('PRAGMA integrity_check').fetchone() != ('ok',) or candidate.execute('PRAGMA foreign_key_check').fetchone():
                raise ValueError('备份数据库校验失败。')
        finally:
            candidate.close()
            expected.close()

    def web_restore(self, payload):
        mode = payload.get('mode')
        if payload.get('confirm') is not True or mode not in {'replace', 'merge'}:
            raise ValueError('请选择并确认替换或合并恢复。')
        content = decode_file(payload.get('base64'), LIMIT_WEB_BACKUP)
        inspect_zip(content, LIMIT_DATABASE)
        with self.lock, tempfile.TemporaryDirectory(dir=self.folder) as folder:
            target = Path(folder) / self.db.name
            try:
                with zipfile.ZipFile(io.BytesIO(content)) as archive:
                    if sorted(archive.namelist()) != [target.name, 'manifest.json']:
                        raise ValueError('备份的文件结构无效。')
                    manifest = json.loads(archive.read('manifest.json'))
                    marker = (manifest.get('format'), manifest.get('version'))
                    if marker not in {(FORMAT, VERSION), ('attendance-local', 1)}:
                        raise ValueError('备份版本不受支持。')
                    target.write_bytes(archive.read(target.name))
                    self._validate_web_backup(target, marker[1])
                if marker[1] == 1:
                    WebStore(target.parent)
                if mode == 'replace':
                    os.replace(target, self.db)
                    return {'messages': ['已用此备份恢复浏览器的本地数据。']}
                result = self._merge(target)
            except (OSError, sqlite3.Error, TypeError, AttributeError, RuntimeError, KeyError, zipfile.BadZipFile, json.JSONDecodeError) as error:
                raise ValueError('无法读取或恢复此备份，当前数据保持原状。') from error
        return {'messages': [f'已合并 {result[0]} 个导入批次和 {result[1]} 次审核。', f'{result[2]} 条不同的复核结果已保留在对应异常的复核历史中。']}

    @staticmethod
    def _batch_files(connection, batch):
        return connection.execute('SELECT * FROM files WHERE batch_id=? ORDER BY id', (batch,)).fetchall()

    def _merge_batches(self, connection, original):
        file_map, batch_map = {}, {}
        inserted = 0
        for batch in original.execute('SELECT * FROM batches ORDER BY id'):
            files = self._batch_files(original, batch['id'])
            restore_signature = batch['signature']
            existing = connection.execute('SELECT id FROM batches WHERE signature=?', (restore_signature,)).fetchone()
            if existing:
                local_files = {row['sha256']: row['id'] for row in self._batch_files(connection, existing['id'])}
                if len(files) == len(local_files) and {row['sha256'] for row in files} == local_files.keys():
                    batch_map[batch['id']] = existing['id']
                    file_map.update((row['id'], local_files[row['sha256']]) for row in files)
                    continue
                restore_signature = digest(dump([restore_signature, [row['sha256'] for row in files]]).encode('utf-8'))
                conflict = connection.execute('SELECT id FROM batches WHERE signature=?', (restore_signature,)).fetchone()
                if conflict:
                    batch_map[batch['id']] = conflict['id']
                    file_map.update((row['id'], local['id']) for row, local in zip(files, self._batch_files(connection, conflict['id'])))
                    continue
            local_batch = _sql_row(connection, 'batches', ('stamp', 'start', 'end', 'signature', 'messages'),
                                   (batch['stamp'], batch['start'], batch['end'], restore_signature, batch['messages']), batch['id'])
            batch_map[batch['id']] = local_batch
            connection.execute('INSERT INTO web_imports VALUES(?,1)', (local_batch,))
            inserted += 1
            for file in files:
                local_file = _sql_row(connection, 'files', ('batch_id', 'name', 'sha256', 'content'),
                                      (local_batch, file['name'], file['sha256'], file['content']), file['id'])
                file_map[file['id']] = local_file
                for sheet in original.execute('SELECT * FROM sheets WHERE file_id=? ORDER BY id', (file['id'],)):
                    local_sheet = _sql_row(connection, 'sheets', ('file_id', 'kind', 'name', 'errors'),
                                           (local_file, sheet['kind'], sheet['name'], sheet['errors']), sheet['id'])
                    windows = original.execute('SELECT windows FROM web_sheets WHERE sheet_id=?', (sheet['id'],)).fetchone()
                    if windows:
                        connection.execute('INSERT INTO web_sheets VALUES(?,?)', (local_sheet, windows['windows']))
                    for entry in original.execute('SELECT * FROM entries WHERE sheet_id=? ORDER BY id', (sheet['id'],)):
                        _sql_row(connection, 'entries', ('sheet_id', 'row_no', 'employee', 'day', 'last_day', 'value'),
                                 (local_sheet, entry['row_no'], entry['employee'], entry['day'], entry['last_day'], entry['value']), entry['id'])
        return batch_map, file_map, inserted

    @staticmethod
    def _copy_run(connection, original, run, key, file_map, batch_map):
        local_id = _sql_row(connection, 'runs', ('stamp', 'start', 'end', 'last_batch', 'metrics'),
                            (run['stamp'], run['start'], run['end'], batch_map.get(run['last_batch'], 0), run['metrics']), run['id'])
        connection.execute('INSERT INTO web_runs VALUES(?,?,?,?,?)',
                           (local_id, key, run['people'], run['with_attendance'], run['reconstructed']))
        for file in original.execute('SELECT file_id FROM web_run_files WHERE run_id=?', (run['id'],)):
            connection.execute('INSERT OR IGNORE INTO web_run_files VALUES(?,?)', (local_id, file_map[file['file_id']]))
        for record in original.execute('SELECT kind,ordinal,entry FROM web_run_records WHERE run_id=?', (run['id'],)):
            connection.execute('INSERT INTO web_run_records VALUES(?,?,?,?)', (local_id, *record))
        return local_id

    @staticmethod
    def _run_identity(connection, run_id):
        return [tuple(row) for row in connection.execute('SELECT id,fingerprint FROM web_run_issues WHERE run_id=? ORDER BY id', (run_id,))]

    def _merge_runs(self, connection, original, file_map, batch_map):
        inserted, reviewed = 0, 0
        for run in original.execute('SELECT r.*,w.key,w.people,w.with_attendance,w.reconstructed FROM runs r JOIN web_runs w ON w.run_id=r.id ORDER BY r.id'):
            key = run['key']
            prior = connection.execute('SELECT run_id FROM web_runs WHERE key=?', (key,)).fetchone()
            if prior and self._run_identity(connection, prior['run_id']) != self._run_identity(original, run['id']):
                key = digest(dump([key, self._run_identity(original, run['id'])]).encode('utf-8'))
                prior = connection.execute('SELECT run_id FROM web_runs WHERE key=?', (key,)).fetchone()
            if prior:
                run_id = prior['run_id']
            else:
                run_id = self._copy_run(connection, original, run, key, file_map, batch_map)
                inserted += 1
            for issue in original.execute('SELECT * FROM web_run_issues WHERE run_id=?', (run['id'],)):
                local = connection.execute('SELECT * FROM web_run_issues WHERE run_id=? AND id=?', (run_id, issue['id'])).fetchone()
                if local is None:
                    connection.execute('INSERT INTO web_run_issues VALUES(?,?,?,?,?,?,?,?)', (run_id, *tuple(issue)[1:]))
                elif issue['reviewed_at'] and any(local[key] != issue[key] for key in ('status', 'reviewer', 'note')):
                    reviewed += connection.execute('INSERT OR IGNORE INTO web_reviews VALUES(?,?,?,?,?,?,?)',
                                                   (run_id, issue['id'], issue['reviewed_at'], issue['status'], issue['reviewer'], issue['note'], 'merged')).rowcount
                    if not local['reviewed_at']:
                        connection.execute('UPDATE web_run_issues SET status=?,reviewer=?,note=?,reviewed_at=? WHERE run_id=? AND id=?',
                                           (issue['status'], issue['reviewer'], issue['note'], issue['reviewed_at'], run_id, issue['id']))
            for event in original.execute('SELECT * FROM web_reviews WHERE run_id=?', (run['id'],)):
                connection.execute('INSERT OR IGNORE INTO web_reviews VALUES(?,?,?,?,?,?,?)',
                                   (run_id, *tuple(event)[1:]))
        return inserted, reviewed

    def _merge(self, target):
        original = sqlite3.connect(target.as_uri() + '?mode=ro', uri=True)
        original.row_factory = sqlite3.Row
        try:
            with self.connect() as connection:
                batches, files, inserted = self._merge_batches(connection, original)
                runs, reviewed = self._merge_runs(connection, original, files, batches)
                return inserted, runs, reviewed
        finally:
            original.close()


def init_store(folder):
    return WebStore(folder)
