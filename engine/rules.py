"""Attendance checks independent of the workbook reader and Windows UI."""

from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
import re


LUNCH_START = time(12)
LUNCH_END = time(13, 30)
OUTING_TOLERANCE = timedelta(minutes=10)
MAIN_GATE_EXEMPTION = timedelta(minutes=2)
SHOP_GATE_EXEMPTION = timedelta(minutes=20)
FLEX_LIMIT = timedelta(minutes=30)
GATE_ACCEPTED = {
    '成功', '通过', '正常', '开门成功', '通行成功', '刷卡成功', '放行', '门禁认证成功',
    'success', 'pass', 'passed',
}
COVERAGE_LABELS = {
    'people': '人员名单',
    'gates': '闸机基础表',
    'punches': '2.1 原始打卡',
    'makeup': '3.1 补卡',
    'overtime': '6.4 加班',
    'leave': '请假',
    'outings': '外出报备',
}
SHIFT_CLOCKS = re.compile(r'(?<!\d)(\d{1,2})\s*[:：]\s*(\d{2})(?!\d)')
SHOP_CHANNEL = re.compile(r'\bDS\s*1\s*[-_]\s*5(?!\d)', re.IGNORECASE)


@dataclass(frozen=True)
class Shift:
    opening: time
    closing: time
    flex: bool


@dataclass(frozen=True)
class Gate:
    at: datetime
    actual: datetime
    direction: str
    channel: str
    ref: str


@dataclass(frozen=True)
class Gap:
    out: Gate
    entry: Gate


def _as_date(value):
    try:
        return value.date() if isinstance(value, datetime) else date.fromisoformat(str(value)[:10])
    except (TypeError, ValueError):
        return None


def _as_datetime(value):
    try:
        if isinstance(value, datetime):
            return value.replace(tzinfo=None)
        return datetime.fromisoformat(str(value)).replace(tzinfo=None)
    except (TypeError, ValueError):
        return None


def _minute(value):
    return value.replace(second=0, microsecond=0) if value else None


def _clock(value):
    return value.strftime('%H:%M')


def _days(first, last):
    while first <= last:
        yield first
        first += timedelta(days=1)


def _shift(value):
    text = str(value or '').strip()
    clocks = SHIFT_CLOCKS.findall(text)
    if len(clocks) < 2 or any(excluded in text for excluded in ('夜', '晚班', '休假', '休息', '中班')):
        return None
    try:
        opening, closing = (time(int(hour), int(minute)) for hour, minute in clocks[:2])
    except ValueError:
        return None
    if opening >= LUNCH_START or closing <= opening:
        return None
    return Shift(opening, closing, '弹性' in text or 'flex' in text.lower())


def _is_outside_scope(value):
    text = str(value or '')
    if any(excluded in text for excluded in ('夜', '晚班', '休假', '休息', '中班')):
        return True
    clocks = SHIFT_CLOCKS.findall(text)
    if len(clocks) >= 2:
        opening, closing = ((int(hour), int(minute)) for hour, minute in clocks[:2])
        return opening >= (12, 0) or closing < opening
    return False


def gate_group(channel):
    """Map a channel label to the gate group used for audit checks."""
    channel = str(channel or '').translate(str.maketrans({'－': '-', '–': '-', '—': '-', '‑': '-'}))
    return 'shop' if SHOP_CHANNEL.search(channel) else 'main'


def gate_success(result):
    """Return whether a gate result represents an accepted passage."""
    return str(result or '').strip().lower() in GATE_ACCEPTED


def _gate_kind(person):
    category = str(person.get('person_type', '')).strip()
    return {'1': 'shop', '2': 'main', '车间': 'shop', '办公室': 'main'}.get(category)


def _subtract(start, end, exclusions):
    if end <= start:
        return []
    remaining = [(start, end)]
    for excluded_start, excluded_end in exclusions:
        new_ranges = []
        for first, last in remaining:
            if excluded_end <= first or excluded_start >= last:
                new_ranges.append((first, last))
                continue
            if first < excluded_start:
                new_ranges.append((first, excluded_start))
            if excluded_end < last:
                new_ranges.append((excluded_end, last))
        remaining = new_ranges
    return remaining


def _intersects(first, last, start, end):
    return first < end and start < last


def _gate_gaps(events):
    gaps, ambiguous, departures = [], [], []
    for event in events:
        if event.direction == 'out':
            departures.append(event)
            continue
        if len(departures) == 1:
            gaps.append(Gap(departures[0], event))
        elif len(departures) > 1:
            ambiguous.append((departures, event))
        departures = []
    return gaps, ambiguous


def _work_overlap(gap, work):
    return sum(
        (max(timedelta(0), min(gap.entry.actual, last) - max(gap.out.actual, first)) for first, last in work),
        timedelta(0),
    )


def _inside_shop(shop, main):
    return not any(shop.out.at <= gate.at <= shop.entry.at for gate in main)


def _same_report(gap, start, end):
    return (
        abs(gap.out.at - start) <= OUTING_TOLERANCE
        and end is not None
        and abs(gap.entry.at - end) <= OUTING_TOLERANCE
    )


def _likely_report(gap, start, end):
    if abs(gap.out.at - start) <= OUTING_TOLERANCE:
        return True
    return end is not None and abs(gap.entry.at - end) <= OUTING_TOLERANCE


def _punch_key(row):
    return str(row.get('employee', '')), _as_date(row.get('day'))


class AttendanceAudit:
    def __init__(self, data, start, end, coverage):
        self.start = start
        self.end = end
        self.coverage = {}
        self.issues = []
        self.issue_keys = set()
        self.people = {}
        self.gates = defaultdict(list)
        self.unknown_gates = defaultdict(list)
        self.punches = defaultdict(list)
        self.punch_people = defaultdict(set)
        self.monthly_shifts = defaultdict(set)
        self.leave = defaultdict(list)
        self.outings = defaultdict(list)
        self.claimed_outing_gaps = set()
        self.data = data
        for kind, ranges in coverage.items():
            clean_ranges = [(_as_date(first), _as_date(last)) for first, last in ranges]
            self.coverage[kind] = [(first, last) for first, last in clean_ranges if first and last and first <= last]
        self._index()

    def _index(self):
        for row in self.data.get('people', []):
            if row.get('employee'):
                self.people[str(row['employee'])] = row
        for row in self.data.get('gates', []):
            actual = _as_datetime(row.get('at'))
            employee = str(row.get('employee', ''))
            channel = str(row.get('channel') or '').strip()
            direction = row.get('direction')
            result = row.get('result')
            ref = str(row.get('_ref') or '')
            if not actual or not employee or not channel:
                continue
            key = employee, actual.date(), gate_group(channel)
            if gate_success(result) and direction in {'in', 'out'}:
                self.gates[key].append(Gate(_minute(actual), actual, direction, channel, ref))
            elif gate_success(result):
                self.unknown_gates[key].append(ref)
        for key, events in self.gates.items():
            ordered = sorted(events, key=lambda item: item.actual)
            self.gates[key] = [
                event for index, event in enumerate(ordered)
                if index == 0 or (event.at, event.direction) != (ordered[index - 1].at, ordered[index - 1].direction)
            ]
        for row in self.data.get('punches', []):
            employee, day = _punch_key(row)
            if not employee or not day:
                continue
            self.punches[employee, day].append(row)
            self.punch_people[day].add(employee)
            shift = _shift(row.get('shift'))
            if shift:
                self.monthly_shifts[employee, day.year, day.month].add(shift)
        for row in self.data.get('leave', []):
            first, last = _minute(_as_datetime(row.get('start'))), _minute(_as_datetime(row.get('end')))
            if first and last and first < last and row.get('employee'):
                self.leave[str(row['employee'])].append((first, last, row))
        for row in self.data.get('outings', []):
            first, last = _minute(_as_datetime(row.get('start'))), _minute(_as_datetime(row.get('end')))
            if first and row.get('employee'):
                self.outings[str(row['employee']), first.date()].append((first, last, row))

    def covered(self, kind, first, last=None):
        ranges = self.coverage.get(kind, [])
        return all(any(start <= day <= end for start, end in ranges) for day in _days(first, last or first))

    def issue(self, employee, day, kind, code, title, detail, evidence=(), status='pending', anchor=''):
        key = employee, day, kind, code, anchor
        if key in self.issue_keys:
            return
        self.issue_keys.add(key)
        refs = []
        for item in evidence:
            ref = item.get('_ref') if isinstance(item, dict) else item.ref if isinstance(item, Gate) else item
            if ref and ref not in refs:
                refs.append(ref)
        self.issues.append({
            'employee': employee,
            'day': day.isoformat(),
            'kind': kind,
            'code': code,
            'title': title,
            'detail': detail,
            'evidence': refs,
            'status': status,
            'anchor': anchor,
        })

    def has_person(self, employee, day, kind, evidence):
        if not self.covered('people', day):
            return False
        person = self.people.get(employee)
        if person is None:
            self.issue(employee, day, kind, 'person_unmapped', '人员不在名单', '当前人员名单未找到该工号，需确认人员范围及适用闸机。', evidence, 'missing')
            return False
        if _gate_kind(person) is None:
            self.issue(employee, day, kind, 'person_type_missing', '人员分类待补充', '请维护该人员的车间或办公室分类，以确定核对闸机。', [person, *evidence], 'missing')
            return False
        return True

    def day_shift(self, employee, day):
        rows = self.punches.get((employee, day), [])
        candidates = {_shift(row.get('shift')) for row in rows}
        if rows:
            if len(candidates) == 1 and None not in candidates:
                return next(iter(candidates))
            return None
        monthly = self.monthly_shifts[employee, day.year, day.month]
        return next(iter(monthly)) if len(monthly) == 1 else None

    def leave_for(self, employee, start, end):
        relevant = [(first, last, row) for first, last, row in self.leave[employee] if _intersects(first, last, start, end)]
        return [(first, last) for first, last, _ in relevant], [row for _, _, row in relevant]

    def work_for(self, employee, day, start, end):
        holidays, refs = self.leave_for(employee, start, end)
        break_period = datetime.combine(day, LUNCH_START), datetime.combine(day, LUNCH_END)
        return _subtract(start, end, [break_period, *holidays]), refs

    def events(self, employee, group, first, last=None):
        return [gate for day in _days(first, last or first) for gate in self.gates[employee, day, group]]

    def gate_directions_known(self, employee, group, first, kind, evidence, anchor='', last=None):
        unknown = [ref for day in _days(first, last or first) for ref in self.unknown_gates[employee, day, group]]
        if not unknown:
            return True
        self.issue(employee, first, kind, 'gate_direction_unknown', '闸机进出方向待核对', '发现方向无法判定的成功闸机记录，需人工确认能否作为该项的考勤证据。', [*evidence, *unknown], 'missing', anchor)
        return False

    def boundary_problem(self, employee, day, kind, evidence, opening, closing, events, anchor='', flex=False):
        first = next((gate for gate in events if gate.direction == 'in'), None)
        last = next((gate for gate in reversed(events) if gate.direction == 'out'), None)
        entry_limit = opening + FLEX_LIMIT if flex else opening
        valid_entry = first is not None and first.at <= entry_limit
        valid_exit = last is not None and last.at >= closing and (first is None or last.actual >= first.actual)
        if kind == 'overtime':
            opening_gate = next((gate for gate in reversed(events) if gate.at <= opening), None)
            closing_gate = next((gate for gate in reversed(events) if gate.at < closing), None)
            boundary_exit = any(gate.at == closing and gate.direction == 'out' for gate in events)
            if valid_entry and opening_gate and opening_gate.direction == 'out':
                self.issue(employee, day, kind, 'outside_at_start', '加班开始时段待核对',
                           f'加班要求 {_clock(opening)} 已到岗，开始时点前最后一条闸机记录是 {_clock(opening_gate.at)} 离开。',
                           [*evidence, opening_gate], anchor=anchor)
            if valid_exit and closing_gate and closing_gate.direction == 'out' and not boundary_exit:
                self.issue(employee, day, kind, 'outside_at_end', '加班结束时段待核对',
                           f'加班要求在 {_clock(closing)} 前仍在岗，该时间前最后一条闸机记录是 {_clock(closing_gate.at)} 离开。',
                           [*evidence, closing_gate, last], anchor=anchor)
        if not valid_entry:
            detail = f'要求进门不晚于 {_clock(entry_limit)}，'
            detail += f'最早有效进门为 {_clock(first.at)}。' if first else '该日没有对应的有效进门记录。'
            self.issue(employee, day, kind, 'entry_boundary', '进门时间待核对', detail, [*evidence, first] if first else evidence, anchor=anchor)
        if not valid_exit:
            detail = f'要求离开不早于 {_clock(closing)}，'
            detail += f'最晚有效离开为 {_clock(last.at)}。' if last else '该日没有对应的有效离开记录。'
            self.issue(employee, day, kind, 'exit_boundary', '离开时间待核对', detail, [*evidence, last] if last else evidence, anchor=anchor)

    def review_day(self, employee, day):
        if not (self.covered('punches', day) and self.covered('leave', day)):
            return
        person = self.people[employee]
        rows = self.punches.get((employee, day), [])
        if rows and all(_is_outside_scope(row.get('shift')) for row in rows):
            return
        shift = self.day_shift(employee, day)
        if shift is None:
            start = datetime.combine(day, time.min)
            end = start + timedelta(days=1)
            leave, leave_refs = self.leave_for(employee, start, end)
            if not rows and not _subtract(start, end, leave):
                return
            self.issue(employee, day, 'punches', 'shift_missing', '当日适用早班待核对', '没有可用的当日早班记录，且无法由该月唯一已知早班补齐。请确认是否应出勤及对应班次。', [person, *rows, *leave_refs], 'missing')
            return
        start = datetime.combine(day, shift.opening)
        end = datetime.combine(day, shift.closing)
        work, leave_refs = self.work_for(employee, day, start, end)
        if not work:
            return
        evidence = [person, *rows, *leave_refs]
        if not any(row.get('times') for row in rows):
            self.issue(employee, day, 'punches', 'no_raw_punch', '当天无原始打卡', '2.1 没有该早班的有效打卡记录，且已批准请假没有覆盖全部应出勤时段。请结合闸机及补卡复核。', evidence)
        if not self.covered('gates', day) or not self.has_person(employee, day, 'punches', rows):
            return
        group = _gate_kind(person)
        if not self.gate_directions_known(employee, group, day, 'punches', evidence):
            return
        events = self.events(employee, group, day)
        opening, closing = work[0][0], work[-1][1]
        flex = shift.flex and opening == start
        if flex:
            entry = next((gate for gate in events if gate.direction == 'in'), None)
            if entry and start < entry.at <= start + FLEX_LIMIT:
                shift_delta = entry.at - start
                flex_work, flex_leave_refs = self.work_for(employee, day, entry.at, end + shift_delta)
                if flex_work:
                    work = flex_work
                    closing = flex_work[-1][1]
                start, end = entry.at, end + shift_delta
                evidence.extend(flex_leave_refs)
        self.boundary_problem(employee, day, 'punches', evidence, opening, closing, events, flex=flex)
        raw_times = [_minute(_as_datetime(value)) for row in rows for value in row.get('times', [])]
        return_times = [finish for _, finish, _ in self.outings[employee, day] if finish is not None]
        if return_times and raw_times and self.covered('outings', day):
            last_return = max(return_times)
            required = max(closing, last_return)
            if not any(value is not None and value >= required for value in raw_times):
                self.issue(employee, day, 'punches', 'checkout_after_outing_missing', '外出后下班打卡待核对',
                           f'最后一次外出填报 {_clock(last_return)} 返回，2.1 未找到 {_clock(required)} 或之后的打卡时点。',
                           [*evidence, *(row for _, _, row in self.outings[employee, day])])
        if self.covered('outings', day):
            lunch = datetime.combine(day, LUNCH_START), datetime.combine(day, LUNCH_END)
            self.review_gaps(employee, day, work, _subtract(start, end, [lunch]), group, events, evidence)

    def review_gaps(self, employee, day, work, scheduled, group, employee_events, evidence):
        if not self.gate_directions_known(employee, 'main', day, 'outings', evidence):
            return
        main = self.events(employee, 'main', day)
        reports = self.outings[employee, day]
        main_pairs, main_ambiguous = _gate_gaps(main)
        pairs = [(gap, 'main', MAIN_GATE_EXEMPTION) for gap in main_pairs]
        ambiguous = [(departures, entry, 'main') for departures, entry in main_ambiguous]
        if group == 'shop':
            shop_pairs, shop_ambiguous = _gate_gaps(employee_events)
            pairs.extend((gap, 'shop', SHOP_GATE_EXEMPTION) for gap in shop_pairs if _inside_shop(gap, main))
            ambiguous.extend(
                (departures, entry, 'shop')
                for departures, entry in shop_ambiguous
                if _inside_shop(Gap(departures[0], entry), main)
            )
        for departures, entry, lane in ambiguous:
            longest = Gap(departures[0], entry)
            if _work_overlap(longest, work) <= timedelta(0):
                continue
            if lane == 'main' and entry.actual - longest.out.actual < MAIN_GATE_EXEMPTION:
                continue
            if lane == 'shop' and _work_overlap(longest, scheduled) <= SHOP_GATE_EXEMPTION:
                continue
            stamp = f'{lane}:{longest.out.at.isoformat()}:{entry.at.isoformat()}'
            self.issue(employee, day, 'outings', 'gate_sequence_ambiguous', '闸机离返配对待核对', f'闸机在 {_clock(entry.at)} 返回前有多条离开记录，无法确定应采用的离开时间，请人工核实。', [*evidence, *departures, entry], anchor=stamp)
        for gap, lane, threshold in pairs:
            overlap = _work_overlap(gap, work)
            if overlap <= timedelta(0):
                continue
            if lane == 'main' and gap.entry.actual - gap.out.actual < threshold:
                continue
            if lane == 'shop' and _work_overlap(gap, scheduled) <= threshold:
                continue
            if (employee, gap) in self.claimed_outing_gaps:
                continue
            stamp = f'{lane}:{gap.out.at.isoformat()}:{gap.entry.at.isoformat()}'
            minutes = int(overlap.total_seconds() // 60)
            nearby_reports = [row for first, last, row in reports if _likely_report(gap, first, last)]
            if nearby_reports:
                self.issue(employee, day, 'outings', 'unmatched_gate_gap', '外出报备配对待核对',
                           f'闸机 {_clock(gap.out.at)} 离开、{_clock(gap.entry.at)} 返回，涉及 {minutes} 分钟应出勤时间。附近有报备，尚未形成对应的离返配对。',
                           [*evidence, gap.out, gap.entry, *nearby_reports], anchor=stamp)
                continue
            if lane == 'shop':
                self.issue(employee, day, 'outings', 'shop_gap_uncovered', '车间离开待复核', f'车间闸机 {_clock(gap.out.at)} 出、{_clock(gap.entry.at)} 入，扣除午休与已批准请假后涉及 {minutes} 分钟应出勤时间，没有对应报备，请人工核实。', [*evidence, gap.out, gap.entry], anchor=stamp)
            else:
                self.issue(employee, day, 'outings', 'outside_gap_uncovered', '大门进出未找到报备', f'大门闸机 {_clock(gap.out.at)} 出、{_clock(gap.entry.at)} 入，涉及 {minutes} 分钟应出勤时间，没有找到可对应的报备。', [*evidence, gap.out, gap.entry], anchor=stamp)
        if main and main[-1].direction == 'out' and work:
            last = main[-1]
            remaining = sum((max(timedelta(0), stop - max(first, last.actual)) for first, stop in work), timedelta(0))
            if remaining >= MAIN_GATE_EXEMPTION and not any(abs(last.at - first) <= OUTING_TOLERANCE for first, _, _ in reports):
                self.issue(employee, day, 'outings', 'outside_return_missing', '班中离开后未见返回',
                           f'大门最后一次通行为 {_clock(last.at)} 离开，之后仍有应出勤时段。请核对返闸记录、请假或外出报备。',
                           [*evidence, last], anchor=last.actual.isoformat())

    def review_makeup(self, row):
        at = _minute(_as_datetime(row.get('at')))
        day = _as_date(row.get('day')) or (at.date() if at else None)
        employee = str(row.get('employee') or '')
        if not at or not day or not employee or not self.start <= day <= self.end:
            return
        if not all(self.covered(kind, day) for kind in ('makeup', 'punches', 'gates', 'leave')):
            return
        if not self.has_person(employee, day, 'makeup', [row]):
            return
        base_rows = self.punches.get((employee, day), [])
        if base_rows and all(_is_outside_scope(item.get('shift')) for item in base_rows):
            return
        shift = self.day_shift(employee, day)
        anchor = at.isoformat()
        evidence = [row, *base_rows]
        if not shift:
            self.issue(employee, day, 'makeup', 'makeup_shift_unknown', '补卡所属班次待核对', '没有可用的早班边界，无法区分上班或下班补卡。', evidence, 'missing', anchor)
            return
        start, end = datetime.combine(day, shift.opening), datetime.combine(day, shift.closing)
        work, leaves = self.work_for(employee, day, start, end)
        evidence.extend(leaves)
        if not work:
            return
        opening, closing = work[0][0], work[-1][1]
        if at <= opening or (shift.flex and opening == start and at <= opening + FLEX_LIMIT):
            direction = 'in'
        elif at >= closing:
            direction = 'out'
        else:
            self.issue(employee, day, 'makeup', 'makeup_midday', '班中补卡待人工核对', f'补卡时间 {_clock(at)} 落在上下班边界之间，单凭补卡时间无法确定核对方向。', evidence, anchor=anchor)
            return
        group = _gate_kind(self.people[employee])
        if not self.gate_directions_known(employee, group, day, 'makeup', evidence, anchor):
            return
        events = self.events(employee, group, day)
        relevant = [gate for gate in events if gate.direction == direction]
        gate = (relevant[0] if direction == 'in' else relevant[-1]) if relevant else None
        supporting = gate and (gate.at <= at if direction == 'in' else gate.at >= at)
        if supporting:
            return
        side = '上班' if direction == 'in' else '下班'
        comparison = '最早进门' if direction == 'in' else '最晚离开'
        detail = f'{side}补卡申报 {_clock(at)}，'
        detail += f'对应闸机{comparison}为 {_clock(gate.at)}。' if gate else f'缺少对应闸机的{comparison}记录。'
        if gate:
            self.issue(employee, day, 'makeup', 'makeup_gate_mismatch', '补卡与闸机时间冲突', detail, [*evidence, *relevant], anchor=anchor)
        else:
            self.issue(employee, day, 'makeup', 'makeup_gate_missing', '补卡缺少闸机佐证', detail, evidence, anchor=anchor)

    def review_overtime(self, row):
        first = _minute(_as_datetime(row.get('start')))
        last = _minute(_as_datetime(row.get('end')))
        employee = str(row.get('employee') or '')
        if not first or not last or not employee or not self.start <= first.date() <= self.end:
            return
        day = first.date()
        if last <= first:
            self.issue(employee, day, 'overtime', 'invalid_overtime', '加班区间待核对', '6.4 的加班结束时间没有晚于开始时间，请核实原单。', [row], 'missing', first.isoformat())
            return
        anchor = f'{first.isoformat()}:{last.isoformat()}'
        if not self.covered('overtime', day) or not self.has_person(employee, day, 'overtime', [row]):
            return
        if not self.covered('gates', day, last.date()):
            self.issue(employee, day, 'overtime', 'overtime_gate_coverage', '加班所需闸机日期缺失', '请补齐加班起止日期范围内的闸机数据后复核。', [row], 'missing', anchor)
            return
        rows = self.punches.get((employee, day), [])
        if rows and all(_is_outside_scope(item.get('shift')) for item in rows):
            return
        group = _gate_kind(self.people[employee])
        if not self.gate_directions_known(employee, group, day, 'overtime', [row, *rows], anchor, last.date()):
            return
        self.boundary_problem(employee, day, 'overtime', [row, *rows], first, last, self.events(employee, group, day, last.date()), anchor)

    def review_outings(self, employee, day, reports):
        if not self.covered('outings', day) or not self.has_person(employee, day, 'outings', [row for _, _, row in reports]):
            return
        group = _gate_kind(self.people[employee])
        for first, last, row in sorted(reports, key=lambda item: (item[0], item[1] or item[0])):
            anchor = str(row.get('response_id') or row.get('submitted') or first.isoformat())
            if last is None:
                main_events = self.events(employee, 'main', day)
                main_pairs, _ = _gate_gaps(main_events)
                possible = [gap for gap in main_pairs if abs(gap.out.at - first) <= OUTING_TOLERANCE]
                if not possible and group == 'shop':
                    shop_pairs, _ = _gate_gaps(self.events(employee, 'shop', day))
                    possible = [gap for gap in shop_pairs if _inside_shop(gap, main_events) and abs(gap.out.at - first) <= OUTING_TOLERANCE]
                evidence = [row, possible[0].out, possible[0].entry] if len(possible) == 1 else [row]
                if len(possible) == 1:
                    self.claimed_outing_gaps.add((employee, possible[0]))
                self.issue(employee, day, 'outings', 'outing_return_missing', '实际返回时间待补填', f'报备外出时间为 {_clock(first)}，实际返回时间为空。', evidence, 'missing', anchor)
                continue
            if last < first:
                self.issue(employee, day, 'outings', 'outing_return_before_departure', '报备时间顺序待核对', '实际返回时间早于报备外出时间，请核实日期及时间。', [row], 'missing', anchor)
                continue
            if not self.covered('gates', day, last.date()):
                self.issue(employee, day, 'outings', 'outing_gate_coverage', '外出所需闸机日期缺失', '请补齐报备离开和返回所在日期的闸机数据。', [row], 'missing', anchor)
                continue
            if not self.gate_directions_known(employee, 'main', day, 'outings', [row], anchor, last.date()):
                continue
            main = self.events(employee, 'main', day, last.date())
            candidates, ambiguous = _gate_gaps(main)
            possible = [gap for gap in candidates if _same_report(gap, first, last)]
            if not possible and group == 'shop':
                if not self.gate_directions_known(employee, 'shop', day, 'outings', [row], anchor, last.date()):
                    continue
                shop_pairs, shop_ambiguous = _gate_gaps(self.events(employee, 'shop', day, last.date()))
                shop = [gap for gap in shop_pairs if _inside_shop(gap, main)]
                ambiguous.extend((departures, entry) for departures, entry in shop_ambiguous if _inside_shop(Gap(departures[0], entry), main))
                candidates.extend(shop)
                possible = [gap for gap in shop if _same_report(gap, first, last)]
            ambiguous_matches = [
                (departures, entry) for departures, entry in ambiguous
                if any(_same_report(Gap(departure, entry), first, last) for departure in departures)
            ]
            if len(possible) == 1 and not ambiguous_matches and (employee, possible[0]) not in self.claimed_outing_gaps:
                self.claimed_outing_gaps.add((employee, possible[0]))
                continue
            if possible or ambiguous_matches:
                evidence = [row, *(gate for gap in possible for gate in (gap.out, gap.entry))]
                evidence.extend(gate for departures, entry in ambiguous_matches for gate in (*departures, entry))
                self.issue(employee, day, 'outings', 'outing_gate_ambiguous', '外出闸机配对待核对', '匹配的闸机离返记录存在歧义，或已关联另一条报备，请人工核对。', evidence, anchor=anchor)
                continue
            nearby = [gap for gap in candidates if _likely_report(gap, first, last)]
            evidence = [row, *(gate for gap in nearby for gate in (gap.out, gap.entry))]
            self.issue(employee, day, 'outings', 'outing_gate_mismatch', '外出报备与闸机待核对', f'报备 {_clock(first)} 离开、{_clock(last)} 实际返回，没有找到离开和返回分别在 ±10 分钟内的有效闸机配对。', evidence, anchor=anchor)

    def run(self):
        for (employee, day), reports in self.outings.items():
            if self.start <= day <= self.end:
                self.review_outings(employee, day, reports)
        for day in _days(self.start, self.end):
            if day.weekday() >= 5:
                continue
            for kind, label in COVERAGE_LABELS.items():
                if not self.covered(kind, day):
                    self.issue('', day, kind, 'source_coverage_missing', f'{label}数据覆盖不足', '该日期未被此类数据的已导入范围覆盖。补齐后可重新核对相关规则。', status='missing')
            if not self.covered('people', day):
                continue
            for employee in self.people:
                self.review_day(employee, day)
            for employee in self.punch_people[day]:
                if employee not in self.people:
                    self.has_person(employee, day, 'punches', self.punches[employee, day])
        for row in self.data.get('makeup', []):
            self.review_makeup(row)
        for row in self.data.get('overtime', []):
            self.review_overtime(row)
        return sorted(self.issues, key=lambda issue: (issue['day'], issue['employee'], issue['kind'], issue['code'], issue['anchor']))


def audit(data, start: date, end: date, coverage) -> list[dict]:
    """Return stable issue records for the inclusive review interval."""
    if start > end:
        raise ValueError('审核起始日期不能晚于结束日期')
    return AttendanceAudit(data, start, end, coverage).run()
