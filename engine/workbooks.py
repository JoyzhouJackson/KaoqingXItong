"""Read the Excel inputs and write the local review/export workbooks."""

from datetime import date, datetime, time
from io import BytesIO
from itertools import chain
from numbers import Real
import re
import unicodedata

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel


EMPLOYEE = ("工号", "员工工号", "人员工号", "员工编号", "人员编号")
NAME = ("姓名", "员工姓名", "人员姓名")
INTERVAL_START = ("申请开始时间", "开始时间", "开始日期时间", "起始时间")
INTERVAL_END = ("申请结束时间", "结束时间", "结束日期时间", "截止时间")

HEADERS = {
    "people": {
        "employee": EMPLOYEE,
        "name": NAME,
        "person_type": ("人员类型", "员工类型", "人员类别", "办公室/车间", "人员类型（1车间/2办公室）"),
    },
    "gates": {
        "employee": EMPLOYEE,
        "at": ("时间", "刷卡时间", "闸机时间", "事件时间", "发生时间", "通过时间", "通行时间", "开门时间", "日期时间", "打卡时间", "刷卡日期时间", "出入时间"),
        "day": ("日期", "刷卡日期", "闸机日期", "事件日期", "打卡日期", "通行日期", "出入日期"),
        "channel": ("门禁通道", "设备名称", "通道名称", "闸机名称", "通道", "门点名称", "门禁点", "门禁点名称", "门禁名称", "门名称", "设备", "开门设备", "出入口"),
        "direction": ("事件类型", "进出方向", "进出类型", "进出状态", "进出标记", "进出", "出入方向", "出入类型", "出入状态", "方向", "通行方向", "通行类型", "出入"),
        "result": ("开门结果", "通行结果", "验证结果", "结果", "开门状态", "通行状态"),
    },
    "punches": {
        "employee": EMPLOYEE,
        "day": ("打卡日期", "刷卡日期", "考勤日期", "日期"),
        "times": ("打卡时间", "刷卡时间", "打卡时点", "原始打卡时间", "实际打卡时间", "原始刷卡时间"),
        "shift": ("班次名称", "班次", "当日班次", "考勤班次"),
    },
    "makeup": {
        "employee": EMPLOYEE,
        "day": ("异常日期", "补卡日期", "考勤日期", "打卡日期", "日期"),
        "at": ("补卡时间", "补卡时点", "补签时间", "申请补卡时间", "补卡日期时间", "异常时间"),
        "submitted": ("表单提交时间", "提交时间", "申请时间"),
        "notes": ("备注", "补卡原因", "申请原因", "说明"),
    },
    "overtime": {
        "employee": EMPLOYEE,
        "start": ("加班开始时间", "加班起始时间", "加班开始日期时间", "申请加班开始时间") + INTERVAL_START,
        "end": ("加班结束时间", "加班截止时间", "加班结束日期时间", "申请加班结束时间") + INTERVAL_END,
        "day": ("加班日期", "申请日期", "日期"),
        "start_day": ("加班开始日期", "申请开始日期", "开始日期"),
        "end_day": ("加班结束日期", "申请结束日期", "结束日期"),
    },
    "leave": {
        "employee": EMPLOYEE,
        "start": ("请假开始时间", "休假开始时间", "申请请假开始时间", "请假起始时间", "请假开始日期时间") + INTERVAL_START,
        "end": ("请假结束时间", "休假结束时间", "申请请假结束时间", "请假截止时间", "请假结束日期时间") + INTERVAL_END,
        "day": ("请假日期", "休假日期", "日期"),
        "start_day": ("请假开始日期", "休假开始日期", "申请开始日期", "开始日期"),
        "end_day": ("请假结束日期", "休假结束日期", "申请结束日期", "结束日期"),
    },
    "outings": {
        "employee": EMPLOYEE,
        "name": NAME,
        "day": ("外出日期", "报备日期"),
        "start": ("外出日期+时间", "外出日期和时间", "外出日期及时间", "外出日期时间", "外出时间", "离开时间", "实际离开时间", "出发时间"),
        "end": ("实际返回时间", "实际返岗时间", "实际返回日期时间", "返回时间"),
        "reason": ("外出事由", "外出原因", "事由"),
        "supervisor": ("外出报备主管", "报备主管", "直属主管"),
        "submitted": ("答卷提交时间", "提交时间", "填写时间", "答卷时间"),
        "response_id": ("答卷编号", "答卷ID", "答卷序号", "提交编号", "记录编号", "记录ID", "答卷记录ID", "答卷记录编号"),
        "notes": ("备注", "说明"),
    },
    "reviews": {
        "issue_id": ("异常编号", "异常ID"),
        "status": ("复核状态", "复核结论", "处理结论"),
        "reviewer": ("复核人", "处理人"),
        "note": ("复核备注", "复核说明", "处理备注"),
        "fingerprint": ("证据版本", "证据指纹", "fingerprint"),
    },
}

REQUIRED = {
    "people": ("employee", "name", "person_type"),
    "gates": ("employee", "at", "channel", "direction", "result"),
    "punches": ("employee", "day", "times", "shift"),
    "makeup": ("employee", "day", "at"),
    "overtime": ("employee", "start", "end"),
    "leave": ("employee", "start", "end"),
    "outings": ("employee", "name", "start", "end", "reason", "supervisor"),
    "reviews": ("issue_id", "status", "reviewer", "note"),
}

SCAN_ROWS = 30
_TIME_LIST_SEPARATOR = re.compile(r"[,，、;；\n\r]+")
_DIGITS = re.compile(r"^[0-9]+$")
_ZERO_NUMBER_FORMAT = re.compile(r"^0{2,}$")


def _header(value):
    return "".join(ch for ch in unicodedata.normalize("NFKC", str(value or "")).casefold()
                   if ch.isalnum())


NORMALIZED = {
    kind: {field: tuple(map(_header, aliases)) for field, aliases in fields.items()}
    for kind, fields in HEADERS.items()
}


def _mapping(kind, row):
    headings = {}
    for index, cell in enumerate(row):
        key = _header(cell.value)
        if key:
            headings.setdefault(key, []).append(index)

    mapping, duplicates = {}, []
    for field, aliases in NORMALIZED[kind].items():
        for alias in aliases:
            if alias in headings:
                if len(headings[alias]) > 1:
                    duplicates.append(HEADERS[kind][field][0])
                mapping[field] = headings[alias][0]
                break
    return mapping, duplicates


def _interval_hint(kind, row, title):
    values = [str(title), *(str(cell.value or '') for cell in row)]
    overtime_named = any('加班' in value or '6.4' in value for value in values)
    leave_named = any('请假' in value or '休假' in value for value in values)
    if overtime_named or leave_named:
        return overtime_named and not leave_named if kind == 'overtime' else leave_named and not overtime_named
    headings = {_header(value) for value in values[1:]}
    if kind == 'overtime':
        return {'开始日期', '开始时间', '结束日期', '结束时间'} <= headings
    return {'申请开始时间', '申请结束时间'} <= headings


def _detect(rows, title, force_kind):
    best = None
    diagnostics = None
    kinds = (force_kind,) if force_kind else HEADERS
    for row_index, row in enumerate(rows, 1):
        for kind in kinds:
            mapping, duplicates = _mapping(kind, row)
            missing = [HEADERS[kind][field][0] for field in REQUIRED[kind] if field not in mapping]
            matched = len(REQUIRED[kind]) - len(missing)
            if diagnostics is None or matched > diagnostics[0]:
                diagnostics = (matched, missing)
            if missing:
                continue
            if not force_kind and kind in ("overtime", "leave") and not _interval_hint(kind, row, title):
                continue
            score = (matched, len(mapping), -row_index)
            if best is None or score > best[0]:
                best = (score, kind, row_index, mapping, duplicates)
    return best, diagnostics


def _cell(row, mapping, field):
    return row[mapping[field]] if field in mapping and mapping[field] < len(row) else None


def _value(row, mapping, field):
    return getattr(_cell(row, mapping, field), "value", None)


def _text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _id(cell, label):
    value = getattr(cell, "value", None)
    if isinstance(value, Real) and not isinstance(value, bool) and value == int(value):
        rendered = str(int(value))
        number_format = str(getattr(cell, "number_format", "") or "").split(";")[0]
        if _ZERO_NUMBER_FORMAT.fullmatch(number_format):
            rendered = rendered.zfill(len(number_format))
    else:
        rendered = _text(value)
    if not rendered:
        raise ValueError(f"{label}为空")
    return rendered


def _parse_temporal(value, epoch, *, time_only=False):
    if isinstance(value, (datetime, date, time)):
        return value
    if isinstance(value, Real) and not isinstance(value, bool):
        return from_excel(value, epoch)
    original = unicodedata.normalize("NFKC", _text(value))
    if not original:
        raise ValueError("日期或时间为空")
    if _DIGITS.fullmatch(original) and len(original) == 8:
        return datetime.strptime(original, "%Y%m%d").date()
    if re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", original) and (
        original.startswith("0.") or 4 <= len(original.split(".")[0]) <= 5
    ):
        return from_excel(float(original), epoch)

    normalized = (original.replace("年", "-").replace("月", "-").replace("日", " ")
                  .replace("/", "-").replace("时", ":").replace("分", ":").removesuffix("秒")
                  .strip().strip(":"))
    normalized = " ".join(normalized.split())
    formats = ("%Y-%m-%d", "%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M:%S.%f",
               "%H:%M", "%H:%M:%S", "%H:%M:%S.%f")
    for parse in (datetime.fromisoformat, time.fromisoformat):
        try:
            parsed = parse(normalized)
        except ValueError:
            continue
        if isinstance(parsed, datetime) and not re.search(r"[ T]\d", normalized):
            return parsed.date()
        return parsed
    for fmt in formats:
        try:
            parsed = datetime.strptime(normalized, fmt)
        except ValueError:
            continue
        if fmt == "%Y-%m-%d":
            return parsed.date()
        return parsed.time() if fmt.startswith("%H") else parsed
    if time_only and original == "0":
        return time()
    raise ValueError("日期或时间格式无法识别")


def _day(value, epoch, label):
    try:
        parsed = _parse_temporal(value, epoch)
        if isinstance(parsed, datetime):
            return parsed.date()
        if isinstance(parsed, date):
            return parsed
    except (ValueError, OverflowError):
        pass
    raise ValueError(f"{label}缺失或格式无效")


def _stamp(value, epoch, label, day=None, *, optional=False):
    if (value is None or value == "") and optional:
        return None
    try:
        parsed = _parse_temporal(value, epoch, time_only=day is not None)
        if isinstance(parsed, time) and day is not None:
            parsed = datetime.combine(day, parsed)
        if isinstance(parsed, datetime):
            return parsed.replace(tzinfo=None).isoformat(timespec="seconds")
    except (ValueError, OverflowError):
        pass
    raise ValueError(f"{label}缺失或不是可识别的日期时间")


def _direction(value):
    label = _header(value)
    if label in {"in", "entry", "进", "进门", "进入", "进场", "入", "入门", "入场", "入口", "进闸", "入闸", "进厂", "进园", "入园"}:
        return "in"
    if label in {"out", "exit", "出", "出门", "出去", "离开", "出场", "出口", "出闸", "出厂", "出园"}:
        return "out"
    raise ValueError("闸机进出方向缺失或未识别")


def _person_type(value):
    label = _header(_text(value))
    if label in {"1", "车间", "车间人员", "1车间"}:
        return 1
    if label in {"2", "办公室", "办公室人员", "办公", "2办公室"}:
        return 2
    raise ValueError("人员类型应为 1（车间）或 2（办公室）")


def _timestamp_list(value, epoch, work_day):
    if value is None or value == "":
        return []
    pieces = (piece.strip() for piece in _TIME_LIST_SEPARATOR.split(value)) if isinstance(value, str) else (value,)
    return [_stamp(piece, epoch, "打卡时间", work_day) for piece in pieces if piece != ""]


def _optional_stamp(value, epoch, label, day=None):
    return _stamp(value.strip() if isinstance(value, str) else value, epoch, label, day, optional=True)


def _parse_row(kind, row, mapping, epoch):
    def value(field):
        return _value(row, mapping, field)

    def literal(field):
        return _text(value(field))

    def required_text(field, label):
        result = literal(field)
        if not result:
            raise ValueError(f"{label}为空")
        return result

    def optional_day(field):
        return _day(value(field), epoch, HEADERS[kind][field][0]) if literal(field) else None

    if kind == "reviews":
        return {
            "issue_id": _id(_cell(row, mapping, "issue_id"), "异常编号"),
            "status": literal("status"), "reviewer": literal("reviewer"), "note": literal("note"),
            "fingerprint": literal("fingerprint"),
        }

    employee = _id(_cell(row, mapping, "employee"), "工号")
    data = {"employee": employee}
    if kind == "people":
        data.update(name=required_text("name", "姓名"), person_type=_person_type(value("person_type")))
    elif kind == "gates":
        day = optional_day("day")
        result = required_text("result", "开门结果")
        try:
            direction = _direction(value("direction"))
        except ValueError:
            if not any(marker in result for marker in ("失败", "拒绝")):
                raise
            direction = ""
        data.update(at=_stamp(value("at"), epoch, "门禁时间", day),
                    channel=required_text("channel", "门禁通道"), direction=direction, result=result)
    elif kind == "punches":
        day = _day(value("day"), epoch, "打卡日期")
        data.update(day=day.isoformat(), times=_timestamp_list(value("times"), epoch, day),
                    shift=required_text("shift", "班次名称"))
    elif kind == "makeup":
        day = _day(value("day"), epoch, "异常日期")
        data.update(day=day.isoformat(), at=_stamp(value("at"), epoch, "补卡时间", day),
                    submitted=_optional_stamp(value("submitted"), epoch, "提交时间", day), notes=literal("notes"))
    elif kind in {"overtime", "leave"}:
        day = optional_day("day")
        start = _stamp(value("start"), epoch, "申请开始时间", optional_day("start_day") or day)
        end = _stamp(value("end"), epoch, "申请结束时间", optional_day("end_day") or day or date.fromisoformat(start[:10]))
        if end <= start:
            raise ValueError("申请结束时间须晚于开始时间")
        data.update(start=start, end=end)
    else:
        day = optional_day("day")
        start = _stamp(value("start"), epoch, "外出日期+时间", day)
        end = _optional_stamp(value("end"), epoch, "实际返回时间", date.fromisoformat(start[:10]))
        if end is not None and end < start:
            raise ValueError("实际返回时间早于外出时间")
        data.update(name=literal("name"), start=start, end=end, reason=literal("reason"),
                    supervisor=literal("supervisor"), submitted=_optional_stamp(value("submitted"), epoch, "提交时间"),
                    response_id=literal("response_id"), notes=literal("notes"))
    return data


def parse_workbook(content: bytes, force_kind=None) -> dict:
    """Import rows by headers and return source-row errors without exposing their values."""
    if force_kind is not None and force_kind not in HEADERS:
        raise ValueError("不支持的导入数据类型")
    workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    tables, ignored = [], []
    forced_failure = None
    try:
        for sheet in workbook.worksheets:
            rows = sheet.iter_rows()
            preview = []
            for _, row in zip(range(SCAN_ROWS), rows):
                preview.append(row)
            found, diagnostics = _detect(preview, sheet.title, force_kind)
            if found is None:
                ignored.append(f"{sheet.title}：未识别表头")
                if force_kind and (forced_failure is None or diagnostics and diagnostics[0] > forced_failure[0]):
                    matched, missing = diagnostics or (0, [HEADERS[force_kind][f][0] for f in REQUIRED[force_kind]])
                    forced_failure = (matched, missing, sheet.title)
                continue

            _, kind, header_row, mapping, duplicates = found
            table = {"kind": kind, "sheet": sheet.title, "rows": [], "errors": []}
            tables.append(table)
            if duplicates:
                table["errors"].append("表头重复：" + "、".join(duplicates))
                continue
            for excel_row, row in enumerate(chain(preview[header_row:], rows), header_row + 1):
                if not any(_text(getattr(cell, "value", None)) for cell in row):
                    continue
                if kind == "reviews" and not any(_text(_value(row, mapping, field))
                                                 for field in ("status", "reviewer", "note")):
                    continue
                try:
                    record = _parse_row(kind, row, mapping, workbook.epoch)
                except ValueError as exc:
                    table["errors"].append(f"第 {excel_row} 行：{exc}")
                else:
                    record["_row"] = excel_row
                    table["rows"].append(record)

        if not tables and forced_failure:
            _, missing, title = forced_failure
            tables.append({"kind": force_kind, "sheet": title, "rows": [],
                           "errors": ["缺少必需表头：" + "、".join(missing)]})
    finally:
        workbook.close()
    return {"tables": tables, "ignored": ignored}


def write_workbook(sheets: dict[str, list[list]]) -> bytes:
    """Write a plain XLSX with the first row frozen and string cells treated as literal text."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, rows in (sheets or {"工作表": []}).items():
        sheet = workbook.create_sheet(re.sub(r"[\\/*?:\[\]]", " ", str(name))[:31].strip() or "工作表")
        widths = {}
        for row_number, values in enumerate(rows, 1):
            for column, value in enumerate(values, 1):
                if isinstance(value, str):
                    value = ILLEGAL_CHARACTERS_RE.sub("�", value)
                cell = sheet.cell(row_number, column, value)
                if isinstance(value, str):
                    cell.data_type = "s"
                if row_number == 1:
                    cell.fill = PatternFill("solid", fgColor="235953")
                    cell.font = Font(color="FFFFFF", bold=True)
                    cell.alignment = Alignment(vertical="center")
                if value is not None:
                    widest = max((sum(2 if unicodedata.east_asian_width(c) in ("F", "W") else 1 for c in line)
                                  for line in str(value).splitlines()), default=0)
                    widths[column] = min(64, max(widths.get(column, 12), widest + 3))
        if rows:
            sheet.freeze_panes = "A2"
            sheet.row_dimensions[1].height = 22
            if sheet.max_row > 1:
                sheet.auto_filter.ref = sheet.dimensions
        for column, width in widths.items():
            sheet.column_dimensions[get_column_letter(column)].width = width
    stream = BytesIO()
    workbook.save(stream)
    workbook.close()
    return stream.getvalue()
