#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import dataclasses
import datetime as dt
import json
import os
import re
import sys
from dataclasses import dataclass
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

import openpyxl
import yaml
from openpyxl.utils import column_index_from_string, get_column_letter


ERROR_MESSAGES: Dict[str, str] = {
    "E001": "配置文件不存在/无法读取",
    "E002": "YAML 解析失败",
    "E003": "配置字段缺失/非法",
    "E101": "时间格式不合法",
    "E102": "时间未对齐粒度且 policy=error",
    "E201": "目标工作表不存在",
    "E203": "找不到日期列",
    "E204": "找不到目标列",
    "E301": "日期解析失败",
    "E401": "日期/行未命中任何 block",
    "E501": "窗口映射为空",
    "E601": "单元格不是公式",
    "E602": "公式中无 AVERAGE",
    "E603": "未找到 AVERAGE 后小时乘数（仅改范围）",
    "E604": "存在 AVERAGE 但未命中可安全改写的时间轴范围",
}


def _as_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    return str(value)


def fmt_hours(hours: float) -> str:
    if abs(hours - round(hours)) < 1e-9:
        return str(int(round(hours)))
    s = f"{hours:.10f}".rstrip("0").rstrip(".")
    return s


class ConfigError(Exception):
    def __init__(self, code: str, message: Optional[str] = None):
        super().__init__(message or ERROR_MESSAGES.get(code, code))
        self.code = code
        self.message = message or ERROR_MESSAGES.get(code, code)


@dataclass(frozen=True)
class DateSpec:
    year: Optional[int]
    month: int
    day: int

    @staticmethod
    def parse(text: str) -> "DateSpec":
        s = text.strip()
        m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", s)
        if m:
            y, mo, d = map(int, m.groups())
            return DateSpec(y, mo, d)
        m = re.fullmatch(r"(\d{2})-(\d{2})", s)
        if m:
            mo, d = map(int, m.groups())
            return DateSpec(None, mo, d)
        raise ConfigError("E003", f"非法日期格式: {text!r}（仅支持 YYYY-MM-DD 或 MM-DD）")

    def bind_year(self, year: int) -> dt.date:
        return dt.date(self.year if self.year is not None else year, self.month, self.day)


@dataclass(frozen=True)
class DateRange:
    start: DateSpec
    end: DateSpec

    @staticmethod
    def parse(obj: Any) -> "DateRange":
        if isinstance(obj, str):
            parts = [p.strip() for p in re.split(r"~|—|–|-{2,}", obj) if p.strip()]
            if len(parts) == 2:
                return DateRange(DateSpec.parse(parts[0]), DateSpec.parse(parts[1]))
        if isinstance(obj, (list, tuple)) and len(obj) == 2:
            return DateRange(DateSpec.parse(_as_str(obj[0])), DateSpec.parse(_as_str(obj[1])))
        raise ConfigError("E003", f"非法 date_range: {obj!r}")

    def contains(self, date: dt.date) -> bool:
        start = self.start.bind_year(date.year)
        end = self.end.bind_year(date.year)
        return start <= date <= end


@dataclass(frozen=True)
class RowRange:
    start: int
    end: int

    @staticmethod
    def parse(obj: Any) -> "RowRange":
        if isinstance(obj, str):
            m = re.fullmatch(r"\s*(\d+)\s*~\s*(\d+)\s*", obj)
            if m:
                a, b = map(int, m.groups())
                return RowRange(a, b)
        if isinstance(obj, (list, tuple)) and len(obj) == 2:
            return RowRange(int(obj[0]), int(obj[1]))
        raise ConfigError("E003", f"非法 row_range: {obj!r}")

    def contains(self, row: int) -> bool:
        return self.start <= row <= self.end


@dataclass(frozen=True)
class TimeWindow:
    start: str
    end: str

    @staticmethod
    def parse(obj: Any) -> "TimeWindow":
        if isinstance(obj, str):
            parts = [p.strip() for p in re.split(r"~|—|–|-{1}", obj) if p.strip()]
            if len(parts) == 2:
                return TimeWindow(parts[0], parts[1])
        if isinstance(obj, (list, tuple)) and len(obj) == 2:
            return TimeWindow(_as_str(obj[0]).strip(), _as_str(obj[1]).strip())
        raise ConfigError("E003", f"非法 time window: {obj!r}")


@dataclass(frozen=True)
class Options:
    time_granularity_minutes: int = 15
    invalid_time_policy: str = "error"  # error|floor|round
    stop_at_keywords: Tuple[str, ...] = ("年平均负荷",)


@dataclass(frozen=True)
class Targets:
    sheet: str = "负荷数据&测算"
    date_col: str = "A"  # fixed by decision, but still configurable in schema
    header_row: int = 1
    data_start_row: int = 2
    time_row: int = 1
    time_col_start: str = "B"
    time_col_count: int = 96
    columns_mode: str = "col_letter"  # fixed: col_letter first


@dataclass(frozen=True)
class BlockSelector:
    date_ranges: Tuple[DateRange, ...] = ()
    row_ranges: Tuple[RowRange, ...] = ()

    def matches(self, row: int, date: Optional[dt.date]) -> bool:
        if self.row_ranges:
            if not any(rr.contains(row) for rr in self.row_ranges):
                return False
        if self.date_ranges:
            if date is None:
                return False
            if not any(dr.contains(date) for dr in self.date_ranges):
                return False
        return True


@dataclass(frozen=True)
class Block:
    name: str
    columns: Tuple[str, ...]
    selector: BlockSelector
    windows_by_column: Dict[str, Tuple[TimeWindow, ...]]
    index: int = 0


@dataclass(frozen=True)
class Config:
    version: int
    options: Options
    targets: Targets
    missing_cycle_policy: str  # keep_formula|zero|mark_na
    mark_na_text: str
    blocks: Tuple[Block, ...]


def parse_time_minutes(text: str) -> int:
    s = text.strip()
    m = re.fullmatch(r"(\d{1,2}):(\d{2})", s)
    if not m:
        raise ConfigError("E101", f"非法时间格式: {text!r}")
    hh, mm = map(int, m.groups())
    if hh == 24 and mm == 0:
        return 24 * 60
    if not (0 <= hh <= 23 and 0 <= mm <= 59):
        raise ConfigError("E101", f"非法时间: {text!r}")
    return hh * 60 + mm


def align_minutes(minutes: int, gran: int, policy: str) -> int:
    if minutes % gran == 0:
        return minutes
    if policy == "error":
        raise ConfigError("E102", f"时间未对齐粒度: {minutes}min, gran={gran}")
    if policy == "floor":
        return (minutes // gran) * gran
    if policy == "round":
        return int(round(minutes / gran) * gran)
    raise ConfigError("E003", f"非法 invalid_time_policy: {policy!r}")


def windows_to_time_columns(
    windows: Sequence[TimeWindow],
    *,
    gran: int,
    invalid_time_policy: str,
    time_col_start_index: int,
    time_col_count: int,
) -> List[int]:
    cols: List[int] = []
    for w in windows:
        start = align_minutes(parse_time_minutes(w.start), gran, invalid_time_policy)
        end_raw = parse_time_minutes(w.end)
        end = align_minutes(end_raw, gran, invalid_time_policy)
        if end_raw == 24 * 60:
            end = 24 * 60
        if end == start:
            continue
        if end < start:
            segments = [(start, 24 * 60), (0, end)]
        else:
            segments = [(start, end)]
        for seg_start, seg_end in segments:
            for m in range(seg_start, seg_end, gran):
                slot = m // gran
                cols.append(time_col_start_index + slot)
    cols = sorted(set(cols))
    min_col = time_col_start_index
    max_col = time_col_start_index + time_col_count - 1
    return [c for c in cols if min_col <= c <= max_col]


def columns_to_ranges(cols: Sequence[int], row: int) -> str:
    if not cols:
        return ""
    parts: List[str] = []
    start = prev = cols[0]
    for c in cols[1:]:
        if c == prev + 1:
            prev = c
            continue
        parts.append(f"{get_column_letter(start)}{row}:{get_column_letter(prev)}{row}")
        start = prev = c
    parts.append(f"{get_column_letter(start)}{row}:{get_column_letter(prev)}{row}")
    return ",".join(parts)


def normalize_ws(value: str) -> str:
    return re.sub(r"\s+", "", value)


def extract_average_calls(formula: str) -> List[Tuple[int, int, int]]:
    calls: List[Tuple[int, int, int]] = []
    i = 0
    while i < len(formula):
        m = re.search(r"(?i)\bAVERAGE\s*\(", formula[i:])
        if not m:
            break
        start = i + m.start()
        open_paren = i + m.end() - 1
        depth = 0
        j = open_paren
        while j < len(formula):
            ch = formula[j]
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    close_paren = j
                    calls.append((start, open_paren, close_paren))
                    i = close_paren + 1
                    break
            j += 1
        else:
            break
    return calls


_RANGE_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)$")


def is_time_axis_ranges_arg(
    arg_text: str,
    *,
    row: int,
    time_start_col: int,
    time_end_col: int,
) -> bool:
    if "!" in arg_text:
        return False
    tokens = [t.strip() for t in arg_text.split(",") if t.strip()]
    if not tokens:
        return False
    for token in tokens:
        m = _RANGE_RE.fullmatch(token)
        if not m:
            return False
        c1, r1, c2, r2 = m.groups()
        if int(r1) != row or int(r2) != row:
            return False
        i1 = column_index_from_string(c1)
        i2 = column_index_from_string(c2)
        if not (time_start_col <= i1 <= time_end_col and time_start_col <= i2 <= time_end_col):
            return False
    return True


def rewrite_formula_for_row(
    formula: str,
    *,
    row: int,
    new_ranges: str,
    new_hours: float,
    time_start_col: int,
    time_end_col: int,
) -> Tuple[str, Optional[str], bool]:
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula, "E601", False

    calls = extract_average_calls(formula)
    if not calls:
        return formula, "E602", False

    hours_text = fmt_hours(new_hours)
    arg_replacements: List[Tuple[int, int, str]] = []
    old_hours_literals: List[str] = []
    warn_code: Optional[str] = None
    for start, open_paren, close_paren in calls:
        args = formula[open_paren + 1 : close_paren]
        if not is_time_axis_ranges_arg(
            args, row=row, time_start_col=time_start_col, time_end_col=time_end_col
        ):
            continue
        arg_replacements.append((open_paren + 1, close_paren, new_ranges))
        after = formula[close_paren + 1 :]
        m_mul = re.match(r"\s*\*\s*(\d+(?:\.\d+)?)", after)
        if m_mul:
            old_hours_literals.append(m_mul.group(1))
        else:
            if warn_code is None:
                warn_code = "E603"

    if not arg_replacements:
        return formula, "E604", False

    out_parts: List[str] = []
    cursor = 0
    for a, b, text in sorted(arg_replacements, key=lambda x: x[0]):
        if a < cursor:
            continue
        out_parts.append(formula[cursor:a])
        out_parts.append(text)
        cursor = b
    out_parts.append(formula[cursor:])
    new_formula = "".join(out_parts)

    unique_old = sorted(set(old_hours_literals))
    if len(unique_old) == 1:
        old_text = unique_old[0]
        token_re = re.compile(rf"(?<![0-9.]){re.escape(old_text)}(?![0-9.])")
        new_formula = token_re.sub(hours_text, new_formula)
    elif len(unique_old) > 1:
        # 多个不同 old_hours 存在时，不做全局替换，避免误伤其它口径常量
        # 仍然保留 ranges 改写；小时数仅保证 AVERAGE 后紧随乘数不被误改写。
        if warn_code is None:
            warn_code = "E603"

    changed = normalize_ws(new_formula) != normalize_ws(formula)
    return new_formula, warn_code, changed


def read_yaml(path: str) -> Dict[str, Any]:
    try:
        with open(path, "r", encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    except FileNotFoundError as e:
        raise ConfigError("E001", str(e))
    except OSError as e:
        raise ConfigError("E001", str(e))
    except yaml.YAMLError as e:
        raise ConfigError("E002", str(e))


def load_config(path: str) -> Config:
    raw = read_yaml(path)
    return load_config_from_raw(raw)


def load_config_from_raw(raw: Dict[str, Any]) -> Config:
    if not isinstance(raw, dict):
        raise ConfigError("E003", "配置根节点必须是对象")
    version = int(raw.get("version", 0))
    if version != 1:
        raise ConfigError("E003", "仅支持 version=1")

    options_raw = raw.get("options") or {}
    targets_raw = raw.get("targets") or {}

    options = Options(
        time_granularity_minutes=int(options_raw.get("time_granularity_minutes", 15)),
        invalid_time_policy=_as_str(options_raw.get("invalid_time_policy") or "error"),
        stop_at_keywords=tuple(options_raw.get("stop_at_keywords") or ["年平均负荷"]),
    )

    targets = Targets(
        sheet=_as_str(targets_raw.get("sheet") or "负荷数据&测算"),
        date_col=_as_str(targets_raw.get("date_col") or "A"),
        header_row=int(targets_raw.get("header_row") or 1),
        data_start_row=int(targets_raw.get("data_start_row") or 2),
        time_row=int(targets_raw.get("time_row") or 1),
        time_col_start=_as_str(targets_raw.get("time_col_start") or "B"),
        time_col_count=int(targets_raw.get("time_col_count") or 96),
        columns_mode=_as_str(targets_raw.get("columns_mode") or "col_letter"),
    )

    missing_cycle_policy = _as_str(raw.get("missing_cycle_policy") or "keep_formula")
    if missing_cycle_policy not in {"keep_formula", "zero", "mark_na"}:
        raise ConfigError("E003", f"非法 missing_cycle_policy: {missing_cycle_policy!r}")
    mark_na_text = _as_str(raw.get("mark_na_text") or "无数据/数据缺失")

    blocks_raw = raw.get("blocks")
    if not isinstance(blocks_raw, list) or not blocks_raw:
        raise ConfigError("E003", "blocks 必须是非空数组")

    blocks: List[Block] = []
    for idx, b in enumerate(blocks_raw):
        if not isinstance(b, dict):
            raise ConfigError("E003", f"block[{idx}] 必须是对象")
        name = _as_str(b.get("name") or f"block_{idx+1}")
        columns_raw = b.get("columns")
        if not isinstance(columns_raw, list) or not columns_raw:
            raise ConfigError("E003", f"{name}: columns 必须是非空数组")
        columns = tuple(_as_str(x).strip().upper() for x in columns_raw if _as_str(x).strip())
        if not columns:
            raise ConfigError("E003", f"{name}: columns 不能为空")

        selector_raw = b.get("selector") or {}
        if not isinstance(selector_raw, dict):
            raise ConfigError("E003", f"{name}: selector 必须是对象")
        date_ranges_raw = selector_raw.get("date_ranges") or []
        row_ranges_raw = selector_raw.get("row_ranges") or []
        date_ranges = tuple(DateRange.parse(x) for x in date_ranges_raw) if date_ranges_raw else ()
        row_ranges = tuple(RowRange.parse(x) for x in row_ranges_raw) if row_ranges_raw else ()
        selector = BlockSelector(date_ranges=date_ranges, row_ranges=row_ranges)

        windows_raw = b.get("windows") or {}
        if not isinstance(windows_raw, dict):
            raise ConfigError("E003", f"{name}: windows 必须是对象（按列提供）")
        windows_by_column: Dict[str, Tuple[TimeWindow, ...]] = {}
        for col_key, win_list in windows_raw.items():
            col = _as_str(col_key).strip().upper()
            if not col:
                continue
            if not isinstance(win_list, list):
                raise ConfigError("E003", f"{name}: windows[{col}] 必须是数组")
            windows_by_column[col] = tuple(TimeWindow.parse(x) for x in win_list)

        blocks.append(
            Block(
                name=name,
                columns=columns,
                selector=selector,
                windows_by_column=windows_by_column,
                index=idx + 1,
            )
        )

    return Config(
        version=version,
        options=options,
        targets=targets,
        missing_cycle_policy=missing_cycle_policy,
        mark_na_text=mark_na_text,
        blocks=tuple(blocks),
    )


def excel_get_cell_str(ws: openpyxl.worksheet.worksheet.Worksheet, row: int, col_letter: str) -> Any:
    return ws[f"{col_letter}{row}"].value


def excel_set_cell(ws: openpyxl.worksheet.worksheet.Worksheet, row: int, col_letter: str, value: Any) -> None:
    ws[f"{col_letter}{row}"].value = value


def iter_data_rows(ws: openpyxl.worksheet.worksheet.Worksheet, *, cfg: Config) -> Iterable[Tuple[int, Optional[dt.date], Optional[str]]]:
    date_col = cfg.targets.date_col.upper()
    for r in range(cfg.targets.data_start_row, ws.max_row + 1):
        raw = excel_get_cell_str(ws, r, date_col)
        if raw is None or _as_str(raw).strip() == "":
            break
        text = _as_str(raw).strip()
        if any(k in text for k in cfg.options.stop_at_keywords):
            break
        try:
            if isinstance(raw, dt.datetime):
                d = raw.date()
            elif isinstance(raw, dt.date):
                d = raw
            else:
                d = dt.date.fromisoformat(text[:10])
        except Exception:
            yield r, None, "E301"
            continue
        yield r, d, None


def choose_block_for_cell(cfg: Config, *, row: int, date: Optional[dt.date], col: str) -> Optional[Block]:
    chosen: Optional[Block] = None
    col_u = col.upper()
    for b in cfg.blocks:
        if col_u not in b.columns:
            continue
        if not b.selector.matches(row, date):
            continue
        chosen = b
    return chosen


def _fmt_date_range(dr: DateRange) -> str:
    def fmt_spec(ds: DateSpec) -> str:
        if ds.year is None:
            return f"{ds.month:02d}-{ds.day:02d}"
        return f"{ds.year:04d}-{ds.month:02d}-{ds.day:02d}"

    return f"{fmt_spec(dr.start)}~{fmt_spec(dr.end)}"


def _fmt_row_range(rr: RowRange) -> str:
    return f"{rr.start}~{rr.end}"


def _fmt_windows(windows: Sequence[TimeWindow]) -> List[str]:
    return [f"{w.start}~{w.end}" for w in windows]


def default_out_path(in_path: str) -> str:
    root, ext = os.path.splitext(in_path)
    return f"{root}_auto{ext or '.xlsx'}"


def run(cfg_path: str, in_path: str, out_path: Optional[str], report_csv: str, report_json: str, dry_run: bool) -> int:
    raw_cfg = read_yaml(cfg_path)
    cfg = load_config_from_raw(raw_cfg)
    wb = openpyxl.load_workbook(in_path, data_only=False)
    if cfg.targets.sheet not in wb.sheetnames:
        raise ConfigError("E201", f"找不到工作表: {cfg.targets.sheet!r}")
    ws = wb[cfg.targets.sheet]

    date_col = cfg.targets.date_col.upper()
    if column_index_from_string(date_col) < 1:
        raise ConfigError("E203", f"非法日期列: {date_col!r}")

    time_start_col = column_index_from_string(cfg.targets.time_col_start.upper())
    time_end_col = time_start_col + cfg.targets.time_col_count - 1

    rows_report: List[Dict[str, Any]] = []
    stats = {"rewritten": 0, "skipped": 0, "missing": 0, "errors": 0, "warn": 0}

    for row, date, row_err in iter_data_rows(ws, cfg=cfg):
        for col in sorted({c for b in cfg.blocks for c in b.columns}):
            record: Dict[str, Any] = {
                "row": row,
                "date": date.isoformat() if date else None,
                "col": col,
                "block": None,
                "block_idx": None,
                "block_date_ranges": None,
                "block_row_ranges": None,
                "block_windows": None,
                "ranges": None,
                "hours": None,
                "action": None,
                "code": None,
                "message": None,
            }

            if row_err:
                record.update(action="error", code=row_err, message=ERROR_MESSAGES.get(row_err))
                rows_report.append(record)
                stats["errors"] += 1
                continue

            block = choose_block_for_cell(cfg, row=row, date=date, col=col)
            if block is None:
                record.update(action="skip", code="E401", message=ERROR_MESSAGES["E401"])
                rows_report.append(record)
                stats["skipped"] += 1
                continue

            record["block"] = block.name
            record["block_idx"] = block.index
            record["block_date_ranges"] = (
                [_fmt_date_range(dr) for dr in block.selector.date_ranges] if block.selector.date_ranges else []
            )
            record["block_row_ranges"] = (
                [_fmt_row_range(rr) for rr in block.selector.row_ranges] if block.selector.row_ranges else []
            )
            windows = block.windows_by_column.get(col.upper())
            record["block_windows"] = _fmt_windows(windows) if windows else []
            if not windows:
                if cfg.missing_cycle_policy == "zero":
                    if not dry_run:
                        excel_set_cell(ws, row, col, 0)
                    record.update(action="missing->zero", code=None, message=None, ranges=None, hours=None)
                    rows_report.append(record)
                    stats["missing"] += 1
                    continue
                if cfg.missing_cycle_policy == "mark_na":
                    if not dry_run:
                        excel_set_cell(ws, row, col, cfg.mark_na_text)
                    record.update(action="missing->mark_na", code=None, message=None, ranges=None, hours=None)
                    rows_report.append(record)
                    stats["missing"] += 1
                    continue
                record.update(action="missing->keep_formula", code=None, message=None, ranges=None, hours=None)
                rows_report.append(record)
                stats["missing"] += 1
                continue

            cols = windows_to_time_columns(
                windows,
                gran=cfg.options.time_granularity_minutes,
                invalid_time_policy=cfg.options.invalid_time_policy,
                time_col_start_index=time_start_col,
                time_col_count=cfg.targets.time_col_count,
            )
            if not cols:
                record.update(action="error", code="E501", message=ERROR_MESSAGES["E501"])
                rows_report.append(record)
                stats["errors"] += 1
                continue

            ranges = columns_to_ranges(cols, row)
            hours = len(cols) * cfg.options.time_granularity_minutes / 60.0
            record["ranges"] = ranges
            record["hours"] = float(fmt_hours(hours))

            old_value = excel_get_cell_str(ws, row, col)
            new_value, warn_code, changed = rewrite_formula_for_row(
                old_value,
                row=row,
                new_ranges=ranges,
                new_hours=hours,
                time_start_col=time_start_col,
                time_end_col=time_end_col,
            )

            if warn_code:
                record.update(code=warn_code, message=ERROR_MESSAGES.get(warn_code))
                stats["warn"] += 1

            if changed:
                if not dry_run:
                    excel_set_cell(ws, row, col, new_value)
                record.update(action="rewritten")
                stats["rewritten"] += 1
            else:
                if record.get("code") in {"E601", "E602", "E604"}:
                    record.update(action="skip")
                    stats["skipped"] += 1
                else:
                    record.update(action="skip")
                    stats["skipped"] += 1
            rows_report.append(record)

    out_path_final = out_path or default_out_path(in_path)
    if not dry_run:
        wb.save(out_path_final)

    os.makedirs(os.path.dirname(report_csv) or ".", exist_ok=True)
    os.makedirs(os.path.dirname(report_json) or ".", exist_ok=True)

    csv_fields = [
        "row",
        "date",
        "col",
        "block",
        "block_idx",
        "block_date_ranges",
        "block_row_ranges",
        "block_windows",
        "action",
        "ranges",
        "hours",
        "code",
        "message",
    ]
    with open(report_csv, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=csv_fields)
        w.writeheader()
        for r in rows_report:
            row_out = {k: r.get(k) for k in csv_fields}
            # CSV 里用分号拼接，便于 Excel 直接对比查看
            for key in ("block_date_ranges", "block_row_ranges", "block_windows"):
                if isinstance(row_out.get(key), list):
                    row_out[key] = ";".join(row_out[key])
            w.writerow(row_out)

    payload = {
        "meta": {
            "config": os.path.abspath(cfg_path),
            "config_echo": raw_cfg,
            "input": os.path.abspath(in_path),
            "output": os.path.abspath(out_path_final),
            "dry_run": dry_run,
            "generated_at": dt.datetime.now().isoformat(timespec="seconds"),
            "stats": stats,
        },
        "rows": rows_report,
    }
    with open(report_json, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    return 0


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="AvgFix 配置驱动公式改写工具（按列+纵向日期选区）")
    p.add_argument("--config", required=True, help="YAML 配置文件路径")
    p.add_argument("--in", dest="in_path", required=True, help="输入 Excel 文件路径")
    p.add_argument("--out", dest="out_path", default=None, help="输出 Excel 文件路径（默认 *_auto.xlsx）")
    p.add_argument("--report-csv", default="rewrite_summary.csv", help="CSV 报告输出路径")
    p.add_argument("--report-json", default="rewrite_summary.json", help="JSON 报告输出路径")
    p.add_argument("--dry-run", action="store_true", help="不写 Excel，仅输出报告")
    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_arg_parser().parse_args(argv)
    try:
        return run(
            cfg_path=args.config,
            in_path=args.in_path,
            out_path=args.out_path,
            report_csv=args.report_csv,
            report_json=args.report_json,
            dry_run=args.dry_run,
        )
    except ConfigError as e:
        sys.stderr.write(f"[{e.code}] {e.message}\n")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
