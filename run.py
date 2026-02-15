"""
LL試験書 Excel 生成。YAML/JSON を読み込み、Excel を出力する。
使い方: python run.py sample_input.yaml [-o 出力.xlsx]
"""
from __future__ import annotations

import argparse
import json
import logging
import math
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
logger = logging.getLogger(__name__)

# ---- 配色 ----
DEFAULT_HEADER_BG = "DDEBF7"
EXPECTED_BLOCK_BG = "FFE4CC"
RESULT_BLOCK_BG = "E2EFDA"
RESULT_OK_BG, RESULT_OK_FONT = "C6EFCE", "006100"
RESULT_NG_BG, RESULT_NG_FONT = "FFC7CE", "9C0006"
RESULT_INVALID_BG, RESULT_INVALID_FONT = "D9D9D9", "404040"
DATA_FONT_SIZE = 9
_THIN = Side(style="thin", color="000000")
DEFAULT_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

def _fill(color: str):
    return PatternFill(start_color=color, end_color=color, fill_type="solid")

def fill_default_header(): return _fill(DEFAULT_HEADER_BG)
def fill_expected_block(): return _fill(EXPECTED_BLOCK_BG)
def fill_result_block_default(): return _fill(RESULT_BLOCK_BG)
def font_header(): return Font(bold=True, color="000000", size=DATA_FONT_SIZE)
def font_data(): return Font(color="000000", size=DATA_FONT_SIZE)

# ---- 設定・スキーマ ----
@dataclass
class ToolConfig:
    use_expected_footnotes: bool = True
    expected_key: str = "expected"

    @classmethod
    def from_dict(cls, d: dict[str, Any]) -> ToolConfig:
        return cls(
            use_expected_footnotes=d.get("use_expected_footnotes", True),
            expected_key=str(d.get("expected_key", "expected")),
        )

RESULT_STATUS_VALUES = ("OK", "NG", "未実施", "無効")

@dataclass
class TestCase:
    blocks: dict[str, dict[str, Any]] = field(default_factory=dict)
    footnote_keys: dict[str, set[str]] = field(default_factory=dict)
    execution_info: dict[str, Any] = field(default_factory=dict)
    result_status: Any = field(default_factory=list)

    def __post_init__(self) -> None:
        if isinstance(self.result_status, list) and self.result_status:
            self.result_status = [s if s in ("OK", "NG", "無効") else "" for s in self.result_status]
        elif self.result_status not in (None, "") and not (isinstance(self.result_status, list) and len(self.result_status) == 0):
            if self.result_status not in RESULT_STATUS_VALUES and str(self.result_status).strip():
                self.result_status = "未実施"

    def get_result_for_index(self, idx: int) -> str:
        if isinstance(self.result_status, list):
            return self.result_status[idx] if idx < len(self.result_status) else ""
        return self.result_status if self.result_status != "未実施" else ""

def _resolve_block_value(raw: Any) -> tuple[dict[str, Any], set[str]]:
    resolved, footnote_keys = {}, set()
    if not isinstance(raw, dict):
        return resolved, footnote_keys
    for k, v in raw.items():
        if isinstance(v, dict):
            text = v.get("value") or v.get("text") or ""
            resolved[k] = str(text).strip() if text else ""
            if v.get("footnote"):
                footnote_keys.add(k)
        else:
            resolved[k] = str(v).strip() if v is not None else ""
    return resolved, footnote_keys

def parse_test_cases(data: list[dict[str, Any]]) -> list[TestCase]:
    cases = []
    for row in data:
        blocks, footnote_keys = {}, {}
        for k, v in row.items():
            if k in ("execution_info", "result_status", "ExecutionInfo", "ResultStatus"):
                continue
            if isinstance(v, dict):
                resolved, fn_set = _resolve_block_value(v)
                blocks[k] = resolved
                if fn_set:
                    footnote_keys[k] = fn_set
        ei = row.get("execution_info") or row.get("ExecutionInfo") or {}
        if not isinstance(ei, dict):
            ei = {}
        rs = row.get("result_status") or row.get("ResultStatus")
        rs = [str(s).strip() or "" for s in rs] if isinstance(rs, list) else (str(rs).strip() if rs is not None else [])
        cases.append(TestCase(blocks=blocks, footnote_keys=footnote_keys, execution_info=ei, result_status=rs))
    return cases

# ---- Excel 定数 ----
TABLE_COL_OFFSET = 2
TOP_HEADER_WIDTH = 52
HL_FIXED_WIDTH = 26
BLOCK_NAMES = {"test_id": "No", "result": "確認結果"}
RESULT_FIXED_COLUMNS = ("確認者", "確認日")
CIRCLED_NUMBERS = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
MAX_COLS_PER_ITEM = 6
EXPECTED_FOOTNOTE_THRESHOLD = 80
RESULT_DROPDOWN_VALUES = ("OK", "NG", "無効")
DISPLAY_WIDTH_PER_COL = 5.0
LINE_HEIGHT_PT = 12.0
MIN_ROW_HEIGHT = 12.75

def _str_val(v: object) -> str:
    return "" if v is None else str(v).strip()

def _display_width(s: str) -> float:
    if not s:
        return 0
    w = 0
    for c in str(s):
        ea = unicodedata.east_asian_width(c)
        w += 2.0 if ea in ("F", "W", "A") else 1.0
    return w

def _collect_column_keys(cases: list[TestCase], config: ToolConfig) -> dict[str, list[str]]:
    order, seen = {}, {}
    for case in cases:
        for block_name, block_dict in case.blocks.items():
            if block_name not in order:
                order[block_name], seen[block_name] = [], set()
            for col_key in block_dict:
                if col_key not in seen[block_name]:
                    seen[block_name].add(col_key)
                    order[block_name].append(col_key)
    return order

def _calc_item_col_counts(cases: list[TestCase], key_order: dict, config: ToolConfig) -> dict[tuple[str, str], int]:
    max_width = {}
    ek = config.expected_key
    for block, keys in key_order.items():
        if block == ek:
            continue
        for k in keys:
            max_width[(block, k)] = _display_width(k)
    for case in cases:
        for block, block_dict in case.blocks.items():
            for k, v in block_dict.items():
                key = (block, k)
                max_width[key] = max(max_width.get(key, 0), _display_width(_str_val(v)))
    return {key: min(MAX_COLS_PER_ITEM, max(2, math.ceil(w / DISPLAY_WIDTH_PER_COL))) for key, w in max_width.items()}

def _build_column_layout(config: ToolConfig, key_order: dict, item_col_counts: dict, expected_count: int) -> list[tuple[str, str, str, bool]]:
    layout = [("test_id", "No", BLOCK_NAMES["test_id"], True)]

    def add_block(block: str, keys: list[str]) -> None:
        for k in keys:
            cols = item_col_counts.get((block, k), 2)
            layout.append((block, k, k, True))
            for _ in range(cols - 1):
                layout.append((block, k, "", False))

    ek = config.expected_key
    for bn in key_order:
        if bn == ek:
            continue
        add_block(bn, key_order[bn])
    if ek in key_order:
        add_block(ek, key_order[ek])
    for col in RESULT_FIXED_COLUMNS:
        layout.append(("result", col, col, True))
        layout.append(("result", col, "", False))
    for i in range(expected_count):
        label = f"結果{CIRCLED_NUMBERS[i]}" if i < len(CIRCLED_NUMBERS) else f"結果{i+1}"
        layout.append(("result", label, label, True))
        layout.append(("result", label, "", False))
    return layout

def _block_ranges(layout: list) -> list[tuple[str, int, int]]:
    if not layout:
        return []
    ranges, start, prev = [], 1, layout[0][0]
    for i in range(1, len(layout) + 1):
        if i == len(layout):
            ranges.append((prev, start, i))
            break
        if layout[i][0] != prev:
            ranges.append((prev, start, i))
            start, prev = i + 1, layout[i][0]
    return ranges

def _header_fill_font(block: str, expected_key: str) -> tuple:
    if block == expected_key:
        return fill_expected_block(), font_header()
    if block == "result":
        return fill_result_block_default(), font_header()
    return fill_default_header(), font_header()

def _write_header_rows(ws: Worksheet, layout: list, ranges: list, start_row: int, col_offset: int, expected_key: str) -> None:
    row1, row2 = start_row, start_row + 1
    for block, start, end in ranges:
        s, e = start + col_offset, end + col_offset
        label = "確認項目" if block == expected_key else BLOCK_NAMES.get(block, block)
        if block == "test_id":
            ws.merge_cells(start_row=row1, start_column=s, end_row=row2, end_column=e)
            cell = ws.cell(row=row1, column=s, value=label)
        else:
            if s < e:
                ws.merge_cells(start_row=row1, start_column=s, end_row=row1, end_column=e)
            cell = ws.cell(row=row1, column=s, value=label)
        fill, font = _header_fill_font(block, expected_key)
        cell.fill, cell.font, cell.border = fill, font, DEFAULT_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    i = 0
    while i < len(layout):
        block, logical_name, display_name, is_data = layout[i]
        col_1 = i + 1 + col_offset
        if block == "test_id" or not is_data:
            i += 1
            continue
        span, j = 1, i + 1
        while j < len(layout) and layout[j][0] == block and layout[j][1] == logical_name and not layout[j][3]:
            span, j = span + 1, j + 1
        if span > 1:
            ws.merge_cells(start_row=row2, start_column=col_1, end_row=row2, end_column=col_1 + span - 1)
        cell = ws.cell(row=row2, column=col_1, value=display_name)
        fill, font = _header_fill_font(block, expected_key)
        cell.fill, cell.font, cell.border = fill, font, DEFAULT_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        i = j

def _add_conditional_formatting(ws: Worksheet, result_col: int, first_row: int, last_row: int) -> None:
    from openpyxl.formatting.rule import FormulaRule
    col = get_column_letter(result_col)
    rng = f"{col}{first_row}:{col}{last_row}"
    base = f"{col}{first_row}"
    for val, bg, fg in [("OK", RESULT_OK_BG, RESULT_OK_FONT), ("NG", RESULT_NG_BG, RESULT_NG_FONT), ("無効", RESULT_INVALID_BG, RESULT_INVALID_FONT)]:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'={base}="{val}"'], fill=_fill(bg), font=Font(color=fg)))

def _get_merged_span(ws: Worksheet, row: int, col: int) -> int:
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= row <= mr.max_row and mr.min_col == col:
            return mr.max_col - mr.min_col + 1
    return 1

def _calc_row_height(ws: Worksheet, row_idx: int, max_col: int) -> float:
    from openpyxl.cell.cell import MergedCell
    max_lines = 1
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        if isinstance(cell, MergedCell) or cell.value is None:
            continue
        text = str(cell.value).strip()
        if not text:
            continue
        span = _get_merged_span(ws, row_idx, col_idx)
        lines = max(1, math.ceil(_display_width(text) / (span * DISPLAY_WIDTH_PER_COL)))
        max_lines = max(max_lines, lines)
    return max(MIN_ROW_HEIGHT, max_lines * LINE_HEIGHT_PT)

def _apply_cell_merges(ws: Worksheet, layout: list, first_row: int, last_row: int, col_offset: int) -> None:
    item_info = []
    i = 0
    while i < len(layout):
        block, logical_name, _, is_data = layout[i]
        if block == "test_id" or not is_data:
            i += 1
            continue
        col_1 = i + 1 + col_offset
        span, j = 1, i + 1
        while j < len(layout) and layout[j][0] == block and layout[j][1] == logical_name and not layout[j][3]:
            span, j = span + 1, j + 1
        item_info.append((col_1, span))
        i = j
    for row_idx in range(first_row, last_row + 1):
        for item_col, span in item_info:
            if span >= 2:
                try:
                    ws.merge_cells(start_row=row_idx, start_column=item_col, end_row=row_idx, end_column=item_col + span - 1)
                except Exception:
                    pass

def _set_validation(ws: Worksheet, result_col: int, first_row: int, last_row: int) -> None:
    dv = DataValidation(type="list", formula1=", ".join(f'"{v}"' for v in RESULT_DROPDOWN_VALUES), allow_blank=True)
    dv.error, dv.errorTitle = "一覧から選択してください", "入力エラー"
    ws.add_data_validation(dv)
    dv.add(f"{get_column_letter(result_col)}{first_row}:{get_column_letter(result_col)}{last_row}")

def _write_sheet_header(ws: Worksheet, start_row: int, sheet_label: str | None) -> tuple[int, int, int]:
    row, w = start_row, TOP_HEADER_WIDTH
    hl_fill = fill_default_header()
    if sheet_label:
        ws.cell(row=row, column=1, value=f"対応HLシート: {sheet_label}").font = font_header()
        for c in range(1, w + 1):
            ws.cell(row=row, column=c).fill = hl_fill
            ws.cell(row=row, column=c).border = DEFAULT_BORDER
        if w >= 2:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=w)
        row += 1
    stats_start = w - 3
    label_row, value_row = row, row + 1
    for idx, label in enumerate(["総数", "OK", "NG", "-"]):
        c = stats_start + idx
        ws.cell(row=label_row, column=c, value=label).font = font_header()
        ws.cell(row=label_row, column=c).fill = hl_fill
        ws.cell(row=label_row, column=c).border = DEFAULT_BORDER
        ws.cell(row=value_row, column=c).border = DEFAULT_BORDER
        ws.cell(row=value_row, column=c).alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, w + 1):
        ws.column_dimensions[get_column_letter(c)].width = 5
    return value_row + 2, value_row, stats_start

def _build_table_at_row(ws: Worksheet, cases: list[TestCase], config: ToolConfig, reference: Any, offset_row: int) -> tuple[int, list[tuple[int, int]]]:
    from openpyxl.cell.cell import MergedCell

    if not cases:
        return offset_row, []

    col_off = TABLE_COL_OFFSET
    key_order = _collect_column_keys(cases, config)
    expected_count = len(key_order.get(config.expected_key, []))
    item_col_counts = _calc_item_col_counts(cases, key_order, config)
    layout = _build_column_layout(config, key_order, item_col_counts, expected_count)
    ranges = _block_ranges(layout)
    max_col = len(layout)
    w = HL_FIXED_WIDTH

    result_cols = [col_off + i for i, (block, name, _, is_data) in enumerate(layout, start=1) if block == "result" and name.startswith("結果") and is_data]

    start_row = offset_row
    table_stats_refs = []
    if reference:
        display = reference.strip() if isinstance(reference, str) else (reference.get("label") or reference.get("text") or "").strip()
        if display:
            hl_fill = fill_default_header()
            ws.cell(row=start_row, column=2, value=str(display).strip()).font = font_header()
            for c in range(2, w + 1):
                ws.cell(row=start_row, column=c).fill = hl_fill
                ws.cell(row=start_row, column=c).border = DEFAULT_BORDER
            if w > 2:
                ws.merge_cells(start_row=start_row, start_column=2, end_row=start_row, end_column=w)
            stats_start = w - 3
            lr, vr = start_row + 1, start_row + 2
            first_data_row = start_row + 6
            last_data_row = first_data_row + len(cases) - 1
            result_range = f"{get_column_letter(result_cols[0])}{first_data_row}:{get_column_letter(result_cols[-1])}{last_data_row}" if result_cols else ""
            header_range = f"{get_column_letter(result_cols[0])}{start_row+5}:{get_column_letter(result_cols[-1])}{start_row+5}" if result_cols else ""
            for idx, label in enumerate(["総数", "OK", "NG", "-"]):
                c = stats_start + idx
                ws.cell(row=lr, column=c, value=label).font = font_header()
                ws.cell(row=lr, column=c).fill = hl_fill
                ws.cell(row=lr, column=c).border = DEFAULT_BORDER
                vc = ws.cell(row=vr, column=c)
                vc.border = DEFAULT_BORDER
                vc.alignment = Alignment(horizontal="center", vertical="center")
                if idx == 0 and result_range:
                    vc.value = f"=ROWS({result_range})*COUNTA({header_range})"
                elif idx == 1 and result_range:
                    vc.value = f'=COUNTIF({result_range},"OK")'
                elif idx == 2 and result_range:
                    vc.value = f'=COUNTIF({result_range},"NG")'
                elif idx == 3 and result_range:
                    vc.value = f'=COUNTIF({result_range},"無効")'
                else:
                    vc.value = 0
                table_stats_refs.append((vr, c))
            start_row += 4

    first_data_row = start_row + 2
    _write_header_rows(ws, layout, ranges, start_row, col_off, config.expected_key)

    footnotes_by_text, footnotes_order = {}, []
    for case_num, case in enumerate(cases, start=1):
        row_idx = first_data_row + case_num - 1
        result_idx = 0
        for col_idx, (block, logical_name, display_name, is_data) in enumerate(layout, start=1):
            if not is_data:
                continue
            cell = ws.cell(row=row_idx, column=col_idx + col_off)
            val = None
            if block == "test_id":
                val = str(case_num)
            elif block == "result":
                if logical_name == "確認者":
                    val = _str_val(case.execution_info.get("ExecutedBy") or case.execution_info.get("確認者"))
                elif logical_name == "確認日":
                    val = _str_val(case.execution_info.get("ExecutedAt") or case.execution_info.get("確認日"))
                elif logical_name.startswith("結果"):
                    val = case.get_result_for_index(result_idx)
                    result_idx += 1
            else:
                raw = _str_val(case.blocks.get(block, {}).get(logical_name))
                as_footnote = block == config.expected_key and (logical_name in case.footnote_keys.get(block, set()) or (config.use_expected_footnotes and len(raw) > EXPECTED_FOOTNOTE_THRESHOLD))
                if as_footnote and raw:
                    if raw not in footnotes_by_text:
                        ref = f"※{len(footnotes_order)+1}"
                        footnotes_by_text[raw] = ref
                        footnotes_order.append((ref, raw))
                    val = footnotes_by_text[raw]
                else:
                    val = raw
            if val is not None:
                cell.value = val
            cell.border = DEFAULT_BORDER

    last_data_row = first_data_row + len(cases) - 1
    footnote_start = last_data_row + 2
    if footnotes_order:
        for i, (ref, text) in enumerate(footnotes_order):
            r = footnote_start + i
            ws.cell(row=r, column=1+col_off, value=f"{ref}: {text}").font = font_data()
            ws.cell(row=r, column=1+col_off).alignment = Alignment(vertical="top", wrap_text=True)
            if max_col > 1:
                ws.merge_cells(start_row=r, start_column=1+col_off, end_row=r, end_column=max_col+col_off)

    next_row = (footnote_start + len(footnotes_order) + 4) if footnotes_order else (last_data_row + 5)

    for rc in result_cols:
        if last_data_row >= first_data_row:
            _set_validation(ws, rc, first_data_row, last_data_row)
            _add_conditional_formatting(ws, rc, first_data_row, last_data_row)

    for col_idx in range(1, max_col + col_off + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 5
    ws.row_dimensions[start_row].height = 13.5
    ws.row_dimensions[start_row + 1].height = 13.5
    _apply_cell_merges(ws, layout, first_data_row, last_data_row, col_off)

    for row_idx in range(start_row, last_data_row + 1):
        for col_idx in range(1 + col_off, max_col + col_off + 1):
            ws.cell(row=row_idx, column=col_idx).border = DEFAULT_BORDER

    data_font = font_data()
    center_cols = {col_off + i for i, (block, _, _, is_data) in enumerate(layout, start=1) if is_data and (block == "test_id" or block == "result")}
    for row_idx in range(first_data_row, last_data_row + 1):
        for col_idx in range(1 + col_off, max_col + col_off + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if isinstance(cell, MergedCell):
                continue
            cell.font = data_font
            cell.alignment = Alignment(horizontal="center" if col_idx in center_cols else "left", vertical="center", wrap_text=True)

    for row_idx in range(first_data_row, last_data_row + 1):
        ws.row_dimensions[row_idx].height = _calc_row_height(ws, row_idx, max_col + col_off)

    return next_row, table_stats_refs

def create_excel(tables: list[dict], config: ToolConfig, output_path: str, sheet_name: str = "LL試験", sheet_label: str | None = None) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]
    top_next_row, value_row, stats_start = _write_sheet_header(ws, 1, sheet_label)
    refs_total, refs_ok, refs_ng, refs_invalid = [], [], [], []

    current_row = top_next_row
    for table in tables:
        cases = table.get("cases", [])
        if not cases:
            continue
        current_row, refs = _build_table_at_row(ws, cases, config, table.get("reference") or table.get("hl_reference"), current_row)
        for i, (r, c) in enumerate(refs):
            (refs_total if i == 0 else refs_ok if i == 1 else refs_ng if i == 2 else refs_invalid).append((r, c))

    def sum_f(refs):
        return "0" if not refs else "=SUM(" + ",".join(get_column_letter(c) + str(r) for r, c in refs) + ")"
    ws.cell(row=value_row, column=stats_start).value = sum_f(refs_total)
    ws.cell(row=value_row, column=stats_start + 1).value = sum_f(refs_ok)
    ws.cell(row=value_row, column=stats_start + 2).value = sum_f(refs_ng)
    ws.cell(row=value_row, column=stats_start + 3).value = sum_f(refs_invalid)
    wb.save(output_path)

# ---- エントリ ----
def load_input(path: Path) -> dict:
    text = path.read_text(encoding="utf-8")
    suffix = path.suffix.lower()
    if suffix in (".yaml", ".yml"):
        data = yaml.safe_load(text) or {}
    elif suffix == ".json":
        data = json.loads(text)
    else:
        raise ValueError("拡張子は .yaml, .yml, .json のいずれかにしてください")
    if not isinstance(data, dict):
        raise ValueError("ルートはオブジェクトである必要があります")
    return data

def main() -> int:
    parser = argparse.ArgumentParser(description="LL試験書をYAML/JSONからExcelで生成")
    parser.add_argument("input", type=Path, help="入力YAMLまたはJSON")
    parser.add_argument("-o", "--output", type=Path, help="出力Excel（未指定時は入力ベースで .xlsx）")
    parser.add_argument("--sheet-name", default="LL試験", help="シート名")
    args = parser.parse_args()

    if not args.input.exists():
        logger.error("input file not found: %s", args.input)
        return 1

    try:
        data = load_input(args.input)
    except Exception as e:
        logger.exception("Failed to load input: %s", e)
        return 1

    config = ToolConfig.from_dict(data.get("config") or {})
    out_path = args.output or args.input.with_suffix(".xlsx")
    sheet_label = data.get("sheet_name") or data.get("hl_sheet_name") or data.get("hl_sheet")

    if isinstance(data.get("tables"), list):
        tables_input = data["tables"]
    else:
        cases_data = data.get("test_cases") or data.get("cases") or data.get("items") or []
        ref = data.get("reference") or data.get("hl_reference")
        tables_input = [{"reference": ref, "test_cases": cases_data}] if cases_data else []

    tables = []
    for t in tables_input:
        ref = t.get("reference") or t.get("hl_reference")
        cases_data = t.get("test_cases") or t.get("cases") or []
        try:
            cases = parse_test_cases(cases_data)
        except Exception as e:
            logger.exception("Failed to parse test cases: %s", e)
            return 1
        if cases:
            tables.append({"reference": ref, "cases": cases})

    if not tables:
        logger.warning("no tables found, skipping output.")
        return 0

    try:
        create_excel(tables, config, str(out_path), sheet_name=args.sheet_name, sheet_label=sheet_label)
    except Exception as e:
        logger.exception("Failed to generate Excel: %s", e)
        return 1

    logger.info("Output: %s", out_path)
    return 0

if __name__ == "__main__":
    sys.exit(main())
