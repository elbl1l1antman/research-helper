"""Make a report-form copy of an N/% pair TableN workbook: keep 사례수 and % columns only.

Each "[표 ...]" block whose column-header row reads "사례수 | N | % | N | % ..." is
collapsed to "사례수 | % | % ...", and the trailing "계" pair is dropped. The banner label
(merged over N and %) moves onto the kept % column. Other blocks are copied unchanged.
Values and number formats are copied; the source workbook is never modified.

Usage: pct_only_workbook.py <TableN.xlsx> <out.xlsx> [--sheet Sheet1] [--keep-total] [--plain-counts]
"""
import argparse
import re
from copy import copy

import openpyxl
from openpyxl.utils import get_column_letter

parser = argparse.ArgumentParser()
parser.add_argument("source")
parser.add_argument("output")
parser.add_argument("--sheet", default="Sheet1")
parser.add_argument("--keep-total", action="store_true", help="Keep the trailing 계 column.")
parser.add_argument("--single-header", action="store_true",
                    help="Drop the '사례수 | % | %' row of collapsed blocks; 사례수 moves onto the banner row.")
parser.add_argument("--plain-counts", action="store_true", help="Write '(820)' sample counts as numbers (820).")
args = parser.parse_args()

wb = openpyxl.load_workbook(args.source)
src = wb[args.sheet]
out_wb = openpyxl.Workbook()
out = out_wb.active
out.title = args.sheet

max_col = src.max_column
merged_anchor = {}
for rng in src.merged_cells.ranges:
    for r in range(rng.min_row, rng.max_row + 1):
        for c in range(rng.min_col, rng.max_col + 1):
            merged_anchor[(r, c)] = (rng.min_row, rng.min_col)


def text(r, c):
    v = src.cell(r, c).value
    return "" if v is None else str(v).strip()


def anchored_text(r, c):
    ar, ac = merged_anchor.get((r, c), (r, c))
    return text(ar, ac)


starts = [r for r in range(1, src.max_row + 1) if text(r, 1).startswith("[표")]
blocks = list(zip(starts, starts[1:] + [src.max_row + 1]))
collapsed = 0
next_row = 1
row_map = {}
for start, end in blocks:
    head = start + 2  # row with 사례수 | N | %
    marks = [text(head, c) for c in range(1, max_col + 1)]
    paired = "N" in marks and "%" in marks
    if paired:
        keep = [1, 2, 3]
        for c in range(4, max_col + 1):
            if marks[c - 1] != "%":
                continue
            label = anchored_text(start + 1, c)
            if label == "계" and not args.keep_total:
                continue
            keep.append(c)
        collapsed += 1
    else:
        keep = [c for c in range(1, max_col + 1)]
    for r in range(start, end):
        if paired and args.single_header and r == head:
            continue
        orow = row_map[r] = next_row
        next_row += 1
        for new_c, c in enumerate(keep, 1):
            cell = src.cell(r, c)
            value = cell.value
            if paired and r == start + 1 and c > 3:
                value = anchored_text(r, c)
            if paired and args.single_header and r == start + 1 and c == 3:
                value = text(head, 3) or "사례수"
            sample = isinstance(value, str) and re.fullmatch(r"\(\s*[\d,]+\s*\)", value.strip())
            if sample and args.plain_counts:
                value = int(re.sub(r"[^\d]", "", value))
            target = out.cell(orow, new_c, value)
            if cell.has_style:
                target.number_format = "#,##0" if sample and args.plain_counts else cell.number_format
                target.font = copy(cell.font)
                target.alignment = copy(cell.alignment)
    # Keep merges that sit wholly in the label columns (A:C) of this block.
    for rng in src.merged_cells.ranges:
        if start <= rng.min_row and rng.max_row < end and rng.max_col <= 3:
            top, bottom = row_map.get(rng.min_row), row_map.get(rng.max_row)
            if top is None or bottom is None:
                bottom = max(v for k, v in row_map.items() if rng.min_row <= k <= rng.max_row)
                top = min(v for k, v in row_map.items() if rng.min_row <= k <= rng.max_row)
            if (top, bottom, rng.min_col, rng.max_col) != (bottom, bottom, rng.max_col, rng.max_col):
                out.merge_cells(start_row=top, end_row=bottom, start_column=rng.min_col, end_column=rng.max_col)

for c in range(1, 4):
    out.column_dimensions[get_column_letter(c)].width = src.column_dimensions[get_column_letter(c)].width or 12
out_wb.save(args.output)
print(f"blocks={len(blocks)} collapsed={collapsed} -> {args.output}")
