"""Make a report-form copy of an N/% pair TableN workbook: keep 사례수 and % columns only.

Each "[표 ...]" block whose column-header row reads "사례수 | N | % | N | % ..." is
collapsed to "사례수 | % | % ...", and the trailing "계" pair is dropped. The banner label
(merged over N and %) moves onto the kept % column. Other blocks are copied unchanged.
Values and number formats are copied; the source workbook is never modified.

--drop-banner NAME removes a banner group (its "■ NAME" row and the rows under it), e.g. a group
whose only row is "DK 분류 안됨". --rename-banner OLD=NEW renames a group ("주력 사업(대분류)=산업 유형").
--strip-row-prefix writes "장비제조-3D프린터 국내 제조" as "3D프린터 국내 제조" when "장비제조" is a row of
another group in the same block. With --single-header, blocks whose second header row is "사례수" plus one
repeated measure ("평균(%)") also lose that row.
Number formats that hide the leading zero ("####.0" shows 0.5 as ".5") get one ("###0.0").

Usage: pct_only_workbook.py <TableN.xlsx> <out.xlsx> [--sheet Sheet1] [--keep-total] [--plain-counts]
       [--drop-banner NAME ...] [--rename-banner OLD=NEW ...] [--strip-row-prefix]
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
parser.add_argument("--drop-banner", action="append", default=[], metavar="NAME",
                    help="Drop the rows of this banner group (label without the leading ■).")
parser.add_argument("--rename-banner", action="append", default=[], metavar="OLD=NEW")
parser.add_argument("--strip-row-prefix", action="store_true",
                    help="Drop a 'parent-' prefix from row labels when the parent is a row of another group.")
args = parser.parse_args()
drop_banners = {name.strip() for name in args.drop_banner}
rename_banners = dict((old.strip(), new.strip()) for old, new in (item.split("=", 1) for item in args.rename_banner))
MEASURE = re.compile(r"^(%|평균|합계|(평균|합계)?\s*\([^)]*\))$")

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


def with_leading_zero(fmt):
    """'####.0' / '#,###.0' -> '###0.0' / '#,##0.0' so 0.5 is not shown as '.5'."""
    return ";".join(re.sub(r"#(?=\.)", "0", part) if re.search(r"#\.", part) and not re.search(r"0\.", part)
                    else part for part in str(fmt).split(";"))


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
    measure_cols = [c for c in range(4, max_col + 1) if marks[c - 1]]
    measures = {re.sub(r"[\s▶◀]", "", marks[c - 1]) for c in measure_cols}
    uniform = (not paired and marks[2] == "사례수" and len(measures) == 1 and MEASURE.match(next(iter(measures)))
               # every measure column has a name of its own above it (not a merge from the 사례수 column)
               and all(text(start + 1, c) and merged_anchor.get((start + 1, c), (0, c))[1] == c for c in measure_cols))
    collapse_head = args.single_header and (paired or uniform)
    parents = {text(r, 2) for r in range(start, end) if text(r, 2)} if args.strip_row_prefix else set()
    banner = ""
    for r in range(start, end):
        if collapse_head and r == head:
            continue
        label = text(r, 1)
        if label.startswith("■"):
            banner = label.lstrip("■").strip()
        elif label:
            banner = ""
        if banner in drop_banners:
            continue
        orow = row_map[r] = next_row
        next_row += 1
        for new_c, c in enumerate(keep, 1):
            cell = src.cell(r, c)
            value = cell.value
            if paired and r == start + 1 and c > 3:
                value = anchored_text(r, c)
            if collapse_head and r == start + 1 and c == 3:
                value = text(head, 3) or "사례수"
            if c == 1 and isinstance(value, str) and value.lstrip().startswith("■"):
                name = value.lstrip().lstrip("■").strip()
                value = f"■ {rename_banners[name]}" if name in rename_banners else value
            if c == 2 and parents and isinstance(value, str) and "-" in value:
                parent, _, rest = value.partition("-")
                value = rest.strip() if parent.strip() in parents and rest.strip() else value
            sample = isinstance(value, str) and re.fullmatch(r"\(\s*[\d,]+\s*\)", value.strip())
            if sample and args.plain_counts:
                value = int(re.sub(r"[^\d]", "", value))
            target = out.cell(orow, new_c, value)
            if cell.has_style:
                target.number_format = "#,##0" if sample and args.plain_counts else with_leading_zero(cell.number_format)
                target.font = copy(cell.font)
                target.alignment = copy(cell.alignment)
    # Two header rows with 사례수 only on the lower one: 사례수 spans both, no blank box above it.
    if (not collapse_head and head in row_map and start + 1 in row_map and not text(start + 1, 3)
            and text(head, 3) == "사례수" and (start + 1, 3) not in merged_anchor and (head, 3) not in merged_anchor):
        out.cell(row_map[start + 1], 3).value = "사례수"
        out.cell(row_map[head], 3).value = None
        out.merge_cells(start_row=row_map[start + 1], end_row=row_map[head], start_column=3, end_column=3)
    # Keep merges that sit wholly in the label columns (A:C) of this block; blocks whose columns are copied
    # one-to-one also keep their header merges ("합계" over "평균(명) | 합계(명)").
    for rng in src.merged_cells.ranges:
        if start <= rng.min_row and rng.max_row < end and (rng.max_col <= 3 or not paired):
            kept = [v for k, v in row_map.items() if rng.min_row <= k <= rng.max_row]
            if not kept:  # every row of the merge was dropped
                continue
            top, bottom = min(kept), max(kept)
            if (top, bottom, rng.min_col, rng.max_col) != (bottom, bottom, rng.max_col, rng.max_col):
                out.merge_cells(start_row=top, end_row=bottom, start_column=rng.min_col, end_column=rng.max_col)

for c in range(1, 4):
    out.column_dimensions[get_column_letter(c)].width = src.column_dimensions[get_column_letter(c)].width or 12
out_wb.save(args.output)
print(f"blocks={len(blocks)} collapsed={collapsed} -> {args.output}")
