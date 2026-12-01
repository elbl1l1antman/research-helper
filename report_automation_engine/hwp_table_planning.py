"""One table-planning entry point shared by the HWP writer and the split preview.

The writer measures the real body width in Hancom; the preview estimates it
from the template or page setup. Both then call :func:`plan_hwp_table`, so the
preview shows exactly the fragments, widths, and warnings the writer will use.
"""

from __future__ import annotations

import re
from typing import Any, Dict

try:
    from .hwp_style_config import TABLE_OUTPUT_DEFAULTS, margin_units, style_name_for_cell_role
    from .hwp_table_layout import _text_units, apply_vertical_banner_policy, plan_table_parts, prepare_report_table
    from .hwp_table_layout_options import LAYOUT_DEFAULTS
    from .hwp_table_output import apply_header_labels, format_table_display
    from .report_table_matrix import resolve_table_metadata
except ImportError:
    from hwp_style_config import TABLE_OUTPUT_DEFAULTS, margin_units, style_name_for_cell_role
    from hwp_table_layout import _text_units, apply_vertical_banner_policy, plan_table_parts, prepare_report_table
    from hwp_table_layout_options import LAYOUT_DEFAULTS
    from hwp_table_output import apply_header_labels, format_table_display
    from report_table_matrix import resolve_table_metadata


# Hancom breaks Korean header labels per character inside narrow table cells even when the
# style asks for word breaks, so long labels get explicit line breaks at natural points:
# before "(" or "_", after "/", and at spaces ("출력(프린팅)" -> "출력\n(프린팅)").
_SEGMENT = re.compile(r"[^\s(_/]*/|[(_][^\s(_/]*/?|[^\s(_/]+|\s+")


def _wrap_label(text: str, room_units: float) -> str:
    """Greedy line fill over natural segments; a segment longer than a line stays whole."""
    lines, current = [], ""
    for segment in _SEGMENT.findall(text):
        if segment.isspace():
            if current:
                current += " "
            continue
        if current and _text_units(current.rstrip() + segment) > room_units:
            lines.append(current.rstrip())
            current = segment
        else:
            current += segment
    if current.strip():
        lines.append(current.rstrip())
    return "\n".join(lines)


def add_header_break_hints(table: Dict[str, Any], style_config: Dict[str, Any] | None) -> Dict[str, Any]:
    """Break header labels wider than their column into lines at natural points.

    The width check uses the planned column widths minus the cell's side margins; labels that
    fit on one line keep their original text, so nothing changes where nothing would wrap.
    """
    widths = table.get("column_widths_hwpunit")
    header_rows = int(table.get("header_row_count") or 0)
    if not widths or not header_rows:
        return table
    config = style_config or {}
    changed = False
    matrix = []
    for row_index, row in enumerate(table["matrix"]):
        converted = []
        for col_index, cell in enumerate(row):
            text = str(cell.get("display_text") or "")
            if (row_index < header_rows and not cell.get("covered_by") and text and "\n" not in text
                    and cell.get("role") in {"banner_horizontal", "header"}):
                name = style_name_for_cell_role("header" if row_index == header_rows - 1 else cell["role"], config)
                font = config.get("paragraph_styles", {}).get(name, {}).get("font_size_pt", 9)
                margins = config.get("table_cell_styles", {}).get(name, {}).get("margins_mm") or {}
                room = sum(widths[col_index:col_index + int(cell.get("colspan") or 1)])
                room -= sum(margin_units(margins.get(side, 0)) for side in ("left", "right"))
                # 0.9: Hancom's bold glyphs run wider than the 1/0.55 character estimate.
                room_units = room * 0.9 / (font * 100)
                if _text_units(text) > room_units:
                    wrapped = _wrap_label(text, room_units)
                    if wrapped != text:
                        cell = {**cell, "display_text": wrapped}
                        changed = True
            converted.append(cell)
        matrix.append(converted)
    if not changed:
        return table
    return {**table, "matrix": matrix, "cells": [c for row in matrix for c in row]}


def table_font_size(style_config: Dict[str, Any] | None) -> float:
    if not style_config:
        return 9
    return max(style_config["paragraph_styles"][name]["font_size_pt"] for name in style_config["table_cell_styles"])


def choose_orientation(source, body_width, font_size, style_config, layout, landscape_width):
    """Return (orientation, width, parts) following ``wide_table_policy``."""
    policy = layout["wide_table_policy"]
    try:
        parts, error = plan_table_parts(source, body_width, font_size, style_config, layout), None
    except ValueError as exc:
        parts, error = None, exc
    rotate = landscape_width and (
        (policy == "landscape_if_needed" and parts is None)
        or (policy == "landscape_if_split" and (parts is None or len(parts) > 1))
    )
    if rotate:
        try:
            rotated = plan_table_parts(source, landscape_width, font_size, style_config, layout)
        except ValueError as exc:
            if parts is None:
                raise ValueError(f"세로 용지: {error} / 가로 용지: {exc}") from exc
        else:
            if parts is None or len(rotated) < len(parts):
                return "landscape", int(landscape_width), rotated
    if parts is None:
        raise error
    return "portrait", int(body_width), parts


def prepare_source(table, style_config, layout):
    """Apply the same display formatting and banner policy the writer uses."""
    metadata = resolve_table_metadata(table)
    source = {**table, "base_label": metadata["base_label"], "unit": metadata["unit"]}
    options = {**TABLE_OUTPUT_DEFAULTS, **(style_config or {}).get("table_output", {})}
    source = format_table_display(source, options)
    source = apply_header_labels(source, options)
    if "metadata_pattern" in options:
        source["metadata_pattern"] = options["metadata_pattern"]
    return apply_vertical_banner_policy(source, layout["vertical_banner_policy"]), metadata


def effective_layout(table, layout):
    """Drop saved cuts/widths that were made for a different column structure."""
    layout = {**LAYOUT_DEFAULTS, **(layout or {})}
    saved = layout.pop("col_count", None)
    matrix = table.get("matrix") or []
    count = len(matrix[0]) if matrix and matrix[0] else 0
    if saved is not None and saved != count and ("cuts" in layout or "column_widths_mm" in layout):
        layout.pop("cuts", None)
        layout.pop("column_widths_mm", None)
        return layout, f"저장된 분할·열 폭 보정은 {saved}열 표용이라 현재 {count}열 표에는 적용하지 않았습니다. 미리보기에서 다시 지정하세요."
    return layout, None


def plan_hwp_table(
    table: Dict[str, Any],
    body_width: int,
    style_config: Dict[str, Any] | None = None,
    layout: Dict[str, Any] | None = None,
    *,
    landscape_width: int | None = None,
) -> Dict[str, Any]:
    """Plan render-ready fragments for one package table with a ``matrix``.

    ``body_width`` is the current section's width. ``landscape_width`` is the
    width after rotating that section; pass ``None`` to forbid rotation.
    Raises ValueError with a user-facing reason when no layout is possible.
    """
    layout, ignored = effective_layout(table, layout)
    key = str(table.get("table_key", ""))
    font_size = table_font_size(style_config)
    # Resolve metadata before splitting so every fragment carries the same unit.
    source, metadata = prepare_source(table, style_config, layout)
    orientation, width, planned = choose_orientation(source, body_width, font_size, style_config, layout, landscape_width)
    parts = [prepare_report_table(part, layout["header_merge_policy"]) for part in planned]
    if {**TABLE_OUTPUT_DEFAULTS, **(style_config or {}).get("table_output", {})}.get("header_break_hints"):
        parts = [add_header_break_hints(part, style_config) for part in parts]

    warnings = [f"{key}: {ignored}"] if ignored else []
    if "확인 필요" in (metadata["base_label"], metadata["unit"]):
        warnings.append(f"{key}: BASE 조건 또는 단위를 확인해 주세요.")
    if source.get("vertical_banner_repeated"):
        warnings.append(f"{key}: 세로 배너 {source['vertical_banner_repeated']}개를 행마다 반복 표시했습니다.")
    for message in dict.fromkeys(m for part in planned for m in part.get("layout_warnings", [])):
        warnings.append(f"{key}: {message}")
    for message in dict.fromkeys(part["header_repeat_warning"] for part in parts if part.get("header_repeat_warning")):
        warnings.append(f"{key}: {message}")
    if orientation == "landscape":
        warnings.append(f"{key}: 세로 용지 본문 폭에 맞지 않아 이 표를 가로 용지 구역에 배치합니다.")
    if len(parts) > 1:
        warnings.append(f"{key}: 본문 폭에 맞춰 {len(parts)}개 표로 가로 분할했습니다. 보기/BASE 열은 반복됩니다.")
    return {"table_key": key, "orientation": orientation, "body_width_hwpunit": width,
            "parts": parts, "warnings": warnings, "layout": layout, "metadata": metadata}
