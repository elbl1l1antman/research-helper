from __future__ import annotations

import copy
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from report_automation_engine.hwp_style_config import DEFAULT_HWP_STYLE_CONFIG, validate_hwp_style_config
from report_automation_engine.hwp_table_layout import plan_table_parts, prepare_report_table
from report_automation_engine.hwp_table_output import apply_header_labels, metadata_text
from report_automation_engine.hwp_table_planning import add_header_break_hints


def cell(row, col, role, text, **extra):
    return {"row": row, "col": col, "rowspan": 1, "colspan": 1, "role": role, "display_text": text,
            "covered_by": "", "source_cell": f"R{row}C{col}", **extra}


def survey_table(labels=("2000년~2009년", "2010년~2019년", "2020년 이후")):
    header = [cell(1, 1, "base", "BASE:전체", colspan=2), cell(1, 2, "blank", "", covered_by="R1C1"),
              cell(1, 3, "banner_horizontal", "사례수")]
    header += [cell(1, 4 + i, "banner_horizontal", label) for i, label in enumerate(labels)]
    total = [cell(2, 1, "banner_vertical", "전체", colspan=2), cell(2, 2, "blank", "", covered_by="R2C1"),
             cell(2, 3, "value", "820")] + [cell(2, 4 + i, "value", "12.5") for i in range(len(labels))]
    body = [cell(3, 1, "banner_vertical", "활용 기술"), cell(3, 2, "stub", "아웃소싱형"),
            cell(3, 3, "value", "49")] + [cell(3, 4 + i, "value", "2.0") for i in range(len(labels))]
    matrix = [header, total, body]
    return {"table_key": "T1", "matrix": matrix, "cells": [c for row in matrix for c in row],
            "row_count": 3, "col_count": len(header), "base_label": "전체", "unit": "%", "sample_count": 820}


class HeaderOptionTests(unittest.TestCase):
    def test_header_labels_replace_base_and_count_only_in_header(self):
        table = apply_header_labels(survey_table(), {"base_header_text": "구   분", "count_header_text": "사례 수(개)"})
        self.assertEqual(table["matrix"][0][0]["display_text"], "구   분")
        self.assertEqual(table["matrix"][0][2]["display_text"], "사례 수(개)")
        self.assertEqual(table["matrix"][1][0]["display_text"], "전체")
        self.assertIs(apply_header_labels(table, {}), table)

    def test_metadata_text_fills_n_or_drops_it(self):
        pattern = "(Base : {base}, n={n}, 단위 : {unit})"
        self.assertEqual(metadata_text(pattern, "전체", "%", 1820), "(Base : 전체, n=1,820, 단위 : %)")
        self.assertEqual(metadata_text(pattern, "전체", "%", None), "(Base : 전체, 단위 : %)")

    def test_prepared_table_uses_metadata_pattern(self):
        table = {**survey_table(), "metadata_pattern": "(Base : {base}, n={n}, 단위 : {unit})"}
        self.assertEqual(prepare_report_table(table)["matrix"][0][0]["display_text"], "(Base : 전체, n=820, 단위 : %)")
        self.assertEqual(prepare_report_table(survey_table())["matrix"][0][0]["display_text"], "[BASE : 전체 | 단위 : %]")

    def test_count_header_with_unit_stays_tight(self):
        table = apply_header_labels(survey_table(), {"count_header_text": "사례 수(개)"})
        parts = plan_table_parts(table, 44220, 9)
        self.assertEqual(parts[0]["tight_columns"], [2])

    def test_spare_width_goes_to_wrapping_header_labels(self):
        parts = plan_table_parts(survey_table(), 44220, 9)
        widths = parts[0]["column_widths_hwpunit"]
        self.assertEqual(sum(widths), 44220 - 500)
        # Long header labels get more room than the stub column's proportional share would give.
        self.assertGreater(widths[3], 7.4 * 900)

    def test_value_min_units_lets_more_columns_fit(self):
        labels = tuple(f"특화설계보기{i}" for i in range(7))
        config = copy.deepcopy(DEFAULT_HWP_STYLE_CONFIG)
        self.assertEqual(len(plan_table_parts(survey_table(labels), 44220, 9, config)), 2)
        config["table_output"] = {**config.get("table_output", {}), "value_min_units": 4}
        config = validate_hwp_style_config(config)
        self.assertEqual(len(plan_table_parts(survey_table(labels), 44220, 9, config)), 1)

    def test_split_parts_repeat_the_sample_count_column(self):
        labels = tuple(f"특화설계보기{i}" for i in range(7))
        parts = plan_table_parts(survey_table(labels), 44220, 9)
        self.assertEqual(len(parts), 2)
        for part in parts:
            self.assertEqual(part["source_columns"][:3], [1, 2, 3])
            self.assertEqual(part["repeated_columns"], [1, 2, 3])
            self.assertEqual(part["tight_columns"], [2])
        self.assertEqual(sorted(c for part in parts for c in part["source_columns"][3:]), list(range(4, 11)))

    def test_text_options_are_validated(self):
        config = copy.deepcopy(DEFAULT_HWP_STYLE_CONFIG)
        config["table_output"] = {"metadata_pattern": "(Base : {base}, n={n})", "part_pattern": " ({index}/{count})",
                                  "base_header_text": "구   분", "value_min_units": 4}
        self.assertEqual(validate_hwp_style_config(config)["table_output"]["value_min_units"], 4)
        config["table_output"]["metadata_pattern"] = "{basis}"
        with self.assertRaisesRegex(ValueError, "metadata_pattern"):
            validate_hwp_style_config(config)
        config["table_output"]["metadata_pattern"] = "(Base : {base})"
        config["table_output"]["value_min_units"] = 12
        with self.assertRaisesRegex(ValueError, "value_min_units"):
            validate_hwp_style_config(config)

    def test_break_hints_only_touch_labels_wider_than_their_column(self):
        table = survey_table(("출력(프린팅)", "해석/시뮬레이션", "재료압출_MEX", "기타"))
        table.update(column_widths_hwpunit=[5000, 7000, 2900, 3800, 3800, 3800, 12000], header_row_count=1)
        config = copy.deepcopy(DEFAULT_HWP_STYLE_CONFIG)
        hinted = add_header_break_hints(table, config)
        labels = [cell["display_text"] for cell in hinted["matrix"][0][3:]]
        self.assertEqual(labels, ["출력\n(프린팅)", "해석/\n시뮬레이션", "재료압출\n_MEX", "기타"])
        table["column_widths_hwpunit"] = [5000, 7000, 2900, 12000, 12000, 12000, 12000]
        self.assertIs(add_header_break_hints(table, config), table)

    def test_header_break_hints_option_is_boolean(self):
        config = copy.deepcopy(DEFAULT_HWP_STYLE_CONFIG)
        config["table_output"] = {"header_break_hints": "yes"}
        with self.assertRaisesRegex(ValueError, "header_break_hints"):
            validate_hwp_style_config(config)


if __name__ == "__main__":
    unittest.main()
