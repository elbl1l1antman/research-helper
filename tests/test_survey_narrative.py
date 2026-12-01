from __future__ import annotations

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from report_automation_engine.survey_narrative import (apply_survey_narratives, build_narrative, has_batchim,
                                                       target_text)


def cell(role, text, **extra):
    return {"role": role, "display_text": text, "covered_by": "", "colspan": 1, "rowspan": 1, **extra}


def survey_table(options, total, rows, title="3D프린팅에 활용하는 소재 (중복응답)", base="전체", unit="%"):
    header = [cell("base", "BASE:전체", colspan=2), cell("blank", "", covered_by="R1C1"), cell("banner_horizontal", "사례수")]
    header += [cell("banner_horizontal", label) for label in options]
    matrix = [header, [cell("banner_vertical", "전체", colspan=2), cell("blank", "", covered_by="R2C1"),
                       cell("value", total[0])] + [cell("value", v) for v in total[1:]]]
    group = None
    for name, label, values in rows:
        first = cell("banner_vertical", name) if name != group else cell("blank", "", covered_by="banner")
        group = name
        matrix.append([first, cell("stub", label), cell("value", values[0])] + [cell("value", v) for v in values[1:]])
    return {"table_key": "T1", "title": title, "base_label": base, "unit": unit, "matrix": matrix}


TABLE = survey_table(
    ["플라스틱", "금속", "세라믹", "기타", "잘 모름"],
    ["820", "94.0", "11.5", "2.3", "2.4", "1.0"],
    [("활용 기술", "도입형", ["758", "95.0", "10.0", "2.0", "2.0", "0.5"]),
     ("활용 기술", "혼합형", ["13", "90.0", "23.1", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "자동차", ["51", "92.0", "15.0", "2.0", "2.0", "0.0"]),
     ("주 사업분야", "발전/에너지", ["12", "88.0", "41.7", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "조선/해양", ["19", "90.0", "26.3", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "기타", ["72", "80.0", "60.0", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "소비재", ["8", "70.0", "70.0", "0.0", "0.0", "0.0"])])


class SurveyNarrativeTests(unittest.TestCase):
    def test_ranking_sentence_follows_2025_wording(self):
        first = build_narrative(TABLE).split("\n")[0]
        self.assertEqual(first, "3D프린팅 활용기업(820개)을 대상으로 3D프린팅에 활용하는 소재를 조사한 결과, "
                                "'플라스틱'이 94.0%로 가장 높게 나타났으며, 다음으로 '금속'(11.5%), '기타'(2.4%), "
                                "'세라믹'(2.3%) 순으로 나타남")

    def test_group_sentences_cite_rows_well_above_total(self):
        lines = build_narrative(TABLE).split("\n")
        self.assertEqual(lines[1], "활용 기술별로 살펴보면, '금속' 응답이 '혼합형'(23.1%)에서 타 유형 대비 높게 나타남")
        # "기타" rows and rows under min_group_n (소비재, n=8) are never cited.
        self.assertEqual(lines[2], "주 사업분야별로 살펴보면, '금속' 응답이 '발전/에너지'(41.7%)와 '조선/해양'(26.3%)에서 "
                                   "타 분야 대비 높게 나타남")

    def test_two_option_tables_list_both_in_column_order(self):
        table = survey_table(["도입함", "도입하지 않음"], ["820", "14.8", "85.2"], [], title="3D스캐너 도입 여부")
        self.assertEqual(build_narrative(table), "3D프린팅 활용기업(820개)을 대상으로 3D스캐너 도입 여부를 조사한 결과, "
                                                 "'도입함'이 14.8%, '도입하지 않음'이 85.2%로 나타남")

    def test_rank_basis_and_base_wording(self):
        table = survey_table(["성능", "가격"], ["786", "44.4", "39.9"], [], title="구매 시 고려사항(1순위)",
                             base="① 도입형 or ③ 혼합형")
        self.assertIn("도입형·혼합형 기업(786개)을 대상으로 구매 시 고려사항을 조사한 결과, ", build_narrative(table))
        self.assertEqual(target_text("C2_3_1>0 응답자", 5, {"count_unit": "개"}), "해당 응답 기업(5개)을")

    def test_non_percent_tables_and_user_text_are_left_alone(self):
        self.assertEqual(build_narrative({**TABLE, "unit": "명"}), "")
        package = {"tables": [TABLE], "sections": [
            {"table_key": "T1", "narrative_final": "직접 쓴 문장", "narrative_source": "사용자 수정문"}]}
        self.assertEqual(apply_survey_narratives(package)["kept_user_text"], 1)
        self.assertEqual(package["sections"][0]["narrative_final"], "직접 쓴 문장")
        package["sections"][0]["narrative_source"] = "최종 사용문"
        apply_survey_narratives(package)
        self.assertEqual(len(package["sections"][0]["narrative_blocks"]), 3)

    def test_batchim_ignores_closing_brackets(self):
        self.assertTrue(has_batchim("출력(프린팅)"))
        self.assertFalse(has_batchim("발전/에너지"))


if __name__ == "__main__":
    unittest.main()
