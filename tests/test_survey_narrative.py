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
    ["500", "90.0", "12.0", "3.0", "4.0", "1.0"],
    [("활용 기술", "도입형", ["430", "91.0", "10.0", "2.0", "2.0", "1.5"]),
     ("활용 기술", "혼합형", ["15", "90.0", "25.0", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "자동차", ["60", "88.0", "15.0", "2.0", "2.0", "0.0"]),
     ("주 사업분야", "발전/에너지", ["14", "85.0", "45.0", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "조선/해양", ["20", "90.0", "30.0", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "기타", ["70", "80.0", "60.0", "0.0", "0.0", "0.0"]),
     ("주 사업분야", "소비재", ["8", "70.0", "70.0", "0.0", "0.0", "0.0"])])


class SurveyNarrativeTests(unittest.TestCase):
    def test_ranking_sentence_follows_2025_wording(self):
        first = build_narrative(TABLE).split("\n")[0]
        self.assertEqual(first, "3D프린팅 활용기업(500개)을 대상으로 3D프린팅에 활용하는 소재를 조사한 결과, "
                                "'플라스틱'이 90.0%로 가장 높게 나타났으며, 다음으로 '금속'(12.0%), '기타'(4.0%), "
                                "'세라믹'(3.0%) 순으로 나타남")

    def test_group_sentences_cite_rows_well_above_total(self):
        lines = build_narrative(TABLE).split("\n")
        self.assertEqual(lines[1], "활용 기술별로 살펴보면, '금속' 응답이 '혼합형'(25.0%)에서 타 유형 대비 높게 나타남")
        # "기타" rows and rows under min_group_n (소비재, n=8) are never cited.
        self.assertEqual(lines[2], "주 사업분야별로 살펴보면, '금속' 응답이 '발전/에너지'(45.0%)와 '조선/해양'(30.0%)에서 "
                                   "타 분야 대비 높게 나타남")

    def test_two_option_tables_list_both_in_column_order(self):
        table = survey_table(["도입함", "도입하지 않음"], ["500", "20.0", "80.0"], [], title="3D스캐너 도입 여부")
        self.assertEqual(build_narrative(table), "3D프린팅 활용기업(500개)을 대상으로 3D스캐너 도입 여부를 조사한 결과, "
                                                 "'도입함'이 20.0%, '도입하지 않음'이 80.0%로 나타남")

    def test_rank_basis_and_base_wording(self):
        table = survey_table(["성능", "가격"], ["450", "45.0", "35.0"], [], title="구매 시 고려사항(1순위)",
                             base="① 도입형 or ③ 혼합형")
        self.assertIn("도입형·혼합형 기업(450개)을 대상으로 구매 시 고려사항을 조사한 결과, ", build_narrative(table))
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

    def test_supplier_wording_and_sub_category_labels(self):
        table = survey_table(
            ["2000년 이전", "2020년 이후"], ["300", "10.0", "20.0"],
            [("주력 사업(대분류)", "장비제조", ["100", "11.0", "15.0"]),
             ("주력 사업(대분류)", "서비스", ["160", "8.0", "22.0"]),
             ("주력 사업(중분류)", "장비제조-3D프린터 국내 제조", ["40", "30.0", "10.0"]),
             ("주력 사업(중분류)", "서비스-출력지원 서비스", ["120", "6.0", "23.0"])],
            title="설립연도 구간")
        options = {"population": "3D프린팅 공급기업",
                   "group_labels": {"주력 사업(대분류)": "산업 유형", "주력 사업(중분류)": "세부 산업 유형"}}
        lines = build_narrative(table, options).split("\n")
        self.assertTrue(lines[0].startswith("3D프린팅 공급기업(300개)을 대상으로 설립연도 구간을 조사한 결과, "))
        self.assertEqual(lines[1], "세부 산업 유형별로 살펴보면, '2000년 이전' 응답이 '3D프린터 국내 제조'(30.0%)에서 "
                                   "타 유형 대비 높게 나타남")

    def test_category_banners_with_subtotals_read_as_one_dimension(self):
        table = survey_table(
            ["국내", "해외"], ["300", "60.0", "40.0"],
            [("장비제조", "소계", ["100", "40.0", "60.0"]),
             ("장비제조", "3D프린터 국내 제조", ["40", "80.0", "20.0"]),
             ("장비제조", "3D프린터 외산 유통", ["50", "20.0", "80.0"]),
             ("서비스", "소계", ["160", "70.0", "30.0"]),
             ("서비스", "출력지원 서비스", ["120", "78.0", "22.0"]),
             ("주력 사업(장비)", "국산 제조", ["45", "55.0", "45.0"]),
             ("주력 사업(장비)", "외산 유통", ["55", "30.0", "70.0"])],
            title="주요 판매처")
        options = {"population": "3D프린팅 공급기업", "subtotal_group": "산업 유형", "detail_group": "세부 산업 유형",
                   "group_labels": {"주력 사업(장비)": "장비 사업 유형"}}
        lines = build_narrative(table, options).split("\n")
        self.assertEqual(lines[1:], [
            "산업 유형별로 살펴보면, '해외' 응답이 '장비제조'(60.0%)에서 타 유형 대비 높게 나타남",
            "세부 산업 유형별로 살펴보면, '해외' 응답이 '3D프린터 외산 유통'(80.0%)에서 타 유형 대비 높게 나타남",
            "장비 사업 유형별로 살펴보면, '해외' 응답이 '외산 유통'(70.0%)에서 타 유형 대비 높게 나타남"])

    def test_mean_share_tables_name_options_by_the_upper_header(self):
        table = survey_table(["공공 (B to G)", "민간 (B to B, B to C)"], ["300", "35.0", "65.0"], [],
                             title="2025년 매출액 수요처별 비중")
        table["matrix"].insert(1, [cell("blank", "", covered_by="A1"), cell("blank", "", covered_by="A1"),
                                   cell("banner_horizontal", "사례수"), cell("banner_horizontal", "평균(%)"),
                                   cell("banner_horizontal", "평균(%)")])
        table["matrix"][0][2]["display_text"] = ""  # 사례수 sits on the lower row
        self.assertIn("'공공 (B to G)'이 35.0%, '민간 (B to B, B to C)'이 65.0%로 나타남", build_narrative(table))

    def test_raw_value_columns_and_question_titles(self):
        raw = survey_table(["0원", ".1", ".2", "3억원"], ["300", "10.0", "8.0", "6.0", "5.0"], [], title="총 매출액")
        self.assertEqual(build_narrative(raw), "")
        shares = survey_table(["0%", "100%", ".08", "2%"], ["20", "50.0", "40.0", "8.0", "8.0"], [], title="매출비중 - 기타")
        self.assertEqual(build_narrative(shares), "")
        question = survey_table(["예", "아니오"], ["300", "40.0", "60.0"], [],
                                title="데이터를 수집·관리하고 있습니까?")
        self.assertIn("대상으로 '데이터를 수집·관리하고 있습니까?' 질문의 응답을 조사한 결과, ", build_narrative(question))
        coded = survey_table(["01)자동차", "02)우주/항공", "평균(명)"], ["300", "2.0", "1.0", "2.5"], [],
                             title="수요 산업별 비중 - summary(평균)")
        self.assertIn("수요 산업별 비중을 조사한 결과, '자동차'가 2.0%, '우주/항공'이 1.0%로 나타남", build_narrative(coded))
        ranked = survey_table(["비용", "인력"], ["90", "50.0", "40.0"], [], title="AI 도입 장애 요인(1+2+3순위)")
        self.assertIn("AI 도입 장애 요인을 조사한 결과, 1순위부터 3순위 응답을 합친 기준으로 ", build_narrative(ranked))

    def test_amount_tables_report_the_mean_and_rank_columns(self):
        table = survey_table(["합계", "", "초급", "", "고급", ""], ["300", "5.0", "1500", "1.5", "450", "3.0", "900"],
                             [("장비제조", "소계", ["100", "9.0", "900", "1.0", "100", "3.5", "350"]),
                              ("장비제조", "3D프린터 국내 제조", ["40", "8.0", "320", "1.5", "25", "4.0", "160"]),
                              ("서비스", "소계", ["160", "3.0", "480", "0.5", "80", "2.0", "320"]),
                              ("서비스", "출력지원 서비스", ["120", "2.0", "240", "0.4", "48", "1.0", "120"])],
                             title="2025년 3D프린팅 전문인력 수", unit="명")
        table["matrix"].insert(1, [cell("blank", "", covered_by="A1"), cell("blank", "", covered_by="A1"),
                                   cell("banner_horizontal", "사례수")]
                               + [cell("banner_horizontal", m) for m in ["평균(명)", "합계(명)"] * 3])
        table["matrix"][0][2]["display_text"] = ""
        options = {"population": "3D프린팅 공급기업", "subtotal_group": "산업 유형", "amount_tables": True}
        self.assertEqual(build_narrative(table), "")  # opt-in
        self.assertEqual(build_narrative(table, options).split("\n"), [
            "3D프린팅 공급기업(300개)을 대상으로 2025년 3D프린팅 전문인력 수를 조사한 결과, 평균 5.0명으로 나타났으며, "
            "'고급'이 3.0명으로 가장 높고, 다음으로 '초급'(1.5명) 순으로 나타남",
            "산업 유형별로 살펴보면, 평균은 '장비제조'(9.0명)가 가장 높았으며, '서비스'(3.0명) 순으로 나타남"])

    def test_raw_value_tables_can_lose_the_launcher_text(self):
        raw = survey_table(["0원", ".1", ".2", "3억원"], ["300", "10.0", "8.0", "6.0", "5.0"], [], title="총 매출액")
        package = {"tables": [raw], "sections": [
            {"table_key": "T1", "narrative_final": "총 매출액은 '.1'이 8.0%로 가장 높게 나타남", "narrative_source": "최종 사용문"}]}
        self.assertEqual(apply_survey_narratives(package)["skipped"], 1)
        self.assertEqual(apply_survey_narratives(package, {"drop_raw_value_text": True})["cleared"], 1)
        self.assertEqual(package["sections"][0]["narrative_final"], "")

    def test_batchim_follows_the_word_before_a_note(self):
        self.assertTrue(has_batchim("출력(프린팅)"))
        self.assertFalse(has_batchim("발전/에너지"))
        self.assertTrue(has_batchim("수도권(서울,인천,경기)"))
        self.assertFalse(has_batchim("지사(사업장)"))


if __name__ == "__main__":
    unittest.main()
