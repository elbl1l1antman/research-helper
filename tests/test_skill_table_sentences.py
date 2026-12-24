"""research-report-helper 스킬 스크립트와 패키지 빌드 검증.

합성 집계표를 openpyxl로 저장한 뒤 실제 엔진 파서를 거쳐 수치·문장·패키지 구성을
확인한다(Office·COM 불필요).
"""

import importlib.util
import json
import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPT = REPO_ROOT / "skills" / "research-report-helper" / "scripts" / "table_sentences.py"


def _load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module  # dataclass가 모듈을 찾을 수 있도록 먼저 등록
    spec.loader.exec_module(module)
    return module


ts = _load("skill_table_sentences", SCRIPT)
build = _load("build_skill_tool", REPO_ROOT / "tools" / "build_skill.py")

MEDIA_TABLE = [
    ["[표 1] 주 이용 매체"],
    ["구분", None, "사례수", "방송매체", "인터넷", "신문", "기타"],
    ["전체", None, 1000, 80.2, 12.1, 5.0, 2.7],
    ["성별", "남성", 500, 75.0, 17.0, 6.0, 2.0],
    [None, "여성", 500, 85.4, 7.2, 4.0, 3.4],
    ["연령", "20대", 300, 60.0, 30.0, 5.0, 5.0],
    [None, "30~40대", 400, 82.0, 10.0, 6.0, 2.0],
    [None, "50대 이상", 280, 95.1, 1.0, 3.9, 0.0],
    [None, "70대 이상", 20, 40.0, 10.0, 30.0, 20.0],
]
LIKERT_TABLE = [
    ["[표 2] 서비스 만족도"],
    ["구분", None, "사례수", "매우 불만족", "불만족", "보통", "만족", "매우 만족",
     "부정", "보통(중립)", "긍정", "5점 평균"],
    ["전체", None, 1000, 2, 8, 30, 40, 20, 10, 30, 60, 3.68],
]
MULTI_TABLE = [
    ["[표 3] 이용 경로(복수응답)"],
    ["구분", None, "사례수", "TV", "유튜브", "포털"],
    ["전체", None, 500, 70.0, 55.0, 40.0],
]


def save(tmp_path, *blocks, merge_banners=False, name="tables.xlsx"):
    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        ws.title = "Data"
        for block in blocks:
            for row in block:
                ws.append(row)
            ws.append([])
        if merge_banners:
            # 성별(4~5행), 연령(6~9행)을 실제 집계표처럼 세로 병합
            ws.merge_cells("A4:A5")
            ws.merge_cells("A6:A9")
        path = tmp_path / name
        wb.save(path)
        return path
    finally:
        wb.close()


def report_for(path, **kwargs):
    return ts.build_report(path, ts.SentenceOptions(**kwargs))


def table_by_title(report, title):
    return next(t for t in report["tables"] if t["normalized_title"] == title)


@pytest.mark.parametrize("merge", [False, True])
def test_total_values_and_overall_sentence_form1(tmp_path, merge):
    report = report_for(save(tmp_path, MEDIA_TABLE, merge_banners=merge))
    table = table_by_title(report, "주 이용 매체")
    assert table["base"] == 1000
    assert [i["label"] for i in table["total"]["items"]] == ["방송매체", "인터넷", "신문", "기타"]
    assert table["sentences"]["overall"] == (
        "주 이용 매체를 살펴보면, '방송매체'(80.2%)가 가장 높게 나타났다. "
        "그다음으로는 '인터넷'(12.1%), '신문'(5.0%) 순으로 나타났다."
    )


def test_overall_sentence_form2_and_follow_count(tmp_path):
    report = report_for(save(tmp_path, MEDIA_TABLE), style="2", follow=1)
    assert table_by_title(report, "주 이용 매체")["sentences"]["overall"] == (
        "주 이용 매체를 보면, '방송매체'(80.2%)가 가장 높게 나타남. "
        "다음으로는 '인터넷'(12.1%) 순으로 높게 나타남."
    )


@pytest.mark.parametrize("merge", [False, True])
def test_banner_outliers_one_sentence_per_banner(tmp_path, merge):
    report = report_for(save(tmp_path, MEDIA_TABLE, merge_banners=merge))
    table = table_by_title(report, "주 이용 매체")
    banners = {b["banner"]: b for b in table["banners"]}
    assert list(banners) == ["성별", "연령"]
    assert banners["성별"]["high"] == ["여성"] and banners["성별"]["low"] == ["남성"]
    assert banners["연령"]["high"] == ["50대 이상"]
    assert banners["연령"]["low"] == ["20대"]
    # 사례수 20인 집단은 값이 가장 낮아도 이상치로 쓰지 않는다
    assert banners["연령"]["small_base"] == ["70대 이상"]
    assert table["sentences"]["details"] == [
        "성별로 보면, '방송매체' 응답은 '여성'(85.4%)에서 상대적으로 높고, '남성'(75.0%)에서 낮게 나타났다.",
        "연령별로 보면, '방송매체' 응답은 '50대 이상'(95.1%)에서 상대적으로 높고, '20대'(60.0%)에서 낮게 나타났다.",
    ]
    assert any("사례수 30 미만" in note for note in table["review_notes"])


def test_banner_selection_focus_and_gap(tmp_path):
    path = save(tmp_path, MEDIA_TABLE)
    table = table_by_title(report_for(path, banners=["연령"], focus="high", style="2"), "주 이용 매체")
    assert [b["banner"] for b in table["banners"]] == ["연령"]
    assert table["sentences"]["details"] == [
        "연령별로 보면, '방송매체' 응답은 '50대 이상'(95.1%)에서 상대적으로 높게 나타남."
    ]
    wide = table_by_title(report_for(path, banners=["성별"], gap=10), "주 이용 매체")
    assert wide["sentences"]["details"] == [
        "성별로 보면, '방송매체' 응답은 집단 간 큰 차이가 나타나지 않았다(전체 대비 10%p 미만)."
    ]


def test_likert_uses_explicit_aggregate_columns_and_means(tmp_path):
    table = table_by_title(report_for(save(tmp_path, LIKERT_TABLE)), "서비스 만족도")
    # '만족'·'불만족'도 응답 항목으로 순위에 들어가고, 긍정/부정/중립 합산 열은 빠진다
    assert [i["label"] for i in table["total"]["items"]] == ["만족", "보통", "매우 만족", "불만족", "매우 불만족"]
    assert table["total"]["aggregates"] == {"부정": 10, "보통(중립)": 30, "긍정": 60}
    assert table["total"]["means"] == {"5점 평균": 3.68}
    s = table["sentences"]
    assert s["overall"].startswith("서비스 만족도를 살펴보면, '만족'(40.0%)이 가장 높게 나타났다.")
    assert s["likert"] == "서비스 만족도 조사 결과, '긍정'(60.0%)이 가장 높게 나타났다."
    assert s["mean"] == "서비스 만족도는 5점 평균 3.68점으로 나타났다."


def test_no_likert_sentence_without_explicit_positive_negative(tmp_path):
    table = table_by_title(report_for(save(tmp_path, MEDIA_TABLE)), "주 이용 매체")
    assert table["sentences"]["likert"] is None
    assert table["sentences"]["mean"] is None


def test_multi_response_is_flagged(tmp_path):
    table = report_for(save(tmp_path, MULTI_TABLE))["tables"][0]
    assert table["multi_response"] is True
    assert any("복수응답" in note for note in table["review_notes"])


def test_unknown_unit_keeps_raw_numbers_without_percent(tmp_path):
    rows = [["보유 대수"], ["Category", "Custom response", "Other response"], ["전체", 100, 65], ["남성", 40, 70]]
    table = report_for(save(tmp_path, rows))["tables"][0]
    assert "UNIT_UNKNOWN" in table["warnings"]
    assert "%" not in (table["sentences"]["overall"] or "")
    assert any("단위" in note for note in table["review_notes"])


@pytest.mark.parametrize("word,expected", [
    ("'방송매체'(80.2%)", "가"), ("'만족'(40.0%)", "이"), ("주 이용 매체", "가"),
    ("서비스 만족도", "가"), ("'20대'(60.0%)", "가"), ("응답 3", "이"),
])
def test_particle_follows_word_before_parenthesis(word, expected):
    assert ts.josa(word, "이", "가").endswith(expected)


def test_text_output_order_and_cli(tmp_path):
    path = save(tmp_path, MEDIA_TABLE, LIKERT_TABLE)
    out = tmp_path / "draft.txt"
    assert ts.main(["--excel", str(path), "--format", "text", "--output", str(out)]) == 0
    lines = [line for line in out.read_text(encoding="utf-8").splitlines() if line]
    assert lines[0].startswith("▶ 주 이용 매체")
    assert lines[1].startswith("주 이용 매체를 살펴보면")
    assert lines[2].startswith("성별로 보면") and lines[3].startswith("연령별로 보면")
    likert_start = lines.index(next(line for line in lines if line.startswith("▶ 서비스 만족도")))
    assert lines[likert_start + 1].startswith("서비스 만족도를 살펴보면")
    assert lines[likert_start + 2].startswith("서비스 만족도 조사 결과")


def test_engine_draft_is_kept_for_comparison(tmp_path):
    table = table_by_title(report_for(save(tmp_path, MEDIA_TABLE)), "주 이용 매체")
    assert table["engine_draft"]["overall"].startswith("주 이용 매체는 '방송매체'")


def test_survey_style_uses_survey_narrative_wording(tmp_path):
    # 가상 집계표: survey_narrative 기본값(차이 10%p, 사례수 10 이상)을 그대로 쓴다
    report = report_for(save(tmp_path, MEDIA_TABLE, LIKERT_TABLE), population="가상 조사 대상", count_unit="명")
    media = table_by_title(report, "주 이용 매체")
    assert media["sentences"]["survey_style"] == [
        "가상 조사 대상(1,000명)을 대상으로 주 이용 매체를 조사한 결과, '방송매체'가 80.2%로 가장 높게 나타났으며, "
        "다음으로 '인터넷'(12.1%), '신문'(5.0%), '기타'(2.7%) 순으로 나타남",
        "연령별로 살펴보면, '신문' 응답이 '70대 이상'(30.0%)에서 다른 집단 대비 높게 나타남",
    ]
    # 긍정·부정 합산 열과 평균 열은 응답 항목 순위에 섞이지 않는다
    likert = table_by_title(report, "서비스 만족도")
    assert likert["sentences"]["survey_style"] == [
        "가상 조사 대상(1,000명)을 대상으로 서비스 만족도를 조사한 결과, '만족'이 40.0%로 가장 높게 나타났으며, "
        "다음으로 '보통'(30.0%), '매우 만족'(20.0%), '불만족'(8.0%) 등의 순으로 나타남"
    ]
    assert not any("기본값" in note for note in media["review_notes"])


def test_survey_style_options_banners_and_default_population_note(tmp_path):
    path = save(tmp_path, MEDIA_TABLE)
    strict = table_by_title(report_for(path, survey_min_base=30), "주 이용 매체")
    assert strict["sentences"]["survey_style"][1] == (
        "연령별로 살펴보면, '인터넷' 응답이 '20대'(30.0%)에서 다른 집단 대비 높게 나타남")
    only_gender = table_by_title(report_for(path, banners=["성별"]), "주 이용 매체")
    assert len(only_gender["sentences"]["survey_style"]) == 1  # 성별 차이는 10%p 미만
    assert any("기본값" in note for note in only_gender["review_notes"])


def test_survey_style_text_output(tmp_path):
    path = save(tmp_path, MEDIA_TABLE)
    out = tmp_path / "survey.txt"
    ts.main(["--excel", str(path), "--style", "survey", "--format", "text", "--population", "가상 조사 대상",
             "--count-unit", "명", "--output", str(out)])
    lines = [line for line in out.read_text(encoding="utf-8").splitlines() if line]
    assert lines[1].startswith("가상 조사 대상(1,000명)을 대상으로 주 이용 매체를 조사한 결과")
    assert lines[2].startswith("연령별로 살펴보면")
    assert not any(line.startswith("주 이용 매체를 살펴보면") for line in lines)


def test_unknown_unit_table_gets_no_survey_style(tmp_path):
    rows = [["보유 대수"], ["Category", "Custom response", "Other response"], ["전체", 100, 65], ["남성", 40, 70]]
    assert report_for(save(tmp_path, rows))["tables"][0]["sentences"]["survey_style"] == []


def test_build_skill_package_contents_and_offline_run(tmp_path):
    archive = build.build_skill(tmp_path / "skill")
    with zipfile.ZipFile(archive) as zf:
        names = set(zf.namelist())
        zf.extractall(tmp_path / "unzipped")
    assert names == {
        "research-report-helper/SKILL.md",
        "research-report-helper/LICENSE",
        "research-report-helper/scripts/table_sentences.py",
        "research-report-helper/scripts/report_automation_engine/__init__.py",
        "research-report-helper/scripts/report_automation_engine/excel_report_generator.py",
        "research-report-helper/scripts/report_automation_engine/config/default_style_schema.json",
        "research-report-helper/scripts/report_automation_engine/survey_narrative.py",
        "research-report-helper/scripts/report_automation_engine/report_package.py",
        "research-report-helper/scripts/report_automation_engine/template_inspector.py",
        "research-report-helper/scripts/report_automation_engine/report_table_matrix.py",
        "research-report-helper/scripts/report_automation_engine/report_table_evidence.py",
    }
    assert not any("hwp_com" in n or "hwp_survey_charts" in n for n in names)
    skill_md = (tmp_path / "unzipped" / "research-report-helper" / "SKILL.md").read_text(encoding="utf-8")
    assert skill_md.startswith("---\nname: research-report-helper\n")

    xlsx = save(tmp_path, MEDIA_TABLE, LIKERT_TABLE)
    packaged = tmp_path / "unzipped" / "research-report-helper" / "scripts" / "table_sentences.py"
    result = subprocess.run(
        [sys.executable, "-I", str(packaged), "--excel", str(xlsx)],
        capture_output=True, text=True, encoding="utf-8", cwd=tmp_path, check=True,
    )
    packaged_report = json.loads(result.stdout)
    repo_report = report_for(xlsx)
    assert packaged_report["tables"] == json.loads(json.dumps(repo_report["tables"], ensure_ascii=False))


def test_build_skill_rejects_com_imports(tmp_path, monkeypatch):
    bad = tmp_path / "bad.py"
    bad.write_text("import win32com.client\n", encoding="utf-8")
    monkeypatch.setattr(build, "planned_files", lambda: [(bad, "scripts/bad.py")])
    with pytest.raises(SystemExit, match="Office/GUI"):
        build.build_skill(tmp_path / "out")
