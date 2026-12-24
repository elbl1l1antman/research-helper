"""엑셀 집계표에서 표별 핵심 수치와 문장 초안을 만드는 Claude 스킬용 스크립트.

ReportAutomation 엔진(`report_automation_engine.excel_report_generator`)의 원본 표
파서(`--raw-tables` 경로와 같은 `extract_tables_from_excel`)를 그대로 불러 쓰고,
엔진 파일은 수정하지 않는다. Office·HWP·COM 없이 openpyxl만으로 동작한다.

이 스크립트가 하는 일:
1. 집계표 블록을 찾아 표별 수치(전체값 순위, 긍정/부정 등 집계 열, 평균, 배너별 값)를
   JSON으로 정리한다.
2. SKILL.md의 문장 규칙(형식 1·2, '항목'(80.2%) 표기, 문장 배치 순서)에 맞춘 문장
   초안을 함께 만든다. 세부 분석 문장은 사용자가 배너·이상치 방향을 확인한 뒤 다시
   생성하는 것을 전제로 한 "후보"이다.
3. 비교용으로 엔진 자체 문장(`engine_draft`)도 그대로 담는다.

사용 예:
    python table_sentences.py --excel 집계표.xlsx --format text
    python table_sentences.py --excel 집계표.xlsx --style 2 --banners 성별,연령 --focus both
"""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

_SCRIPT_DIR = Path(__file__).resolve().parent


def _import_engine():
    """패키지된 스킬(scripts/ 옆)과 저장소(skills/... 기준 상위 3단계) 양쪽에서 엔진을 찾는다."""

    candidates = [_SCRIPT_DIR]
    if len(_SCRIPT_DIR.parents) >= 3:
        candidates.append(_SCRIPT_DIR.parents[2])
    for path in candidates:
        if (path / "report_automation_engine" / "excel_report_generator.py").is_file():
            if str(path) not in sys.path:
                sys.path.insert(0, str(path))
            break
    from report_automation_engine import excel_report_generator as engine  # noqa: E402
    from report_automation_engine import survey_narrative  # noqa: E402

    return engine, survey_narrative


engine, survey_narrative = _import_engine()

# 긍정/부정 등 이미 합산된 열. 순위 문장에서는 빼고 리커트 문장에만 쓴다.
AGGREGATE_KEYWORDS = ("긍정", "부정", "중립", "TOP", "BOTTOM", "Top", "Bottom", "top", "bottom")
MEAN_KEYWORDS = ("평균", "100점", "5점", "점수")
STYLE_CHOICES = ("1", "2", "survey")
FOCUS_CHOICES = ("high", "low", "both")


# =========================
# 한국어 조사·숫자 표기
# =========================
_DIGIT_HAS_BATCHIM = {"0": True, "1": True, "2": False, "3": True, "4": False,
                      "5": False, "6": True, "7": True, "8": True, "9": False}


def _has_batchim(text: str) -> bool:
    """마지막 의미 있는 글자에 받침이 있는지 판정한다.

    조사는 괄호 안 내용이 아니라 괄호 앞말에 맞춘다. 그래서 `'방송매체'(80.2%)`는
    '방송매체'를 기준으로 '가', `'만족'(40.0%)`은 '만족'을 기준으로 '이'를 붙인다.
    """

    stripped = text.rstrip()
    if stripped.endswith(")") and "(" in stripped:
        stripped = stripped[: stripped.rfind("(")]
    stripped = stripped.rstrip(" '\"’”]")
    if not stripped:
        return False
    last = stripped[-1]
    if "가" <= last <= "힣":
        return (ord(last) - 0xAC00) % 28 != 0
    if last in _DIGIT_HAS_BATCHIM:
        return _DIGIT_HAS_BATCHIM[last]
    return False


def josa(word: str, with_batchim: str, without_batchim: str) -> str:
    return word + (with_batchim if _has_batchim(word) else without_batchim)


def format_value(value: Optional[float], percent: bool = True) -> str:
    """보고서 표기용 값. 비율은 소수 첫째 자리까지 고정해 '80.0%'처럼 쓴다."""

    if value is None:
        return "-"
    text = f"{value:,.1f}"
    return text + ("%" if percent else "")


def format_mean(value: Optional[float]) -> str:
    if value is None:
        return "-"
    return f"{value:.2f}" if abs(value) < 10 else f"{value:.1f}"


def item_text(label: str, value: Optional[float], percent: bool = True) -> str:
    """SKILL.md 6번 표기 규칙: '방송매체'(80.2%)."""

    return f"'{label}'({format_value(value, percent)})"


# =========================
# 표 해석
# =========================
@dataclass
class SentenceOptions:
    style: str = "1"
    follow: int = 2
    banners: Optional[List[str]] = None
    focus: str = "both"
    gap: float = 5.0
    min_base: float = 30.0
    # 실태조사 서식(survey_narrative) 전용. None이면 그 모듈의 기본값(10%p, 10사례)을 쓴다.
    survey_gap: Optional[float] = None
    survey_min_base: Optional[float] = None
    population: Optional[str] = None
    count_unit: Optional[str] = None
    group_labels: Optional[Dict[str, str]] = None


def _is_aggregate_column(name: str) -> bool:
    return any(k in name for k in AGGREGATE_KEYWORDS)


def _is_mean_column(name: str) -> bool:
    return any(k in name for k in MEAN_KEYWORDS)


def item_columns(table, config) -> List[str]:
    """순위 문장에 쓸 응답 항목 열.

    엔진의 `ranked_columns`는 '만족'·'인지'처럼 요약 키워드가 들어간 응답 항목을
    summary로 분류해 순위에서 빼므로, 스킬에서는 응답 열 전체에서 사례수·평균 등
    제외 열과 긍정/부정 같은 합산 열만 걸러 낸다.
    """

    columns = []
    for name in table.response_columns:
        if engine.should_exclude_column(name, config):
            continue
        if _is_aggregate_column(name):
            continue
        columns.append(name)
    return columns


def aggregate_columns(table, config) -> List[str]:
    return [c for c in table.response_columns
            if _is_aggregate_column(c) and not engine.should_exclude_column(c, config) and not _is_mean_column(c)]


def mean_columns(table) -> List[str]:
    """평균·환산 점수 열. 엔진 설정은 이 열들을 제외 키워드로 걸러 `mean_columns`가
    비어 있으므로 스킬에서 열 이름으로 직접 찾는다."""

    return [c for c in table.response_columns if _is_mean_column(c) and "표준편차" not in c]


def ranked_items(row, columns: Sequence[str], config) -> List[Tuple[str, float]]:
    return engine.rank_columns(row, list(columns), config)


def banner_groups(table, config) -> List[Tuple[str, List[Any]]]:
    """전체 행을 뺀 행을 배너(성별·연령 등)별로 묶는다.

    병합되지 않은 집계표는 첫 행에만 배너명이 있으므로, 같은 표 안에서는 바로 위
    배너명을 이어받는다(엔진 행 데이터는 바꾸지 않고 여기서만 해석).
    """

    groups: List[Tuple[str, List[Any]]] = []
    current = ""
    for row in table.rows:
        if engine.is_total_label(row.label, config) or engine.should_exclude_label(row.label, config):
            continue
        group = row.group or current
        current = group
        name = group or "구분"
        if not groups or groups[-1][0] != name:
            groups.append((name, []))
        groups[-1][1].append(row)
    return groups


def _banner_name_matches(name: str, wanted: Sequence[str]) -> bool:
    return any(w and (w == name or w in name) for w in wanted)


def analyze_banner(name: str, rows: List[Any], focus_label: str, total_value: Optional[float],
                   options: SentenceOptions) -> Dict[str, Any]:
    entries = []
    for row in rows:
        value = row.values.get(focus_label)
        diff = None if value is None or total_value is None else round(value - total_value, 1)
        small = row.case_count is not None and row.case_count < options.min_base
        entries.append({
            "label": row.subgroup or row.label,
            "case_count": row.case_count,
            "value": value,
            "diff_from_total": diff,
            "small_base": small,
        })
    eligible = [e for e in entries if e["diff_from_total"] is not None and not e["small_base"]]
    high = sorted([e for e in eligible if e["diff_from_total"] >= options.gap],
                  key=lambda e: -e["diff_from_total"])
    low = sorted([e for e in eligible if e["diff_from_total"] <= -options.gap],
                 key=lambda e: e["diff_from_total"])
    return {
        "banner": name,
        "focus_item": focus_label,
        "rows": entries,
        "high": [e["label"] for e in high],
        "low": [e["label"] for e in low],
        "small_base": [e["label"] for e in entries if e["small_base"]],
    }


# =========================
# 문장 생성 (SKILL.md 3·4·6·7번 규칙)
# =========================
def _ending(style: str, form1: str, form2: str) -> str:
    return form1 if style == "1" else form2


def overall_sentence(title: str, items: List[Tuple[str, float]], options: SentenceOptions,
                     percent: bool = True) -> Optional[str]:
    if not items:
        return None
    top_label, top_value = items[0]
    top = josa(item_text(top_label, top_value, percent), "이", "가")
    if options.style == "1":
        text = f"{josa(title, '을', '를')} 살펴보면, {top} 가장 높게 나타났다."
    else:
        text = f"{josa(title, '을', '를')} 보면, {top} 가장 높게 나타남."
    follow = items[1 : 1 + max(options.follow, 0)]
    if follow:
        joined = ", ".join(item_text(label, value, percent) for label, value in follow)
        text += _ending(options.style,
                        f" 그다음으로는 {joined} 순으로 나타났다.",
                        f" 다음으로는 {joined} 순으로 높게 나타남.")
    return text


def likert_sentence(title: str, aggregates: Dict[str, Optional[float]], options: SentenceOptions) -> Optional[str]:
    """긍정·부정 열이 표에 명시된 경우에만 만든다(척도 항목을 직접 합산하지 않음)."""

    has_positive = any("긍정" in k for k in aggregates)
    has_negative = any("부정" in k for k in aggregates)
    if not (has_positive and has_negative):
        return None
    candidates = [(k, v) for k, v in aggregates.items() if v is not None]
    if not candidates:
        return None
    label, value = max(candidates, key=lambda kv: kv[1])
    top = josa(item_text(label, value), "이", "가")
    return _ending(options.style,
                   f"{title} 조사 결과, {top} 가장 높게 나타났다.",
                   f"{title} 조사 결과, {top} 가장 높게 나타남.")


def mean_sentence(title: str, means: Dict[str, Optional[float]], options: SentenceOptions) -> Optional[str]:
    parts = [f"{name} {format_mean(value)}점" for name, value in means.items() if value is not None]
    if not parts:
        return None
    return _ending(options.style,
                   f"{josa(title, '은', '는')} {', '.join(parts)}으로 나타났다.",
                   f"{josa(title, '은', '는')} {', '.join(parts)}으로 나타남.")


def detail_sentence(analysis: Dict[str, Any], options: SentenceOptions, percent: bool = True) -> str:
    """배너 하나의 세부 항목을 1문장으로 통합한다(SKILL.md 4번)."""

    name = analysis["banner"]
    focus = analysis["focus_item"]
    by_label = {e["label"]: e for e in analysis["rows"]}

    def listing(labels: List[str]) -> str:
        return ", ".join(item_text(label, by_label[label]["value"], percent) for label in labels)

    high = analysis["high"] if options.focus in ("high", "both") else []
    low = analysis["low"] if options.focus in ("low", "both") else []
    banner = name if name.endswith("별") else f"{name}별"
    head = f"{banner}로 보면, '{focus}' 응답은"
    if high and low:
        body = f"{listing(high)}에서 상대적으로 높고, {listing(low)}에서 낮게"
    elif high:
        body = f"{listing(high)}에서 상대적으로 높게"
    elif low:
        body = f"{listing(low)}에서 상대적으로 낮게"
    else:
        gap = f"{options.gap:g}%p" if percent else f"{options.gap:g}"
        return _ending(options.style,
                       f"{head} 집단 간 큰 차이가 나타나지 않았다(전체 대비 {gap} 미만).",
                       f"{head} 집단 간 큰 차이가 나타나지 않음(전체 대비 {gap} 미만).")
    return _ending(options.style, f"{head} {body} 나타났다.", f"{head} {body} 나타남.")


# =========================
# 실태조사 서식(2025 보고서 문체) — survey_narrative 연동
# =========================
def _cell(role: str, text: Any, covered: bool = False) -> Dict[str, Any]:
    return {"role": role, "display_text": "" if text is None else str(text), "covered_by": "covered" if covered else ""}


def _display(value: Optional[float]) -> str:
    return "" if value is None else f"{value:.1f}"


def survey_matrix_table(table, config, options: SentenceOptions) -> Optional[Dict[str, Any]]:
    """원본 표(ExcelTableData)를 survey_narrative가 읽는 표 행렬(dict)로 바꾼다.

    survey_narrative는 VBA 패키지의 셀 역할(banner_vertical/stub/value)을 읽으므로, 같은 모양으로
    맞춰 그 문체 규칙을 그대로 쓴다. 수치는 표의 값을 소수 첫째 자리로 표시한 것만 넘긴다.
    """

    if table.total_row is None or "UNIT_UNKNOWN" in table.recognition_warnings:
        return None
    # 긍정·부정 합산 열과 평균 열을 넘기면 응답 항목과 섞여 순위가 매겨지므로 응답 항목만 넘긴다.
    columns = item_columns(table, config)
    header = [_cell("base", "BASE:전체"), _cell("blank", "", covered=True), _cell("banner_horizontal", "사례수")]
    header += [_cell("banner_horizontal", c) for c in columns]

    def value_cells(row) -> List[Dict[str, Any]]:
        count = "" if row.case_count is None else f"{int(row.case_count)}"
        return [_cell("value", count)] + [_cell("value", _display(row.values.get(c))) for c in columns]

    matrix = [header, [_cell("banner_vertical", "전체"), _cell("blank", "", covered=True)] + value_cells(table.total_row)]
    for name, rows in banner_groups(table, config):
        if options.banners and not _banner_name_matches(name, options.banners):
            continue
        for i, row in enumerate(rows):
            first = _cell("banner_vertical", name) if i == 0 else _cell("blank", "", covered=True)
            matrix.append([first, _cell("stub", row.subgroup or row.label)] + value_cells(row))
    return {"table_key": f"{table.sheet_name}!{table.start_row}", "title": table.title,
            "base_label": "전체", "unit": "%", "matrix": matrix}


def survey_options(options: SentenceOptions) -> Dict[str, Any]:
    picked: Dict[str, Any] = {}
    if options.population:
        picked["population"] = options.population
    if options.count_unit:
        picked["count_unit"] = options.count_unit
    if options.survey_gap is not None:
        picked["min_gap_pp"] = options.survey_gap
    if options.survey_min_base is not None:
        picked["min_group_n"] = options.survey_min_base
    if options.group_labels:
        picked["group_labels"] = options.group_labels
    return picked


def survey_style_lines(table, config, options: SentenceOptions) -> List[str]:
    matrix_table = survey_matrix_table(table, config, options)
    if matrix_table is None:
        return []
    text = survey_narrative.build_narrative(matrix_table, survey_options(options))
    return [line for line in text.split("\n") if line]


# =========================
# 표 → JSON
# =========================
def _engine_draft(table, config) -> Dict[str, str]:
    return {
        "overall": engine.overall_summary(table, config),
        "district": engine.district_summary(table, config),
        "characteristic": engine.characteristic_summary(table, config),
    }


def describe_table(table, config, options: SentenceOptions) -> Dict[str, Any]:
    percent = "UNIT_UNKNOWN" not in table.recognition_warnings
    columns = item_columns(table, config)
    total = table.total_row
    total_items = ranked_items(total, columns, config) if total is not None else []
    aggregates = {c: total.values.get(c) for c in aggregate_columns(table, config)} if total is not None else {}
    means = {c: total.values.get(c) for c in mean_columns(table)} if total is not None else {}

    sentences: Dict[str, Any] = {"overall": None, "likert": None, "mean": None, "details": [],
                                 "survey_style": survey_style_lines(table, config, options)}
    if total is not None:
        sentences["overall"] = overall_sentence(table.normalized_title, total_items, options, percent)
        sentences["likert"] = likert_sentence(table.normalized_title, aggregates, options) if percent else None
        sentences["mean"] = mean_sentence(table.normalized_title, means, options)

    banners = []
    focus_label = total_items[0][0] if total_items else None
    if focus_label is not None:
        total_value = total.values.get(focus_label)
        for name, rows in banner_groups(table, config):
            if options.banners and not _banner_name_matches(name, options.banners):
                continue
            analysis = analyze_banner(name, rows, focus_label, total_value, options)
            banners.append(analysis)
            sentences["details"].append(detail_sentence(analysis, options, percent))

    review_notes = []
    if not percent:
        review_notes.append("수치 단위를 확인하지 못해 %를 붙이지 않았습니다.")
    if total is None:
        review_notes.append("전체 행을 찾지 못해 전체값 문장을 만들지 않았습니다.")
    if table.multi_response:
        review_notes.append("응답 합계가 100%를 넘어 복수응답 표로 보입니다. 문장에 복수응답 기준을 밝혀 주세요.")
    if sentences["survey_style"] and not options.population:
        review_notes.append("실태조사 서식 문장의 대상 표기에 기본값('" + survey_narrative.DEFAULT_OPTIONS["population"]
                            + "')을 썼습니다. 다른 조사면 --population·--count-unit을 지정해 주세요.")
    if any(b["small_base"] for b in banners):
        review_notes.append(f"사례수 {options.min_base:g} 미만 집단은 이상치 판단에서 제외했습니다.")

    return {
        "id": f"{table.sheet_name}!{table.start_row}",
        "sheet": table.sheet_name,
        "start_row": table.start_row,
        "end_row": table.end_row,
        "title": table.title,
        "normalized_title": table.normalized_title,
        "subtype": table.subtype,
        "unit": table.unit_text,
        "multi_response": table.multi_response,
        "warnings": list(table.recognition_warnings),
        "base": total.case_count if total is not None else None,
        "total": {
            "items": [{"label": label, "value": value} for label, value in total_items],
            "aggregates": aggregates,
            "means": means,
        },
        "banners": banners,
        "sentences": sentences,
        "review_notes": review_notes,
        "engine_draft": _engine_draft(table, config),
    }


def build_report(excel_path: str | Path, options: SentenceOptions, config_path: Optional[str | Path] = None,
                 sheet: Optional[str] = None, max_tables: Optional[int] = None) -> Dict[str, Any]:
    config = engine.load_style_config(config_path or engine.DEFAULT_CONFIG_PATH)
    tables = engine.extract_tables_from_excel(excel_path, config, sheet_name=sheet, max_tables=max_tables)
    return {
        "source": Path(excel_path).name,
        "engine": "report_automation_engine.excel_report_generator (raw tables)",
        "options": {
            "style": options.style, "follow": options.follow, "banners": options.banners,
            "focus": options.focus, "gap": options.gap, "min_base": options.min_base,
            "survey": survey_options(options),
        },
        "tables": [describe_table(t, config, options) for t in tables],
    }


def render_text(report: Dict[str, Any]) -> str:
    """SKILL.md 7번 배치 순서: 전체값 → (리커트·평균) → 세부 분석 1, 2 …"""

    lines: List[str] = []
    for table in report["tables"]:
        lines.append(f"▶ {table['normalized_title']}  [{table['id']}]")
        s = table["sentences"]
        if report["options"]["style"] == "survey":
            lines.extend(s.get("survey_style") or [])
        else:
            for key in ("overall", "likert", "mean"):
                if s.get(key):
                    lines.append(s[key])
            lines.extend(s.get("details", []))
        for note in table["review_notes"]:
            lines.append(f"[확인 필요] {note}")
        if table["warnings"]:
            lines.append("[표 해석 확인 필요: " + ", ".join(table["warnings"]) + "]")
        lines.append("")
    return "\n".join(lines).strip() + "\n"


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="엑셀 집계표에서 표별 수치와 보고서 문장 초안을 만듭니다.")
    parser.add_argument("--excel", required=True, help="입력 집계표(.xlsx) 경로")
    parser.add_argument("--config", help="스타일 설정 JSON(기본: 엔진 default_style_schema.json)")
    parser.add_argument("--sheet", help="분석할 시트명. 생략 시 모든 후보 시트")
    parser.add_argument("--max-tables", type=int, default=None, help="최대 표 개수")
    parser.add_argument("--style", choices=STYLE_CHOICES, default="1",
                        help="1=~나타났다, 2=~나타남, survey=2025 실태조사 서식(survey_narrative)")
    parser.add_argument("--follow", type=int, default=2, help="1순위 다음에 나열할 항목 수")
    parser.add_argument("--banners", help="세부 분석할 배너, 쉼표 구분(예: 성별,연령). 생략 시 전체")
    parser.add_argument("--focus", choices=FOCUS_CHOICES, default="both", help="이상치 방향")
    parser.add_argument("--gap", type=float, default=5.0, help="전체 대비 차이 기준(%%p)")
    parser.add_argument("--min-base", type=float, default=30.0, help="이상치 판단에서 뺄 최소 사례수")
    parser.add_argument("--survey-gap", type=float, help="실태조사 서식의 차이 기준(%%p, 기본 10)")
    parser.add_argument("--survey-min-base", type=float, help="실태조사 서식의 최소 사례수(기본 10)")
    parser.add_argument("--population", help="실태조사 서식의 전체 대상 표기(기본 '3D프린팅 활용기업')")
    parser.add_argument("--count-unit", help="실태조사 서식의 사례수 단위(기본 '개', 개인 조사는 '명')")
    parser.add_argument("--group-label", action="append", default=[], metavar="배너=표기",
                        help="실태조사 서식의 배너 표기, 예: \"주력 사업(대분류)=산업 유형\"")
    parser.add_argument("--format", choices=("json", "text"), default="json", help="출력 형식")
    parser.add_argument("--output", help="출력 파일. 생략 시 표준 출력")
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    options = SentenceOptions(
        style=args.style,
        follow=args.follow,
        banners=[b.strip() for b in args.banners.split(",") if b.strip()] if args.banners else None,
        focus=args.focus,
        gap=args.gap,
        min_base=args.min_base,
        survey_gap=args.survey_gap,
        survey_min_base=args.survey_min_base,
        population=args.population,
        count_unit=args.count_unit,
        group_labels=dict(item.split("=", 1) for item in args.group_label) or None,
    )
    report = build_report(args.excel, options, args.config, args.sheet, args.max_tables)
    text = render_text(report) if args.format == "text" else json.dumps(report, ensure_ascii=False, indent=2)
    if args.output:
        Path(args.output).write_text(text, encoding="utf-8")
        print(args.output)
    else:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8")
        sys.stdout.write(text if text.endswith("\n") else text + "\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
