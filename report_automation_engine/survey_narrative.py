"""Rewrite package narratives in the survey-report style of the 2025 3D printing report.

The 2025 report describes each result table in three kinds of bullets:

1. the overall ranking: "3D프린팅 활용기업(500개)을 대상으로 주로 활용하는 소재를 조사한 결과,
   '플라스틱'이 90.0%로 가장 높게 나타났으며, 다음으로 '금속'(12.0%), ... 순으로 나타남"
2. per banner group: "주 사업분야별로 살펴보면, '금속' 응답이 '우주/항공'(30.0%)과 '국방/방산'(25.0%)에서
   타 분야 대비 높게 나타남"
3. an interpretation paragraph written by the analyst (not generated here).

A row label "장비제조-3D프린터 국내 제조" is cited as '3D프린터 국내 제조' when "장비제조" is a row of
another banner group of the same table (a sub-category repeats its parent as a prefix).
Banner groups that open with a "소계" row ("■ 장비제조 | 소계, 3D프린터 국내 제조, ...") are categories of one
dimension: their 소계 rows are cited by the category name under "subtotal_group", the other rows under
"detail_group" (supplier tables: 산업 유형 / 세부 산업 유형).

Only percentage tables are rewritten (with "amount_tables", also 명/억원 mean and sum tables); narratives a user
edited ("사용자 수정문") are kept.
Every number in a generated sentence is a display value of the table itself.

Usage: python -m report_automation_engine.survey_narrative <package.json> --output <out.json>
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    from .report_package import split_narrative_blocks
except ImportError:
    from report_package import split_narrative_blocks

DEFAULT_OPTIONS = {
    "population": "3D프린팅 활용기업",  # wording for BASE "전체"
    "count_unit": "개",
    "min_group_n": 10,      # rows with fewer cases are not cited in group sentences
    "min_gap_pp": 10.0,     # a row is "높게" when it beats the total by at least this many %p
    "max_ranked": 3,        # options listed after the top one
    "max_group_rows": 3,    # rows cited per group sentence
    "group_labels": {},     # banner name -> wording, e.g. {"주력 사업(대분류)": "산업 유형"}
    "subtotal_group": "대분류",   # wording for the 소계 rows of category banners
    "detail_group": "세부 분류",  # wording for the rows under them
    "amount_tables": False,  # also write 명/억원 mean and sum tables (amount_narrative)
    "drop_raw_value_text": False,  # clear the launcher text of raw-value tables (it quotes '.2', '100.000')
}
NARRATIVE_SOURCE = "실태조사 서식 분석문"
NON_OPTION_LABELS = {"사례수", "계", "합계", "소계", "평균", "전체", "%", "N", "n", "명"}
NOT_RANKED = {"무응답", "모름", "잘모름", "모르겠음", "모름/무응답", "dk/na", "dk", "na", "응답거절", "해당없음", "없음"}
NOT_CITED_ROWS = {"기타"}
AMOUNT_UNITS = {"명", "억원", "백만원"}  # mean/sum tables written by amount_narrative
_TRAILING_NOTE = re.compile(r"\s*\((중복응답|복수응답|단수응답|1순위|1\+2순위|1\+2\+3순위|1~3순위|\d+순위[^)]*)\)\s*$")
# A header label that names a measure ("평균(%)", "%") rather than an answer option.
_MEASURE_LABEL = re.compile(r"^(%|N|n|평균|합계|(평균|합계)?\s*\([^)]*\))$")
_BARE_NUMBER = re.compile(r"^[\d.,]+\s*%?$")  # raw answer values such as ".2", "100.000", "2%"
_OPTION_CODE = re.compile(r"^\d{1,2}\)\s*")  # "01)자동차" -> "자동차"


def has_batchim(text: str) -> bool:
    """Final consonant of the word the particle follows; a trailing "(...)" note is skipped."""
    cleaned = str(text).rstrip("'\"”’ ")
    cleaned = re.sub(r"\s*[(\[][^()\[\]]*[)\]]$", "", cleaned) or cleaned
    cleaned = cleaned.rstrip(")]} ")
    if not cleaned:
        return False
    char = cleaned[-1]
    if "가" <= char <= "힣":
        return (ord(char) - 0xAC00) % 28 != 0
    if char.isdigit():
        return char in "013678"
    if char.isascii() and char.isalpha():
        return char.lower() in "lmnr"
    return False


def josa(word: str, with_batchim: str, without_batchim: str) -> str:
    return with_batchim if has_batchim(word) else without_batchim


def q(label: str) -> str:
    return f"'{label}'"


def _number(text: Any) -> Optional[float]:
    try:
        return float(str(text).replace(",", "").replace("%", "").strip())
    except ValueError:
        return None


def read_survey_table(table: Dict[str, Any], amounts: bool = False, allow_raw: bool = False) -> Optional[Dict[str, Any]]:
    """Return options, the total row and banner groups of a cross table, or None."""
    matrix = table.get("matrix") or []
    header_rows = next((i for i, row in enumerate(matrix) if any(c.get("role") == "value" for c in row)), 0)
    if not header_rows:
        return None
    labels, measures = [], []
    for col in range(len(matrix[0])):
        texts = [str(row[col].get("display_text") or "").strip() for row in matrix[:header_rows]
                 if not row[col].get("covered_by") and str(row[col].get("display_text") or "").strip()]
        # "공공 / 평균(%)" names the option by the upper label; the lower one is the measure.
        named = [text for text in texts if not _MEASURE_LABEL.match(text.replace(" ", ""))]
        # "합계 / 평균(명)": both look like measures, the upper one names the column.
        measured = len(texts) >= 2 and bool(_MEASURE_LABEL.match(texts[-1].replace(" ", "")))
        labels.append((named[-1] if named else texts[-2]) if measured else (texts[-1] if texts else ""))
        measures.append(texts[-1].replace(" ", "") if measured else "")
    count_col = next((i for i, label in enumerate(labels) if label.replace(" ", "").startswith("사례수")), None)
    total, groups, group = None, [], None
    for row in matrix[header_rows:]:
        head = [c for c in row if c.get("role") in {"banner_vertical", "stub"} and not c.get("covered_by")]
        values = {i: c.get("display_text") for i, c in enumerate(row) if c.get("role") == "value"}
        if not values:
            continue
        stub = next((c for c in head if c.get("role") == "stub"), None)
        banner = next((c for c in head if c.get("role") == "banner_vertical"), None)
        if banner is not None:
            group = str(banner.get("display_text") or "").strip()
        label = str((stub or banner or {}).get("display_text") or "").strip()
        n = _number(values.get(count_col)) if count_col is not None else None
        entry = {"label": label, "n": n, "values": values}
        if stub is None and label == "전체":
            total = entry
        elif stub is not None and group:
            if not groups or groups[-1]["name"] != group:
                groups.append({"name": group, "rows": []})
            groups[-1]["rows"].append(entry)
    if total is None:
        return None
    if amounts:  # 명/억원 tables: every labelled value column, with its measure ("평균(명)", "합계(명)")
        columns = [(i, _OPTION_CODE.sub("", label), measures[i]) for i, label in enumerate(labels)
                   if i in total["values"] and i != count_col and label]
        return {"columns": columns, "total": total, "groups": groups} if columns else None
    options = [(i, _OPTION_CODE.sub("", label)) for i, label in enumerate(labels)
               if i in total["values"] and i != count_col and label and label.replace(" ", "") not in NON_OPTION_LABELS
               and not label.replace(" ", "").startswith(("평균", "합계"))]
    if not options:
        return None
    if not allow_raw and is_raw_value_columns(options):
        return None  # raw answer values (".2", "100.000000") as columns: not a reportable distribution
    return {"options": options, "total": total, "groups": groups}


def is_raw_value_columns(options: List[Tuple[int, str]]) -> bool:
    return sum(1 for _, label in options if _BARE_NUMBER.match(label)) * 10 >= len(options) * 3


def is_raw_value_table(table: Dict[str, Any]) -> bool:
    """A % table whose columns are raw answer values (".2", "100.000", "2%") rather than answer options."""
    if str(table.get("unit") or "").strip() != "%":
        return False
    survey = read_survey_table(table, allow_raw=True)
    return survey is not None and is_raw_value_columns(survey["options"])


def not_ranked(label: str) -> bool:
    return label.replace(" ", "").lower() in NOT_RANKED


def subject_text(title: str) -> str:
    """Table title as the object of "조사한 결과": no answer-type note, no leading base note."""
    text = _TRAILING_NOTE.sub("", str(title or "")).strip()
    text = re.sub(r"^\([^)]*\)\s*", "", text)
    text = re.sub(r"\s*-?\s*summary(\([^)]*\))?$", "", text, flags=re.I)
    return re.sub(r"\s+-\s+", " ", text).strip()


def rank_basis(title: str) -> str:
    match = re.search(r"\((1\+2\+3|1\+2|1~3|1)순위\)", str(title or ""))
    if not match:
        return ""
    return {"1": "1순위 기준으로 ", "1+2": "1순위와 2순위 응답을 합친 기준으로 ",
            "1~3": "1순위부터 3순위 응답을 합친 기준으로 ",
            "1+2+3": "1순위부터 3순위 응답을 합친 기준으로 "}[match.group(1)]


def target_text(base_label: str, n: Optional[float], options: Dict[str, Any]) -> str:
    """Who was asked, e.g. "도입형·혼합형 기업(771개)을" (the particle follows the name, not the count)."""
    count = f"({int(n):,}{options['count_unit']})" if n else ""
    name = _target_name(base_label, options)
    return f"{name}{count}{josa(name, '을', '를')}"


def _target_name(base_label: str, options: Dict[str, Any]) -> str:
    base = str(base_label or "").replace("BASE:", "").strip()
    if base in {"", "전체"}:
        return options["population"]
    cleaned = re.sub(r"^[A-Z]\d[\w\-]*\)?\s*", "", base)
    circled = re.findall(r"[①-⑳]\s*([^①-⑳]+?)(?=\s*(?:or|,|및|[①-⑳]|$))", cleaned)
    if circled and len(circled) > 1:
        cleaned = "·".join(part.strip() for part in circled) + " 기업"
    elif circled:
        cleaned = circled[0].strip()
        cleaned = cleaned if cleaned.endswith(("응답자", "기업")) else f"{cleaned} 기업"
    if not cleaned or re.search(r"[A-Za-z_<>=]|\d\)", cleaned):
        cleaned = "해당 응답 기업"
    return cleaned


def ranking_sentence(survey: Dict[str, Any], title: str, base_label: str, options: Dict[str, Any]) -> str:
    total = survey["total"]
    items = [(label, total["values"][i]) for i, label in survey["options"]]
    numeric = [(label, text, _number(text)) for label, text in items if _number(text) is not None]
    target = target_text(base_label, total["n"], options)
    subject = subject_text(title)
    if subject.endswith("?"):  # a question as the title: quote it
        lead = f"{target} 대상으로 '{subject}' 질문의 응답을 조사한 결과, {rank_basis(title)}"
    else:
        lead = f"{target} 대상으로 {subject}{josa(subject, '을', '를')} 조사한 결과, {rank_basis(title)}"
    if len(numeric) == 2:
        (a, at, _), (b, bt, _) = numeric
        return f"{lead}{q(a)}{josa(a, '이', '가')} {at}%, {q(b)}{josa(b, '이', '가')} {bt}%로 나타남"
    ranked = sorted((item for item in numeric if not not_ranked(item[0])), key=lambda item: -item[2])
    if not ranked:
        return ""
    top, rest = ranked[0], [item for item in ranked[1:] if item[2] > 0]
    sentence = f"{lead}{q(top[0])}{josa(top[0], '이', '가')} {top[1]}%로 가장 높게 나타남"
    if rest:
        listed = rest[:options["max_ranked"]]
        tail = "등의 순으로" if len(rest) > len(listed) else "순으로"
        sentence = sentence[:-len("나타남")] + "나타났으며, 다음으로 " + ", ".join(
            f"{q(label)}({text}%)" for label, text, _ in listed) + f" {tail} 나타남"
    return sentence


def cited_label(label: str, survey: Dict[str, Any]) -> str:
    """Drop a "parent-" prefix when the parent is a row label of the same table."""
    parent, sep, rest = label.partition("-")
    if sep and rest.strip():
        parents = {row["label"] for group in survey["groups"] for row in group["rows"]}
        if parent.strip() in parents:
            return rest.strip()
    return label


def group_sentence(group: Dict[str, Any], survey: Dict[str, Any], options: Dict[str, Any]) -> str:
    """Cite the option whose best row beats the total by the widest margin."""
    total = survey["total"]["values"]
    rows = [row for row in group["rows"] if row["label"] not in NOT_CITED_ROWS
            and (row["n"] is None or row["n"] >= options["min_group_n"])]
    if len(group["rows"]) < 2 or not rows:
        return ""
    best: Tuple[float, int, str] | None = None
    for col, label in survey["options"]:
        base = _number(total.get(col))
        if base is None or not_ranked(label) or label == "기타":
            continue
        for row in rows:
            value = _number(row["values"].get(col))
            if value is not None and (best is None or value - base > best[0]):
                best = (value - base, col, label)
    if best is None or best[0] < options["min_gap_pp"]:
        return ""
    _, col, option = best
    base = _number(total[col])
    cited = sorted((row for row in rows if (_number(row["values"].get(col)) or 0) - base >= options["min_gap_pp"]),
                   key=lambda row: -_number(row["values"][col]))[:options["max_group_rows"]]
    labels = [cited_label(row["label"], survey) for row in cited]
    parts = [f"{q(label)}({row['values'][col]}%)" for label, row in zip(labels, cited)]
    if len(parts) == 2:
        where = f"{parts[0]}{josa(labels[0], '과', '와')} {parts[1]}"
    else:
        where = ", ".join(parts)
    name = (options.get("group_labels") or {}).get(group["name"], group["name"])
    other = "타 분야" if name.endswith("분야") else "타 유형" if name.endswith(("기술", "유형", "방법")) else "다른 집단"
    return f"{name}별로 살펴보면, {q(option)} 응답이 {where}에서 {other} 대비 높게 나타남"


def regroup_subtotals(groups: List[Dict[str, Any]], options: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Merge category banners ("■ 장비제조 | 소계, ...") into one group of 소계 rows and one of detail rows."""
    if not any(row["label"] == "소계" for group in groups for row in group["rows"]):
        return groups
    top = {"name": options["subtotal_group"], "rows": []}
    detail = {"name": options["detail_group"], "rows": []}
    rest = []
    for group in groups:
        if not any(row["label"] == "소계" for row in group["rows"]):
            rest.append(group)
            continue
        top["rows"] += [{**row, "label": group["name"]} for row in group["rows"] if row["label"] == "소계"]
        detail["rows"] += [row for row in group["rows"] if row["label"] != "소계"]
    return [group for group in (top, detail) if group["rows"]] + rest


def amount_narrative(table: Dict[str, Any], options: Dict[str, Any]) -> str:
    """명/억원 tables in the 2025 wording: "… 조사한 결과, 평균 4.9명으로 나타났으며, '고급'이 2.3명으로 가장 높고,
    다음으로 '중급'(2.1명), '초급'(0.5명) 순으로 나타남", then the 산업 유형 ranking of the overall figure."""
    unit = str(table.get("unit") or "").strip()
    survey = read_survey_table(table, amounts=True)
    if survey is None:
        return ""
    title = str(table.get("title") or "")
    stat = "합계" if re.search(r"합계\)?\s*$", title) else "평균"
    columns = survey["columns"]
    if any(measure for _, _, measure in columns):  # "평균(명) | 합계(명)" pairs: keep the columns of one measure
        columns = [col for col in columns if col[2].startswith(stat)]
    overall = next((col for col in columns if re.match(r"^(\[합계\]|합계|계$)", col[1].replace(" ", ""))), None)
    items = [col for col in columns if col is not overall and not col[1].startswith("[")
             and _number(survey["total"]["values"].get(col[0])) is not None]
    if not items and overall is None:
        return ""
    target = target_text(table.get("base_label", ""), survey["total"]["n"], options)
    subject = subject_text(title)
    lead = f"{target} 대상으로 {subject}{josa(subject, '을', '를')} 조사한 결과, "
    if overall is not None:
        value = survey["total"]["values"][overall[0]]
        lead += f"{stat} {value}{unit}으로 나타났으며, " if items else f"{stat} {value}{unit}으로 나타남"
    sentence = lead
    ranked = sorted(items, key=lambda col: -_number(survey["total"]["values"][col[0]]))
    if ranked:
        top, rest = ranked[0], [col for col in ranked[1:] if _number(survey["total"]["values"][col[0]]) > 0]
        top_value = survey["total"]["values"][top[0]]
        sentence += f"{q(top[1])}{josa(top[1], '이', '가')} {top_value}{unit}으로 가장 높"
        if rest:
            listed = rest[:options["max_ranked"]]
            tail = "등의 순으로" if len(rest) > len(listed) else "순으로"
            sentence += "고, 다음으로 " + ", ".join(f"{q(label)}({survey['total']['values'][i]}{unit})"
                                                for i, label, _ in listed) + f" {tail} 나타남"
        else:
            sentence += "게 나타남"
    lines = [sentence]
    category = regroup_subtotals(survey["groups"], options)
    if overall is not None and category and category[0]["name"] == options["subtotal_group"]:
        rows = sorted((row for row in category[0]["rows"] if _number(row["values"].get(overall[0])) is not None),
                      key=lambda row: -_number(row["values"][overall[0]]))
        if len(rows) >= 2:
            first, others = rows[0], rows[1:]
            lines.append(f"{options['subtotal_group']}별로 살펴보면, {stat}{josa(stat, '은', '는')} {q(first['label'])}"
                         f"({first['values'][overall[0]]}{unit}){josa(first['label'], '이', '가')} 가장 높았으며, "
                         + ", ".join(f"{q(row['label'])}({row['values'][overall[0]]}{unit})" for row in others)
                         + " 순으로 나타남")
    return "\n".join(lines)


def build_narrative(table: Dict[str, Any], options: Dict[str, Any] | None = None) -> str:
    options = {**DEFAULT_OPTIONS, **(options or {})}
    unit = str(table.get("unit") or "").strip()
    if unit in AMOUNT_UNITS and options["amount_tables"]:
        return amount_narrative(table, options)
    if unit != "%":
        return ""
    survey = read_survey_table(table)
    if survey is None:
        return ""
    lines = [ranking_sentence(survey, table.get("title", ""), table.get("base_label", ""), options)]
    lines += [group_sentence(group, survey, options) for group in regroup_subtotals(survey["groups"], options)]
    return "\n".join(line for line in lines if line)


def apply_survey_narratives(package: Dict[str, Any], options: Dict[str, Any] | None = None) -> Dict[str, int]:
    tables = {table["table_key"]: table for table in package.get("tables", [])}
    options = {**DEFAULT_OPTIONS, **(options or {})}
    counts = {"rewritten": 0, "kept_user_text": 0, "skipped": 0, "cleared": 0}
    for section in package.get("sections", []):
        if section.get("narrative_source") == "사용자 수정문":
            counts["kept_user_text"] += 1
            continue
        table = tables.get(section.get("table_key"))
        narrative = build_narrative(table, options) if table else ""
        if not narrative and table and options["drop_raw_value_text"] and is_raw_value_table(table):
            section.update(narrative_final="", narrative_blocks=[], narrative_source=NARRATIVE_SOURCE, summary="")
            counts["cleared"] += 1
            continue
        if not narrative:
            counts["skipped"] += 1
            continue
        section.update(narrative_final=narrative, narrative_blocks=split_narrative_blocks(narrative),
                       narrative_source=NARRATIVE_SOURCE, summary=narrative)
        counts["rewritten"] += 1
    return counts


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("package")
    parser.add_argument("--output", required=True)
    parser.add_argument("--population", default=DEFAULT_OPTIONS["population"])
    parser.add_argument("--min-group-n", type=int, default=DEFAULT_OPTIONS["min_group_n"])
    parser.add_argument("--min-gap-pp", type=float, default=DEFAULT_OPTIONS["min_gap_pp"])
    parser.add_argument("--group-label", action="append", default=[], metavar="BANNER=WORDING",
                        help='Wording for a banner group, e.g. "주력 사업(대분류)=산업 유형".')
    parser.add_argument("--subtotal-group", default=DEFAULT_OPTIONS["subtotal_group"],
                        help="Wording for the 소계 rows of category banners, e.g. 산업 유형.")
    parser.add_argument("--detail-group", default=DEFAULT_OPTIONS["detail_group"],
                        help="Wording for the rows under category banners, e.g. 세부 산업 유형.")
    parser.add_argument("--amount-tables", action="store_true", help="Also write 명/억원 mean and sum tables.")
    parser.add_argument("--drop-raw-value-text", action="store_true",
                        help="Leave raw-value tables without text instead of keeping the launcher sentence.")
    args = parser.parse_args()
    group_labels = dict(item.split("=", 1) for item in args.group_label)
    package = json.loads(Path(args.package).read_text(encoding="utf-8"))
    counts = apply_survey_narratives(package, {"population": args.population, "min_group_n": args.min_group_n,
                                               "min_gap_pp": args.min_gap_pp, "group_labels": group_labels,
                                               "subtotal_group": args.subtotal_group, "detail_group": args.detail_group,
                                               "amount_tables": args.amount_tables,
                                               "drop_raw_value_text": args.drop_raw_value_text})
    Path(args.output).write_text(json.dumps(package, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps(counts, ensure_ascii=False))


if __name__ == "__main__":
    main()
