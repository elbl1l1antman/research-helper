"""research-report-helper Claude 스킬 패키지(.skill)를 만든다.

Office 없이 도는 엔진 모듈과 스타일 설정 JSON만 골라 `outputs/skill/`에 복사하고,
`research-report-helper.skill`(zip) 파일을 만든다. HWP·Excel COM 모듈은 넣지 않으며,
복사한 Python 파일이 COM 관련 모듈을 import하면 빌드를 멈춘다.

사용:
    python tools/build_skill.py              # outputs/skill/ 에 생성
    python tools/build_skill.py --out DIR    # 다른 위치에 생성
"""

from __future__ import annotations

import argparse
import ast
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Iterable, List

REPO_ROOT = Path(__file__).resolve().parents[1]
SKILL_NAME = "research-report-helper"
DEFAULT_OUT = REPO_ROOT / "outputs" / "skill"

# (저장소 경로, 스킬 안 경로)
SKILL_FILES = [
    ("skills/research-report-helper/SKILL.md", "SKILL.md"),
    ("skills/research-report-helper/scripts/table_sentences.py", "scripts/table_sentences.py"),
    ("LICENSE", "LICENSE"),
]
ENGINE_FILES = [
    "report_automation_engine/__init__.py",
    "report_automation_engine/excel_report_generator.py",
    "report_automation_engine/config/default_style_schema.json",
    # 실태조사 서식 문체(survey_narrative)와 그 import 사슬. 모두 순수 Python(openpyxl·표준 라이브러리).
    "report_automation_engine/survey_narrative.py",
    "report_automation_engine/report_package.py",
    "report_automation_engine/template_inspector.py",
    "report_automation_engine/report_table_matrix.py",
    "report_automation_engine/report_table_evidence.py",
]
# 스킬 환경(Linux, Office 없음)에서 동작하지 않는 모듈
FORBIDDEN_IMPORTS = {"win32com", "pythoncom", "pywintypes", "win32api", "comtypes", "tkinter"}
FORBIDDEN_FILE_PREFIXES = ("hwp_com_", "hwp_survey_charts")


def planned_files() -> List[tuple[Path, str]]:
    files = [(REPO_ROOT / src, dst) for src, dst in SKILL_FILES]
    files += [(REPO_ROOT / src, "scripts/" + src) for src in ENGINE_FILES]
    return files


def top_level_imports(path: Path) -> set[str]:
    """모듈 최상위 import만 검사한다(함수 안의 지연 import는 그 함수를 부를 때만 쓰인다)."""

    tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
    names: set[str] = set()
    for node in tree.body:
        if isinstance(node, ast.Import):
            names.update(alias.name.split(".")[0] for alias in node.names)
        elif isinstance(node, ast.ImportFrom) and node.module and node.level == 0:
            names.add(node.module.split(".")[0])
    return names


def check_offline_safe(files: Iterable[tuple[Path, str]]) -> None:
    problems = []
    for src, dst in files:
        if not src.is_file():
            problems.append(f"파일 없음: {src.relative_to(REPO_ROOT)}")
            continue
        if Path(dst).name.startswith(FORBIDDEN_FILE_PREFIXES):
            problems.append(f"PC 전용 모듈은 넣지 않음: {dst}")
        if src.suffix == ".py":
            bad = top_level_imports(src) & FORBIDDEN_IMPORTS
            if bad:
                problems.append(f"{dst}: Office/GUI 의존 import {sorted(bad)}")
    if problems:
        raise SystemExit("스킬 빌드 중단:\n- " + "\n- ".join(problems))


def build_skill(out_dir: Path = DEFAULT_OUT) -> Path:
    files = planned_files()
    check_offline_safe(files)

    out_dir = Path(out_dir)
    stage = out_dir / SKILL_NAME
    if stage.exists():
        shutil.rmtree(stage)
    for src, dst in files:
        target = stage / dst
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, target)

    archive = out_dir / f"{SKILL_NAME}.skill"
    if archive.exists():
        archive.unlink()
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(stage.rglob("*")):
            if path.is_file() and "__pycache__" not in path.parts:
                zf.write(path, Path(SKILL_NAME) / path.relative_to(stage))
    return archive


def main(argv: List[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="research-report-helper 스킬 패키지를 만듭니다.")
    parser.add_argument("--out", default=str(DEFAULT_OUT), help="출력 폴더(기본: outputs/skill)")
    args = parser.parse_args(argv)
    archive = build_skill(Path(args.out))
    print(archive)
    return 0


if __name__ == "__main__":
    sys.exit(main())
