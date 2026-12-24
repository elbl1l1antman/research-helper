"""Source data must stay out of Git: .gitignore does not stop files that were force-added."""
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


def git(*args):
    return subprocess.run(["git", "-c", "core.quotepath=off", *args], cwd=ROOT, capture_output=True,
                          text=True, encoding="utf-8")


@pytest.fixture(autouse=True)
def needs_git_checkout():
    if not (ROOT / ".git").exists():
        pytest.skip("not a Git checkout")


def test_no_tracked_file_matches_gitignore():
    result = git("ls-files", "--cached", "--ignored", "--exclude-per-directory=.gitignore")
    assert result.returncode == 0, result.stderr
    assert result.stdout.splitlines() == []


@pytest.mark.parametrize("path", [
    "table.xlsx", "docs/통계표.XLSX", "raw.sav", "tests/survey.csv", "sample.hwpx", "report.pdf", "data.dta",
    "templates/customer.hwpx", "test-data/notes.txt", "원자료/survey.txt", "docs/예시파일/a.json", "CLAUDE.local.md",
])
def test_data_files_are_ignored(path):
    assert git("check-ignore", "--no-index", "-q", path).returncode == 0
