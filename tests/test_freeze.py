"""The announcement-day version was frozen before any later result was loaded, and hasn't changed since."""
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
TAG = "announcement-day"


def git(*args):
    return subprocess.run(["git", *args], cwd=ROOT, check=True, capture_output=True).stdout


@pytest.mark.parametrize("path", [
    "model/announcement/deal_receipt_2021.xlsx",
    "data/facts_announcement.csv",
    "data/assumptions.csv",
    "data/scenarios.csv",
])
def test_the_frozen_files_match_the_tag(path):
    assert git("rev-parse", f"{TAG}:{path}").strip() == git("hash-object", f"--path={path}", path).strip()


def test_no_later_result_was_in_the_repo_at_the_freeze():
    assert b"data/facts_later.csv" not in git("ls-tree", "-r", "--name-only", TAG)
