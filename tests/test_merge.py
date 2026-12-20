"""Runs the merge on the synthetic sample and checks the behaviours the README promises."""
import csv
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import qc_audit_merge as m  # noqa: E402


def _rows(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def test_sample(tmp_path):
    res = m.run(ROOT / "sample" / "config.json", None, tmp_path, pseudonymise=False)
    assert res["tasks"] == 11
    audit = {r["Task ID"]: r for r in _rows(tmp_path / "task_audit.csv")}
    # ids normalised across sources (t-0001 vs T-0001)
    assert "T-0001" in audit and "t-0001" not in audit
    # decision spellings normalised
    assert audit["T-0004"]["Annotator Decision"] == "Accept"
    # precedence: audit sheet wins over the platform export
    assert audit["T-0005"]["QC Task Decision"] == "Reject"
    flags = {(r["Task ID"], r["Flag"]) for r in _rows(tmp_path / "flags.csv")}
    assert ("T-0005", "source_conflict") in flags
    assert ("T-0005", "qc_sqc_disagree") in flags
    assert ("T-0008", "duplicate_in_source") in flags
    assert ("T-0011", "missing_in_source") in flags
    assert ("T-0006", "awaiting_qc") in flags


def test_decision_normalising():
    assert m.norm_decision("Needs-Rework", m.DEFAULT_DECISIONS) == ("Rework", True)
    assert m.norm_decision("maybe", m.DEFAULT_DECISIONS) == ("maybe", False)
    assert m.norm_decision("", m.DEFAULT_DECISIONS) == ("", True)


def test_pseudonym_is_stable_and_salted():
    assert m.pseudonym("A01", "s1") == m.pseudonym("a01", "s1")
    assert m.pseudonym("A01", "s1") != m.pseudonym("A01", "s2")
    assert m.pseudonym("", "s1") == ""
