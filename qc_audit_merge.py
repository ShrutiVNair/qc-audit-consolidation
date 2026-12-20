#!/usr/bin/env python3
"""Merge multi-source annotation audit sheets into one task-audit / QC-decision workbook.

A labelling programme usually ends up with the same tasks described in several places: a
platform export (decisions, reviewer IDs, timings), a manual audit sheet (findings, notes) and
one or more QC / second-level-QC review forms. Column names differ, decisions are spelled
differently ("accepted", "Approve", "ACCEPT"), some tasks appear twice and some are missing.

This tool reads every source described in a JSON config, maps its columns onto one canonical
schema, normalises the decision values, and writes:

  Task Audit     one row per task, grouped TASK / ANNOTATOR / QC / SQC / AUDIT / REF
  Mapping Check  per-source values for every compared field, with the conflicts called out
  Flags          everything a human should look at (conflicts, gaps, duplicates, unknown values)
  Summary        decision counts per stage, agreement rates, flag counts
  Data Sources   provenance: file, rows read, rows kept, SHA-256, time read
  Lists          allowed decision values (used as drop-downs on the Task Audit sheet)

Inputs may be .csv or .xlsx. Output is .xlsx (needs openpyxl) and, with --csv-dir, one CSV per tab.

Usage:
  qc_audit_merge.py --config config.json --out audit.xlsx [--csv-dir out/] [--pseudonymise]
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import sys
from collections import Counter, OrderedDict
from datetime import datetime, timezone
from pathlib import Path

# --------------------------------------------------------------------------------------------
# Canonical schema: (group, field, header). Every source maps its own column names onto these.
# --------------------------------------------------------------------------------------------
SCHEMA = [
    ("TASK", "task_id", "Task ID"),
    ("TASK", "category", "Task Category"),
    ("TASK", "batch", "Batch"),
    ("ANNOTATOR", "annotator_id", "Annotator"),
    ("ANNOTATOR", "annotator_decision", "Annotator Decision"),
    ("ANNOTATOR", "annotator_justification", "Annotator Justification"),
    ("ANNOTATOR", "annotation_minutes", "Annotation Duration (mins)"),
    ("QC", "qc_reviewer_id", "QC Reviewer"),
    ("QC", "qc_task_decision", "QC Task Decision"),
    ("QC", "qc_annotation_decision", "QC Annotation Decision"),
    ("QC", "qc_task_justification", "QC Task Justification"),
    ("QC", "qc_annotation_justification", "QC Annotation Justification"),
    ("QC", "qc_minutes", "QC Duration (mins)"),
    ("SQC", "sqc_reviewer_id", "SQC Reviewer"),
    ("SQC", "sqc_decision", "SQC Decision"),
    ("SQC", "sqc_justification", "SQC Justification"),
    ("AUDIT", "audit_findings", "Audit Findings"),
    ("AUDIT", "audit_note", "Audit Note"),
    ("AUDIT", "audit_status", "Audit Status"),
    ("REF", "annotation_session_id", "Annotation Session ID"),
    ("REF", "qc_session_id", "QC Session ID"),
]
FIELDS = [f for _, f, _ in SCHEMA]
HEADER = {f: h for _, f, h in SCHEMA}
DECISION_FIELDS = ["annotator_decision", "qc_task_decision", "qc_annotation_decision", "sqc_decision"]
PERSON_FIELDS = ["annotator_id", "qc_reviewer_id", "sqc_reviewer_id"]

DEFAULT_DECISIONS = {
    "accept": "Accept", "accepted": "Accept", "approve": "Accept", "approved": "Accept", "pass": "Accept",
    "reject": "Reject", "rejected": "Reject", "fail": "Reject",
    "rework": "Rework", "needs rework": "Rework", "send back": "Rework", "returned": "Rework",
}


# --------------------------------------------------------------------------------------------
# Reading
# --------------------------------------------------------------------------------------------
def read_table(path: Path, sheet: str | None, header_row: int) -> list[dict]:
    """Read a CSV or XLSX sheet into a list of {header: value} dicts (values as stripped strings)."""
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
    elif path.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError:
            sys.exit("Reading .xlsx needs openpyxl: pip install openpyxl")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]
    else:
        sys.exit(f"Unsupported file type: {path}")
    if len(rows) < header_row:
        return []
    head = [h.strip() for h in rows[header_row - 1]]
    out = []
    for r in rows[header_row:]:
        if not any(str(c).strip() for c in r):
            continue
        out.append({head[i]: str(r[i]).strip() for i in range(min(len(head), len(r))) if head[i]})
    return out


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


# --------------------------------------------------------------------------------------------
# Normalising
# --------------------------------------------------------------------------------------------
def norm_task_id(v: str, cfg: dict) -> str:
    v = v.strip()
    if cfg.get("task_id_upper", True):
        v = v.upper()
    for p in cfg.get("task_id_strip_prefixes", []):
        if v.startswith(p.upper() if cfg.get("task_id_upper", True) else p):
            v = v[len(p):]
    return v


def norm_decision(v: str, table: dict) -> tuple[str, bool]:
    """Return (normalised value, known?). Empty stays empty and counts as known."""
    if not v:
        return "", True
    key = " ".join(v.lower().replace("_", " ").replace("-", " ").split())
    if key in table:
        return table[key], True
    return v, False


def pseudonym(value: str, salt: str) -> str:
    if not value:
        return ""
    return "P-" + hashlib.sha256((salt + value.lower()).encode()).hexdigest()[:8]


# --------------------------------------------------------------------------------------------
# Merging
# --------------------------------------------------------------------------------------------
def load_sources(cfg: dict, base: Path, decisions: dict, flags: list, provenance: list) -> OrderedDict:
    """Return {source_name: {task_id: {field: value}}}."""
    per_source: OrderedDict = OrderedDict()
    for src in cfg["sources"]:
        name = src["name"]
        path = (base / src["path"]).resolve()
        rows = read_table(path, src.get("sheet"), int(src.get("header_row", 1)))
        mapping = src["columns"]  # {source header: canonical field}
        bad = [f for f in mapping.values() if f not in FIELDS]
        if bad:
            sys.exit(f"source {name}: unknown canonical field(s) {bad}. Known: {FIELDS}")
        if "task_id" not in mapping.values():
            sys.exit(f"source {name}: no column is mapped to task_id")
        recs: dict = {}
        kept = 0
        for r in rows:
            rec = {mapping[h]: v for h, v in r.items() if h in mapping}
            tid = norm_task_id(rec.get("task_id", ""), cfg)
            if not tid:
                continue
            rec["task_id"] = tid
            for f in DECISION_FIELDS:
                if f in rec:
                    rec[f], known = norm_decision(rec[f], decisions)
                    if not known:
                        flags.append((tid, "unknown_decision_value", f"{name}.{f} = '{rec[f]}'"))
            if tid in recs:
                flags.append((tid, "duplicate_in_source", f"{name}: later row fills gaps, earlier non-empty values kept"))
                for k, v in rec.items():
                    if v and not recs[tid].get(k):
                        recs[tid][k] = v
            else:
                recs[tid] = rec
                kept += 1
        per_source[name] = recs
        provenance.append({
            "Source": name, "File": path.name, "Sheet": src.get("sheet") or "",
            "Rows read": len(rows), "Tasks kept": kept,
            "SHA-256": file_sha256(path)[:16],
            "Read at (UTC)": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"),
        })
    return per_source


def merge(per_source: OrderedDict, cfg: dict, flags: list) -> tuple[list[dict], list[dict]]:
    order = list(per_source)
    precedence = cfg.get("precedence", {})
    compare = cfg.get("compare", DECISION_FIELDS)
    all_ids = sorted({t for recs in per_source.values() for t in recs})
    merged, checks = [], []
    for tid in all_ids:
        row = {"task_id": tid}
        present = [s for s in order if tid in per_source[s]]
        for s in cfg.get("required_sources", order):
            if s not in present:
                flags.append((tid, "missing_in_source", s))
        for f in FIELDS[1:]:
            for s in precedence.get(f, order):
                v = per_source.get(s, {}).get(tid, {}).get(f, "")
                if v:
                    row[f] = v
                    row.setdefault("_from", {})[f] = s
                    break
            else:
                row[f] = ""
        row["sources"] = ", ".join(present)
        # Mapping check: did the sources agree on each compared field?
        issues = []
        chk = {"task_id": tid}
        for f in compare:
            vals = {s: per_source[s][tid].get(f, "") for s in present if f in per_source[s][tid]}
            for s, v in vals.items():
                chk[f"{HEADER[f]} ({s})"] = v
            chk[f"{HEADER[f]} (merged)"] = row[f]
            distinct = {v for v in vals.values() if v}
            if len(distinct) > 1:
                detail = "; ".join(f"{s}={v}" for s, v in vals.items() if v)
                issues.append(f"{HEADER[f]}: {detail}")
                flags.append((tid, "source_conflict", f"{HEADER[f]}: {detail} -> kept {row['_from'][f]}"))
        chk["Issues"] = " | ".join(issues)
        checks.append(chk)
        # Decision-chain checks
        if row["annotator_decision"] and not row["qc_task_decision"]:
            flags.append((tid, "awaiting_qc", "annotator decision present, no QC task decision"))
        if row["qc_task_decision"] and row["sqc_decision"] and row["qc_task_decision"] != row["sqc_decision"]:
            flags.append((tid, "qc_sqc_disagree", f"QC={row['qc_task_decision']}, SQC={row['sqc_decision']}"))
        if row["qc_task_decision"] == "Reject" and not row["qc_task_justification"]:
            flags.append((tid, "reject_without_justification", "QC rejected with no justification"))
        merged.append(row)
    return merged, checks


def summarise(merged: list[dict], flags: list) -> list[tuple]:
    out = [("Tasks", len(merged))]
    for f in DECISION_FIELDS:
        c = Counter(r[f] or "(blank)" for r in merged)
        for k in sorted(c):
            out.append((f"{HEADER[f]}: {k}", c[k]))

    def agree(a, b):
        both = [r for r in merged if r[a] and r[b]]
        if not both:
            return "n/a"
        same = sum(r[a] == r[b] for r in both)
        return f"{same}/{len(both)} ({100 * same / len(both):.0f}%)"

    out.append(("Annotator vs QC task decision agree", agree("annotator_decision", "qc_task_decision")))
    out.append(("QC vs SQC decision agree", agree("qc_task_decision", "sqc_decision")))
    for k, n in sorted(Counter(kind for _, kind, _ in flags).items()):
        out.append((f"Flags: {k}", n))
    by_cat = Counter(r["category"] or "(blank)" for r in merged)
    for k in sorted(by_cat):
        out.append((f"Category: {k}", by_cat[k]))
    return out


# --------------------------------------------------------------------------------------------
# Writing
# --------------------------------------------------------------------------------------------
def write_csvs(outdir: Path, tabs: dict) -> None:
    outdir.mkdir(parents=True, exist_ok=True)
    for name, (head, rows) in tabs.items():
        with (outdir / f"{name.lower().replace(' ', '_')}.csv").open("w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(head)
            w.writerows(rows)


def write_xlsx(path: Path, merged: list[dict], tabs: dict, decision_values: list[str]) -> None:
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.datavalidation import DataValidation
    except ImportError:
        sys.exit("Writing .xlsx needs openpyxl: pip install openpyxl (or use --csv-dir only)")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Task Audit"
    bold = Font(bold=True)
    fills = {"TASK": "DDEBF7", "ANNOTATOR": "E2EFDA", "QC": "FFF2CC", "SQC": "FCE4D6", "AUDIT": "EDEDED", "REF": "F2F2F2"}
    cols = [(g, f, h) for g, f, h in SCHEMA] + [("REF", "sources", "Sources")]
    # Row 1: group bands, row 2: headers
    start = 1
    for i, (g, _, _) in enumerate(cols + [(None, None, None)], start=1):
        if i > len(cols) or (i > 1 and g != cols[i - 2][0]):
            grp = cols[start - 1][0]
            ws.cell(row=1, column=start, value=grp).font = bold
            if i - 1 > start:
                ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=i - 1)
            for c in range(start, i):
                ws.cell(row=1, column=c).fill = PatternFill("solid", fgColor=fills[grp])
                ws.cell(row=2, column=c).fill = PatternFill("solid", fgColor=fills[grp])
            start = i
    for c, (_, _, h) in enumerate(cols, start=1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = bold
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[get_column_letter(c)].width = 30 if "Justification" in h or "Findings" in h or "Note" in h else 16
    for r, row in enumerate(merged, start=3):
        for c, (_, f, _) in enumerate(cols, start=1):
            ws.cell(row=r, column=c, value=row.get(f, ""))
    ws.freeze_panes = "B3"
    if merged:
        ws.auto_filter.ref = f"A2:{get_column_letter(len(cols))}{len(merged) + 2}"

    # Lists tab + drop-downs on decision columns
    lists = wb.create_sheet("Lists")
    lists.cell(row=1, column=1, value="Decision").font = bold
    for i, v in enumerate(decision_values, start=2):
        lists.cell(row=i, column=1, value=v)
    dv = DataValidation(type="list", formula1=f"=Lists!$A$2:$A${len(decision_values) + 1}", allow_blank=True)
    ws.add_data_validation(dv)
    for c, (_, f, _) in enumerate(cols, start=1):
        if f in DECISION_FIELDS and merged:
            col = get_column_letter(c)
            dv.add(f"{col}3:{col}{len(merged) + 2}")

    for name, (head, rows) in tabs.items():
        if name == "Task Audit":
            continue
        s = wb.create_sheet(name)
        for c, h in enumerate(head, start=1):
            s.cell(row=1, column=c, value=h).font = bold
            s.column_dimensions[get_column_letter(c)].width = 22
        for r, row in enumerate(rows, start=2):
            for c, v in enumerate(row, start=1):
                s.cell(row=r, column=c, value=v)
        s.freeze_panes = "A2"
    wb.move_sheet("Lists", offset=len(wb.sheetnames))
    wb.save(path)


# --------------------------------------------------------------------------------------------
def run(config_path: Path, out: Path | None, csv_dir: Path | None, pseudonymise: bool) -> dict:
    cfg = json.loads(config_path.read_text(encoding="utf-8"))
    decisions = dict(DEFAULT_DECISIONS)
    decisions.update({k.lower(): v for k, v in cfg.get("decision_values", {}).items()})
    flags: list = []
    provenance: list = []
    per_source = load_sources(cfg, config_path.parent, decisions, flags, provenance)
    merged, checks = merge(per_source, cfg, flags)

    if pseudonymise:
        salt = os.environ.get("PSEUDONYM_SALT", "")
        if not salt:
            print("note: PSEUDONYM_SALT is not set; pseudonyms will be the same across runs and teams", file=sys.stderr)
        for r in merged:
            for f in PERSON_FIELDS:
                r[f] = pseudonym(r[f], salt)

    summary = summarise(merged, flags)
    check_cols: dict = {}
    for c in checks:
        for k in c:
            if k not in ("task_id", "Issues"):
                check_cols.setdefault(k, None)
    check_head = ["task_id"] + list(check_cols) + ["Issues"]
    tabs = OrderedDict()
    tabs["Task Audit"] = ([HEADER[f] for f in FIELDS] + ["Sources"], [[r[f] for f in FIELDS] + [r["sources"]] for r in merged])
    tabs["Mapping Check"] = (check_head, [[c.get(k, "") for k in check_head] for c in checks if c["Issues"]])
    tabs["Flags"] = (["Task ID", "Flag", "Detail"], [list(f) for f in sorted(flags)])
    tabs["Summary"] = (["Metric", "Value"], [list(s) for s in summary])
    tabs["Data Sources"] = (list(provenance[0].keys()) if provenance else [], [list(p.values()) for p in provenance])
    decision_values = sorted(set(decisions.values()))

    if csv_dir:
        write_csvs(csv_dir, tabs)
    if out:
        write_xlsx(out, merged, tabs, decision_values)
    return {"tasks": len(merged), "flags": len(flags), "conflicts": sum(1 for c in checks if c["Issues"])}


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--config", type=Path, required=True, help="JSON config describing the sources (paths are relative to it)")
    p.add_argument("--out", type=Path, help="output .xlsx path")
    p.add_argument("--csv-dir", type=Path, help="also (or only) write one CSV per tab here")
    p.add_argument("--pseudonymise", action="store_true",
                   help="replace annotator / reviewer IDs with salted hashes (salt from PSEUDONYM_SALT)")
    a = p.parse_args(argv)
    if not a.out and not a.csv_dir:
        p.error("give --out, --csv-dir, or both")
    res = run(a.config, a.out, a.csv_dir, a.pseudonymise)
    print(f"{res['tasks']} task(s) merged, {res['conflicts']} with source conflicts, {res['flags']} flag(s) raised.")
    if a.out:
        print(f"wrote {a.out}")
    if a.csv_dir:
        print(f"wrote CSVs to {a.csv_dir}/")
    return 0


if __name__ == "__main__":
    sys.exit(main())
