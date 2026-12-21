# qc-audit-consolidation

A command-line tool that merges messy, multi-source annotation audit sheets into one clean
task-audit and QC-decision workbook, with conflicts, gaps and duplicates flagged for review.

## Context

At Deccan AI I ran quality-control operations for annotation programmes that produce coding tasks
for evaluating AI models. Each task passes through an annotator, a QC reviewer and often a
second-level QC (SQC) reviewer. This repo is a generalised re-implementation of the consolidation
work I did for one of those programmes in October 2026. It contains no programme data; the sample
files are synthetic.

## Problem

By audit time, the same tasks were described in several sheets: a platform export with
decisions, reviewer IDs and timings; a manual audit sheet with findings and corrected decisions;
and QC / SQC review forms. Each used different column names and different spellings of the same
decision, some tasks appeared twice, some were missing from one source, and some decisions
disagreed between sheets. Leads needed one sheet that answered, per task: what did the annotator
decide, what did QC decide about the task and about the annotation, what did SQC say, and why.

## What I built / my role

I ran the programme's QC operations and did the consolidation with Claude Code and Python
(**AI-assisted**). The original work was a series of one-off scripts and sessions against the
programme's own sheets, which cannot be published. For this repo I wrote, with Claude Code, a
general version of the same method:

- a single-file CLI, `qc_audit_merge.py`, driven by a JSON config that maps each source's columns
  onto one canonical schema and sets which source wins for which field;
- ID and decision-value normalisation, duplicate handling and per-field provenance;
- a **Mapping Check** tab that puts every source's decision next to the merged one, and a **Flags**
  tab for everything a human should look at;
- a **Summary** tab (decision counts per stage, annotator-vs-QC and QC-vs-SQC agreement) and a
  **Data Sources** tab (file, row counts, hash, time read);
- optional pseudonymisation of annotator and reviewer IDs;
- synthetic sample data and tests.

The method is written up in [docs/method.md](docs/method.md).

## Architecture

```mermaid
flowchart LR
  P[Platform export<br/>.csv / .xlsx] --> L
  A[Audit sheet] --> L
  Q[QC / SQC form] --> L
  C[config.json<br/>column maps, precedence,<br/>decision values] --> L
  L[Load + map columns<br/>to canonical schema] --> N[Normalise IDs<br/>and decisions]
  N --> M[Merge by task ID<br/>precedence per field]
  M --> K[Mapping check<br/>per-source vs merged]
  M --> F[Flags]
  M --> S[Summary]
  L --> D[Data sources<br/>provenance]
  K & F & S & D & M --> O[(audit.xlsx<br/>+ optional CSVs)]
```

Output workbook:

| Tab | Contents |
|---|---|
| Task Audit | One row per task, columns grouped TASK / ANNOTATOR / QC / SQC / AUDIT / REF, decision drop-downs |
| Mapping Check | Tasks where sources disagree, with every source's value and the merged value |
| Flags | Task, flag type, detail |
| Summary | Decision counts, agreement rates, flag counts, tasks per category |
| Data Sources | Source, file, rows read, tasks kept, SHA-256 prefix, time read |
| Lists | Allowed decision values |

## Stack

Python 3.9+, standard library plus `openpyxl` (only needed for `.xlsx` input or output).

## Results

- On the real programme, several partial audit sheets were consolidated into one task-audit and
  QC-decision sheet (task, annotator decision, QC decisions, justifications), which then fed the
  effort reviews and QC batches that followed.
- On the synthetic sample in this repo: 11 tasks from 3 sources merged, 1 cross-source decision
  conflict and 8 flags raised (see `tests/test_merge.py`).

No figures from the real programme are given here; its sheets contain personal and commercial data.

## What I learned

- **Decide precedence before merging.** Most arguments about "the right decision" were really about
  which sheet to trust for which column. Writing that down per field ended them.
- **Show disagreements instead of resolving them.** A side-by-side mapping check found data-entry
  errors and unrecorded decision changes that a silent merge would have hidden.
- **Record provenance.** Sheets were re-exported several times; noting the file, row count and time
  read made it possible to say which version a number came from.
- **Keep people data out of the merge by default.** Map only the columns the audit needs; payment
  and contact columns never enter the config.

## Repo layout

```
qc-audit-consolidation/
├── qc_audit_merge.py       the CLI
├── sample/                 synthetic inputs (fake task and reviewer IDs) and config.json
│   ├── platform_export.csv
│   ├── audit_sheet.csv
│   ├── sqc_review.csv
│   └── config.json
├── tests/test_merge.py     checks normalisation, precedence, flags, pseudonyms
├── docs/method.md          the consolidation method, step by step
├── requirements.txt
└── LICENSE
```

## How to run

```bash
pip install -r requirements.txt

python3 qc_audit_merge.py --config sample/config.json --out out/audit.xlsx --csv-dir out/csv
# 11 task(s) merged, 1 with source conflicts, 8 flag(s) raised.

# share without identities
PSEUDONYM_SALT='choose-a-secret' python3 qc_audit_merge.py --config sample/config.json \
  --out out/audit-shared.xlsx --pseudonymise

python3 -m pytest -q
```

To use it on your own sheets, copy `sample/config.json`, point each source's `path` at your file
(add `"sheet"` and `"header_row"` for `.xlsx`), and map your column names onto the canonical fields
listed in `SCHEMA` at the top of `qc_audit_merge.py`. Set `required_sources` to the sources every
task should appear in, and add any extra decision spellings under `decision_values`.

---

By [Shruti Vinod Nair](https://github.com/ShrutiVNair) · Portfolio: [shrutivnair.vercel.app](https://shrutivnair.vercel.app) · [LinkedIn](https://www.linkedin.com/in/shrutivnair/)
