# Method: consolidating audit sheets into one QC decision record

This is the process the tool automates. It is written so it can be followed by hand as well.

## 1. Inventory the sources before merging anything

List every place the same tasks are described and what each one is trusted for. A typical set:

| Source | Usually trusted for | Usually weak on |
|---|---|---|
| Platform export | IDs, reviewer assignment, timestamps, durations, session IDs | Free-text justifications; decisions changed after the fact |
| Manual audit sheet | Findings, notes on effort, corrected decisions | Coverage (late tasks missing), spelling of IDs and values |
| QC / second-level QC form | The second reviewer's decision and reason | Only covers the tasks that reached that stage |

Write this down as the precedence order per field. The tool reads it from `precedence` in the
config; fields without an entry fall back to the order the sources are listed in.

## 2. Map columns onto one schema

Each source names the same thing differently ("Task ID", "task", "Item ID"). Map every
column you keep onto one canonical field; drop the rest. The canonical schema is grouped by stage
so the output reads left to right in the order work happens:

```
TASK -> ANNOTATOR -> QC -> SQC -> AUDIT -> REF
```

## 3. Normalise keys and values

- **Task IDs**: trim, upper-case, strip known prefixes. Most "missing" tasks are a case or
  whitespace mismatch.
- **Decisions**: map every spelling onto a small fixed set (Accept / Reject / Rework). Any value
  not in the map is kept as-is and flagged, never silently dropped.
- **Duplicates within a source**: keep the first row's non-empty values and let later rows fill
  gaps, and flag it. A duplicate usually means a task was re-submitted.

## 4. Merge with provenance

For each task and field, take the first non-empty value in precedence order. Keep a note of which
source supplied it, so a conflict can say which value won.

## 5. Check the mapping, do not trust it

For every compared field (the decisions), put each source's value next to the merged one. Any
task where two sources disagree goes onto the **Mapping Check** tab. This is the tab a lead reads
first: a disagreement is either a data-entry error or a decision that was changed and not
recorded everywhere, and both need a human.

## 6. Flag, do not fix

The tool raises flags and leaves the decisions to people:

| Flag | Meaning |
|---|---|
| `source_conflict` | Sources disagree on a decision; the merged value came from the higher-precedence source |
| `missing_in_source` | Task is absent from a source marked as required |
| `duplicate_in_source` | Task appears more than once in one source |
| `unknown_decision_value` | A decision spelling the map does not recognise |
| `awaiting_qc` | Annotator decided, QC has not |
| `qc_sqc_disagree` | Second-level QC overturned QC |
| `reject_without_justification` | QC rejected the task without saying why |

## 7. Summarise and record provenance

The **Summary** tab counts decisions per stage, the agreement rate between annotator and QC and
between QC and second-level QC, and the number of each flag. The **Data Sources** tab records the
file, the rows read, the tasks kept, a hash of the file and when it was read, so anyone can tell
which version of each sheet the numbers came from.

## 8. Handle people data carefully

Audit sheets carry reviewer and annotator identities, and often payment-related columns. Only map
the columns the audit needs; leave payment columns out of the config entirely. Use
`--pseudonymise` (with a `PSEUDONYM_SALT` kept outside the repo) when the output is shared
beyond the people who need identities, and never commit real sheets: the repo's `.gitignore`
ignores every `.xlsx` and `.csv` outside `sample/`.
