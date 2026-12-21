# ISMS-Sentinel Workflow

## Custom Agent

In VS Code, open Copilot Chat, select the `ISMS-Sentinel` custom agent, and use:

`My system is 100% complete. Generate my ISMS documentation.`

The prompt requires the target root, trusted template, output directory,
mapping and explicit human approval.

## CLI Fallback

Start a workflow:

`ISMS-Sentinel.Engine.exe workflow-start <project-root> <template> <mapping> <output-directory>`

Submit Copilot proposals:

`ISMS-Sentinel.Engine.exe workflow-proposals <state-file> <proposal-file>`

Select reviewed proposals without granting workflow approval:

`ISMS-Sentinel.Engine.exe workflow-review-proposals <state-file> <review-file>`

Check status:

`ISMS-Sentinel.Engine.exe workflow-status <state-file>`

Resume after explicit approval:

`ISMS-Sentinel.Engine.exe workflow-resume <state-file> <approval-file>`

If resuming an already approved checkpoint manually with `generate-isms`, the
output must be the run's `direct-generation` child directory.

The approval file must use `WorkflowApproval` schema version `2`,
`approved: true`, the matching workflow `runId`, `scope: "PROPOSED_VALUES_ONLY"`,
`approvalType: "LOCAL_APPROVAL_RECORD"`, and SHA-256 hashes for the template,
mapping, evidence and field-values artifacts. A local approval record is not
an authenticated identity.

The target fingerprint covers bounded eligible text files and directory
structure using the analyzer's exclusions. Sensitive-named files are excluded
without reading their contents; generated, unsupported/binary and reparse-point
entries are not followed or content-hashed. Fingerprinting fails closed on
oversized eligible files, access errors, scan limits or detected concurrent
changes. Changes confined to intentionally excluded file contents are outside
the fingerprint scope.

Automatic correction is not implemented. Unsupported validation failures stop
the run; any revised values require renewed human approval.

Workflow state and reports are local and ignored by Git. A workflow stops at
human approval and never declares compliance or certification.

## Workbook Targets and Coverage

The approved generation template is `templates/ISMS-Master.xlsx`. The
`references/SpecsViewer-Reference.xlsx` workbook is read-only format guidance;
it is never used as the output source. Mapping validation compares the supplied
template hash with the mapping's `templateSha256`.

Cell mappings continue to use `targetType: "cell"` (or omit `targetType`) and a
single worksheet-local `address`. A supported text box or flowchart-node
mapping must use its stable drawing identity:

```json
{
  "targetType": "textBox",
  "shapeName": "TextBox 1",
  "shapeType": 17,
  "anchorAddress": "D10",
  "address": ""
}
```

For `flowchartNode`, use `shapeType: 1` and include the exact Excel
`autoShapeType` (flowchart-node types 60 through 79). Shape name, type, and
top-left anchor are revalidated against the hashed workbook. `address` remains
present in the schema but is empty for shape targets. Only approved mapped
shape text is replaced; unrelated shape text, layout, and formatting are
validated. Repeated labels or equal approved text at distinct targets remain
separate fields; only duplicate target identities are rejected.

Groups, linked text, connectors, and unrecognized drawings are not writable.
Flowchart node text does not create, remove, or reroute connectors. Unsupported
graph relationships and embedded drawing internals are explicitly reported for
human review.

Generation and validation reports provide counts per worksheet and a reason
for every pending field. Missing required inputs remain pending and do not
trigger fabricated values. Each proposed evidence reference must be relevant to
the field classification/label; workflow submissions also validate project
relative source paths and line ranges against the approved local target.

Human-supplied values are allowed only for a mapping classified
`MANUAL_INPUT` with `requiresApproval: true`. Mark these proposals with
`sourceType: "human_input"`, an empty `evidenceIds` array, and
`reviewStatus: "pending_review"`. Do not infer or auto-approve these values:
the selected batch review must approve them, followed by the final hash-bound
workflow approval. A human-input source on any other mapping, or one submitted
as already approved, is rejected. `UNKNOWN` mappings remain pending until the
mapping itself is reviewed and reclassified.

Static evidence may identify manifests, framework declarations, routes,
controllers/services, control-flow syntax, input-validation APIs,
authorization declarations, parameter APIs, DDL, migrations, ORM models, and
relationship declarations. These indicators do not prove execution,
effectiveness, business meaning, database deployment, security controls, or
compliance. Business process steps, objectives, dates, names, signatures, and
schema details without verified evidence remain pending for human input.

Both workbook files are currently tracked. Keep them local; do not post their
content or rewrite repository history. Any removal or history remediation
requires explicit owner authorization.

## Exact identities and disposable layout preflight

Worksheet names are Excel identities, including meaningful trailing whitespace.
Mapping lookup, writes, preservation exclusions and coverage must use the same
untrimmed name. Excel's case-insensitive lookup does not make whitespace an alias.
Only approved cell values are exempt from preservation comparison; mapped-cell
formatting, protection and merged-area geometry remain checked.

Before publication, generation writes only to a disposable template copy.
Mapped shapes must retain their original geometry and effective text style,
including AutoSize and wrapping, immediately after writing and after reopening
the saved copy. An AutoSize resize or failed content-fit check rejects the copy,
publishes no workbook, and saves a generation report with
`preflightStatus: "REJECTED_NO_DRAFT"`. Rejected reports have no populated fields.
No automatic resizing, truncation, font shrinking or styling correction is made.

Generation and validation include a `fitChecks` entry per checked field:

- `VERIFIED`: the supported screen-layout check passed; not print certification.
- `FAILED`: the original shape layout/style changed, text bounds overflowed,
  or a supported cell measurement exceeded its available dimensions.
- `UNVERIFIED`: an explicit review is required. Merged-cell AutoFit replicas
  remain estimates, even when they suggest adequate space; numeric display,
  unsupported formatting and unsuccessful COM measurements are not certified.

Cell measurements use a separate disposable measurement workbook, never
AutoFit on the template or draft. All entries retain `printFit: "UNVERIFIED"`.
An unverified field may be fully written while also listed as pending review;
this is not an omitted value or permission to release. Per-sheet validation
coverage prioritizes errors and pending reviews over successful value readback.
Readback counts alone do not establish layout validity.

Validation summaries use exclusive mapped-field outcomes, evaluated after all
field and workbook checks: field-scoped `ERROR` / invalid, then
`NEEDS_REVIEW` / pending, then verified populated, then reported skipped,
otherwise pending. A populated outcome requires both the generation report's
populated ID and an independently matching approved-value readback, with no
field-scoped error or review issue. An existing pending reason does not change
this precedence. Worksheet identities retain their exact whitespace.

In validation JSON, `validFieldCount` is the sum of per-sheet
`populatedFieldCount` (verified populated fields), not all readbacks or skipped
fields. `mappedFieldCount` equals `validFieldCount + invalidFieldCount +
pendingFieldCount + skippedFieldCount`; the same exclusive identity holds
within each worksheet. Only mapping entries with a field ID and worksheet
identity enter these buckets; malformed entries remain explicit workbook-level
errors. Pending outcomes always have a reason and keep status at least
`NEEDS_REVIEW`, even without a field issue.

`readbackMatchFieldCount` and `readbackMatchFieldIds` independently record exact
approved-value matches, including fields whose content fit failed or remains
unverified. They do not certify layout, print fit, or release readiness.
`errorIssueCount` / `reviewIssueCount` count all findings, while
`errorFieldIds` / `reviewFieldIds` identify distinct affected field IDs.
Multiple findings on a field do not multiply its exclusive outcome; a field
may appear in both affected-ID lists but has only the invalid outcome.
Findings without a field ID remain unchanged and are counted separately as
`workbookErrorIssueCount` / `workbookReviewIssueCount`. They can make overall
status invalid or review-pending without inventing invalid mapped fields.
These summary properties are additive to validation report schema version 1.

Geometry reads activate the owning workbook and worksheet. Validation also
isolates the original and generated workbooks in dedicated Excel instances
and closes measurement workbooks before preservation checks, avoiding
cross-workbook coordinate context. Geometry signatures remain exact: no
tolerance, rounding or suppressed unsupported-object findings is introduced.
Changed geometry and content-fit findings can refer to the same field and
must not be counted as independent defects.
Hidden worksheets cannot be activated by this stabilization path and require
separate compatibility review; worksheets are never silently unhidden.

Standalone `validate-isms` can revalidate an existing failed draft into a new
output directory without changing the draft, original reports, workflow state
or approval artifacts. It does not resume a failed workflow or approve any
replacement values. Continuation documents, template-layout revisions and
object/print checks require separate human review.

### Insert-only process diagrams

An `.xlsx` mapping may designate one empty worksheet region (`targetType`:
`diagram`, `populationMethod`: `DIAGRAM_INSERT`, `classification`:
`SYSTEM_PROCESS`, `dataType`: `text`, `requiresApproval`: `true`). Use the
exact worksheet name and an uppercase local range such as `C3:AS36`. Do not
specify a shape to replace. Existing content, formulas, protected drawings,
an occupied region or insufficient space cause rejection, not replacement.
Region inspection is limited to 5,000 cells.

The field proposal's `proposedValue` is a JSON string containing `nodes` and
`edges`. Nodes have `id`, `kind` (`start`, `step`, `decision`, `end`),
`label`, zero-based `row` (0–5) and `column` (0–2), and `evidenceIds`. Edges
have `from`, `to`, `label` (empty for ordinary arrows), and `evidenceIds`.
Every node and edge cites relevant evidence from the proposal's evidence list.
Arrows advance one row; each decision has two distinct short branch labels.
Put the proposed graph through selective field review and the normal final
hash-bound workflow approval; it is not an implicit side effect of approving
the other answers.

The generator embeds a locally rendered PNG in the draft and reopens it to
check coordinates and pixels. Independent validation rechecks the approved
target, graph and picture, then still applies preservation checks to every
original drawing. Print fit and unrelated embedded-object internals are not
certified by the diagram check.
