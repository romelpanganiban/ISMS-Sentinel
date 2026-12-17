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
