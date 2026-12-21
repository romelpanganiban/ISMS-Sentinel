
---
description: Analyze the ISMS Excel template and generate a reusable field mapping.
agent: agent
---

# ISMS-Sentinel Template Intelligence

## Objective

Analyze the exact approved local `templates/ISMS-Master.xlsx` and map it for
automated ISMS generation. Use `references/SpecsViewer-Reference.xlsx` only as
read-only structural and formatting guidance, never as the generation template
or evidence. Keep the mapping and report local.

## Execution Rules

- Execute available tasks autonomously.
- Use approved local tools.
- Do not install unauthorized dependencies.
- Never modify the original Excel workbook.
- Do not fabricate worksheet or cell information.
- Report unavailable tools as blockers.

## Phase 1: Workbook Discovery

Read `outputs/template-analysis.xml` as a starting inventory, then verify every
worksheet and candidate against the actual workbook in Excel. The XML records
blank cells as well as populated cells, but it does not determine which blank
cells are intended inputs.

Identify:

- Workbook name
- All worksheet names
- Visible and hidden worksheets
- Used cell ranges
- Merged cells
- Formulas
- Tables
- Named ranges
- Embedded images and objects
- Protected worksheets
- Data validation rules
- Blank cells and possible input cells

## Phase 2: Field Identification

For each relevant worksheet, identify:

- Section names
- Field labels
- Required fields
- Target cell addresses
- Expected data types
- Example values
- Repeating sections
- Read-only cells
- Editable cells

## Phase 3: Field Classification

Classify each field as:

- SYSTEM_METADATA
- SYSTEM_ARCHITECTURE
- SYSTEM_FEATURE
- SYSTEM_PROCESS
- DATABASE_INFORMATION
- SECURITY_CONTROL
- RISK_ASSESSMENT
- NETWORK_INFORMATION
- USER_INFORMATION
- TEST_EVIDENCE
- APPROVAL_REQUIRED
- MANUAL_INPUT
- STATIC_CONTENT
- FORMULA
- UNKNOWN

## Phase 4: Evidence Mapping

Determine whether each field can be populated
from:

- Source code
- Configuration files
- Database schema
- System documentation
- Security configuration
- Test results
- User-provided information
- Human approval

Never infer compliance without verified evidence.

For each Secure Coding Check List item, record the allowed answer values and
what evidence would establish applicability. `Not Applicable` is allowed only
when the template permits that value and relevant evidence or explicit
field-specific human confirmation establishes non-applicability. Lack of
evidence is not proof; leave unknown items unchanged and list the missing fact
or question per field. Do not treat example answers as evidence or infer a pass.

## Phase 5: Generate Mapping

Create `config/template_mapping.json` with `schemaVersion`, the SHA-256 hash of
the original workbook as `templateSha256`, and a `fields` array. For every
mapped field include:

- `id`, `sheet`, `address`, `label`, `classification`, `dataType`, `required`
  (`true`, `false`, or `null` when unknown), `evidenceSources` (array),
  `populationMethod`, `requiresApproval`, and `reviewStatus`

Bind the mapping to the SHA-256 of the approved master, not the reference or
a stale inventory. Preserve exact worksheet names including trailing spaces,
and stable unique field IDs. Use local single-cell addresses (merged-cell
top-left anchors) for `targetType: "cell"`. Use `targetType: "textBox"` or
`"flowchartNode"` with the exact `shapeName`, numeric `shapeType`, and top-left
`anchorAddress`; flowchart nodes also require the exact numeric `autoShapeType`.
Keep `address` empty for these shape targets. Reject duplicate target
identities, not repeated labels. Groups, linked text, connectors, and other
unsupported existing drawings are read-only; mark unsupported targets pending.

On the Process Flow Chart worksheet, look for one adequately sized, empty
region of at most 5,000 cells. Check for content, formulas, overlapping objects,
and drawing protection. When safe, propose the exact uppercase local range
using `targetType: "diagram"`, `populationMethod: "DIAGRAM_INSERT"`,
`classification: "SYSTEM_PROCESS"`, `dataType: "text"`, and
`requiresApproval: true`, without shape identity fields. It is an insertion,
not a replacement. If no safe region exists, state why and keep it pending.
Use the [insert-only graph format](../../docs/workflow.md#insert-only-process-diagrams)
at proposal time: `fieldId`, `dataType: "text"`, `sourceType: "system_evidence"`,
`reviewStatus: "pending_review"`, `evidenceIds`, and `proposedValue` (a JSON
string). Cite relevant evidence on each node and edge from the proposal's
`evidenceIds`. For `workflow-proposals` the document envelope is
`{"schemaVersion":1,"draft":true,"values":[...]}`. Keep insufficiently
supported graphs pending. Require human
mapping approval, selective diagram proposal review and explicit final
hash-bound approval. Never infer business flow from the template.

Keep uncertain fields as `UNKNOWN` with `reviewStatus: "pending_review"`; do
not infer required status, approval, or compliance from example values.

Create `docs/template-analysis.md` with sanitized structural findings, counts,
and unresolved questions. Do not copy workbook cell values, example data, or
confidential paths into GitHub or other external services.

## Phase 6: Validation

Verify that:

- Worksheet names exist.
- Template hash matches the original workbook.
- Cell addresses are valid single-cell targets and merged cells use anchors.
- Drawing identities match the workbook and any insert-only diagram region is
  safe and distinct from other approved writes.
- Duplicate writable targets, formula targets, locked cells on protected
  worksheets, and static content declared writable are rejected.
- Static content is preserved.
- Example data is not mistaken for actual evidence.
- Uncertain mappings are marked for review.

Validate a mapping with:

`ISMS-Sentinel.Engine.exe validate-map <template-path> <mapping-path>`

## Final Output

Report:

1. Total worksheets discovered.
2. Total fields identified.
3. Automatically populated fields.
4. Fields requiring manual input.
5. Fields requiring approval.
6. Mapping file location.
7. Validation results.
8. Unresolved issues.

Do not declare the mapping approved unless a person has reviewed all pending
fields. Validation checks structure and workbook targets; it does not establish
compliance or verify evidence.
