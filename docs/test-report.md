# ISMS-Sentinel Test Report

## Status

Step 11 workflow hardening fixes were built and exercised locally.
Production or compliance readiness is not claimed.

## Step 11

Verified fixes include:

- Workflow start pauses after analysis and mapping/evidence validation for
  proposal preparation; it no longer accepts preexisting field-values as a
  preapproved proposal.
- Copilot proposals are submitted through a separate workflow stage and
  evidence IDs are revalidated before the human approval gate.
- Approval records are schema version 2 and bind to the workflow run ID plus
  template, mapping, evidence and proposal hashes.
- Approval identity fields are explicitly distinguished from an authenticated
  identity; `LOCAL_APPROVAL_RECORD` is not treated as authentication.
- Resume validates state schema, allowed stages/statuses, paths, mandatory
  artifact hashes and target-directory changes. Invalid state paths are rejected
  without writing through untrusted state.
- Target fingerprints use bounded analyzer-compatible traversal, skip sensitive
  contents and reparse targets, and fail closed on oversized eligible files,
  incomplete coverage or detected concurrent changes.
- Approval validation checks the prior status/stage and recorded approval hash
  before transitioning to approved; stale approvals do not replace the record.
- Direct generation accepts only a matching approved checkpoint and writes to
  its fixed run-local `direct-generation` directory outside the target.
- State writes use temporary files and replace/move the final state atomically.
- Unsupported validation failures stop fail-closed; automatic correction is
  not implemented and changed values require renewed approval.

## Build

Passed: Visual Studio MSBuild rebuilt the engine and all test harnesses
successfully after the Step 11 changes.
Result: 0 build warnings, 0 build errors.

## Test Suites

| Suite | Passed | Failed |
|---|---:|---:|
| MappingValidatorTests | 10 | 0 |
| SystemAnalyzerTests | 5 | 0 |
| IsmsDocumentGeneratorTests | 10 | 0 |
| IsmsDocumentValidatorTests | 7 | 0 |
| AgenticWorkflowTests | 17 | 0 |
| EndToEndTests | 7 | 0 |
| **Total** | **56** | **0** |

## Regression Coverage

The synthetic end-to-end suite verified:

- System analysis and evidence generation
- Evidence-backed field proposals
- Approval gate and interrupted workflow status
- Explicit approval resume
- Generated draft creation
- Missing-evidence rejection
- Stale approval rejection
- Direct generation approval gate, approved output scope and stale-hash rejection
- Invalid state path rejection without writes
- Sensitive-file exclusion, junction non-following and oversized-file fail-closed
- Large text-like source fingerprinting above the 1 MB analysis limit
- Target changes between analysis/proposal stages
- Invalid output rejection
- Target and template hash preservation
- Dummy-secret exclusion

## Live Mapping and Population Diagnosis

The local live run was diagnosed against its workflow state, evidence, proposals,
generation report and validation report. The diagnosis is fail-closed:

- Template mapping: 789 fields across 15 worksheets.
- 150 fields are static content candidates.
- 639 fields remain pending manual or unknown input.
- Evidence scan: 0 eligible source files scanned.
- Evidence findings: 9 findings; 8 are unknown or absence-neutral indicators
  and 1 is an unverified module-directory inference.
- Field proposals: 0 entries.
- Populated workbook fields: 0.
- Evidence references in the draft validation: 0.
- Validation status: NEEDS_REVIEW.
- Invalid fields: 0.

The live target supplied workbook artifacts only. The static analyzer correctly
excluded those binary/unsupported files and disclosed that no source files were
scanned. No legitimate system-derived value could be established from the
available evidence, so the engine preserved static fields and left manual fields
pending instead of inventing values.

## Fresh Source Workflow Diagnosis

The target project was confirmed as a local ASP.NET MVC/C# source root. The
template workbook is outside that source root and was not used as the workflow
target.

- Source project: local `SpecsViewer/Claim_Monitoring_System` directory
- Source analysis: 179 files scanned, 320 evidence findings
- Mapping: 789 fields
- Mapping classifications: 150 static, 6 automatic candidates after reuse, 568 manual/unknown
- Mapping validation after approval: 789 fields, 0 errors
- Fresh workflow state: NEEDS_REVIEW / HUMAN_REVIEW
- Draft output: separate local workbook under the run output directory
- Populated fields: 6 in the fresh verified-population run
- Invalid fields: 0
- Pending fields: 574

The verified-population run used a supported batch proposal review transition,
renewed hash-bound approval, and an explicit human-reviewed proposal set.
No target-source edits were made. The draft is not a compliance or approval
assertion and remains pending final human review.

## Successful Evidence-Backed Population

The refreshed workflow populated and independently verified six Excel fields:

- `Secure Coding Check List!C5`: Claim Monitoring System
- `Secure Coding Check List!C7`: ASP.NET MVC Web Application; .NET Framework 4.7.2; ASP.NET MVC 5.2.9
- `Process Flow Chart!K38`: Claim Monitoring System
- `Process Flow Chart!J39`: Claim Monitoring System
- `Project Charter!K38`: Claim Monitoring System
- `Project Charter!J39`: Claim Monitoring System

Evidence references: EV-000002 and EV-000257. Independent revalidation
reported 221 valid fields, 0 invalid fields, 568 pending fields, and 7 evidence
references. Manual/unknown fields remain pending. Static content and formatting
were preserved.

## Terminal Status Fix

The rebuilt engine now accepts a `NEEDS_REVIEW / HUMAN_REVIEW` state with a
matching prior approval hash and returns exit code 2 with the human-review
status. The live run `20261216-031708943` was queried successfully:
`NEEDS_REVIEW`, `HUMAN_REVIEW`, and exit code 2. The AgenticWorkflow harness
also passed a new synthetic terminal-status regression; 18 workflow cases
passed locally.

Additional evidence-backed automation opportunities are limited to fields
supported by the existing evidence model:

- Package or project metadata can improve framework, language, and framework
  version fields while preserving observed/inferred/unknown confidence.
- Repeated verified system-name evidence can populate matching name fields,
  but should remain field-specific and approval-bound.
- Database-provider and database-name evidence should be mapped separately;
  a provider indicator does not establish the deployed database name.
- Authentication and authorization claims require endpoint, configuration, or
  framework evidence stronger than filename or directory matches.
- Sensitive-file exclusions, binary/generated assets, and reparse points should
  remain explicit coverage gaps rather than becoming populated fields.

## Human-Required Verification

- The live VS Code custom-agent invocation could not be executed by a
  non-interactive test harness. The custom-agent file and prompt are present,
  but live Copilot Chat selection and real human approval remain required.
- The actual `SpecsViewer.xlsx` mapping has not been smoke-tested against an
  approved company environment.
- No compliance, certification or release-readiness claim is made from
  synthetic tests.

## Remaining Blockers

- Live VS Code custom-agent invocation requires interactive Copilot Chat.
- Actual approved-template smoke testing requires company permission.
- `SpecsViewer.xlsx` is tracked by Git and needs authorized repository exposure
  remediation; no rewrite or publication was performed.
- Synthetic tests do not establish production readiness or compliance.
- Fingerprints intentionally exclude content of sensitive-named, generated,
  unsupported/binary, and reparse-point entries; changes limited to these
  excluded contents are outside the target fingerprint scope.
- Automatic correction is intentionally unsupported; validation failures stop
  for human correction and renewed approval.

## Repository Findings

- Generated outputs, reports, state, field-values and evidence paths are ignored
  by the current `.gitignore`.
- `SpecsViewer.xlsx` was found in Git's tracked file set.
