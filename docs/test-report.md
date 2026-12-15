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
  artifact hashes and target-directory changes.
- State writes use temporary files and replace/move the final state atomically.
- Unsupported validation failures stop rather than silently retrying or
  regenerating changed values.
- Direct `generate-isms` CLI generation requires matching approved workflow
  state and approval artifacts; unapproved invocations are rejected.

## Build

Passed: Visual Studio MSBuild rebuilt the engine and all test harnesses
successfully after the Step 11 changes.
Result: 0 build warnings, 0 build errors.

## Test Suites

| Suite | Passed | Failed |
|---|---:|---:|
| MappingValidatorTests | 10 | 0 |
| SystemAnalyzerTests | 5 | 0 |
| IsmsDocumentGeneratorTests | 8 | 0 |
| IsmsDocumentValidatorTests | 7 | 0 |
| AgenticWorkflowTests | 11 | 0 |
| EndToEndTests | 7 | 0 |
| **Total** | **48** | **0** |

## End-to-End Coverage

The synthetic end-to-end suite verified:

- System analysis and evidence generation
- Evidence-backed field proposals
- Approval gate and interrupted workflow status
- Explicit approval resume
- Generated draft creation
- Missing-evidence rejection
- Stale approval rejection
- Direct generation approval gate and stale target evidence
- Invalid output rejection
- Target and template hash preservation
- Dummy-secret exclusion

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

## Repository Findings

- Generated outputs, reports, state, field-values and evidence paths are ignored
  by the current `.gitignore`.
- `SpecsViewer.xlsx` was found in Git's tracked file set.
