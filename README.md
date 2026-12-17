# ISMS-Sentinel

ISMS-Sentinel is a local .NET Framework 4.8 agentic workflow for generating
and validating ISMS workbook drafts with GitHub Copilot. It uses Microsoft
Excel Interop and built-in .NET libraries. It does not use a separate AI API,
local language model, model training, or autonomous background service.

## Prerequisites

- Windows
- Microsoft Excel with Interop available
- Visual Studio 2022 Build Tools or approved Visual Studio MSBuild
- .NET Framework 4.8 developer targeting pack
- Approved local `templates/ISMS-Master.xlsx` generation template
- Local `references/SpecsViewer-Reference.xlsx` read-only format reference
- GitHub Copilot with the ISMS-Sentinel custom agent available

## Build

From the repository root:

```powershell
& "C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\amd64\MSBuild.exe" "ISMS-Sentinel.Engine\ISMS-Sentinel.Engine.sln" /t:Rebuild /p:Configuration=Debug /p:Platform="Any CPU" /m:1
```

## VS Code Custom Agent

Open Copilot Chat in VS Code, select `ISMS-Sentinel`, and enter:

`My system is 100% complete. Generate my ISMS documentation.`

Before execution, confirm:

1. Exact target project root
2. Approved trusted template
3. Separate local output directory
4. Permission to analyze
5. Approved mapping and evidence-backed field proposals

The workflow stops for explicit human approval and never declares compliance,
signatures or certification.

## CLI Fallback

```text
ISMS-Sentinel.Engine.exe analyze-system <project-root> <output-directory>
ISMS-Sentinel.Engine.exe validate-map <template-path> <mapping-path>
ISMS-Sentinel.Engine.exe generate-isms <template> <mapping> <evidence> <field-values> <state-file> <approval-file> <output-directory>
ISMS-Sentinel.Engine.exe validate-isms <template> <mapping> <evidence> <field-values> <generated-workbook> <generation-report> <output-directory>
ISMS-Sentinel.Engine.exe workflow-start <project-root> <template> <mapping> <output-directory>
ISMS-Sentinel.Engine.exe workflow-proposals <state-file> <proposal-file>
ISMS-Sentinel.Engine.exe workflow-review-proposals <state-file> <review-file>
ISMS-Sentinel.Engine.exe workflow-status <state-file>
ISMS-Sentinel.Engine.exe workflow-resume <state-file> <approval-file>
```

## Approval File

Approval is scoped to proposed values only:

```json
{
  "schemaVersion": 2,
  "approved": true,
  "runId": "<workflow-run-id>",
  "scope": "PROPOSED_VALUES_ONLY",
  "templateSha256": "<SHA-256>",
  "mappingSha256": "<SHA-256>",
  "evidenceSha256": "<SHA-256>",
  "fieldValuesSha256": "<SHA-256>",
  "approvalType": "LOCAL_APPROVAL_RECORD",
  "approvalIdentity": "<optional local reviewer label>"
}
```

Changing proposed values requires renewed approval. Resume invalidates stale
artifacts by hash.

## Tests

Build and run each executable test harness with the engine path:

```powershell
tools\MappingValidatorTests\bin\Debug\MappingValidatorTests.exe "ISMS-Sentinel.Engine\ISMS-Sentinel.Engine\bin\Debug\ISMS-Sentinel.Engine.exe"
tools\SystemAnalyzerTests\bin\Debug\SystemAnalyzerTests.exe "ISMS-Sentinel.Engine\ISMS-Sentinel.Engine\bin\Debug\ISMS-Sentinel.Engine.exe"
tools\IsmsDocumentGeneratorTests\bin\Debug\IsmsDocumentGeneratorTests.exe "ISMS-Sentinel.Engine\ISMS-Sentinel.Engine\bin\Debug\ISMS-Sentinel.Engine.exe"
tools\IsmsDocumentValidatorTests\bin\Debug\IsmsDocumentValidatorTests.exe "ISMS-Sentinel.Engine\ISMS-Sentinel.Engine\bin\Debug\ISMS-Sentinel.Engine.exe"
tools\AgenticWorkflowTests\bin\Debug\AgenticWorkflowTests.exe "ISMS-Sentinel.Engine\ISMS-Sentinel.Engine\bin\Debug\ISMS-Sentinel.Engine.exe"
tools\EndToEndTests\bin\Debug\EndToEndTests.exe "ISMS-Sentinel.Engine\ISMS-Sentinel.Engine\bin\Debug\ISMS-Sentinel.Engine.exe"
```

## Security and Limitations

- Static analysis does not execute target code or prove compliance.
- Workbook validation is structural and evidence-oriented, not certification.
- Excel text boxes and supported flowchart-node text use explicit
  `sheet/name/type/anchor` mappings. Linked shapes, groups, connectors, and
  unverified embedded drawing internals remain read-only or require review.
- Approved text replaces existing target text; duplicate target identities are
  rejected while distinct repeated titles remain distinct.
- Reports include per-worksheet coverage and pending reasons. Missing inputs
  remain pending instead of being fabricated or force-completed.
- Evidence records contain relative file/line provenance and sanitized
  observations; the engine rejects irrelevant evidence for a mapped field.
- `SpecsViewer-Reference.xlsx` and `ISMS-Master.xlsx` may contain confidential
  company content. Keep both local. They are tracked in Git; removal or history
  remediation requires owner authorization and is never performed automatically.
- Synthetic tests do not replace actual approved-template smoke testing.
- Live custom-agent approval is a human action and is never automated.
