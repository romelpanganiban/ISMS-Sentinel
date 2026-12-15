# ISMS-Sentinel Workflow

## Custom Agent

In VS Code, open Copilot Chat, select the `ISMS-Sentinel` custom agent, and use:

`My system is 100% complete. Generate my ISMS documentation.`

The prompt requires the target root, trusted template, output directory,
mapping, field-values and explicit human approval.

## CLI Fallback

Start a workflow:

`ISMS-Sentinel.Engine.exe workflow-start <project-root> <template> <mapping> <field-values> <output-directory> [approval-file]`

Check status:

`ISMS-Sentinel.Engine.exe workflow-status <state-file>`

Resume after explicit approval:

`ISMS-Sentinel.Engine.exe workflow-resume <state-file> <approval-file>`

The approval file must use the `WorkflowApproval` schema with
`schemaVersion: 1`, `approved: true`, `scope: "PROPOSED_VALUES_ONLY"`, and
SHA-256 hashes for the template, mapping, evidence and field-values artifacts.

Workflow state and reports are local and ignored by Git. A workflow stops at
human approval and never declares compliance or certification.
