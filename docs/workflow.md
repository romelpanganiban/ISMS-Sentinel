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

Check status:

`ISMS-Sentinel.Engine.exe workflow-status <state-file>`

Resume after explicit approval:

`ISMS-Sentinel.Engine.exe workflow-resume <state-file> <approval-file>`

The approval file must use `WorkflowApproval` schema version `2`,
`approved: true`, the matching workflow `runId`, `scope: "PROPOSED_VALUES_ONLY"`,
`approvalType: "LOCAL_APPROVAL_RECORD"`, and SHA-256 hashes for the template,
mapping, evidence and field-values artifacts. A local approval record is not
an authenticated identity.

Workflow state and reports are local and ignored by Git. A workflow stops at
human approval and never declares compliance or certification.
