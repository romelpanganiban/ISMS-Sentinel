
# ISMS-Sentinel Development Instructions

## Project Overview

ISMS-Sentinel is a standalone, reusable agentic AI
toolkit for automated ISMS documentation.

GitHub Copilot is the primary AI reasoning engine.

## Architecture Requirements

- Use modular and maintainable architecture.
- Support multiple programming languages.
- Support multiple system architectures.
- Provide reusable plug-and-play integration.
- Support local execution of automation tools.
- Avoid unnecessary external dependencies.
- Do not require a separate AI API.
- Do not require a local language model.
- Do not require AI model training.

## Environment Restrictions

- The company has restricted internet access.
- GitHub Copilot is the approved AI assistant.
- Prefer existing and approved local tools.
- Do not automatically download dependencies.
- Report missing dependencies before proceeding.

## Excel Template Requirements

- SpecsViewer.xlsx is the primary ISMS reference.
- Inspect all relevant worksheets before mapping.
- Preserve the original Excel template.
- Preserve formulas, formatting and merged cells.
- Preserve embedded objects where supported.
- Replace example data only with verified data.
- Generate a separate output workbook.
- Validate the generated workbook.

## Agentic AI Requirements

- Autonomous task planning.
- System analysis.
- Evidence collection.
- Template understanding.
- Tool execution.
- Document generation.
- Self-validation.
- Error correction.
- Task progress tracking.
- Human approval when necessary.

## Security Requirements

- Protect confidential company information.
- Never expose passwords or API keys.
- Never fabricate security evidence.
- Never claim compliance without verification.
- Use read-only system analysis by default.
- Never publish confidential output automatically.
- Follow company Copilot data handling policies.

## Development Standards

- Keep components independent and reusable.
- Use descriptive names.
- Include error handling.
- Include automated tests.
- Document installation and usage.
- Validate functionality before declaring completion.

## Completion Criteria

A task is complete only when its implementation
has been tested and validated.

Report all unresolved errors and limitations.
