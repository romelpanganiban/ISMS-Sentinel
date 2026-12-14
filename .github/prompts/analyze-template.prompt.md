
---
description: Analyze the ISMS Excel template and generate a reusable field mapping.
agent: agent
---

# ISMS-Sentinel Template Intelligence

## Objective

Analyze SpecsViewer.xlsx and create a reusable
template mapping for automated ISMS generation.

## Execution Rules

- Execute available tasks autonomously.
- Use approved local tools.
- Do not install unauthorized dependencies.
- Never modify the original Excel workbook.
- Do not fabricate worksheet or cell information.
- Report unavailable tools as blockers.

## Phase 1: Workbook Discovery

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

## Phase 5: Generate Mapping

Create the following files:

config/template_mapping.json
docs/template-analysis.md

For every mapped field include:

- Field ID
- Worksheet name
- Cell address or range
- Field label
- Classification
- Expected data type
- Required status
- Evidence source
- Population method
- Validation rules
- Human approval requirement

## Phase 6: Validation

Verify that:

- Worksheet names exist.
- Cell addresses are valid.
- Formulas are protected.
- Static content is preserved.
- Merged cells are handled correctly.
- Example data is not mistaken for actual evidence.
- Uncertain mappings are marked for review.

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

Do not declare success unless the actual workbook
has been inspected.
