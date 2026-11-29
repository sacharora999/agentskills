---
name: credit-utilization
description: >
  Generate a customer-wise Credit Line Utilization
  Report using SAP FBL5n, VendorMaster, BUMaster
  and CreditLine input files. Use this skill for
  credit exposure, credit utilization and approved
  credit limit reporting.
---

# Credit Utilization Report

## Objective

Generate a formatted Excel report showing approved
credit limits and actual credit utilization.

## Required Inputs

- FBL5n.xls
- VendorMaster.xls
- BUMaster.xls
- CreditLine.xls
- Report date in YYYY-MM-DD format

## Workflow

1. Verify required input files are available.
2. Read references/business_rules.md.
3. Execute scripts/generate.py.
4. Validate the generated report.
5. Return the output file path.

## Execution Rules

- Use the approved Python script only.
- Do not generate alternative calculation code.
- Do not modify source files.
- Do not fabricate missing customer mappings.
- Stop execution if validation fails.
- Do not publish an invalid report.

## Expected Output

Credit_Utilization_YYYY_MM.xlsx
