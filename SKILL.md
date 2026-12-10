
---
name: credit-utilization
description: >
  Generate monthly customer-wise Credit Line Utilization
  Report from SAP FBL5n, VendorMaster, BUMaster and
  CreditLine Excel files. Use this skill for credit
  utilization, customer credit exposure, credit limit
  monitoring and monthly credit reporting.
---

# Credit Line Utilization Report

## Objective

Generate an accurate and formatted monthly Credit Line
Utilization Report by dynamically generating and
executing a temporary Python script.

## Required Inputs

- FBL5n.xls
- VendorMaster.xls
- BUMaster.xls
- CreditLine.xls
- Report date in YYYY-MM-DD format

## Required References

Read and follow all three reference files before
generating Python code:

- references/input-schema.md
- references/business-rules.md
- references/output-schema.md

Do not assume missing business rules or column mappings.

## Code Generation Instructions

Generate a complete, standalone Python script at runtime.

The script must:

1. Use pandas for data processing.
2. Use openpyxl for Excel generation and formatting.
3. Accept three positional command-line arguments:
   - input_dir
   - output_dir
   - report_date
4. Support the required Excel input formats.
5. Validate mandatory input files and columns.
6. Normalize column headers and mapping keys.
7. Implement all referenced business rules.
8. Handle missing values and duplicate mappings.
9. Perform deterministic financial calculations.
10. Generate the report according to the output schema.
11. Apply the specified conditional colour formatting.
12. Save the final workbook as report.xlsx.

Return only valid executable Python code.
Do not include Markdown code fences or explanations.
Do not generate incomplete code or placeholders.

## Execution Workflow

1. Load and understand all reference files.
2. Generate the complete Python script.
3. Submit the generated code for validation.
4. Execute the validated script in the approved runtime.
5. Validate the generated Excel report.
6. Request cleanup of temporary execution resources.
7. Return the validated report.

The execution engine is responsible for script creation,
execution, timeout management and automatic cleanup.

## Error Handling

- Fail if any mandatory input file is missing.
- Fail if any required column is missing.
- Fail if mandatory customer or branch mappings are missing.
- Fail if conflicting master data mappings are detected.
- Do not silently discard financial transactions.
- Handle zero credit limits according to the business rules.
- Return meaningful error messages.

## Security Restrictions

- Never modify source Excel files.
- Never access external websites or network services.
- Never access credentials or environment variables.
- Never install packages.
- Never execute operating system commands.
- Never launch additional subprocesses.
- Never read files outside input_dir.
- Never write files outside output_dir.
- Never delete source files.
- Never generate additional output files.

## Expected Output

Generate exactly one Excel workbook:

output_dir/report.xlsx

The workbook must comply with all requirements defined
in references/output-schema.md.

## Script Lifecycle

The generated Python script is temporary.

Do not retain the generated script as a permanent
report-specific implementation.

The execution engine must automatically remove the
temporary script after execution, including normally
handled execution failures.

## Python Code Quality Rules

- Generate syntactically valid Python code.
- Use dictionary-style access for pandas columns
  containing spaces or special characters.
- Prefer iterrows() for accessing original column names.
- Never use invalid attribute expressions such as
  row.Credit Line or row.Customer Name.
- Use row["Credit Line"] and row["Customer Name"].
- Ensure all variables are defined before use.
- Ensure all required libraries are imported.
- Review the entire script before returning it.
- Return complete executable Python code.

## Excel Formatting Rules

- The report contains merged header cells.
- Never access column_letter directly from a cell.
- Never use col[0].column_letter.
- Use openpyxl.utils.get_column_letter() with
  the numeric column index.
- Use enumerate(ws.columns, start=1) when
  calculating column widths.
- Ignore cells with None values when calculating
  column widths.
- Do not assign values to merged placeholder cells.
- Write values only to the top-left cell of a
  merged range.
- Apply column widths after populating report data.
