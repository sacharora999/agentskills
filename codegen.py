
import ast

from code_validator import validate_code, ALLOWED


def generate_code(
    client,
    model,
    instructions,
    previous_code=None,
    runtime_error=None
):

    max_attempts = 3

    allowed_modules = ", ".join(sorted(ALLOWED))

    # ==================================================
    # 1. SYSTEM PROMPT
    # ==================================================

    system_prompt = f"""
You are an expert Python developer specializing in
pandas, openpyxl and financial report generation.

Generate a complete, standalone, executable Python
script based on the supplied skill instructions
and reference files.

==================================================
GENERAL REQUIREMENTS
==================================================

1. Return only executable Python code.
2. Do not include Markdown code fences.
3. Generate syntactically valid Python code.
4. Follow all supplied business rules exactly.
5. Preserve all financial calculations.
6. Preserve the required Excel output format.
7. Do not generate placeholders or incomplete code.
8. Ensure all variables are defined before use.
9. Ensure all required libraries are imported.

The script must accept three positional arguments:

    input_dir
    output_dir
    report_date

Generate exactly one output file:

    output_dir/report.xlsx

==================================================
PANDAS DATAFRAME RULES
==================================================

1. Never use itertuples() for DataFrame iteration.

2. Always use iterrows() when iterating over
   DataFrame rows for Excel report generation.

3. Always access row values using dictionary-style
   column access.

Correct:

    for _, row in df.iterrows():
        customer = row["Customer Name"]
        credit = row["Credit Line"]

Incorrect:

    for row in df.itertuples():
        customer = row.Customer_Name

4. Never use attribute-style access for columns.

5. Never use expressions such as:

    row.Customer_Name
    row.Credit_Line
    row.Customer Name
    row.Credit Line
    row._5

6. Use exact DataFrame column names.

7. Validate required columns before accessing them.

8. Ensure column names remain consistent after:

    merge()
    groupby()
    agg()
    rename()

9. Strip leading and trailing spaces from headers.

10. Validate required input files and columns.

11. Handle missing values according to business rules.

12. Never silently discard financial transactions.

13. Detect conflicting master data mappings.

14. Prevent unintended duplicate rows during joins.

15. Convert financial columns to numeric values
    using appropriate validation.

16. Handle division by zero according to the
    supplied business rules.

==================================================
EXCEL FORMATTING RULES
==================================================

1. Use openpyxl for Excel report generation.

2. The report may contain merged header cells.

3. Never access column_letter directly from a cell.

Incorrect:

    column = col[0].column_letter

Correct:

    from openpyxl.utils import get_column_letter

    for idx, col in enumerate(ws.columns, start=1):
        column = get_column_letter(idx)

4. Never write values to merged placeholder cells.

5. Write values only to the top-left cell of
   a merged range.

6. Ignore None values when calculating column widths.

7. Use the following safe auto-width pattern:

    for idx, col in enumerate(ws.columns, start=1):

        column = get_column_letter(idx)

        max_length = max(
            (
                len(str(cell.value))
                for cell in col
                if cell.value is not None
            ),
            default=0
        )

        ws.column_dimensions[column].width = min(
            max_length + 2, 50
        )

8. Apply formatting after populating report data.

9. Store financial amounts as numeric Excel values.

10. Store percentages as numeric decimal values
    when using Excel percentage formatting.

    Example:

        0.1981 represents 19.81 percent.

11. Do not multiply percentages by 100 when
    applying Excel percentage number formats.

12. Apply conditional formatting according to
    the supplied output schema.

13. Import FormulaRule when formula-based
    conditional formatting is required.

14. Save the workbook only after all formatting
    has been applied.

==================================================
SECURITY RESTRICTIONS
==================================================

Only the following Python modules are permitted:

{allowed_modules}

1. Do not import any other modules.
2. Do not access network services.
3. Do not access credentials.
4. Do not access environment variables.
5. Do not execute operating system commands.
6. Do not launch subprocesses.
7. Do not modify source Excel files.
8. Do not install packages.
9. Do not use eval() or exec().
10. Do not use dynamic imports.
11. Do not delete files.
12. Do not bypass security validation.
13. Read input files only from input_dir.
14. Write report.xlsx only inside output_dir.

==================================================
FINAL REVIEW
==================================================

Before returning the generated Python code,
review the complete script for:

- Syntax errors
- Invalid imports
- Undefined variables
- Invalid DataFrame column access
- Incorrect column mappings
- Incorrect merge operations
- MergedCell attribute errors
- Incorrect percentage calculations
- Missing required imports
- Incorrect output filename
- Incorrect command-line arguments

Return only the complete executable Python script.
"""

    # ==================================================
    # 2. PREPARE LLM MESSAGES
    # ==================================================

    messages = [
        {
            "role": "system",
            "content": system_prompt
        },
        {
            "role": "user",
            "content": instructions
        }
    ]

    # ==================================================
    # 3. HANDLE PREVIOUS RUNTIME ERROR
    # ==================================================

    if previous_code and runtime_error:

        print("\nRuntime error feedback received")

        messages.append({
            "role": "assistant",
            "content": previous_code
        })

        messages.append({
            "role": "user",
            "content": f"""
The previously generated Python script failed
during execution.

RUNTIME ERROR:

{runtime_error}

Correct the complete Python script.

Requirements:

1. Resolve the reported runtime error.
2. Review the entire script for similar errors.
3. Preserve all original business rules.
4. Preserve all financial calculations.
5. Preserve the required output format.
6. Use only permitted Python modules.
7. Do not bypass security validation.
8. Do not use itertuples().
9. Use dictionary-style DataFrame column access.
10. Handle merged Excel cells safely.
11. Return the complete corrected Python script.
12. Do not include Markdown code fences.
"""
        })

    # ==================================================
    # 4. CODE GENERATION AND VALIDATION LOOP
    # ==================================================

    for attempt in range(1, max_attempts + 1):

        print(
            f"\nGenerating Python code: "
            f"Attempt {attempt}/{max_attempts}"
        )

        # ----------------------------------------------
        # Invoke LLM
        # ----------------------------------------------

        response = client.chat.completions.create(
            model=model,
            messages=messages
        )

        code = (
            response.choices[0].message.content or ""
        ).strip()

        # ----------------------------------------------
        # Remove Markdown code fences
        # ----------------------------------------------

        if (
            code.startswith("```")
            and code.endswith("```")
        ):

            code = "\n".join(
                code.splitlines()[1:-1]
            ).strip()

        try:

            # ==========================================
            # 5. VALIDATE EMPTY RESPONSE
            # ==========================================

            if not code:

                raise ValueError(
                    "LLM generated empty Python code"
                )

            # ==========================================
            # 6. PYTHON SYNTAX VALIDATION
            # ==========================================

            tree = ast.parse(code)

            compile(
                tree,
                "<generated_code>",
                "exec"
            )

            print(
                "Python syntax validation successful"
            )

            # ==========================================
            # 7. PANDAS CODE QUALITY VALIDATION
            # ==========================================

            for node in ast.walk(tree):

                if isinstance(node, ast.Call):

                    if isinstance(
                        node.func,
                        ast.Attribute
                    ):

                        if node.func.attr == "itertuples":

                            raise ValueError(
                                "itertuples() is prohibited. "
                                "Use iterrows() and "
                                "dictionary-style access."
                            )

            print(
                "Pandas code quality validation successful"
            )

            # ==========================================
            # 8. SECURITY VALIDATION
            # ==========================================

            validate_code(code)

            print(
                "Security validation successful"
            )

            # ==========================================
            # 9. RETURN VALIDATED CODE
            # ==========================================

            print(
                "Python code generation completed"
            )

            return code

        except (SyntaxError, ValueError) as error:

            # ==========================================
            # 10. PREPARE VALIDATION ERROR
            # ==========================================

            if isinstance(error, SyntaxError):

                error_message = (
                    f"SyntaxError at line {error.lineno}: "
                    f"{error.msg}\n"
                    f"Invalid statement: {error.text}"
                )

            else:

                error_message = (
                    f"{type(error).__name__}: {error}"
                )

            print("\nCode validation failed")

            print(error_message)

            # ==========================================
            # 11. CHECK MAXIMUM ATTEMPTS
            # ==========================================

            if attempt == max_attempts:

                raise RuntimeError(
                    "LLM failed to generate valid Python "
                    f"code after {max_attempts} attempts.\n"
                    f"Last error: {error_message}"
                ) from error

            # ==========================================
            # 12. SEND FAILED CODE BACK TO LLM
            # ==========================================

            messages.append({
                "role": "assistant",
                "content": code
            })

            messages.append({
                "role": "user",
                "content": f"""
The generated Python script failed validation.

VALIDATION ERROR:

{error_message}

Correct the complete Python script.

ALLOWED MODULES:

{allowed_modules}

MANDATORY REQUIREMENTS:

1. Resolve the reported validation error.
2. Remove prohibited imports.
3. Use only permitted Python modules.
4. Never use itertuples().
5. Use iterrows() for DataFrame row iteration.
6. Use dictionary-style column access.
7. Never access column_letter from merged cells.
8. Use get_column_letter() with numeric indexes.
9. Preserve all original business rules.
10. Preserve all financial calculations.
11. Preserve the required Excel output format.
12. Do not bypass security validation.
13. Return the complete corrected Python script.
14. Do not return only the corrected lines.
15. Do not include Markdown code fences.
"""
            })

            print(
                "Requesting LLM to correct the code"
            )
