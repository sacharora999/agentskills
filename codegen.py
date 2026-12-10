
import ast

from code_validator import validate_code, ALLOWED


# ======================================================
# CONFIGURATION
# ======================================================

MAX_ATTEMPTS = 3


# ======================================================
# STATIC CODE VALIDATION
# ======================================================

def validate_generated_code(code):

    if not code or not code.strip():
        raise ValueError("LLM generated empty Python code")

    # Validate Python syntax
    tree = ast.parse(code)

    compile(
        tree,
        "<generated_code>",
        "exec"
    )

    print("Python syntax validation successful")

    for node in ast.walk(tree):

        # ----------------------------------------------
        # Validate imports
        # ----------------------------------------------

        modules = []

        if isinstance(node, ast.Import):

            modules = [
                alias.name
                for alias in node.names
            ]

        elif isinstance(node, ast.ImportFrom):

            if node.level:
                raise ValueError(
                    "Relative imports are prohibited"
                )

            modules = [node.module or ""]

        for module in modules:

            root_module = module.split(".")[0]

            if root_module not in ALLOWED:

                raise ValueError(
                    f"Prohibited import: {module} "
                    f"at line {node.lineno}. "
                    f"Allowed modules: "
                    f"{', '.join(sorted(ALLOWED))}"
                )

        # ----------------------------------------------
        # Validate pandas iteration
        # ----------------------------------------------

        if isinstance(node, ast.Call):

            if isinstance(node.func, ast.Attribute):

                if node.func.attr == "itertuples":

                    raise ValueError(
                        f"itertuples() is prohibited "
                        f"at line {node.lineno}. "
                        "Use iterrows() with "
                        "dictionary-style column access."
                    )

        # ----------------------------------------------
        # Validate Excel column access
        # ----------------------------------------------

        if isinstance(node, ast.Attribute):

            if node.attr == "column_letter":

                raise ValueError(
                    f"Direct column_letter access "
                    f"at line {node.lineno} is prohibited. "
                    "Use openpyxl.utils.get_column_letter "
                    "with a numeric column index."
                )

    print("Import validation successful")
    print("Code quality validation successful")

    # Existing security validator
    validate_code(code)

    print("Security validation successful")


# ======================================================
# REMOVE MARKDOWN CODE FENCES
# ======================================================

def clean_generated_code(code):

    code = (code or "").strip()

    if code.startswith("```") and code.endswith("```"):

        code = "\n".join(
            code.splitlines()[1:-1]
        ).strip()

    return code


# ======================================================
# GENERATE PYTHON SCRIPT
# ======================================================

def generate_code(
    client,
    model,
    instructions,
    previous_code=None,
    runtime_error=None
):

    allowed_modules = ", ".join(sorted(ALLOWED))

    # ==================================================
    # SYSTEM PROMPT
    # ==================================================

    system_prompt = f"""
You are an expert Python developer specializing in
pandas, openpyxl and financial report generation.

Generate a complete standalone Python script using
the supplied Agent Skill instructions and references.

==================================================
1. GENERAL REQUIREMENTS
==================================================

- Return only executable Python code.
- Do not include Markdown code fences.
- Generate complete code without placeholders.
- Follow all supplied business rules.
- Preserve all financial calculations.
- Preserve the required Excel report format.
- Do not invent missing business rules.
- Ensure all variables are defined before use.

The script must accept three positional arguments:

    input_dir
    output_dir
    report_date

Use sys.argv to read these arguments.

Generate exactly one output file:

    output_dir/report.xlsx

==================================================
2. ALLOWED PYTHON IMPORTS
==================================================

Only the following root modules are permitted:

{allowed_modules}

Do not import any module outside this list.

Mandatory implementation rules:

- Use pathlib.Path instead of os.path.
- Use math.isfinite() instead of numpy.isfinite().
- Use sys.argv instead of argparse.
- Use pandas.read_excel() to read Excel files.
- Use built-in Python types for type annotations.
- Do not import xlrd directly.
- Do not import numpy.
- Do not import os.
- Do not import argparse.
- Do not import warnings.
- Do not import traceback.
- Do not import typing.
- Do not import logging.
- Do not import subprocess.
- Do not import shutil.
- Do not import tempfile.

Use only modules explicitly permitted above.

Never bypass import restrictions.

==================================================
3. PANDAS DATAFRAME RULES
==================================================

- Strip whitespace from source column headers.
- Validate mandatory input columns.
- Follow the internal column naming convention
  defined in the business rules.
- Rename source columns before performing joins.
- Use exact internal column names.
- Pandas column names are case-sensitive.
- Do not invent column names.
- Do not use original column names after renaming.
- Validate all merge keys in both DataFrames.
- Use explicit merge keys.
- Validate merge cardinality.
- Prevent unintended duplicate rows.
- Detect conflicting master data mappings.
- Reject missing mandatory mappings.
- Track column names after merge, rename,
  groupby and aggregation operations.
- Preserve financial transaction amounts.
- Do not silently discard transactions.
- Handle missing values according to business rules.
- Handle division by zero safely.

Never use itertuples().

Always use iterrows() when generating Excel rows.

Correct:

    for _, row in df.iterrows():
        customer = row["customer"]
        credit = row["credit_line"]

Incorrect:

    for row in df.itertuples():
        customer = row.Customer_Name

Never use attribute-style access for DataFrame
row values.

Use dictionary-style access with exact column names.

==================================================
4. FINANCIAL CALCULATIONS
==================================================

- Follow the supplied business rules exactly.
- Validate financial columns before calculations.
- Use pandas numeric conversion.
- Use math.isfinite() for scalar finite checks.
- Do not use numpy for numeric validation.
- Preserve positive, negative and zero amounts
  according to the business rules.
- Do not introduce undocumented currency scaling.
- Do not invent missing credit limits.
- Prevent division by zero.
- Reconcile report totals against eligible inputs.
- Reject reports that fail financial validation.

==================================================
5. EXCEL FORMATTING RULES
==================================================

Use openpyxl for Excel report generation.

The report may contain merged header cells.

Never access column_letter directly from a cell.

Incorrect:

    column = col[0].column_letter

Correct:

    from openpyxl.utils import get_column_letter

    for idx, col in enumerate(ws.columns, start=1):
        column = get_column_letter(idx)

Use this safe column-width calculation:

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

Additional formatting requirements:

- Never write to merged placeholder cells.
- Write only to the top-left cell of merged ranges.
- Apply formatting after populating report data.
- Store financial amounts as numeric values.
- Convert missing numeric values to None.
- Never write NaN or infinity into Excel.
- Store percentages as numeric decimal fractions.
- Use Excel percentage number formatting.

Example:

    0.1981 represents 19.81 percent.

Do not multiply percentages by 100 when applying
Excel percentage number formats.

Use FormulaRule and PatternFill for conditional
formatting when required by the output schema.

Import these classes explicitly when needed.

Apply conditional formatting only to report data rows.

Save the workbook after all formatting is completed.

==================================================
6. SECURITY RESTRICTIONS
==================================================

- Never access network services.
- Never access credentials.
- Never access environment variables.
- Never execute operating system commands.
- Never launch subprocesses.
- Never modify source files.
- Never install packages.
- Never use eval().
- Never use exec().
- Never use dynamic imports.
- Never delete files.
- Never bypass security validation.
- Read input files only from input_dir.
- Write report.xlsx only inside output_dir.

The execution engine is responsible for temporary
script creation, execution and destruction.

The generated script must not attempt to delete itself.

==================================================
7. FINAL REVIEW
==================================================

Before returning the Python script, review it for:

- Prohibited imports
- Invalid Python syntax
- Undefined variables
- Incorrect DataFrame column names
- Missing merge keys
- Incorrect merge cardinality
- Incorrect financial calculations
- Invalid Excel formatting
- MergedCell errors
- Incorrect percentage formatting
- Incorrect command-line arguments
- Incorrect output filename

Return only the complete executable Python script.
"""

    # ==================================================
    # PREPARE LLM MESSAGES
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
    # OPTIONAL RUNTIME ERROR FEEDBACK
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
The previous Python script failed during execution.

RUNTIME ERROR:

{runtime_error}

Correct the complete Python script.

Requirements:

- Resolve the reported runtime error.
- Review the entire script for similar errors.
- Preserve all original business rules.
- Preserve all financial calculations.
- Preserve the required Excel output format.
- Use only permitted Python modules.
- Do not bypass security validation.
- Return the complete corrected Python script.
- Do not include Markdown code fences.
"""
        })

    # ==================================================
    # GENERATION AND SELF-CORRECTION LOOP
    # ==================================================

    for attempt in range(1, MAX_ATTEMPTS + 1):

        print(
            f"\nGenerating Python code: "
            f"Attempt {attempt}/{MAX_ATTEMPTS}"
        )

        # ----------------------------------------------
        # Invoke LLM
        # ----------------------------------------------

        response = client.chat.completions.create(
            model=model,
            messages=messages
        )

        choice = response.choices[0]

        code = clean_generated_code(
            choice.message.content
        )

        try:

            # ------------------------------------------
            # Check for truncated responses
            # ------------------------------------------

            if choice.finish_reason == "length":

                raise ValueError(
                    "LLM response was truncated. "
                    "Generate a complete and more concise "
                    "Python script."
                )

            # ------------------------------------------
            # Validate generated code
            # ------------------------------------------

            validate_generated_code(code)

            print(
                "Python code generation completed"
            )

            return code

        except (SyntaxError, ValueError) as error:

            # ------------------------------------------
            # Prepare actionable error feedback
            # ------------------------------------------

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

            # ------------------------------------------
            # Stop after maximum attempts
            # ------------------------------------------

            if attempt == MAX_ATTEMPTS:

                raise RuntimeError(
                    "LLM failed to generate valid Python "
                    f"code after {MAX_ATTEMPTS} attempts.\n"
                    f"Last error: {error_message}"
                ) from error

            # ------------------------------------------
            # Send failed code back to LLM
            # ------------------------------------------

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

ALLOWED PYTHON MODULES:

{allowed_modules}

Correct the entire Python script.

Mandatory requirements:

1. Resolve the reported validation error.
2. Remove all prohibited imports.
3. Use only permitted Python modules.
4. Use pathlib instead of os.
5. Use math instead of numpy.
6. Use sys.argv instead of argparse.
7. Never use itertuples().
8. Use dictionary-style DataFrame column access.
9. Use get_column_letter() for Excel column indexes.
10. Preserve all business rules.
11. Preserve all financial calculations.
12. Preserve the required Excel output format.
13. Do not bypass security validation.
14. Return the complete corrected Python script.
15. Do not return only corrected lines.
16. Do not include Markdown code fences.
"""
            })

            print(
                "Requesting LLM to correct the code"
            )
