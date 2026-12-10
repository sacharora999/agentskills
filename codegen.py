
import ast

from code_validator import validate_code, ALLOWED


# ======================================================
# CONFIGURATION
# ======================================================

MAX_ATTEMPTS = 3


# ======================================================
# APPROVED OPENPYXL IMPORTS
# ======================================================

OPENPYXL_IMPORTS = {
    "Workbook": "openpyxl",
    "FormulaRule": "openpyxl.formatting.rule",
    "CellIsRule": "openpyxl.formatting.rule",
    "ColorScaleRule": "openpyxl.formatting.rule",
    "DataBarRule": "openpyxl.formatting.rule",
    "PatternFill": "openpyxl.styles",
    "Font": "openpyxl.styles",
    "Alignment": "openpyxl.styles",
    "Border": "openpyxl.styles",
    "Side": "openpyxl.styles",
    "NamedStyle": "openpyxl.styles",
    "get_column_letter": "openpyxl.utils",
    "column_index_from_string": "openpyxl.utils",
    "MergedCell": "openpyxl.cell.cell"
}


# ======================================================
# CLEAN GENERATED CODE
# ======================================================

def clean_generated_code(code):

    code = (code or "").strip()

    if code.startswith("```") and code.endswith("```"):

        code = "\n".join(
            code.splitlines()[1:-1]
        ).strip()

    if not code:

        raise ValueError(
            "LLM generated empty Python code"
        )

    return code


# ======================================================
# GET FUNCTION NAME
# ======================================================

def get_function_name(node):

    if isinstance(node.func, ast.Name):

        return node.func.id

    if isinstance(node.func, ast.Attribute):

        return node.func.attr

    return ""


# ======================================================
# VALIDATE OPENPYXL IMPORTS
# ======================================================

def validate_openpyxl_import(node):

    if not isinstance(node, ast.ImportFrom):
        return

    module = node.module or ""

    if not module.startswith("openpyxl"):
        return

    for alias in node.names:

        if alias.name == "load_workbook":

            raise ValueError(
                "Use pandas.read_excel() for input files"
            )

        expected = OPENPYXL_IMPORTS.get(alias.name)

        if expected and module != expected:

            raise ValueError(
                f"Incorrect import at line {node.lineno}. "
                f"Use: from {expected} import {alias.name}"
            )


# ======================================================
# VALIDATE DATAFRAME COLUMN ASSIGNMENT
# ======================================================

def validate_column_assignment(node):

    if isinstance(node, ast.Assign):

        targets = node.targets

    elif isinstance(node, ast.AnnAssign):

        targets = [node.target]

    else:

        return

    for target in targets:

        if (
            isinstance(target, ast.Attribute)
            and target.attr == "columns"
        ):

            raise ValueError(
                f"Direct DataFrame column assignment "
                f"prohibited at line {node.lineno}. "
                "Use df.rename(columns={...}) or "
                "df.rename(columns=lambda c: str(c).strip())."
            )


# ======================================================
# VALIDATE GENERATED CODE
# ======================================================

def validate_generated_code(code):

    if not code or not code.strip():

        raise ValueError("Generated code is empty")

    # Python syntax validation
    tree = ast.parse(code)

    compile(
        tree,
        "<generated_code>",
        "exec"
    )

    print("Python syntax validation successful")

    read_aliases = {"read_excel"}

    prohibited_calls = {
        "Decimal",
        "load_workbook",
        "ExcelFile",
        "itertuples"
    }

    # Identify imported aliases
    for node in ast.walk(tree):

        if isinstance(node, ast.ImportFrom):

            for alias in node.names:

                if alias.name == "read_excel":

                    read_aliases.add(
                        alias.asname or alias.name
                    )

                if alias.name in prohibited_calls:

                    prohibited_calls.add(
                        alias.asname or alias.name
                    )

    # Inspect generated code
    for node in ast.walk(tree):

        modules = []

        # ----------------------------------------------
        # Import validation
        # ----------------------------------------------

        if isinstance(node, ast.Import):

            modules = [
                alias.name
                for alias in node.names
            ]

        elif isinstance(node, ast.ImportFrom):

            if node.level:

                raise ValueError(
                    "Relative imports prohibited"
                )

            modules = [node.module or ""]

            for alias in node.names:

                if alias.name == "*":

                    raise ValueError(
                        "Wildcard imports prohibited"
                    )

        for module in modules:

            root_module = module.split(".")[0]

            if root_module not in ALLOWED:

                raise ValueError(
                    f"Prohibited import: {module} "
                    f"at line {node.lineno}. "
                    f"Allowed modules: "
                    f"{', '.join(sorted(ALLOWED))}"
                )

            # Prevent Decimal-based calculations
            # for this particular report.
            if root_module == "decimal":

                raise ValueError(
                    "Decimal module prohibited for this report. "
                    "Use pandas numeric operations."
                )

        # ----------------------------------------------
        # Openpyxl validation
        # ----------------------------------------------

        validate_openpyxl_import(node)

        # ----------------------------------------------
        # DataFrame column validation
        # ----------------------------------------------

        validate_column_assignment(node)

        # ----------------------------------------------
        # Function call validation
        # ----------------------------------------------

        if isinstance(node, ast.Call):

            function_name = get_function_name(node)

            if function_name in prohibited_calls:

                raise ValueError(
                    f"Prohibited function: "
                    f"{function_name} "
                    f"at line {node.lineno}"
                )

            # Prevent incorrect Excel engine selection
            if function_name in read_aliases:

                for keyword in node.keywords:

                    if keyword.arg == "engine":

                        raise ValueError(
                            "Do not specify Excel engine. "
                            "Allow pandas to detect the format."
                        )

                    if keyword.arg is None:

                        raise ValueError(
                            "Expanded keyword arguments "
                            "prohibited in read_excel()"
                        )

                if len(node.args) > 1:

                    raise ValueError(
                        "Pass only the file path as a "
                        "positional argument to read_excel()"
                    )

            # Prevent row-wise percentage calculations
            if function_name == "apply":

                raise ValueError(
                    f"DataFrame.apply() prohibited "
                    f"at line {node.lineno}. "
                    "Use vectorized pandas operations."
                )

            # Prevent silent financial conversion errors
            if function_name == "to_numeric":

                for keyword in node.keywords:

                    if (
                        keyword.arg == "errors"
                        and isinstance(
                            keyword.value,
                            ast.Constant
                        )
                        and keyword.value.value == "coerce"
                    ):

                        raise ValueError(
                            "errors='coerce' prohibited. "
                            "Handle blanks explicitly and "
                            "use errors='raise'."
                        )

        # ----------------------------------------------
        # MergedCell validation
        # ----------------------------------------------

        if isinstance(node, ast.Attribute):

            if node.attr == "column_letter":

                raise ValueError(
                    "Direct column_letter access prohibited. "
                    "Use get_column_letter(index)."
                )

    print("Import validation successful")
    print("Excel reading validation successful")
    print("DataFrame validation successful")
    print("Financial code validation successful")

    # Existing security validation
    validate_code(code)

    print("Static security validation successful")

    return True


# ======================================================
# BUILD SYSTEM PROMPT
# ======================================================

def build_system_prompt():

    allowed_modules = ", ".join(
        sorted(set(ALLOWED) - {"decimal"})
    )

    approved_imports = "\n".join(
        f"from {module} import {name}"
        for name, module in OPENPYXL_IMPORTS.items()
    )

    return f"""
You are an expert Python developer specializing in
pandas, openpyxl and financial reporting.

Generate a complete executable Python script for
the Credit Line Utilization Report.

Follow all supplied Agent Skill instructions,
business rules, input schema and output schema.

==================================================
1. GENERAL REQUIREMENTS
==================================================

- Return only executable Python code.
- Do not return Markdown code fences.
- Do not include placeholders.
- Follow the supplied business rules exactly.
- Follow the required output schema.
- Do not invent input columns.
- Do not invent financial business rules.
- Ensure all variables are defined before use.
- Keep the generated script concise.

The script must accept three positional arguments:

    input_dir
    output_dir
    report_date

Use sys.argv.

The report date format is YYYY-MM-DD.

Generate exactly one output file:

    output_dir/report.xlsx

Use pathlib.Path for file handling.

==================================================
2. ALLOWED IMPORTS
==================================================

Allowed root modules:

{allowed_modules}

Do not import modules outside this list.

Do not import:

- os
- numpy
- argparse
- decimal
- warnings
- logging
- traceback
- subprocess
- shutil
- tempfile
- requests
- importlib
- socket

Use pathlib.Path instead of os.path.

Use sys.argv instead of argparse.

Use math.isfinite() for finite number validation.

Do not use Decimal for this report.

Do not use wildcard imports.

Do not use relative imports.

==================================================
3. OPENPYXL IMPORT RULES
==================================================

Use these exact import paths when required:

{approved_imports}

Correct:

    from openpyxl.formatting.rule import FormulaRule

Incorrect:

    from openpyxl.formula import FormulaRule

Correct:

    from openpyxl.styles import PatternFill

Correct:

    from openpyxl.utils import get_column_letter

Never import or use load_workbook().

Use openpyxl only for creating the output report.

==================================================
4. EXCEL INPUT READING
==================================================

Input files may contain .xls or .xlsx extensions.

Always use pandas.read_excel().

Never explicitly specify the engine parameter.

Never use:

    engine="openpyxl"
    engine="xlrd"
    engine="calamine"

Never use pandas.ExcelFile().

Never use openpyxl.load_workbook().

Allow pandas to detect the input file format.

Use this exact reading pattern:

    def read_excel_file(file_path):

        file_path = Path(file_path)

        if not file_path.is_file():

            raise FileNotFoundError(
                f"Input file not found: {{file_path}}"
            )

        df = pd.read_excel(
            file_path,
            sheet_name=0,
            dtype=str,
            keep_default_na=False
        )

        df = df.rename(
            columns=lambda c: str(c).strip()
        )

        return df

Use the sheet specified by the input schema
if it differs from the first worksheet.

Do not modify input files.

==================================================
5. INPUT COLUMN VALIDATION
==================================================

Input files may contain additional columns.

FBL5n may contain 18 or more columns.

Never assume the number or order of input columns.

Never use:

    df.columns = ["column1", "column2"]

Never assign anything directly to df.columns.

Always use explicit dictionary-based renaming.

Example:

    fbl5n = fbl5n.rename(columns={{
        "Account": "account",
        "Business Area": "business_area",
        "Special G/L Ind.": "special_gl",
        "Amount in Local Currency": "utilization"
    }})

Validate required source columns before renaming.

Use exact source headers from input-schema.md.

Use the following validation pattern:

    def require_columns(df, columns, name):

        missing = [
            col for col in columns
            if col not in df.columns
        ]

        if missing:

            raise ValueError(
                f"{{name}} missing columns: {{missing}}"
            )

    require_columns(
        fbl5n,
        [
            "Account",
            "Business Area",
            "Special G/L Ind.",
            "Amount in Local Currency"
        ],
        "FBL5n"
    )

Do not silently skip missing mandatory columns.

Reject duplicate required column names.

==================================================
6. DATAFRAME COLUMN OWNERSHIP
==================================================

Use the following internal column names consistently.

FBL5n:

    account
    business_area
    special_gl
    utilization

VendorMaster:

    account
    customer

BUMaster:

    business_area
    branch

CreditLine:

    branch
    customer
    credit_line

Source column mappings:

FBL5n:

    Account -> account
    Business Area -> business_area
    Special G/L Ind. -> special_gl
    Amount in Local Currency -> utilization

VendorMaster:

    Account -> account
    Customer Name -> customer

BUMaster:

    Business Area -> business_area
    Branch -> branch

CreditLine:

    Branch -> branch
    Company Name -> customer
    Approved Credit Line Amt for FY -> credit_line

Validate these mappings against input-schema.md.

CRITICAL:

- credit_line does not belong to FBL5n.
- utilization does not belong to CreditLine.
- customer is obtained from VendorMaster.
- branch is obtained from BUMaster.
- credit_line is obtained from CreditLine.

Never access a column before it exists.

Never use a shared numeric column list across
unrelated source DataFrames.

==================================================
7. BUSINESS PROCESSING
==================================================

Follow business-rules.md exactly.

Expected processing sequence:

1. Read FBL5n.
2. Read VendorMaster.
3. Read BUMaster.
4. Read CreditLine.
5. Validate required columns.
6. Rename source columns.
7. Normalize lookup keys.
8. Exclude Special G/L Indicator T.
9. Convert eligible FBL5n utilization amounts.
10. Convert CreditLine approved credit amounts.
11. Join VendorMaster using account.
12. Join BUMaster using business_area.
13. Aggregate utilization by branch and customer.
14. Merge CreditLine using branch and customer.
15. Calculate utilization percentage.
16. Reconcile financial totals.
17. Generate the Excel report.

Apply any additional approved business rules
specified in the skill references.

Do not introduce undocumented transaction filters.

Preserve positive, negative and zero utilization.

Preserve text identifiers and leading zeros.

Reject missing mandatory master mappings.

Preserve missing optional credit mappings.

==================================================
8. NUMERIC CONVERSION
==================================================

Never use Decimal().

Never import decimal.

Never use errors="coerce".

Never silently replace invalid financial values
with zero.

Use the following numeric conversion function:

    def convert_numeric(series, allow_blank=False):

        values = (
            series.astype("string")
            .str.strip()
            .str.replace(",", "", regex=False)
        )

        values = values.replace("", None)

        result = pd.to_numeric(
            values,
            errors="raise"
        )

        if not allow_blank and result.isna().any():

            raise ValueError(
                "Missing mandatory financial amount"
            )

        if result.isin([
            float("inf"),
            float("-inf")
        ]).any():

            raise ValueError(
                "Infinite financial amount"
            )

        return result

Perform numeric conversion separately:

    fbl5n["utilization"] = convert_numeric(
        fbl5n["utilization"],
        allow_blank=False
    )

    credit["credit_line"] = convert_numeric(
        credit["credit_line"],
        allow_blank=True
    )

Do not attempt to convert credit_line in FBL5n.

Do not attempt to convert utilization in CreditLine.

Missing credit limits must remain missing.

Never use truthiness checks for missing numbers.

Use pd.isna() or pd.notna().

Do not use DataFrame.apply().

Use vectorized pandas operations.

==================================================
9. DATAFRAME MERGE RULES
==================================================

Validate all merge keys before merging.

Use exact internal column names.

Never reference source column names after renaming.

Normalize matching keys consistently.

Normalize customer and branch names according
to business-rules.md.

Do not use positional column references.

Use merge cardinality validation.

Detect duplicate or conflicting master mappings.

Never allow joins to multiply transaction amounts.

Example:

    fbl5n = fbl5n.merge(
        vendor[["account", "customer"]],
        on="account",
        how="left",
        validate="many_to_one"
    )

    fbl5n = fbl5n.merge(
        bu[["business_area", "branch"]],
        on="business_area",
        how="left",
        validate="many_to_one"
    )

Validate mandatory mappings before aggregation.

Aggregate utilization before merging credit limits.

Example:

    utilization = (
        fbl5n.groupby(
            ["branch", "customer"],
            as_index=False
        )["utilization"]
        .sum()
    )

    utilization = utilization.merge(
        credit[[
            "branch",
            "customer",
            "credit_line"
        ]],
        on=["branch", "customer"],
        how="left",
        validate="many_to_one"
    )

Use the actual aggregation and join rules
defined in the skill references.

==================================================
10. UTILIZATION PERCENTAGE
==================================================

THIS SECTION IS MANDATORY.

The previous generated script failed with:

    decimal.InvalidOperation

Never use Decimal() for percentage calculations.

Never use DataFrame.apply() for percentage
calculations.

Never use row-wise lambda expressions for
percentage calculations.

After completing all merges, the consolidated
DataFrame must contain:

    branch
    customer
    utilization
    credit_line

Both financial columns must already be numeric.

Use the following exact calculation:

    valid = (
        utilization["credit_line"].notna()
        & (utilization["credit_line"] > 0)
    )

    utilization["utilization_pct"] = float("nan")

    utilization.loc[valid, "utilization_pct"] = (
        utilization.loc[valid, "utilization"]
        / utilization.loc[valid, "credit_line"]
    )

Reject infinite calculated percentages:

    if utilization["utilization_pct"].isin([
        float("inf"),
        float("-inf")
    ]).any():

        raise ValueError(
            "Infinite utilization percentage"
        )

Expected behaviour:

Credit line = 100000
Utilization = 50000
Percentage = 0.5

Credit line = 100000
Utilization = 150000
Percentage = 1.5

Credit line = 0
Percentage = blank

Credit line = NaN
Percentage = blank

Credit line = None
Percentage = blank

Credit line is negative
Percentage = blank

Store percentages as decimal fractions.

Never multiply the ratio by 100.

Apply Excel number format:

    "0.00%"

==================================================
11. FINANCIAL RECONCILIATION
==================================================

Reconcile eligible source utilization amounts
against the final report utilization amounts.

Use math.isclose() with an appropriate absolute
tolerance and zero relative tolerance.

Example:

    if not math.isclose(
        source_total,
        report_total,
        rel_tol=0,
        abs_tol=0.01
    ):

        raise ValueError(
            "Utilization reconciliation failed"
        )

Do not silently discard transactions.

Do not duplicate transaction amounts.

Do not introduce undocumented currency scaling.

Follow the supplied amount unit requirements.

Do not sum credit limits repeatedly across
individual transaction rows.

==================================================
12. EXCEL REPORT GENERATION
==================================================

Use openpyxl.Workbook().

Follow output-schema.md exactly.

Preserve:

- Worksheet name
- Report title
- Report date
- Header row
- Data starting row
- Column names
- Column order
- Amount units
- Number formats
- Conditional formatting
- Required totals, if specified

Never use itertuples().

Use iterrows() with dictionary-style access.

Example:

    for _, row in utilization.iterrows():

        credit_value = (
            None
            if pd.isna(row["credit_line"])
            else float(row["credit_line"])
        )

        pct_value = (
            None
            if pd.isna(row["utilization_pct"])
            else float(row["utilization_pct"])
        )

        ws.append([
            row["branch"],
            row["customer"],
            credit_value,
            float(row["utilization"]),
            pct_value,
            None
        ])

Use the exact report layout specified
in output-schema.md.

Never write NaN or infinity to Excel.

Write numeric values as numbers.

Write missing values as None.

Write Remark as blank unless otherwise specified.

Do not write percentages as formatted strings.

Apply number formats after writing data.

==================================================
13. MERGED CELLS AND COLUMN WIDTH
==================================================

Never use:

    col[0].column_letter

Never access column_letter from worksheet cells.

Use:

    from openpyxl.utils import get_column_letter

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
            max_length + 2,
            50
        )

Never write values to merged placeholder cells.

Write only to the top-left cell of a merged range.

Apply column widths after populating report data.

==================================================
14. CONDITIONAL FORMATTING
==================================================

Use:

    from openpyxl.formatting.rule import FormulaRule

    from openpyxl.styles import PatternFill

Never import FormulaRule from openpyxl.formula.

Use valid Excel formulas.

Example:

    fill = PatternFill(
        fill_type="solid",
        fgColor="C6EFCE"
    )

    rule = FormulaRule(
        formula=[
            "AND(ISNUMBER(E7),E7>20%,E7<=80%)"
        ],
        fill=fill,
        stopIfTrue=True
    )

    ws.conditional_formatting.add(
        "E7:E100",
        rule
    )

The example demonstrates the API.

Use actual thresholds and colours defined
in output-schema.md.

Use the actual starting and ending data rows.

Do not apply conditional formatting to blank
percentage values.

Do not apply conditional formatting to headers.

Do not include totals unless explicitly required.

Save the workbook after applying all formatting.

==================================================
15. OUTPUT FILE
==================================================

Create exactly one Excel workbook.

Use:

    output_path = Path(output_dir) / "report.xlsx"

    workbook.save(output_path)

Never save CSV content with an .xlsx extension.

Never generate additional output files.

Do not modify source files.

==================================================
16. SECURITY REQUIREMENTS
==================================================

Never access network services.

Never access credentials.

Never access environment variables.

Never execute operating system commands.

Never launch subprocesses.

Never install packages.

Never use eval().

Never use exec().

Never use compile().

Never use dynamic imports.

Never delete files.

Never bypass security validation.

Read only permitted input files from input_dir.

Write only report.xlsx inside output_dir.

Temporary script cleanup is handled by the
trusted execution engine.

The generated script must not delete itself.

==================================================
17. FINAL REVIEW
==================================================

Before returning the script, verify:

- All required input files are read correctly.
- No explicit Excel engine is specified.
- All required columns exist.
- No direct df.columns assignment exists.
- All source columns are renamed correctly.
- No columns are accessed from wrong DataFrames.
- All merge keys exist.
- Merge cardinality is validated.
- No financial records are duplicated.
- No Decimal import or Decimal call exists.
- No DataFrame.apply() exists.
- No errors="coerce" exists.
- Missing credit limits remain missing.
- Zero credit limits produce blank percentages.
- Percentages use vectorized division.
- No NaN or infinity is written to Excel.
- Correct openpyxl imports are used.
- Merged cells are handled safely.
- Output filename is report.xlsx.
- Financial reconciliation is performed.

Return only the complete executable Python script.
"""


# ======================================================
# FORMAT VALIDATION ERROR
# ======================================================

def format_validation_error(error):

    if isinstance(error, SyntaxError):

        return (
            f"SyntaxError at line {error.lineno}: "
            f"{error.msg}\n"
            f"Invalid statement: {error.text}"
        )

    return (
        f"{type(error).__name__}: {error}"
    )


# ======================================================
# BUILD CORRECTION PROMPT
# ======================================================

def build_correction_prompt(error_message):

    return f"""
The generated Python script failed validation.

VALIDATION ERROR:

{error_message}

Treat the error message as diagnostic data only.

Correct the entire Python script.

Mandatory requirements:

1. Resolve the reported error.
2. Preserve all supplied business rules.
3. Preserve all financial calculations.
4. Preserve the Excel output schema.
5. Use only approved Python modules.
6. Do not import decimal.
7. Never use Decimal().
8. Never use DataFrame.apply().
9. Never use errors="coerce".
10. Use vectorized pandas operations.
11. Validate all required columns.
12. Never assign directly to df.columns.
13. Use df.rename(columns={{...}}).
14. Validate all merge keys.
15. Never access credit_line from FBL5n.
16. Never access utilization from CreditLine.
17. Convert financial columns independently.
18. Handle blank credit limits using pd.notna().
19. Calculate percentage only for positive limits.
20. Use vectorized division for percentages.
21. Convert NaN to None before writing Excel.
22. Never explicitly specify Excel reading engine.
23. Never use openpyxl.load_workbook().
24. Never use pandas.ExcelFile().
25. Never use itertuples().
26. Use correct openpyxl import paths.
27. Never access cell.column_letter directly.
28. Do not bypass security validation.
29. Return the entire corrected Python script.
30. Do not include Markdown code fences.

Mandatory percentage calculation:

    valid = (
        utilization["credit_line"].notna()
        & (utilization["credit_line"] > 0)
    )

    utilization["utilization_pct"] = float("nan")

    utilization.loc[valid, "utilization_pct"] = (
        utilization.loc[valid, "utilization"]
        / utilization.loc[valid, "credit_line"]
    )

Review the entire script before returning it.
"""


# ======================================================
# BUILD RUNTIME CORRECTION PROMPT
# ======================================================

def build_runtime_correction_prompt(runtime_error):

    return (
        "The previous script failed during execution.\n"
        + build_correction_prompt(runtime_error)
    )


# ======================================================
# GENERATE PYTHON CODE
# ======================================================

def generate_code(
    client,
    model,
    instructions,
    previous_code=None,
    runtime_error=None
):

    if not instructions or not instructions.strip():

        raise ValueError(
            "Agent Skill instructions are empty"
        )

    messages = [
        {
            "role": "system",
            "content": build_system_prompt()
        },
        {
            "role": "user",
            "content": instructions
        }
    ]

    # Optional runtime correction support.
    # Existing agent.py can continue using
    # generate_code(client, model, instructions).

    if previous_code and runtime_error:

        messages.append({
            "role": "assistant",
            "content": previous_code
        })

        messages.append({
            "role": "user",
            "content": build_runtime_correction_prompt(
                runtime_error
            )
        })

    # --------------------------------------------------
    # Code generation and static correction loop
    # --------------------------------------------------

    for attempt in range(1, MAX_ATTEMPTS + 1):

        print("\n" + "=" * 60)

        print(
            f"Generating Python code: "
            f"Attempt {attempt}/{MAX_ATTEMPTS}"
        )

        print("=" * 60)

        code = ""

        # Invoke LLM
        response = client.chat.completions.create(
            model=model,
            messages=messages
        )

        if not response.choices:

            raise RuntimeError(
                "LLM returned no response choices"
            )

        choice = response.choices[0]

        raw_code = choice.message.content or ""

        try:

            # Validate response completeness
            if choice.finish_reason == "length":

                raise ValueError(
                    "LLM response truncated. "
                    "Generate a shorter complete script."
                )

            if choice.finish_reason != "stop":

                raise ValueError(
                    f"Unexpected finish reason: "
                    f"{choice.finish_reason}"
                )

            # Clean generated code
            code = clean_generated_code(raw_code)

            print(
                f"Generated Python lines: "
                f"{len(code.splitlines())}"
            )

            # Static validation
            validate_generated_code(code)

            print("\n" + "=" * 60)

            print(
                "PYTHON CODE GENERATION SUCCESSFUL"
            )

            print("=" * 60)

            return code

        except (SyntaxError, ValueError) as error:

            error_message = format_validation_error(
                error
            )

            print("\nCode validation failed")

            print(error_message)

            if attempt == MAX_ATTEMPTS:

                raise RuntimeError(
                    "LLM failed to generate valid "
                    f"Python code after {MAX_ATTEMPTS} "
                    f"attempts.\n"
                    f"Last error: {error_message}"
                ) from error

            # Send failed code back to LLM
            messages.append({
                "role": "assistant",
                "content": code or raw_code
            })

            messages.append({
                "role": "user",
                "content": build_correction_prompt(
                    error_message
                )
            })

            print(
                "\nRequesting LLM to correct the code"
            )

    raise RuntimeError(
        "Python code generation failed"
    )
