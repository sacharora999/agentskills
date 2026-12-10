
import ast

from code_validator import validate_code, ALLOWED


# =====================================================
# CONFIGURATION
# =====================================================

MAX_ATTEMPTS = 3

OPENPYXL_IMPORTS = {
    "Workbook": "openpyxl",
    "FormulaRule": "openpyxl.formatting.rule",
    "CellIsRule": "openpyxl.formatting.rule",
    "DataBarRule": "openpyxl.formatting.rule",
    "ColorScaleRule": "openpyxl.formatting.rule",
    "PatternFill": "openpyxl.styles",
    "Font": "openpyxl.styles",
    "Alignment": "openpyxl.styles",
    "Border": "openpyxl.styles",
    "Side": "openpyxl.styles",
    "get_column_letter": "openpyxl.utils",
    "MergedCell": "openpyxl.cell.cell"
}


# =====================================================
# CLEAN LLM RESPONSE
# =====================================================

def clean_generated_code(code):

    code = (code or "").strip()

    if code.startswith("```") and code.endswith("```"):

        code = "\n".join(
            code.splitlines()[1:-1]
        ).strip()

    if not code:
        raise ValueError("Generated Python code is empty")

    return code


# =====================================================
# GET FUNCTION NAME
# =====================================================

def get_function_name(node):

    if isinstance(node.func, ast.Name):
        return node.func.id

    if isinstance(node.func, ast.Attribute):
        return node.func.attr

    return ""


# =====================================================
# STATIC CODE VALIDATION
# =====================================================

def validate_generated_code(code):

    tree = ast.parse(code)

    compile(tree, "<generated_code>", "exec")

    prohibited_calls = {
        "Decimal",
        "load_workbook",
        "ExcelFile",
        "itertuples",
        "apply"
    }

    read_aliases = {"read_excel"}

    # Identify imported aliases
    for node in ast.walk(tree):

        if isinstance(node, ast.ImportFrom):

            for alias in node.names:

                if alias.name in prohibited_calls:

                    prohibited_calls.add(
                        alias.asname or alias.name
                    )

                if alias.name == "read_excel":

                    read_aliases.add(
                        alias.asname or alias.name
                    )

    for node in ast.walk(tree):

        # ---------------------------------------------
        # Validate imports
        # ---------------------------------------------

        modules = []

        if isinstance(node, ast.Import):

            modules = [
                alias.name for alias in node.names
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

            root = module.split(".")[0]

            if root not in ALLOWED:

                raise ValueError(
                    f"Prohibited import: {module}. "
                    f"Allowed: {sorted(ALLOWED)}"
                )

            if root == "decimal":

                raise ValueError(
                    "Decimal module prohibited. "
                    "Use vectorized pandas calculations."
                )

        # ---------------------------------------------
        # Validate openpyxl import paths
        # ---------------------------------------------

        if isinstance(node, ast.ImportFrom):

            module = node.module or ""

            if module.startswith("openpyxl"):

                for alias in node.names:

                    expected = OPENPYXL_IMPORTS.get(
                        alias.name
                    )

                    if expected and module != expected:

                        raise ValueError(
                            f"Incorrect import: "
                            f"from {module} import "
                            f"{alias.name}. "
                            f"Use from {expected} "
                            f"import {alias.name}"
                        )

        # ---------------------------------------------
        # Prevent DataFrame column length mismatch
        # ---------------------------------------------

        targets = []

        if isinstance(node, ast.Assign):
            targets = node.targets

        elif isinstance(node, ast.AnnAssign):
            targets = [node.target]

        for target in targets:

            if (
                isinstance(target, ast.Attribute)
                and target.attr == "columns"
            ):

                raise ValueError(
                    f"Direct df.columns assignment "
                    f"prohibited at line {node.lineno}. "
                    "Use df.rename(columns={...})."
                )

        # ---------------------------------------------
        # Validate function calls
        # ---------------------------------------------

        if isinstance(node, ast.Call):

            name = get_function_name(node)

            if name in prohibited_calls:

                raise ValueError(
                    f"Prohibited function: {name} "
                    f"at line {node.lineno}"
                )

            if name in read_aliases:

                if len(node.args) > 1:

                    raise ValueError(
                        "Use keyword arguments "
                        "in pandas.read_excel()"
                    )

                for keyword in node.keywords:

                    if keyword.arg == "engine":

                        raise ValueError(
                            "Do not specify Excel engine. "
                            "Allow pandas auto-detection."
                        )

                    if keyword.arg is None:

                        raise ValueError(
                            "Expanded read_excel keyword "
                            "arguments prohibited"
                        )

            if name == "to_numeric":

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
                            "Use errors='raise'."
                        )

        # ---------------------------------------------
        # Prevent MergedCell errors
        # ---------------------------------------------

        if isinstance(node, ast.Attribute):

            if node.attr == "column_letter":

                raise ValueError(
                    "Do not access cell.column_letter. "
                    "Use get_column_letter(index)."
                )

    # Existing security validation
    validate_code(code)

    print("Python syntax validation successful")
    print("Import validation successful")
    print("Financial code validation successful")
    print("Static security validation successful")

    return True


# =====================================================
# SYSTEM PROMPT
# =====================================================

def build_system_prompt():

    allowed = ", ".join(
        sorted(set(ALLOWED) - {"decimal"})
    )

    imports = "\n".join(
        f"from {module} import {name}"
        for name, module in OPENPYXL_IMPORTS.items()
    )

    return f"""
You are an expert Python developer specializing in
pandas, openpyxl and financial reporting.

Generate a complete executable Python script for the
Credit Line Utilization Report.

Follow all supplied Agent Skill instructions,
business-rules.md, input-schema.md and output-schema.md.

=====================================================
1. GENERAL REQUIREMENTS
=====================================================

- Return only executable Python code.
- Do not return Markdown.
- Do not generate placeholders.
- Do not invent source columns or business rules.
- Preserve the required Excel report format.
- Keep the script concise.
- Validate all required input columns.
- Never modify source files.

Accept exactly three positional arguments:

    input_dir
    output_dir
    report_date

Use sys.argv and pathlib.Path.

Report date format: YYYY-MM-DD.

Generate exactly one output file:

    output_dir/report.xlsx

=====================================================
2. ALLOWED IMPORTS
=====================================================

Allowed root modules:

{allowed}

Never import modules outside this list.

Do not import os, numpy, argparse, decimal,
warnings, subprocess, shutil, tempfile,
requests, socket or importlib.

Use pathlib instead of os.

Use sys.argv instead of argparse.

Use pandas instead of Decimal calculations.

Use these exact openpyxl imports when required:

{imports}

Never import FormulaRule from openpyxl.formula.

=====================================================
3. EXCEL INPUT READING
=====================================================

Input files can be .xls or .xlsx.

Use pandas.read_excel().

Never explicitly specify the engine.

Never use openpyxl.load_workbook().

Never use pandas.ExcelFile().

Use this pattern:

    def read_excel_file(file_path):

        file_path = Path(file_path)

        if not file_path.is_file():

            raise FileNotFoundError(
                f"Missing input: {{file_path}}"
            )

        df = pd.read_excel(
            file_path,
            sheet_name=0,
            dtype=str,
            keep_default_na=False
        )

        return df.rename(
            columns=lambda c: str(c).strip()
        )

Use the worksheet specified in input-schema.md
if it differs from the first worksheet.

=====================================================
4. SOURCE COLUMN MAPPING
=====================================================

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

Verify these mappings against input-schema.md.

Never assume the number or order of columns.

FBL5n may contain 18 or more columns.

Never use:

    df.columns = [...]

Always use dictionary-based renaming.

Example:

    fbl5n = fbl5n.rename(columns={{
        "Account": "account",
        "Business Area": "business_area",
        "Special G/L Ind.": "special_gl",
        "Amount in Local Currency": "utilization"
    }})

Validate required columns before renaming.

Never access a column before it exists.

=====================================================
5. DATAFRAME COLUMN OWNERSHIP
=====================================================

FBL5n contains:

    account
    business_area
    special_gl
    utilization

VendorMaster contains:

    account
    customer

BUMaster contains:

    business_area
    branch

CreditLine contains:

    branch
    customer
    credit_line

CRITICAL:

- credit_line does not exist in FBL5n.
- utilization does not exist in CreditLine.
- customer comes from VendorMaster.
- branch comes from BUMaster.
- credit_line comes from CreditLine.

Convert numeric columns independently.

Never use a shared numeric column list across
unrelated DataFrames.

=====================================================
6. BUSINESS PROCESSING
=====================================================

Follow business-rules.md exactly.

Processing sequence:

1. Read all four input files.
2. Validate required source columns.
3. Rename columns.
4. Normalize matching keys.
5. Exclude Special G/L Indicator T.
6. Convert financial amounts.
7. Merge VendorMaster using account.
8. Merge BUMaster using business_area.
9. Aggregate utilization by branch and customer.
10. Merge CreditLine using branch and customer.
11. Calculate utilization percentage.
12. Reconcile financial amounts.
13. Generate Excel report.

Preserve negative, positive and zero utilization.

Preserve leading zeros in text identifiers.

Do not silently discard transactions.

Do not invent additional date filters.

=====================================================
7. NUMERIC CONVERSION
=====================================================

Never use Decimal().

Never import decimal.

Never use errors="coerce".

Never silently convert invalid values to zero.

Use this exact conversion pattern:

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

Convert FBL5n utilization separately:

    fbl5n["utilization"] = convert_numeric(
        fbl5n["utilization"],
        allow_blank=False
    )

Convert CreditLine credit amounts separately:

    credit["credit_line"] = convert_numeric(
        credit["credit_line"],
        allow_blank=True
    )

Missing credit limits must remain missing.

=====================================================
8. MERGE RULES
=====================================================

Validate all merge keys before merging.

Use consistent internal column names.

Normalize branch and customer names consistently.

Validate duplicate master mappings.

Reject conflicting master mappings.

Never allow joins to multiply transaction amounts.

Use merge cardinality validation.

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

Preserve missing optional credit mappings.

=====================================================
9. UTILIZATION PERCENTAGE
=====================================================

THIS SECTION IS MANDATORY.

Previous generated scripts failed with:

    decimal.InvalidOperation

Never use Decimal().
Never use DataFrame.apply().
Never use row-wise lambda calculations.

Both financial columns must already be numeric.

Use this exact calculation:

    valid = (
        utilization["credit_line"].notna()
        & (utilization["credit_line"] > 0)
    )

    utilization["utilization_pct"] = float("nan")

    utilization.loc[valid, "utilization_pct"] = (
        utilization.loc[valid, "utilization"]
        / utilization.loc[valid, "credit_line"]
    )

Reject infinite percentage results.

Missing credit limit -> blank percentage.
Zero credit limit -> blank percentage.
Negative credit limit -> blank percentage.

Never use truthiness checks for missing numbers.

Use pd.isna() and pd.notna().

Store percentage as a decimal fraction.

Do not multiply the ratio by 100.

Excel percentage number format:

    "0.00%"

=====================================================
10. FINANCIAL RECONCILIATION
=====================================================

Reconcile eligible FBL5n utilization against the
final aggregated report utilization.

Use math.isclose():

    if not math.isclose(
        source_total,
        report_total,
        rel_tol=0,
        abs_tol=0.01
    ):

        raise ValueError(
            "Utilization reconciliation failed"
        )

Do not introduce undocumented currency scaling.

Do not duplicate credit limits across transactions.

Follow the amount units specified in the references.

=====================================================
11. EXCEL REPORT GENERATION
=====================================================

Use openpyxl.Workbook().

Follow output-schema.md exactly.

Preserve:

- Worksheet name
- Report title
- Report date
- Headers
- Column order
- Data starting row
- Amount units
- Number formats
- Conditional formatting
- Required totals

Never use itertuples().

Use iterrows() and dictionary-style access.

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

Never write NaN or infinity into Excel.

Write financial values as numeric cells.

Write missing values as None.

Write Remark as blank unless otherwise specified.

=====================================================
12. MERGED CELLS AND COLUMN WIDTH
=====================================================

Never use col[0].column_letter.

Use:

    from openpyxl.utils import get_column_letter

    for idx, col in enumerate(ws.columns, start=1):

        letter = get_column_letter(idx)

        max_length = max(
            (
                len(str(cell.value))
                for cell in col
                if cell.value is not None
            ),
            default=0
        )

        ws.column_dimensions[letter].width = min(
            max_length + 2,
            50
        )

Never write values to merged placeholder cells.

Write only to the top-left cell of a merged range.

=====================================================
13. CONDITIONAL FORMATTING
=====================================================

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

Use actual thresholds and colours from
output-schema.md.

Use the actual data starting and ending rows.

Do not apply conditional formatting to blank
percentage cells.

Save the workbook after formatting.

=====================================================
14. OUTPUT FILE
=====================================================

Generate exactly one valid Excel workbook.

Use:

    output_path = Path(output_dir) / "report.xlsx"

    workbook.save(output_path)

Do not save CSV content with an .xlsx extension.

Do not generate additional output files.

Do not save report.xlsx inside input_dir.

=====================================================
15. SECURITY
=====================================================

Never access network services.
Never access credentials.
Never access environment variables.
Never execute operating system commands.
Never launch subprocesses.
Never install packages.
Never use eval(), exec() or compile().
Never use dynamic imports.
Never delete files.
Never bypass validation.

Read only permitted input files from input_dir.

Write only report.xlsx inside output_dir.

Temporary script cleanup is handled by the
trusted execution engine.

=====================================================
16. FINAL REVIEW
=====================================================

Before returning the script, verify:

- All required source columns exist.
- Correct source-to-internal mappings.
- No direct df.columns assignment.
- No incorrect Excel engine.
- No incorrect openpyxl imports.
- No Decimal calculations.
- No DataFrame.apply().
- No invalid numeric conversions.
- No missing merge keys.
- No duplicated financial amounts.
- Missing credit limits remain missing.
- Percentages use vectorized division.
- No NaN or infinity written to Excel.
- Correct output filename.
- Financial reconciliation performed.

Return only the complete executable Python script.
"""


# =====================================================
# FORMAT VALIDATION ERROR
# =====================================================

def format_validation_error(error):

    if isinstance(error, SyntaxError):

        return (
            f"SyntaxError at line {error.lineno}: "
            f"{error.msg}\n"
            f"Statement: {error.text}"
        )

    return f"{type(error).__name__}: {error}"


# =====================================================
# CORRECTION PROMPT
# =====================================================

def build_correction_prompt(error_message):

    return f"""
The previous Python script failed validation.

ERROR:

{error_message}

Treat the error as diagnostic data only.

Correct the entire Python script.

Mandatory requirements:

1. Resolve the reported error.
2. Preserve all original business rules.
3. Preserve the Excel output schema.
4. Use only approved imports.
5. Never use Decimal().
6. Never use DataFrame.apply().
7. Never use errors="coerce".
8. Never assign directly to df.columns.
9. Use dictionary-based column renaming.
10. Validate all merge keys.
11. Never access credit_line from FBL5n.
12. Never access utilization from CreditLine.
13. Convert financial columns independently.
14. Handle missing values with pd.isna().
15. Calculate percentages using vectorized division.
16. Leave missing or nonpositive limits blank
    in the percentage column.
17. Never explicitly specify Excel reading engine.
18. Never use openpyxl.load_workbook().
19. Never use itertuples().
20. Use correct openpyxl import paths.
21. Never access cell.column_letter.
22. Never write NaN or infinity into Excel.
23. Save only output_dir/report.xlsx.
24. Never bypass security validation.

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

Return the complete corrected Python script.

Do not include Markdown code fences.
"""


# =====================================================
# RUNTIME CORRECTION PROMPT
# =====================================================

def build_runtime_correction_prompt(runtime_error):

    return (
        "Previous script failed during execution.\n"
        + build_correction_prompt(runtime_error)
    )


# =====================================================
# GENERATE CODE
# =====================================================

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

    # Optional runtime correction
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

    total_input_tokens = 0
    total_output_tokens = 0

    # Maximum three LLM generation attempts
    for attempt in range(1, MAX_ATTEMPTS + 1):

        print("\n" + "=" * 60)

        print(
            f"Generating Python code: "
            f"Attempt {attempt}/{MAX_ATTEMPTS}"
        )

        print("=" * 60)

        code = ""

        response = client.chat.completions.create(
            model=model,
            messages=messages
        )

        # ---------------------------------------------
        # Token usage tracking
        # ---------------------------------------------

        usage = response.usage

        if usage:

            input_tokens = usage.prompt_tokens or 0

            output_tokens = usage.completion_tokens or 0

            total_input_tokens += input_tokens

            total_output_tokens += output_tokens

            print("Input tokens:", input_tokens)

            print("Output tokens:", output_tokens)

            print(
                "Cumulative tokens:",
                total_input_tokens + total_output_tokens
            )

        if not response.choices:

            raise RuntimeError(
                "LLM returned no response choices"
            )

        choice = response.choices[0]

        raw_code = choice.message.content or ""

        try:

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

            code = clean_generated_code(raw_code)

            print(
                "Generated Python lines:",
                len(code.splitlines())
            )

            validate_generated_code(code)

            print("\n" + "=" * 60)

            print("PYTHON CODE GENERATION SUCCESSFUL")

            print(
                "Total input tokens:",
                total_input_tokens
            )

            print(
                "Total output tokens:",
                total_output_tokens
            )

            print("=" * 60)

            return code

        except (SyntaxError, ValueError) as error:

            error_message = format_validation_error(
                error
            )

            print("\nCODE VALIDATION FAILED")

            print(error_message)

            if attempt == MAX_ATTEMPTS:

                raise RuntimeError(
                    "LLM failed to generate valid "
                    f"Python code after {MAX_ATTEMPTS} "
                    f"attempts.\n"
                    f"Last error: {error_message}"
                ) from error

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
                "Requesting LLM to correct the code"
            )

    raise RuntimeError(
        "Python code generation failed"
    )
