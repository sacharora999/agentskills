
import math
from pathlib import Path
from datetime import date

import pandas as pd
from openpyxl import load_workbook
from zipfile import is_zipfile


# =====================================================
# CONFIGURATION
# =====================================================

AMOUNT_TOLERANCE = 0.01
PERCENTAGE_TOLERANCE = 0.000001

OUTPUT_HEADERS = [
    "Branch",
    "Customer (Open Credit)",
    "Credit Line",
    "Utilization",
    "%",
    "Remark"
]


# =====================================================
# NORMALIZE TEXT
# =====================================================

def norm(value):

    if value is None or pd.isna(value):
        return ""

    return " ".join(
        str(value).strip().upper().split()
    )


# =====================================================
# SAFE NUMERIC CONVERSION
# =====================================================

def num(value, allow_blank=False):

    if value is None or pd.isna(value):

        if allow_blank:
            return None

        raise ValueError(
            "Mandatory financial amount is missing"
        )

    text = str(value).strip()

    if text.lower() in (
        "", "-", "nan", "none", "null"
    ):

        if allow_blank:
            return None

        raise ValueError(
            "Mandatory financial amount is blank"
        )

    text = text.replace(",", "")

    # Handle accounting-style negative numbers
    # Example: (1000) -> -1000
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]

    try:

        result = float(text)

    except (ValueError, TypeError) as error:

        raise ValueError(
            f"Invalid financial amount: {value!r}"
        ) from error

    if not math.isfinite(result):

        raise ValueError(
            f"Non-finite financial amount: {value!r}"
        )

    return result


# =====================================================
# RESOLVE INPUT AND OUTPUT PATHS
# =====================================================

def resolve_paths(report_path, input_dir):

    report_path = Path(report_path).resolve()
    input_dir = Path(input_dir).resolve()

    if report_path.is_dir():
        report_path = report_path / "report.xlsx"

    print("\nInput directory:", input_dir)
    print("Report path:", report_path)

    if not input_dir.is_dir():

        raise FileNotFoundError(
            f"Input directory not found: {input_dir}"
        )

    if not report_path.is_file():

        raise FileNotFoundError(
            f"Generated report.xlsx not found: "
            f"{report_path}"
        )

    if report_path.name != "report.xlsx":

        raise ValueError(
            "Expected output filename: report.xlsx"
        )

    if report_path.stat().st_size == 0:

        raise ValueError(
            "Generated report.xlsx is empty"
        )

    if not is_zipfile(report_path):

        raise ValueError(
            "Generated report.xlsx is not a valid "
            "Excel XLSX file"
        )

    return report_path, input_dir


# =====================================================
# FIND INPUT FILE
# =====================================================

def find_input_file(root, name):

    root = Path(root)

    matches = [
        path
        for path in root.iterdir()
        if path.is_file()
        and path.stem.lower() == name.lower()
        and path.suffix.lower() in (".xls", ".xlsx")
    ]

    if not matches:

        raise FileNotFoundError(
            f"Input file not found: {name}"
        )

    if len(matches) > 1:

        raise ValueError(
            f"Multiple input files found for {name}"
        )

    return matches[0]


# =====================================================
# READ EXCEL FILE
# =====================================================

def read(root, name):

    file_path = find_input_file(root, name)

    print(f"Reading: {file_path.name}")

    df = pd.read_excel(
        file_path,
        sheet_name=0,
        dtype=str,
        keep_default_na=False
    )

    df = df.rename(
        columns=lambda c: norm(c)
    )

    if df.columns.duplicated().any():

        raise ValueError(
            f"Duplicate columns found in {name}"
        )

    # Remove completely blank rows
    blank_rows = df.eq("").all(axis=1)

    df = df.loc[~blank_rows].copy()

    print(f"Records: {len(df)}")

    return df


# =====================================================
# VALIDATE REQUIRED COLUMNS
# =====================================================

def require_columns(df, columns, source):

    missing = [
        col
        for col in columns
        if norm(col) not in df.columns
    ]

    if missing:

        raise ValueError(
            f"{source} missing columns: {missing}"
        )


# =====================================================
# CREATE MASTER LOOKUP
# =====================================================

def mapping(df, keys, value, convert=norm):

    keys = [norm(key) for key in keys]
    value = norm(value)

    require_columns(
        df,
        keys + [value],
        "Master data"
    )

    result = {}

    for index, row in df.iterrows():

        key = tuple(
            norm(row[column])
            for column in keys
        )

        raw_value = row[value]

        # Ignore completely blank master records
        if not any(key) and not norm(raw_value):
            continue

        if not all(key):

            raise ValueError(
                f"Incomplete master key at "
                f"Excel row {index + 2}"
            )

        try:

            converted = convert(raw_value)

        except ValueError as error:

            raise ValueError(
                f"Invalid master value at Excel "
                f"row {index + 2}: {error}"
            ) from error

        if key in result:

            if result[key] != converted:

                raise ValueError(
                    f"Conflicting master mapping: {key}"
                )

        result[key] = converted

    return result


# =====================================================
# CALCULATE EXPECTED REPORT
# =====================================================

def calculate_expected(input_dir):

    fbl5n = read(input_dir, "FBL5n")
    vendor = read(input_dir, "VendorMaster")
    bu = read(input_dir, "BUMaster")
    credit = read(input_dir, "CreditLine")

    # -------------------------------------------------
    # Validate FBL5n columns
    # -------------------------------------------------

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

    # -------------------------------------------------
    # Vendor lookup
    # Account -> Customer Name
    # -------------------------------------------------

    vendor_map = mapping(
        vendor,
        ["Account"],
        "Customer Name"
    )

    # -------------------------------------------------
    # BU lookup
    # Business Area -> Branch
    # -------------------------------------------------

    bu_map = mapping(
        bu,
        ["Business Area"],
        "Branch"
    )

    # -------------------------------------------------
    # Credit lookup
    # Branch + Company Name -> Approved Credit Line
    # Blank credit limits are permitted
    # -------------------------------------------------

    credit_map = mapping(
        credit,
        ["Branch", "Company Name"],
        "Approved Credit Line Amt for FY",
        lambda value: num(
            value,
            allow_blank=True
        )
    )

    expected = {}
    source_amounts = []
    excluded_count = 0

    # -------------------------------------------------
    # Process FBL5n transactions
    # -------------------------------------------------

    for index, row in fbl5n.iterrows():

        special_gl = norm(
            row["SPECIAL G/L IND."]
        )

        if special_gl == "T":

            excluded_count += 1
            continue

        account = norm(row["ACCOUNT"])

        business_area = norm(
            row["BUSINESS AREA"]
        )

        try:

            amount = num(
                row["AMOUNT IN LOCAL CURRENCY"],
                allow_blank=False
            )

        except ValueError as error:

            raise ValueError(
                f"FBL5n Excel row {index + 2}: "
                f"{error}"
            ) from error

        customer = vendor_map.get(
            (account,)
        )

        branch = bu_map.get(
            (business_area,)
        )

        if not customer:

            raise ValueError(
                f"Customer mapping missing for "
                f"Account: {account}"
            )

        if not branch:

            raise ValueError(
                f"Branch mapping missing for "
                f"Business Area: {business_area}"
            )

        key = (branch, customer)

        if key not in expected:

            expected[key] = {
                "amounts": [],
                "utilization": 0.0,
                "credit_line": None,
                "percentage": None
            }

        expected[key]["amounts"].append(amount)

        source_amounts.append(amount)

    # -------------------------------------------------
    # Aggregate and calculate percentages
    # -------------------------------------------------

    for key, record in expected.items():

        utilization = math.fsum(
            record.pop("amounts")
        )

        credit_line = credit_map.get(key)

        record["utilization"] = utilization
        record["credit_line"] = credit_line

        if credit_line is not None and credit_line > 0:

            percentage = utilization / credit_line

            if not math.isfinite(percentage):

                raise ValueError(
                    f"Invalid percentage for {key}"
                )

            record["percentage"] = percentage

    source_total = math.fsum(source_amounts)

    expected_total = math.fsum(
        record["utilization"]
        for record in expected.values()
    )

    if not math.isclose(
        source_total,
        expected_total,
        rel_tol=0,
        abs_tol=AMOUNT_TOLERANCE
    ):

        raise ValueError(
            "Expected utilization reconciliation failed"
        )

    print("\nExcluded transactions:", excluded_count)
    print("Expected report rows:", len(expected))
    print("Expected utilization:", source_total)

    return expected, source_total


# =====================================================
# FIND REPORT HEADER
# =====================================================

def find_header(ws):

    required = [
        norm(header)
        for header in OUTPUT_HEADERS
    ]

    for row_number in range(
        1,
        min(ws.max_row, 30) + 1
    ):

        values = [
            norm(cell.value)
            for cell in ws[row_number]
        ]

        for start in range(
            len(values) - len(required) + 1
        ):

            if values[start:start + len(required)] == required:

                return row_number, start + 1

    raise ValueError(
        "Required report headers not found. "
        f"Expected: {OUTPUT_HEADERS}"
    )


# =====================================================
# COMPARE FINANCIAL VALUES
# =====================================================

def compare_amount(
    actual,
    expected,
    label,
    key,
    tolerance=AMOUNT_TOLERANCE
):

    if expected is None:

        if actual is not None:

            raise ValueError(
                f"{label} must be blank for {key}. "
                f"Actual: {actual}"
            )

        return

    if actual is None:

        raise ValueError(
            f"{label} missing for {key}"
        )

    if not math.isclose(
        actual,
        expected,
        rel_tol=0,
        abs_tol=tolerance
    ):

        raise ValueError(
            f"{label} mismatch for {key}. "
            f"Expected: {expected}, "
            f"Actual: {actual}"
        )


# =====================================================
# VALIDATE EXCEL NUMERIC CELL
# =====================================================

def read_numeric_cell(cell, allow_blank=False):

    value = cell.value

    if value is None:

        return num(
            value,
            allow_blank=allow_blank
        )

    if cell.data_type == "f":

        raise ValueError(
            f"Unexpected formula in {cell.coordinate}"
        )

    if isinstance(value, bool):

        raise ValueError(
            f"Boolean financial value in "
            f"{cell.coordinate}"
        )

    if not isinstance(value, (int, float)):

        raise ValueError(
            f"Expected numeric Excel cell at "
            f"{cell.coordinate}. Actual: {value!r}"
        )

    return num(
        value,
        allow_blank=allow_blank
    )


# =====================================================
# VALIDATE GENERATED OUTPUT
# =====================================================

def validate_output(
    report_path,
    input_dir,
    report_date
):

    print("\n" + "=" * 60)
    print("STARTING OUTPUT VALIDATION")
    print("=" * 60)

    # Validate report date argument
    date.fromisoformat(str(report_date))

    report_path, input_dir = resolve_paths(
        report_path,
        input_dir
    )

    expected, source_total = calculate_expected(
        input_dir
    )

    workbook = load_workbook(
        report_path,
        data_only=False
    )

    try:

        ws = workbook.active

        header_row, start_col = find_header(ws)

        print("Worksheet:", ws.title)
        print("Header row:", header_row)

        actual_keys = set()
        actual_amounts = []

        # ---------------------------------------------
        # Validate every generated data row
        # ---------------------------------------------

        for row_number in range(
            header_row + 1,
            ws.max_row + 1
        ):

            cells = [
                ws.cell(
                    row=row_number,
                    column=start_col + offset
                )
                for offset in range(6)
            ]

            values = [
                cell.value
                for cell in cells
            ]

            if all(
                value is None or value == ""
                for value in values
            ):

                continue

            branch = norm(values[0])
            customer = norm(values[1])

            # Reject unexpected totals or extra rows
            # unless explicitly implemented in schema.
            if not branch or not customer:

                raise ValueError(
                    f"Incomplete report row: {row_number}"
                )

            key = (branch, customer)

            if key in actual_keys:

                raise ValueError(
                    f"Duplicate report record: {key}"
                )

            if key not in expected:

                raise ValueError(
                    f"Unexpected report record: {key}"
                )

            if cells[0].data_type == "f" or cells[1].data_type == "f":

                raise ValueError(
                    f"Unexpected text formula at "
                    f"row {row_number}"
                )

            actual_keys.add(key)

            actual_credit = read_numeric_cell(
                cells[2],
                allow_blank=True
            )

            actual_utilization = read_numeric_cell(
                cells[3],
                allow_blank=False
            )

            actual_percentage = read_numeric_cell(
                cells[4],
                allow_blank=True
            )

            expected_record = expected[key]

            # -----------------------------------------
            # Credit limit validation
            # -----------------------------------------

            compare_amount(
                actual_credit,
                expected_record["credit_line"],
                "Credit Line",
                key
            )

            # -----------------------------------------
            # Utilization validation
            # -----------------------------------------

            compare_amount(
                actual_utilization,
                expected_record["utilization"],
                "Utilization",
                key
            )

            # -----------------------------------------
            # Percentage validation
            # -----------------------------------------

            compare_amount(
                actual_percentage,
                expected_record["percentage"],
                "Utilization Percentage",
                key,
                tolerance=PERCENTAGE_TOLERANCE
            )

            if actual_percentage is not None:

                if "%" not in cells[4].number_format:

                    raise ValueError(
                        f"Missing percentage format at "
                        f"{cells[4].coordinate}"
                    )

            # -----------------------------------------
            # Remark must be blank
            # -----------------------------------------

            if values[5] not in (None, ""):

                raise ValueError(
                    f"Remark must be blank for {key}"
                )

            actual_amounts.append(
                actual_utilization
            )

        # ---------------------------------------------
        # Validate missing records
        # ---------------------------------------------

        missing_keys = (
            set(expected.keys()) - actual_keys
        )

        if missing_keys:

            raise ValueError(
                f"Missing report records: "
                f"{list(missing_keys)[:10]}"
            )

        # ---------------------------------------------
        # Final financial reconciliation
        # ---------------------------------------------

        actual_total = math.fsum(actual_amounts)

        compare_amount(
            actual_total,
            source_total,
            "Total Utilization",
            "REPORT TOTAL"
        )

        print("\nExpected records:", len(expected))
        print("Actual records:", len(actual_keys))
        print("Expected total:", source_total)
        print("Actual total:", actual_total)

        print(
            "Difference:",
            actual_total - source_total
        )

        print("\nOUTPUT VALIDATION SUCCESSFUL")
        print("=" * 60)

        return True

    finally:

        workbook.close()
