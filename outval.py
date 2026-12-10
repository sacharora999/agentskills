
import math
from pathlib import Path
from collections import defaultdict
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook


# ======================================================
# CONFIGURATION
# ======================================================

AMOUNT_TOLERANCE = 0.01
PERCENTAGE_TOLERANCE = 0.000001

HEADER_ROW = 6
DATA_START_ROW = 7

# Change to True only if approved by business.
ALLOW_BLANK_CREDIT_LIMIT = False

EXPECTED_HEADERS = [
    "Branch",
    "Customer (Open Credit)",
    "Credit Line",
    "Utilization",
    "%",
    "Remark"
]


# ======================================================
# CHECK BLANK VALUES
# ======================================================

def is_blank(value):

    return (
        pd.isna(value)
        or str(value).strip() == ""
    )


# ======================================================
# NORMALIZE MAPPING KEYS
# ======================================================

def norm(value):

    if is_blank(value):
        return ""

    return str(value).strip().upper()


# ======================================================
# CONVERT NUMERIC VALUES
# ======================================================

def num(value):

    if is_blank(value):

        raise ValueError(
            "Blank financial amount"
        )

    text = str(value).replace(",", "").strip()

    try:

        amount = float(text)

    except (ValueError, TypeError) as error:

        raise ValueError(
            f"Invalid financial amount: {text}"
        ) from error

    if not math.isfinite(amount):

        raise ValueError(
            "Non-finite financial amount"
        )

    return amount


# ======================================================
# CONVERT CREDIT LIMIT
# ======================================================

def credit_num(value):

    if is_blank(value):

        if ALLOW_BLANK_CREDIT_LIMIT:
            return None

        raise ValueError(
            "Approved Credit Line amount is blank"
        )

    amount = num(value)

    if amount < 0:

        raise ValueError(
            "Credit limit cannot be negative"
        )

    return amount


# ======================================================
# RESOLVE INPUT AND OUTPUT PATHS
# ======================================================

def resolve_paths(report_path, input_dir):

    report_path = Path(report_path).resolve()

    input_dir = Path(input_dir).resolve()

    # Support report directory as well as file path.
    if report_path.is_dir():

        report_path = (
            report_path / "report.xlsx"
        )

    print("\nPath validation")

    print(f"Input directory: {input_dir}")

    print(f"Report path: {report_path}")

    print(
        f"Input directory exists: "
        f"{input_dir.is_dir()}"
    )

    print(
        f"Report exists: "
        f"{report_path.is_file()}"
    )

    if not input_dir.is_dir():

        raise FileNotFoundError(
            f"Input directory not found: {input_dir}"
        )

    if not report_path.is_file():

        raise FileNotFoundError(
            f"Generated report.xlsx not found: "
            f"{report_path}"
        )

    if report_path.name.lower() != "report.xlsx":

        raise ValueError(
            f"Unexpected output filename: "
            f"{report_path.name}"
        )

    return report_path, input_dir


# ======================================================
# READ INPUT EXCEL FILE
# ======================================================

def read(root, name):

    root = Path(root)

    candidates = [
        root / f"{name}.xls",
        root / f"{name}.xlsx"
    ]

    matches = [
        path
        for path in candidates
        if path.is_file()
    ]

    if not matches:

        raise FileNotFoundError(
            f"Input file not found: {name}"
        )

    if len(matches) > 1:

        raise ValueError(
            f"Multiple input files found for {name}"
        )

    path = matches[0]

    df = pd.read_excel(
        path,
        sheet_name=0,
        dtype=str,
        keep_default_na=False
    )

    # Normalize column headers.
    df.columns = [
        str(column).strip()
        for column in df.columns
    ]

    if df.columns.duplicated().any():

        raise ValueError(
            f"Duplicate column headers in {name}"
        )

    # Remove completely empty rows.
    empty_rows = df.apply(
        lambda row: all(
            is_blank(value)
            for value in row
        ),
        axis=1
    )

    df = df.loc[~empty_rows].copy()

    print(
        f"Loaded {name}: {len(df)} records"
    )

    return df


# ======================================================
# VALIDATE REQUIRED COLUMNS
# ======================================================

def require_columns(df, columns, name):

    missing = [
        column
        for column in columns
        if column not in df.columns
    ]

    if missing:

        raise ValueError(
            f"{name}: Missing columns {missing}. "
            f"Available columns: {list(df.columns)}"
        )


# ======================================================
# BUILD MASTER DATA MAPPING
# ======================================================

def mapping(df, keys, value, convert=norm):

    require_columns(
        df,
        keys + [value],
        "Master mapping"
    )

    result = {}

    for idx, row in df.iterrows():

        # Ignore completely empty mapping rows.
        if all(
            is_blank(row[column])
            for column in keys + [value]
        ):
            continue

        # Normalize mapping keys.
        key = tuple(
            norm(row[column])
            for column in keys
        )

        # Reject partially missing mapping keys.
        if any(item == "" for item in key):

            raise ValueError(
                f"Missing mapping key at "
                f"Excel row {idx + 2}. "
                f"Required keys: {keys}"
            )

        # Convert mapping value.
        try:

            mapped_value = convert(
                row[value]
            )

        except ValueError as error:

            raise ValueError(
                f"Invalid value in '{value}' "
                f"at Excel row {idx + 2}. "
                f"Mapping key: {key}. "
                f"Reason: {error}"
            ) from error

        if (
            isinstance(mapped_value, str)
            and mapped_value == ""
        ):

            raise ValueError(
                f"Blank mapping value for {key}"
            )

        # Reject conflicting master mappings.
        if (
            key in result
            and result[key] != mapped_value
        ):

            raise ValueError(
                f"Conflicting master mapping "
                f"for {key}. "
                f"Existing: {result[key]}, "
                f"New: {mapped_value}"
            )

        result[key] = mapped_value

    return result


# ======================================================
# BUILD EXPECTED FINANCIAL RESULTS
# ======================================================

def build_expected(root):

    # --------------------------------------------------
    # Read source files
    # --------------------------------------------------

    fbl5n = read(root, "FBL5n")

    vendor = read(root, "VendorMaster")

    bu = read(root, "BUMaster")

    credit = read(root, "CreditLine")

    # --------------------------------------------------
    # Resolve Special G/L Indicator header
    # --------------------------------------------------

    if "Special G/L Ind." in fbl5n.columns:

        special_gl = "Special G/L Ind."

    elif "Special G/L Ind" in fbl5n.columns:

        special_gl = "Special G/L Ind"

    else:

        raise ValueError(
            "Special G/L Indicator column not found"
        )

    # --------------------------------------------------
    # Validate mandatory transaction columns
    # --------------------------------------------------

    require_columns(
        fbl5n,
        [
            "Account",
            "Business Area",
            "Amount in Local Currency",
            special_gl
        ],
        "FBL5n"
    )

    # --------------------------------------------------
    # Customer mapping
    # --------------------------------------------------

    vendor_map = mapping(
        vendor,
        ["Account"],
        "Customer Name"
    )

    # --------------------------------------------------
    # Branch mapping
    # --------------------------------------------------

    bu_map = mapping(
        bu,
        ["Business Area"],
        "Branch"
    )

    # --------------------------------------------------
    # Credit limit mapping
    # --------------------------------------------------

    credit_map = mapping(
        credit,
        ["Branch", "Company Name"],
        "Approved Credit Line Amt for FY",
        credit_num
    )

    print(
        f"Customer mappings: {len(vendor_map)}"
    )

    print(
        f"Branch mappings: {len(bu_map)}"
    )

    print(
        f"Credit mappings: {len(credit_map)}"
    )

    # --------------------------------------------------
    # Initialize financial aggregation
    # --------------------------------------------------

    utilization_map = defaultdict(float)

    eligible_amounts = []

    eligible_count = 0

    excluded_count = 0

    # --------------------------------------------------
    # Process FBL5n transactions
    # --------------------------------------------------

    for idx, row in fbl5n.iterrows():

        # Exclude Special G/L Indicator T.
        if norm(row[special_gl]) == "T":

            excluded_count += 1

            continue

        account = norm(
            row["Account"]
        )

        business_area = norm(
            row["Business Area"]
        )

        if not account or not business_area:

            raise ValueError(
                f"Missing transaction mapping key "
                f"at FBL5n Excel row {idx + 2}"
            )

        # Resolve customer.
        customer = vendor_map.get(
            (account,)
        )

        if customer is None:

            raise ValueError(
                f"Customer mapping not found "
                f"for Account: {account}"
            )

        # Resolve branch.
        branch = bu_map.get(
            (business_area,)
        )

        if branch is None:

            raise ValueError(
                f"Branch mapping not found "
                f"for Business Area: {business_area}"
            )

        # Convert transaction amount.
        try:

            amount = num(
                row["Amount in Local Currency"]
            )

        except ValueError as error:

            raise ValueError(
                f"Invalid utilization amount "
                f"at FBL5n Excel row {idx + 2}. "
                f"Reason: {error}"
            ) from error

        # Aggregate by branch and customer.
        key = (branch, customer)

        utilization_map[key] += amount

        eligible_amounts.append(amount)

        eligible_count += 1

    eligible_total = math.fsum(
        eligible_amounts
    )

    # --------------------------------------------------
    # Build expected output records
    # --------------------------------------------------

    expected = {}

    for key, utilization in utilization_map.items():

        credit_line = credit_map.get(key)

        # Calculate utilization percentage.
        if (
            credit_line is not None
            and credit_line > 0
        ):

            percentage = (
                utilization / credit_line
            )

        else:

            percentage = None

        expected[key] = {
            "credit_line": credit_line,
            "utilization": utilization,
            "percentage": percentage
        }

    print(
        f"Eligible transactions: {eligible_count}"
    )

    print(
        f"Excluded transactions: {excluded_count}"
    )

    print(
        f"Expected report rows: {len(expected)}"
    )

    print(
        f"Expected utilization: "
        f"{eligible_total:,.2f}"
    )

    return expected, eligible_total


# ======================================================
# VALIDATE EXCEL NUMERIC VALUES
# ======================================================

def excel_num(
    value,
    field,
    allow_blank=False
):

    if is_blank(value):

        if allow_blank:
            return None

        raise ValueError(
            f"{field}: Unexpected blank value"
        )

    if (
        isinstance(value, bool)
        or not isinstance(value, (int, float))
    ):

        raise ValueError(
            f"{field}: Expected numeric Excel value. "
            f"Received: {value}"
        )

    return num(value)


# ======================================================
# COMPARE EXPECTED AND ACTUAL VALUES
# ======================================================

def compare(
    actual,
    expected,
    field,
    key,
    tolerance=AMOUNT_TOLERANCE
):

    if actual is None and expected is None:

        return

    if actual is None or expected is None:

        raise ValueError(
            f"{field} mismatch for {key}. "
            f"Expected: {expected}, "
            f"Actual: {actual}"
        )

    if not math.isclose(
        actual,
        expected,
        rel_tol=0.0,
        abs_tol=tolerance
    ):

        raise ValueError(
            f"{field} mismatch for {key}. "
            f"Expected: {expected}, "
            f"Actual: {actual}"
        )


# ======================================================
# VALIDATE REPORT HEADERS
# ======================================================

def validate_headers(ws):

    actual_headers = [
        str(
            ws.cell(
                row=HEADER_ROW,
                column=column
            ).value or ""
        ).strip()
        for column in range(1, 7)
    ]

    if actual_headers != EXPECTED_HEADERS:

        raise ValueError(
            "Incorrect report headers.\n"
            f"Expected: {EXPECTED_HEADERS}\n"
            f"Actual: {actual_headers}"
        )

    print("Report header validation passed")


# ======================================================
# VALIDATE GENERATED REPORT
# ======================================================

def validate_output(
    report_path,
    input_dir,
    report_date=None
):

    print("\n" + "=" * 60)

    print("FINANCIAL OUTPUT VALIDATION")

    print("=" * 60)

    # --------------------------------------------------
    # Validate input and output paths
    # --------------------------------------------------

    report_path, input_dir = resolve_paths(
        report_path,
        input_dir
    )

    # --------------------------------------------------
    # Validate report date argument
    # --------------------------------------------------

    if report_date is not None:

        try:

            datetime.strptime(
                str(report_date),
                "%Y-%m-%d"
            )

        except ValueError as error:

            raise ValueError(
                f"Invalid report date: {report_date}. "
                "Expected YYYY-MM-DD"
            ) from error

        print(f"Report date: {report_date}")

    # --------------------------------------------------
    # Independently calculate expected financial data
    # --------------------------------------------------

    expected, expected_total = build_expected(
        input_dir
    )

    # --------------------------------------------------
    # Open generated Excel report
    # --------------------------------------------------

    workbook = load_workbook(
        report_path,
        data_only=False
    )

    try:

        if len(workbook.worksheets) != 1:

            raise ValueError(
                "Expected exactly one worksheet"
            )

        ws = workbook.active

        # ----------------------------------------------
        # Validate headers
        # ----------------------------------------------

        validate_headers(ws)

        # ----------------------------------------------
        # Initialize report reconciliation
        # ----------------------------------------------

        seen = set()

        actual_amounts = []

        # ----------------------------------------------
        # Validate each report record
        # ----------------------------------------------

        for row_number in range(
            DATA_START_ROW,
            ws.max_row + 1
        ):

            values = [
                ws.cell(
                    row=row_number,
                    column=column
                ).value
                for column in range(1, 7)
            ]

            # Skip completely empty report rows.
            if all(
                is_blank(value)
                for value in values
            ):

                continue

            # Normalize report keys.
            branch = norm(values[0])

            customer = norm(values[1])

            key = (branch, customer)

            # Reject missing mapping keys.
            if not branch or not customer:

                raise ValueError(
                    f"Missing branch or customer "
                    f"at report row {row_number}"
                )

            # Reject duplicate report records.
            if key in seen:

                raise ValueError(
                    f"Duplicate report record: {key}"
                )

            seen.add(key)

            # Reject unexpected report records.
            if key not in expected:

                raise ValueError(
                    f"Unexpected report record: {key}"
                )

            # ------------------------------------------
            # Read financial amounts
            # ------------------------------------------

            actual_credit = excel_num(
                values[2],
                "Credit Line",
                allow_blank=True
            )

            actual_utilization = excel_num(
                values[3],
                "Utilization"
            )

            actual_percentage = excel_num(
                values[4],
                "Utilization Percentage",
                allow_blank=True
            )

            # ------------------------------------------
            # Validate approved credit limit
            # ------------------------------------------

            compare(
                actual_credit,
                expected[key]["credit_line"],
                "Credit Line",
                key
            )

            # ------------------------------------------
            # Validate utilization amount
            # ------------------------------------------

            compare(
                actual_utilization,
                expected[key]["utilization"],
                "Utilization",
                key
            )

            # ------------------------------------------
            # Validate utilization percentage
            # ------------------------------------------

            compare(
                actual_percentage,
                expected[key]["percentage"],
                "Utilization Percentage",
                key,
                PERCENTAGE_TOLERANCE
            )

            # ------------------------------------------
            # Validate Excel percentage formatting
            # ------------------------------------------

            if actual_percentage is not None:

                percentage_cell = ws.cell(
                    row=row_number,
                    column=5
                )

                if "%" not in (
                    percentage_cell.number_format
                ):

                    raise ValueError(
                        f"Incorrect percentage format "
                        f"at report row {row_number}"
                    )

            # ------------------------------------------
            # Validate Remark column
            # ------------------------------------------

            if not is_blank(values[5]):

                raise ValueError(
                    f"Remark must be blank "
                    f"at report row {row_number}"
                )

            actual_amounts.append(
                actual_utilization
            )

        # ----------------------------------------------
        # Validate missing report records
        # ----------------------------------------------

        missing = set(expected) - seen

        if missing:

            raise ValueError(
                f"Missing report records: "
                f"{len(missing)}. "
                f"Examples: {list(missing)[:5]}"
            )

        # ----------------------------------------------
        # Validate report row count
        # ----------------------------------------------

        if len(seen) != len(expected):

            raise ValueError(
                f"Report row count mismatch. "
                f"Expected: {len(expected)}, "
                f"Actual: {len(seen)}"
            )

        # ----------------------------------------------
        # Reconcile total utilization
        # ----------------------------------------------

        actual_total = math.fsum(
            actual_amounts
        )

        compare(
            actual_total,
            expected_total,
            "Total Utilization",
            "Grand Total"
        )

        # ----------------------------------------------
        # Print final validation summary
        # ----------------------------------------------

        print("Credit line validation passed")

        print("Utilization validation passed")

        print("Percentage validation passed")

        print("Duplicate validation passed")

        print("Customer reconciliation passed")

        print("Financial reconciliation passed")

        print(
            f"Expected report rows: {len(expected)}"
        )

        print(
            f"Actual report rows: {len(seen)}"
        )

        print(
            f"Expected total: {expected_total:,.2f}"
        )

        print(
            f"Actual total: {actual_total:,.2f}"
        )

        print("\nOUTPUT VALIDATION SUCCESSFUL")

        print("=" * 60)

        return True

    finally:

        workbook.close()
