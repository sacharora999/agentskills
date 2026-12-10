
import math

from pathlib import Path
from collections import defaultdict
from datetime import datetime, date

import pandas as pd

from openpyxl import load_workbook


# ======================================================
# CONFIGURATION
# ======================================================

HEADER_ROW = 6
DATA_START_ROW = 7

AMOUNT_TOLERANCE = 0.01
PERCENTAGE_TOLERANCE = 0.000001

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
# 1. CHECK BLANK VALUES
# ======================================================

def is_blank(v):

    if v is None:
        return True

    if pd.isna(v):
        return True

    return str(v).strip() == ""


# ======================================================
# 2. NORMALIZE MAPPING KEYS
# ======================================================

def norm(v):

    if is_blank(v):
        return ""

    return str(v).strip().upper()


# ======================================================
# 3. VALIDATE NUMERIC VALUES
# ======================================================

def num(v):

    if is_blank(v):
        raise ValueError("Blank financial amount")

    if isinstance(v, bool):
        raise ValueError("Boolean financial amount")

    text = str(v).replace(",", "").strip()

    try:
        n = float(text)

    except (ValueError, TypeError) as error:

        raise ValueError(
            f"Invalid financial amount: {text}"
        ) from error

    if not math.isfinite(n):

        raise ValueError(
            "Non-finite financial amount"
        )

    return n


# ======================================================
# 4. VALIDATE CREDIT LIMIT
# ======================================================

def credit_num(v):

    if is_blank(v):

        if ALLOW_BLANK_CREDIT_LIMIT:
            return None

        raise ValueError(
            "Approved credit limit is blank"
        )

    amount = num(v)

    if amount < 0:

        raise ValueError(
            "Credit limit cannot be negative"
        )

    return amount


# ======================================================
# 5. READ INPUT EXCEL FILE
# ======================================================

def read(root, name):

    root = Path(root)

    candidates = [
        root / f"{name}.xls",
        root / f"{name}.xlsx"
    ]

    existing = [
        path for path in candidates
        if path.is_file()
    ]

    if not existing:

        raise FileNotFoundError(
            f"Input file not found: {name}"
        )

    if len(existing) > 1:

        raise ValueError(
            f"Multiple input files found: {name}"
        )

    path = existing[0]

    df = pd.read_excel(
        path,
        sheet_name=0,
        dtype=str,
        keep_default_na=False
    )

    df.columns = [
        str(c).strip()
        for c in df.columns
    ]

    if df.columns.duplicated().any():

        raise ValueError(
            f"{name}: Duplicate column headers"
        )

    return df


# ======================================================
# 6. VALIDATE REQUIRED COLUMNS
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
            f"Available columns: "
            f"{df.columns.tolist()}"
        )


# ======================================================
# 7. CREATE MASTER DATA MAPPING
# ======================================================

def mapping(
    df,
    keys,
    value,
    convert=norm,
    name="Master data"
):

    require_columns(
        df,
        [*keys, value],
        name
    )

    result = {}

    for idx, r in df.iterrows():

        row_number = idx + 2

        # Ignore completely empty rows.
        if all(is_blank(v) for v in r.values):
            continue

        # Validate mandatory mapping keys.
        if any(
            is_blank(r[x])
            for x in keys
        ):

            raise ValueError(
                f"{name}: Missing mapping key "
                f"at Excel row {row_number}. "
                f"Required keys: {keys}"
            )

        k = tuple(
            norm(r[x])
            for x in keys
        )

        # Convert and validate mapping value.
        try:

            v = convert(r[value])

        except ValueError as error:

            raise ValueError(
                f"{name}: Invalid value in "
                f"column '{value}', "
                f"Excel row {row_number}. "
                f"Reason: {error}"
            ) from error

        # Reject blank customer or branch names.
        if isinstance(v, str) and not v:

            raise ValueError(
                f"{name}: Blank mapping value "
                f"at Excel row {row_number}"
            )

        # Detect conflicting master mappings.
        if k in result:

            if result[k] != v:

                raise ValueError(
                    f"{name}: Conflicting mapping "
                    f"at Excel row {row_number}"
                )

        else:

            result[k] = v

    return result


# ======================================================
# 8. LOAD MASTER DATA
# ======================================================

def load_masters(root):

    # Account -> Customer Name
    vendor = mapping(
        read(root, "VendorMaster"),
        ["Account"],
        "Customer Name",
        norm,
        "VendorMaster"
    )

    # Business Area -> Branch
    bu = mapping(
        read(root, "BUMaster"),
        ["Business Area"],
        "Branch",
        norm,
        "BUMaster"
    )

    # Branch + Customer -> Approved Credit Line
    credit = mapping(
        read(root, "CreditLine"),
        ["Branch", "Company Name"],
        "Approved Credit Line Amt for FY",
        credit_num,
        "CreditLine"
    )

    return vendor, bu, credit


# ======================================================
# 9. INDEPENDENT FINANCIAL CALCULATION
# ======================================================

def calculate_expected(root):

    vendor, bu, credit = load_masters(root)

    fbl5n = read(root, "FBL5n")

    # Support both Special G/L header variants.
    if "Special G/L Ind." in fbl5n.columns:

        special_col = "Special G/L Ind."

    elif "Special G/L Ind" in fbl5n.columns:

        special_col = "Special G/L Ind"

    else:

        raise ValueError(
            "FBL5n: Special G/L Indicator "
            "column not found"
        )

    require_columns(
        fbl5n,
        [
            "Account",
            "Business Area",
            special_col,
            "Amount in Local Currency"
        ],
        "FBL5n"
    )

    grouped = defaultdict(list)

    eligible_amounts = []

    eligible_count = 0
    excluded_count = 0

    # --------------------------------------------------
    # Process eligible transactions
    # --------------------------------------------------

    for idx, r in fbl5n.iterrows():

        row_number = idx + 2

        if all(is_blank(v) for v in r.values):
            continue

        # Exclude Special G/L Indicator T.
        if norm(r[special_col]) == "T":

            excluded_count += 1

            continue

        account = norm(r["Account"])

        business_area = norm(
            r["Business Area"]
        )

        if not account:

            raise ValueError(
                f"FBL5n row {row_number}: "
                "Account is blank"
            )

        if not business_area:

            raise ValueError(
                f"FBL5n row {row_number}: "
                "Business Area is blank"
            )

        # Customer mapping
        customer = vendor.get((account,))

        if customer is None:

            raise ValueError(
                f"FBL5n row {row_number}: "
                "Customer mapping not found"
            )

        # Branch mapping
        branch = bu.get((business_area,))

        if branch is None:

            raise ValueError(
                f"FBL5n row {row_number}: "
                "Branch mapping not found"
            )

        # Validate transaction amount
        try:

            amount = num(
                r["Amount in Local Currency"]
            )

        except ValueError as error:

            raise ValueError(
                f"FBL5n row {row_number}: "
                f"{error}"
            ) from error

        key = (branch, customer)

        grouped[key].append(amount)

        eligible_amounts.append(amount)

        eligible_count += 1

    # --------------------------------------------------
    # Calculate expected report values
    # --------------------------------------------------

    expected = {}

    for key, amounts in grouped.items():

        utilization = math.fsum(amounts)

        credit_line = credit.get(key)

        if (
            credit_line is not None
            and credit_line > 0
        ):

            percentage = utilization / credit_line

        else:

            percentage = None

        expected[key] = {
            "credit_line": credit_line,
            "utilization": utilization,
            "percentage": percentage
        }

    expected_total = math.fsum(
        eligible_amounts
    )

    print("\nIndependent calculation completed")

    print(
        f"Eligible transactions: {eligible_count}"
    )

    print(
        f"Excluded transactions: {excluded_count}"
    )

    print(
        f"Expected report rows: {len(expected)}"
    )

    return expected, expected_total


# ======================================================
# 10. VALIDATE NUMERIC EXCEL CELLS
# ======================================================

def validate_number(
    actual,
    expected,
    field,
    row_number,
    tolerance
):

    if expected is None:

        if not is_blank(actual):

            raise ValueError(
                f"Report row {row_number}: "
                f"{field} must be blank"
            )

        return

    if is_blank(actual):

        raise ValueError(
            f"Report row {row_number}: "
            f"{field} is missing"
        )

    # Reject text and formula-based financial values.
    if (
        isinstance(actual, bool)
        or not isinstance(actual, (int, float))
    ):

        raise ValueError(
            f"Report row {row_number}: "
            f"{field} must be a numeric Excel cell"
        )

    actual = num(actual)

    if not math.isclose(
        actual,
        expected,
        rel_tol=0,
        abs_tol=tolerance
    ):

        raise ValueError(
            f"Report row {row_number}: "
            f"{field} reconciliation failed"
        )


# ======================================================
# 11. VALIDATE REPORT DATE
# ======================================================

def validate_report_date(ws, report_date):

    target = datetime.strptime(
        str(report_date),
        "%Y-%m-%d"
    ).date()

    accepted_formats = [
        target.strftime("%Y-%m-%d"),
        target.strftime("%d-%m-%Y"),
        target.strftime("%d/%m/%Y"),
        target.strftime("%d.%m.%Y"),
        target.strftime("%d %B %Y"),
        target.strftime("%d %b %Y"),
        target.strftime("%B %Y"),
        target.strftime("%b %Y")
    ]

    for row in ws.iter_rows(
        min_row=1,
        max_row=HEADER_ROW - 1,
        values_only=True
    ):

        for value in row:

            if isinstance(value, datetime):

                if value.date() == target:
                    return

            elif isinstance(value, date):

                if value == target:
                    return

            elif not is_blank(value):

                text = str(value).upper()

                if any(
                    fmt.upper() in text
                    for fmt in accepted_formats
                ):

                    return

    raise ValueError(
        "Expected report date not found "
        "in report header"
    )


# ======================================================
# 12. VALIDATE EXCEL REPORT
# ======================================================

def validate_output(
    input_dir,
    report_path,
    report_date=None
):

    print("\nStarting independent output validation")

    root = Path(input_dir)

    report_path = Path(report_path)

    # Support either output directory or file path.
    if report_path.is_dir():

        report_path = (
            report_path / "report.xlsx"
        )

    if not report_path.is_file():

        raise FileNotFoundError(
            "Generated report.xlsx not found"
        )

    if report_path.name != "report.xlsx":

        raise ValueError(
            "Invalid output filename"
        )

    # --------------------------------------------------
    # Calculate expected financial results independently
    # --------------------------------------------------

    expected, expected_total = (
        calculate_expected(root)
    )

    # data_only=False ensures formulas are not
    # mistaken for independently verified numbers.
    wb = load_workbook(
        report_path,
        data_only=False
    )

    try:

        if len(wb.worksheets) != 1:

            raise ValueError(
                "Expected exactly one worksheet"
            )

        ws = wb.active

        # ----------------------------------------------
        # Validate report headers
        # ----------------------------------------------

        actual_headers = [
            str(
                ws.cell(
                    HEADER_ROW,
                    col
                ).value or ""
            ).strip()
            for col in range(1, 7)
        ]

        if actual_headers != EXPECTED_HEADERS:

            raise ValueError(
                "Invalid report headers.\n"
                f"Expected: {EXPECTED_HEADERS}\n"
                f"Actual: {actual_headers}"
            )

        print("Report headers validated")

        # ----------------------------------------------
        # Validate report date
        # ----------------------------------------------

        if report_date is not None:

            validate_report_date(
                ws,
                report_date
            )

            print("Report date validated")

        # ----------------------------------------------
        # Validate report rows
        # ----------------------------------------------

        seen = set()

        actual_amounts = []

        actual_order = []

        percentage_rows = []

        for row_number in range(
            DATA_START_ROW,
            ws.max_row + 1
        ):

            values = [
                ws.cell(
                    row_number,
                    col
                ).value
                for col in range(1, 7)
            ]

            # Ignore completely blank rows.
            if all(is_blank(v) for v in values):
                continue

            branch = norm(values[0])

            customer = norm(values[1])

            actual_credit = values[2]

            actual_utilization = values[3]

            actual_percentage = values[4]

            remark = values[5]

            if not branch or not customer:

                raise ValueError(
                    f"Report row {row_number}: "
                    "Missing branch or customer"
                )

            key = (branch, customer)

            # Reject duplicate report rows.
            if key in seen:

                raise ValueError(
                    f"Duplicate report row: "
                    f"{row_number}"
                )

            seen.add(key)

            actual_order.append(key)

            # Reject unexpected report rows.
            if key not in expected:

                raise ValueError(
                    f"Unexpected report row: "
                    f"{row_number}"
                )

            exp = expected[key]

            # Validate credit line.
            validate_number(
                actual_credit,
                exp["credit_line"],
                "Credit Line",
                row_number,
                AMOUNT_TOLERANCE
            )

            # Validate utilization.
            validate_number(
                actual_utilization,
                exp["utilization"],
                "Utilization",
                row_number,
                AMOUNT_TOLERANCE
            )

            # Validate utilization percentage.
            validate_number(
                actual_percentage,
                exp["percentage"],
                "Utilization Percentage",
                row_number,
                PERCENTAGE_TOLERANCE
            )

            # Validate Excel percentage format.
            if exp["percentage"] is not None:

                percentage_rows.append(row_number)

                percentage_cell = ws.cell(
                    row_number,
                    5
                )

                if "%" not in (
                    percentage_cell.number_format
                ):

                    raise ValueError(
                        f"Row {row_number}: "
                        "Percentage format missing"
                    )

            # Remark must remain blank.
            if not is_blank(remark):

                raise ValueError(
                    f"Report row {row_number}: "
                    "Remark must be blank"
                )

            actual_amounts.append(
                num(actual_utilization)
            )

        # ----------------------------------------------
        # Validate missing report rows
        # ----------------------------------------------

        missing = set(expected) - seen

        if missing:

            raise ValueError(
                f"{len(missing)} expected "
                "report rows are missing"
            )

        # ----------------------------------------------
        # Validate report sorting
        # ----------------------------------------------

        if actual_order != sorted(actual_order):

            raise ValueError(
                "Report must be sorted by "
                "Branch and Customer"
            )

        # ----------------------------------------------
        # Validate total utilization
        # ----------------------------------------------

        actual_total = math.fsum(
            actual_amounts
        )

        if not math.isclose(
            actual_total,
            expected_total,
            rel_tol=0,
            abs_tol=AMOUNT_TOLERANCE
        ):

            raise ValueError(
                "Total utilization "
                "reconciliation failed"
            )

        # ----------------------------------------------
        # Validate conditional formatting presence
        # ----------------------------------------------

        for row_number in percentage_rows:

            coordinate = f"E{row_number}"

            covered = any(
                coordinate in rule.sqref
                for rule in ws.conditional_formatting
            )

            if not covered:

                raise ValueError(
                    f"Conditional formatting "
                    f"missing for {coordinate}"
                )

        print("Credit limits validated")

        print("Utilization amounts validated")

        print("Utilization percentages validated")

        print("Duplicate row validation passed")

        print("Report sorting validated")

        print("Financial reconciliation passed")

        print("Conditional formatting coverage validated")

        print(f"Validated rows: {len(seen)}")

        print("\nOUTPUT VALIDATION SUCCESSFUL")

        return True

    finally:

        wb.close()


# ======================================================
# 13. COMPATIBILITY FUNCTION
# ======================================================

def validate(
    input_dir,
    report_path,
    report_date=None
):

    return validate_output(
        input_dir,
        report_path,
        report_date
    )
