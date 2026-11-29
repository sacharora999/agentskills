from pathlib import Path
from datetime import date

import pandas as pd

from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment
)

from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter


def clean(series):

    return (
        series.fillna("")
        .astype(str)
        .str.strip()
    )


def normalize(series):

    return clean(series).str.upper()


def generate_report(
    input_dir: str,
    output_dir: str,
    report_date: str
):

    date.fromisoformat(report_date)

    input_dir = Path(input_dir)
    output_dir = Path(output_dir)

    output_dir.mkdir(
        parents=True,
        exist_ok=True
    )

    # 1. Read input files

    fbl5n = pd.read_excel(
        input_dir / "FBL5n.xls",
        dtype={"Account": str}
    )

    vendor = pd.read_excel(
        input_dir / "VendorMaster.xls",
        dtype={"Account": str}
    )

    bu = pd.read_excel(
        input_dir / "BUMaster.xls",
        dtype={"Account": str}
    )

    credit = pd.read_excel(
        input_dir / "CreditLine.xls"
    )

    # 2. Normalize column headers

    for df in [fbl5n, vendor, bu, credit]:

        df.columns = df.columns.str.strip()

    # 3. Exclude Special G/L Indicator T

    fbl5n = fbl5n[
        normalize(fbl5n["Special G/L Ind"]) != "T"
    ].copy()

    # 4. Normalize Account

    for df in [fbl5n, vendor, bu]:

        df["Account"] = clean(df["Account"])

        if df["Account"].eq("").any():

            raise ValueError("Blank Account found")

    # 5. Convert utilization to numeric

    fbl5n["Amount in Local Currency"] = (
        pd.to_numeric(
            fbl5n["Amount in Local Currency"],
            errors="raise"
        )
    )

    if fbl5n["Amount in Local Currency"].isna().any():

        raise ValueError("Missing utilization amount")

    source_total = fbl5n[
        "Amount in Local Currency"
    ].sum()

    # 6. Aggregate utilization by Account

    utilization = (
        fbl5n.groupby("Account", as_index=False)
        ["Amount in Local Currency"]
        .sum()
    )

    # 7. Join VendorMaster

    result = utilization.merge(

        vendor[
            ["Account", "Customer Name"]
        ].drop_duplicates(),

        on="Account",
        how="left",
        validate="many_to_one"
    )

    # 8. Join BUMaster

    result = result.merge(

        bu[
            ["Account", "Branch Name"]
        ].drop_duplicates(),

        on="Account",
        how="left",
        validate="many_to_one"
    )

    for col in ["Customer Name", "Branch Name"]:

        if clean(result[col]).eq("").any():

            raise ValueError(
                f"Missing mapping: {col}"
            )

    # 9. Prepare composite lookup columns

    result["branch_key"] = normalize(
        result["Branch Name"]
    )

    result["customer_key"] = normalize(
        result["Customer Name"]
    )

    credit["branch_key"] = normalize(
        credit["Branch"]
    )

    credit["customer_key"] = normalize(
        credit["Company Name"]
    )

    # 10. Aggregate by customer and branch
    # Prevent duplicate credit limits when a
    # customer has multiple accounts.

    result = result.groupby(
        ["branch_key", "customer_key"],
        as_index=False
    ).agg({
        "Branch Name": "first",
        "Customer Name": "first",
        "Amount in Local Currency": "sum"
    })

    # 11. Join CreditLine master

    result = result.merge(

        credit[[
            "branch_key",
            "customer_key",
            "Approved Credit Line Amt for FY"
        ]].drop_duplicates(),

        on=["branch_key", "customer_key"],
        how="left",
        validate="many_to_one"
    )

    result["Approved Credit Line Amt for FY"] = (
        pd.to_numeric(
            result["Approved Credit Line Amt for FY"],
            errors="raise"
        )
    )

    if result[
        "Approved Credit Line Amt for FY"
    ].isna().any():

        raise ValueError("Missing credit limit mapping")

    # 12. Calculate amounts in millions

    result["Credit Line"] = (
        result["Approved Credit Line Amt for FY"]
        / 1_000_000
    )

    result["Utilization"] = (
        result["Amount in Local Currency"]
        / 1_000_000
    )

    # 13. Calculate utilization percentage

    result["%"] = (

        result["Utilization"]
        / result["Credit Line"].where(
            result["Credit Line"] > 0
        )
    )

    # 14. Prepare output columns

    result["Remark"] = ""

    result = result.rename(columns={

        "Branch Name": "Branch",

        "Customer Name": "Customer (Open Credit)"
    })

    report = result[[
        "Branch",
        "Customer (Open Credit)",
        "Credit Line",
        "Utilization",
        "%",
        "Remark"
    ]]

    report = report.sort_values(
        ["Branch", "Customer (Open Credit)"]
    )

    # 15. Reconcile output totals

    output_total = (
        report["Utilization"].sum()
        * 1_000_000
    )

    if abs(source_total - output_total) > 0.01:

        raise ValueError(
            "Utilization reconciliation failed"
        )

    # 16. Generate filename

    filename = (
        f"Credit_Utilization_"
        f"{report_date[:7].replace('-', '_')}.xlsx"
    )

    output_file = output_dir / filename

    # 17. Write Excel report

    with pd.ExcelWriter(
        output_file,
        engine="openpyxl"
    ) as writer:

        report.to_excel(
            writer,
            sheet_name="Credit Utilization",
            index=False,
            startrow=5
        )

        ws = writer.sheets[
            "Credit Utilization"
        ]

        # Report title

        ws.merge_cells("A1:F1")

        ws["A1"] = "CREDIT UTILIZATION REPORT"

        ws["A1"].font = Font(
            size=20,
            bold=True,
            color="FFFFFF"
        )

        ws["A1"].fill = PatternFill(
            "solid",
            fgColor="17365D"
        )

        ws["A1"].alignment = Alignment(
            horizontal="center"
        )

        ws.row_dimensions[1].height = 35

        ws.merge_cells("A2:F2")

        ws["A2"] = (
            f"Report Date: {report_date}"
        )

        ws["A2"].font = Font(
            italic=True,
            size=12
        )

        ws["A3"] = "Amounts in millions"

        # Format headers

        for cell in ws[6]:

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            cell.fill = PatternFill(
                "solid",
                fgColor="305496"
            )

            cell.alignment = Alignment(
                horizontal="center"
            )

        # Format numeric columns

        for row in range(7, ws.max_row + 1):

            ws[f"C{row}"].number_format = "#,##0.00"

            ws[f"D{row}"].number_format = "#,##0.00"

            ws[f"E{row}"].number_format = "0.00%"

            limit = ws[f"C{row}"].value

            if limit is not None and limit <= 0:

                ws[f"C{row}"].fill = PatternFill(
                    "solid",
                    fgColor="FFC7CE"
                )

        # 18. Conditional formatting

        if ws.max_row >= 7:

            percentage_range = f"E7:E{ws.max_row}"

            rules = [

                ("lessThanOrEqual",
                 ["0.2"], "FFD966"),

                ("between",
                 ["0.20000000000000004", "0.8"],
                 "C6EFCE"),

                ("between",
                 ["0.8000000000000002", "1"],
                 "F4B183"),

                ("greaterThan",
                 ["1"], "FFC7CE")
            ]

            for operator, formula, color in rules:

                ws.conditional_formatting.add(

                    percentage_range,

                    CellIsRule(

                        operator=operator,

                        formula=formula,

                        fill=PatternFill(
                            "solid",
                            fgColor=color
                        ),

                        stopIfTrue=True
                    )
                )

        # 19. Auto-adjust column widths

        widths = [20, 40, 20, 20, 15, 25]

        for i, width in enumerate(widths, 1):

            ws.column_dimensions[
                get_column_letter(i)
            ].width = width

        ws.freeze_panes = "C7"

        ws.sheet_view.showGridLines = False

        ws.auto_filter.ref = (
            f"A6:F{ws.max_row}"
        )

    return str(output_file)
