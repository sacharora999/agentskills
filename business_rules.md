
# Credit Line Utilization Report — Business Rules

## 1. Objective

Generate a monthly branch-wise and customer-wise
Credit Line Utilization Report using four SAP
and master data Excel files.

The report must accurately calculate:

- Approved Credit Line
- Credit Utilization
- Credit Utilization Percentage

All calculations must be deterministic and
reconcilable against the source files.

## 2. Input Files

The following four files are mandatory:

- FBL5n.xls
- VendorMaster.xls
- BUMaster.xls
- CreditLine.xls

Read the first worksheet of each file.

The first row contains column headers.

Validate all mandatory files and columns before
performing any calculations.

## 3. Report Date

Accept report_date in YYYY-MM-DD format.

The input files represent the requested monthly
snapshot.

Use report_date as the report display date.

Do not apply additional posting date filters.

## 4. Column Header Normalization

Strip leading and trailing whitespace from all
input column headers.

Pandas column names are case-sensitive.

Do not assume that the following column names
are interchangeable:

- Customer
- Customer Name
- Company Name
- Company name

Use the exact source column names defined in
the input schema.

Reject missing mandatory columns.

## 5. Mandatory Internal Column Names

Immediately after reading and validating each
input file, rename the required columns to
the following standardized internal names.

### 5.1 FBL5n Mapping

| Source Column | Internal Column |
|---|---|
| Account | account |
| Business Area | business_area |
| Special G/L Ind. | special_gl |
| Amount in Local Currency | utilization |

Accept Special G/L Ind as an alternative header
for Special G/L Ind.

Both represent the same business field.

After renaming, the required FBL5n columns are:

- account
- business_area
- special_gl
- utilization

### 5.2 VendorMaster Mapping

| Source Column | Internal Column |
|---|---|
| Account | account |
| Customer Name | customer |

After renaming, the required VendorMaster columns
are:

- account
- customer

### 5.3 BUMaster Mapping

| Source Column | Internal Column |
|---|---|
| Business Area | business_area |
| Branch | branch |

After renaming, the required BUMaster columns are:

- business_area
- branch

Do not use Account to join BUMaster.

BUMaster must be joined using Business Area.

### 5.4 CreditLine Mapping

| Source Column | Internal Column |
|---|---|
| Branch | branch |
| Company Name | customer |
| Approved Credit Line Amt for FY | credit_line |

After renaming, the required CreditLine columns
are:

- branch
- customer
- credit_line

Company Name from CreditLine and Customer Name
from VendorMaster represent the customer mapping
key.

Both must be renamed to customer before merging.

## 6. Mandatory Naming Convention

Use only standardized internal column names
throughout all calculations, joins, filters
and aggregations.

Allowed internal business column names:

- account
- business_area
- special_gl
- branch
- customer
- utilization
- credit_line
- utilization_pct

Never use original source column names after
the normalization and renaming stage.

Never introduce additional customer aliases
such as:

- Customer
- Customer Name
- Customer_Name
- Company Name
- Company name

Use customer consistently.

Use display column names only when writing
the final Excel report.

## 7. Join Key Normalization

Normalize all join keys before merging.

Apply the following operations:

1. Preserve missing values for validation.
2. Convert non-missing values to strings.
3. Remove leading and trailing whitespace.
4. Convert values to uppercase.

Normalize the following fields:

- account
- business_area
- branch
- customer

Read account identifiers as strings.

Preserve leading zeros in identifiers where
present in the source data.

Do not convert missing values into literal
strings such as NAN or NONE.

Reject blank mandatory mapping keys.

Do not use fuzzy matching or invent mappings.

## 8. Transaction Exclusion Rule

Use the special_gl column from FBL5n.

Normalize the indicator by trimming whitespace
and converting it to uppercase.

Exclude every transaction where:

    special_gl == "T"

Retain all other transactions, including
transactions with blank special_gl values.

Do not exclude transactions based on:

- Negative amounts
- Zero amounts
- Document type
- Posting date

Unless explicitly required by another approved
business rule.

## 9. Numeric Amount Validation

Convert utilization and credit_line values
to numeric values.

Remove thousands separators where applicable.

Reject invalid numeric values.

Reject non-finite numeric values, including:

- NaN
- Positive infinity
- Negative infinity

Preserve the original sign of utilization.

Negative utilization values are permitted.

Zero utilization values are permitted.

Negative credit limits are not permitted.

Do not silently replace invalid financial
amounts with zero.

## 10. Master Data Validation

Validate master data before performing joins.

### VendorMaster

The account field must uniquely identify
a customer.

### BUMaster

The business_area field must uniquely identify
a branch.

### CreditLine

The combination of branch and customer must
uniquely identify a credit_line value.

Identical duplicate mappings may be collapsed.

Conflicting duplicate mappings must raise
a validation error.

Do not arbitrarily select the first or last
record when conflicting mappings exist.

Do not allow duplicate master records to
multiply transaction amounts.

## 11. Mandatory Merge Sequence

Execute the following joins in the exact
specified order.

Before every merge, validate that all required
join columns exist in both DataFrames.

Use explicit merge keys.

Never allow pandas to automatically determine
merge keys.

### Step 1: Customer Mapping

Left dataset:

    FBL5n

Right dataset:

    VendorMaster

Join key:

    account

Retrieve:

    customer

Join type:

    left

Cardinality:

    many_to_one

Expected implementation:

    df = fbl5n.merge(
        vendor[["account", "customer"]],
        on="account",
        how="left",
        validate="many_to_one"
    )

Reject missing customer mappings.

Expected columns after this join:

- account
- business_area
- special_gl
- utilization
- customer

### Step 2: Branch Mapping

Left dataset:

    Customer-mapped transaction dataset

Right dataset:

    BUMaster

Join key:

    business_area

Retrieve:

    branch

Join type:

    left

Cardinality:

    many_to_one

Expected implementation:

    df = df.merge(
        bu[["business_area", "branch"]],
        on="business_area",
        how="left",
        validate="many_to_one"
    )

Reject missing branch mappings.

Expected columns after this join:

- account
- business_area
- special_gl
- utilization
- customer
- branch

### Step 3: Utilization Aggregation

Aggregate transactions using the combination
of branch and customer.

Group by:

- branch
- customer

Calculate:

    utilization = SUM(utilization)

Expected implementation:

    df = df.groupby(
        ["branch", "customer"],
        as_index=False
    )["utilization"].sum()

Expected columns after aggregation:

- branch
- customer
- utilization

Do not aggregate credit limits at this stage.

Do not group only by customer.

The same customer may belong to multiple
branches.

### Step 4: Credit Limit Mapping

Left dataset:

    Aggregated utilization dataset

Right dataset:

    CreditLine

Join keys:

- branch
- customer

Retrieve:

    credit_line

Join type:

    left

Cardinality:

    many_to_one

Expected implementation:

    df = df.merge(
        credit[
            ["branch", "customer", "credit_line"]
        ],
        on=["branch", "customer"],
        how="left",
        validate="many_to_one"
    )

Both datasets must contain branch and customer
before performing this merge.

Do not merge using Customer, Customer Name
or Company Name.

These original column names must already have
been renamed to customer.

Do not drop customers with missing credit limits.

Expected columns after this join:

- branch
- customer
- utilization
- credit_line

## 12. Credit Utilization Calculation

Credit utilization is the sum of signed
Amount in Local Currency values from eligible
FBL5n transactions.

Calculate utilization separately for every
unique branch and customer combination.

Preserve negative and zero amounts.

Do not apply absolute values.

Do not apply additional currency conversion.

## 13. Credit Line Calculation

Retrieve credit_line from:

    Approved Credit Line Amt for FY

Use the value associated with the normalized
branch and customer combination.

Do not sum duplicate credit limits.

Reject conflicting credit limits.

Reject negative credit limits.

If no matching credit limit exists, retain
the customer and leave credit_line blank.

A blank or invalid amount in an existing
CreditLine master record is a validation error.

A missing CreditLine mapping is different
from an invalid master record.

## 14. Utilization Percentage Calculation

Create the internal column:

    utilization_pct

Calculate:

    utilization_pct = utilization / credit_line

Calculate the percentage only when credit_line
exists and is greater than zero.

### Example 1: Normal utilization

Credit Line: 40000000
Utilization: 7924000

Calculated numeric fraction:

    0.1981

Excel display:

    19.81%

### Example 2: Over utilization

Credit Line: 20000000
Utilization: 25000000

Calculated numeric fraction:

    1.25

Excel display:

    125.00%

### Example 3: Zero credit limit

Credit Line: 0
Utilization: 500000

Utilization Percentage:

    Blank

### Example 4: Missing credit limit

Credit Line: Blank
Utilization: 500000

Utilization Percentage:

    Blank

Never divide by zero.

Do not replace missing percentages with zero.

Do not cap utilization percentages at 100%.

Do not multiply the numeric fraction by 100
when applying Excel percentage formatting.

## 15. Currency and Amount Units

All financial amounts are assumed to be INR.

Retain amounts in their original currency units.

Do not divide amounts by:

- 1000
- 100000
- 1000000

Do not apply currency conversion.

Use numeric Excel cells for financial amounts.

Apply display formatting without modifying
the underlying numeric values.

## 16. Final Dataset Structure

Before writing the Excel report, the final
DataFrame must contain:

- branch
- customer
- credit_line
- utilization
- utilization_pct

Validate that all required columns exist.

Each branch and customer combination must
appear exactly once.

Reject duplicate report rows.

Sort the final dataset by:

1. branch ascending
2. customer ascending

## 17. Output Column Mapping

Use the following mapping when writing
the final Excel report.

| Internal Column | Excel Header |
|---|---|
| branch | Branch |
| customer | Customer (Open Credit) |
| credit_line | Credit Line |
| utilization | Utilization |
| utilization_pct | % |
| Constant blank | Remark |

Do not rename the internal DataFrame columns
before completing all calculations.

Use Excel display headers only when creating
the report header row.

The Remark column must remain blank.

## 18. Excel Row Generation

Use iterrows() for writing DataFrame rows
to the Excel worksheet.

Use dictionary-style column access.

Expected implementation:

    for _, row in df.iterrows():

        credit_value = (
            None
            if pd.isna(row["credit_line"])
            else float(row["credit_line"])
        )

        percentage_value = (
            None
            if pd.isna(row["utilization_pct"])
            else float(row["utilization_pct"])
        )

        ws.append([
            row["branch"],
            row["customer"],
            credit_value,
            float(row["utilization"]),
            percentage_value,
            None
        ])

Never use itertuples().

Never use attribute-style column access.

Never write NaN or infinity into Excel cells.

## 19. Conditional Formatting

Apply conditional formatting to numeric
utilization percentage cells.

Use the following thresholds and fill colours:

| Condition | Colour | Hex |
|---|---|---|
| Percentage <= 20% | Yellow | FFD966 |
| Percentage > 20% and <= 80% | Green | C6EFCE |
| Percentage > 80% and <= 100% | Orange | F4B183 |
| Percentage > 100% | Red | FFC7CE |

Use FormulaRule from openpyxl.

Use ISNUMBER to exclude blank percentage cells.

Apply formatting from E7 through the final
report data row.

Use stopIfTrue=True.

Do not apply conditional formatting when
there are no report data rows.

## 20. Financial Reconciliation

Before returning the generated report,
validate the following conditions.

### Transaction Reconciliation

The sum of eligible FBL5n transaction amounts
must equal the sum of final utilization amounts.

### Join Reconciliation

Customer and branch joins must not increase
the number of eligible transaction records.

The credit limit join must not increase
the number of aggregated report rows.

### Customer Reconciliation

Every eligible transaction must be mapped
to a valid customer and branch.

### Credit Limit Reconciliation

Every populated credit_line must match the
approved CreditLine master value.

### Percentage Reconciliation

Every populated utilization_pct must equal:

    utilization / credit_line

### Duplicate Validation

There must be exactly one output row for
each unique branch and customer combination.

Reject the report if any financial
reconciliation fails.

## 21. Error Handling

Raise meaningful validation errors for:

- Missing input files
- Missing mandatory source columns
- Missing internal columns
- Blank mandatory mapping keys
- Missing customer mappings
- Missing branch mappings
- Conflicting master mappings
- Invalid financial amounts
- Negative credit limits
- Duplicate report rows
- Failed financial reconciliation

Never silently ignore financial data errors.

Never invent missing customer or branch mappings.

Never publish a partially generated report.

## 22. Output Requirements

Generate exactly one Excel file:

    output_dir/report.xlsx

Follow all layout and formatting requirements
defined in references/output-schema.md.

Do not generate additional worksheets,
temporary reports or intermediate Excel files.

Do not modify any input file.

## 23. Final Business Rules

All business rules must be implemented
exactly as documented.

Do not introduce undocumented filters,
calculations or mapping assumptions.

Do not change financial amounts to make
reconciliation pass.

The execution engine is responsible for
temporary script cleanup.

The independent output validator must
validate the final report before publication.

## 24. Business Assumptions

The following assumptions require confirmation
from the report owner:

- All amounts are INR.
- Amounts are reported without scaling.
- Inputs represent the requested monthly snapshot.
- Customer and branch names are normalized
  to uppercase.
- Missing credit mappings produce blank limits
  and blank percentages.
- Credit limits are unique by branch and customer.


## Mandatory DataFrame Column Ownership Rules

Each input DataFrame owns a specific set of columns.

### FBL5n DataFrame

- account
- business_area
- special_gl
- utilization

Numeric conversion applies only to utilization.

### VendorMaster DataFrame

- account
- customer

### BUMaster DataFrame

- business_area
- branch

### CreditLine DataFrame

- branch
- customer
- credit_line

Numeric conversion applies only to credit_line.

### Mandatory Processing Rules

- Never access credit_line from FBL5n.
- Never access utilization from CreditLine.
- Never perform numeric conversion across unrelated
  DataFrames using a common column list.
- Validate column existence before accessing it.
- Perform numeric conversion independently for
  each source DataFrame.
- credit_line becomes available in the consolidated
  DataFrame only after merging CreditLine.
- Calculate utilization percentage only after
  completing the required merges.
- Preserve blank credit limits.
- Reject invalid nonblank financial amounts.
- Never silently convert invalid amounts to zero.
