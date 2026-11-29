# Credit Utilization Business Rules

## Source Mapping

FBL5n:
- Account
- Amount in Local Currency
- Special G/L Ind

VendorMaster:
- Account
- Customer Name

BUMaster:
- Account
- Branch Name

CreditLine:
- Branch
- Company Name
- Approved Credit Line Amt for FY

## Filtering

Exclude Special G/L Ind = T.

## Aggregation

Group Amount in Local Currency by Account.

## Mapping

1. Join FBL5n and VendorMaster by Account.
2. Join FBL5n and BUMaster by Account.
3. Match credit limits using Branch and Company Name.

## Calculation

Credit Line = Approved Credit Line Amt / 1000000

Utilization = Sum of Amount in Local Currency / 1000000

Utilization Percentage = Utilization / Credit Line

## Validation

- Reject missing account values.
- Reject ambiguous master data mappings.
- Reject unmatched credit limits.
- Reconcile source and output totals.
- Flag zero or negative credit limits.

## Output

Branch
Customer (Open Credit)
Credit Line
Utilization
%
Remark
