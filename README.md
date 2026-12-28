# Student Financial Term Planner

![Excel](https://img.shields.io/badge/Excel-macro%20enabled%20workbook-217346?style=flat-square&logo=microsoftexcel&logoColor=white)
![Project](https://img.shields.io/badge/project-MSE%20100%20Deliverable%203-2563eb?style=flat-square)
![Status](https://img.shields.io/badge/status-prototype%20tested-0f766e?style=flat-square)

The Student Financial Term Planner is an Excel-based tool for planning income, expenses, bills, savings, and emergency funds across an academic term. It is designed around a simple problem: a student's bank balance is not always the same as the amount they can safely spend.

Upcoming rent, tuition, groceries, unpaid bills, savings contributions, and an emergency reserve may already account for part of the balance. This workbook turns those commitments into a dated projection and gives the user a more conservative spending figure.

## What the tool does

- Projects a running balance over a 120-day planning horizon.
- Separates confirmed income from expenses, bills, and savings commitments.
- Calculates available spending before the next confirmed payment.
- Protects a user-defined emergency reserve and savings contribution.
- Identifies the first projected cash-shortfall date.
- Shows a reserve warning when the balance approaches the protected amount.
- Accepts transactions through an entry sheet with dropdowns and validation.
- Uses a VBA button to transfer a valid entry into the transaction table and recalculate the outputs.
- Provides a line graph for projected balance and emergency reserve across the term.

The workbook is a planning aid, not financial advice. It depends on the accuracy of the user's inputs and cannot predict unexpected changes in income or expenses.

## Workbook tabs

| Tab | Purpose |
| --- | --- |
| `Dashboard` | Main outputs, spending guidance, reserve status, first shortfall date, and chart |
| `Setup` | Opening funds, savings target, contribution, emergency reserve, and planning controls |
| `Entry` | User-friendly transaction entry form with dropdowns and the `AddTransaction` button |
| `Transactions` | Stored income and expense records with type, category, amount, date, and confirmation status |
| `Bills` | Dated bills and upcoming financial commitments |
| `Projection` | Daily running balance and reserve comparison across the 120-day horizon |
| `Decision Matrix` | Alternative design comparison from the earlier project stage |
| `Guide` | Instructions, limitations, and notes about using the workbook safely |

## Main calculation

The baseline available-spending calculation is:

```text
Available spending = opening funds
                     - emergency reserve
                     - savings contribution
                     - bills before the next payment
                     - expenses before the next payment
```

The workbook uses `SUMIFS`, `IF`, `MIN`, `MAX`, `INDEX`, `MATCH`, data validation, and VBA. Confirmed dated records feed the projection, and the dashboard reads from the projection rather than repeating the same logic in several places.

## Prototype checks

### Baseline scenario

The baseline test used:

| Input | Amount |
| --- | ---: |
| Opening funds | $1,600 |
| Emergency reserve | $200 |
| Savings contribution | $100 |
| Bills before next payment | $545 |
| Expenses before next payment | $85 |

The expected available spending was:

```text
$1,600 - $200 - $100 - $545 - $85 = $670
```

The dashboard displayed $670, matching the manual calculation.

### Higher-pressure scenario

The reserve was increased to $1,000 and a $1,500 tuition payment was added for February 1, 2027. The dashboard showed $0 available spending and identified February 1, 2027 as the first projected shortfall date.

This was a development-stage stress check, not a controlled experiment. Spending before the next payment also changed from $85 to $175, so the result should be interpreted as a scenario demonstration rather than a clean one-variable comparison.

## Design decisions

- A worksheet-based entry form was used instead of a separate VBA UserForm to keep the workbook practical on desktop Excel for Mac.
- The projection was extended from 62 days to 120 days so that a student can see further-term commitments such as tuition.
- Dropdowns and validation were added for transaction type, category, date, amount, and confirmation status.
- The dashboard separates reserve warnings from cash-shortfall warnings. A reserve being used does not automatically mean that a payment cannot be made.
- A specific shortfall date was added so the user has a clear point to investigate rather than only seeing a general warning.

## Limitations

- The workbook requires desktop Excel with VBA enabled for the `AddTransaction` workflow.
- Results are only as reliable as the income, expense, bill, and confirmation records entered by the user.
- The projection has a fixed 120-day horizon and a fixed transaction capacity.
- The current design does not classify expenses as essential or discretionary.
- It does not model work hours, academic workload, shared obligations, or scenario comparisons.
- Bills should not be entered twice.
- The planned five-user usability study was not completed, so the entry-time and comprehension targets remain unverified.

## Future improvements

The most useful next steps would be scenario comparison, essential-versus-discretionary expense categories, a financial-feasibility indicator, and a shared-obligation warning. A future version could also include work hours and academic workload so a financially feasible plan can be checked against a student's available time.

## Files in this repository

```text
student-financial-term-planner/
├── README.md
├── deliverables/
│   └── student-financial-term-planner-report.pdf
├── docs/
│   └── verification-matrix.md
└── workbook/
    └── student-financial-term-planner.xlsm
```

Open the `.xlsm` file in desktop Excel to use the VBA entry button. The PDF is the written Deliverable 3 report, including the design rationale, prototype testing, impact discussion, ethics, sustainability trade-offs, and future improvements.

The [verification matrix](docs/verification-matrix.md) separates implemented requirements from checks that still need to be run.

## Responsible use

The workbook contains financial-planning logic, so it should be treated as private when real information is entered. Use anonymized demonstration data in shared copies, protect the file appropriately, and do not treat the spending recommendation as a substitute for financial counselling or emergency support.

## Author

Created by Manya Dabas for MSE 100 Deliverable 3.
