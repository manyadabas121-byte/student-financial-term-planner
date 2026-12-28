# Verification matrix

This matrix records what was implemented and what still needs testing. It is based on the requirements and prototype checks in the Deliverable 3 report.

| ID | Requirement | Evidence in the workbook | Status |
| --- | --- | --- | --- |
| R1 | Produce an accurate dated financial projection | `Projection` uses a running balance across a 120-day horizon | Implemented; baseline checked |
| R2 | Give a conservative spending recommendation | `Dashboard` subtracts reserve, savings, bills, and expenses before the next confirmed payment | Implemented; missing-payment-date case still needs testing |
| E1 | Keep transaction entry efficient | `Entry` sheet, dropdowns, validation, and `AddTransaction` button | Implemented; five-user timing study not completed |
| E2 | Make the result easy to understand | Dashboard cards, reserve warning, first-shortfall date, graph, and `Guide` tab | Implemented; comprehension study not completed |
| T1 | Support categorized income and expenses | `Transactions` stores type and category | Implemented |
| T2 | Support financial goals | `Setup` stores savings target and contribution | Implemented |
| T3 | Provide recommendations | Dashboard spending guidance and warning states | Implemented |
| T4 | Use Excel techniques from the course | VBA, `SUMIFS`, `IF`, `MIN`, `MAX`, `INDEX`, `MATCH`, and validation | Implemented |
| T5 | Separate collection from analysis | `Setup`, `Entry`, `Transactions`, `Bills`, `Projection`, `Dashboard`, and `Guide` are separate | Implemented |
| T6 | Use editable cells and dropdowns | Entry and Setup provide editable fields and standardized choices | Implemented |
| T7 | Automate processing | VBA transfers a valid entry, clears the form, and recalculates formulas | Implemented; macro tested during development |

## Scenarios checked

### Baseline

Opening funds of $1,600 less a $200 reserve, $100 savings contribution, $545 in bills, and $85 in expenses produced $670 of available spending. The dashboard matched the manual calculation.

### Higher pressure

Increasing the reserve to $1,000 and adding a $1,500 tuition bill on February 1, 2027 produced $0 of available spending and a first projected shortfall on February 1, 2027. The comparison was not controlled because spending also changed from $85 to $175.

## Next test cases

- Confirm that a missing next-payment date produces the intended prompt.
- Test a negative or blank transaction amount.
- Test an unconfirmed income record and confirm that it is excluded from safe spending.
- Test a bill at the 120-day boundary.
- Run the planned five-user usability study for entry time and comprehension.
