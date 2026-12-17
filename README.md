# Why did Ganjlik miss its profit budget?

https://github.com/user-attachments/assets/5f3498be-763a-49e5-b8a0-f4617e1c3ece

Compare budgeted and actual profit in [Excel](output/budget_vs_actual.xlsx), break down the gap by month in a [PivotTable](output/monthly_pivot.xlsx), or reconcile the two ledgers with [Power Query](variance.pq).

**Synthetic data.** Four café branches, January through June. All amounts are in AZN. The generator simulates weaker sales at Ganjlik and higher ingredient costs from April. The exercise measures how much each line contributes to the profit gap.

| Profit | Budget | Actual | Difference |
|---|---:|---:|---:|
| Ganjlik | 51,000.00 | 27,649.08 | −23,350.92 |
| All four branches | 219,360.00 | 184,603.15 | −34,756.85 |

Ganjlik accounts for **67.2% of the total shortfall**. Its sales fell 19,668.51 below budget and costs exceeded plan by 3,682.41. Start by checking daily transactions and average ticket size. Across all branches, second-quarter ingredient costs exceeded plan by 11,555.07. Purchase prices and quantities would help distinguish supplier price changes from waste or a different product mix.

## Check the figures in Excel

1. Open [budget_vs_actual.xlsx](output/budget_vs_actual.xlsx) in Microsoft 365 or Excel 2021. On **Summary**, keep B2 at 1 and B3 at 6. Recalculate the workbook. H10 shows the overall profit variance rounded to whole AZN, and I10 shows −15.8%.
2. On **By account**, select **Ganjlik** in B1. Check that B6 and C6 resolve to **Ingredients** and **Cost** using XLOOKUP. A formula error here points to a lookup or compatibility issue.
3. Change Summary B2 to 4. For April–June, By account D6 should show 35,400 and E6 should show 38,651 rounded. F6 is a positive cost overrun of 3,251, so G6 should read **No**. Restore B2 to 1 for the full period.

Keep both month numbers between 1 and 6, with the first no later than the last. The formulas use the supplied row ranges.

## Explore the source data

- **PivotTable.** Open [monthly_pivot.xlsx](output/monthly_pivot.xlsx) and select **Monthly pivot**. Expand account 5000 to compare branch costs by month. The pivot uses all six months irrespective of the Summary inputs. Income and expense entries both carry positive amounts, so grand totals are hidden.
- **Power Query.** In the base workbook, paste [variance.pq](variance.pq) into the Advanced Editor of a blank Excel query. Load to a new worksheet. Expect 168 branch–month–account rows. Sum **Profit impact AZN** across all rows to reconcile the full-period difference of −34,756.85. This column reverses the sign of cost overruns. The query is supplied separately.

## Reproduce and test

Run these read-only checks against the two supplied workbooks with standard Python.

```sh
python -m unittest discover -s tests -v
```

The tests compare formulas across both workbooks, check 14 XLOOKUP references against the account table, and independently sum the source rows to verify saved pivot values and branch profits. Python checks do not run the Microsoft Excel calculation engine or Power Query. The steps above describe the remaining Excel checks.

To regenerate the **base** workbook only, use the following commands. The pivot workbook is a separate snapshot. If the ledger changes, update the pivot source and refresh it in Excel before reconciling the files again.

```sh
python -m pip install -r requirements.txt
python make_workbook.py
```
