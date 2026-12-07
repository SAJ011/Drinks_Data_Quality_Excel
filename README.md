# Drinks Data Quality Project (Excel)

A small Excel project built to practise a **data ingestion and quality-check workflow** on drinks-style market data: bringing in reference data, calculating year-on-year change, flagging suspicious rows, reconciling totals, and writing up findings for an analyst.

> **Note:** all data in this workbook is **synthetic practice data**, made up for learning. It is not real market data and does not come from any company or data provider. Volumes are in thousands of 9-litre cases.

## The dataset

- **40 rows**: 10 markets × 4 categories (Spirits, Wine, Beer, RTD)
- Volumes for **2024 and 2025**
- A separate **Markets** reference table mapping each market to its region
- Three data problems were planted in the raw data to be found during checking

## What I built

| Step | What | Excel features |
|---|---|---|
| 1 | Converted the raw data to a named Table (`tblDrinks`) | Excel Tables, structured references |
| 2 | Added **Region** from the reference table, with a "Not found" fallback | `XLOOKUP` |
| 3 | Calculated **year-on-year change %**, keeping missing values blank so they don't show as a false −100% | `IF` |
| 4 | Added a **Flag** column: `OK`, `Check` (moved more than 30% either way) or `Missing` | Nested `IF`, `ABS`, conditional formatting |
| 5 | Built **check totals** by region and reconciled them to the grand total | `SUMIFS`, `SUM` |
| 6 | Built a **pivot table** (Region × Category) with a Flag filter | PivotTable |
| 7 | **Cross-checked** the pivot totals against the SUMIFS totals | Reconciliation |
| 8 | Wrote up **findings** with likely cause and action for each flagged row | Findings sheet |

### Key formulas

```excel
Region:     =XLOOKUP([@Market], Markets!$A$2:$A$11, Markets!$B$2:$B$11, "Not found")
Change_%:   =IF([@[Volume_2025]]="", "", [@[Volume_2025]]/[@[Volume_2024]]-1)
Flag:       =IF([@[Volume_2025]]="", "Missing", IF(ABS([@[Change_%]])>0.3, "Check", "OK"))
Check total:=SUMIFS(tblDrinks[Volume_2025], tblDrinks[Region], $I4)
```

## Findings

| Market & category | What I found | Likely cause | Action |
|---|---|---|---|
| Spain, Wine | 98.9 → 9.9 (−90%); other Spain categories moved only −5% to +2% | Probably a slipped decimal point | Hold back; ask the source to confirm |
| Brazil, Spirits | No 2025 value submitted | Missing from the file | Hold back; request the figure; leave blank, not 0 |
| Nigeria, RTD | 34.4 → 52.3 (+52%); other Nigeria categories moved −2% to +9% | Could be real growth (RTD is a fast-growing category) or an error | Raise with the market analyst before loading |

## Reconciliation

- SUMIFS regional totals = grand total = pivot table total: **16,821.9**
- With the pivot filtered to `OK` rows only: **16,759.7** (the flagged rows removed)

## What I learned

- **A formula can run without errors and still be wrong.** A misspelt region label ("Asian Pacific") made a whole region total 0 with no error message. The check total caught it.
- **Missing is not zero.** Treating a blank as 0 would have shown a false 100% collapse.
- **Check one method against another.** The SUMIFS totals and the pivot table had to agree before I trusted either.
- **A flag tells you where to look, not what the answer is.** Spain looked like an entry error; Nigeria might be genuine. Each needed a different action, and no figure was changed on a guess.

## Files

- `Drinks_Project.xlsx`: sheets `Data`, `Markets`, `Pivot`, `Findings`
