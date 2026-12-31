# 📊 Pixel Sheets Guide (`.xlsx` Multi-Sheet Spreadsheets)

**Pixel Sheets** is a full multi-sheet spreadsheet studio with **32+ real spreadsheet formulas**, **cross-sheet references**, **interactive Pivot Tables**, **Bar/Line/Pie SVG charts**, and open **`.xlsx`** workbook import/export!

![Pixel Sheets Workspace](./images/sheets.png)

## Multi-Sheet Workbooks
- Use the bottom sheet tabs (`📄 Sales`, `📄 Summary`, **`+ Add Sheet`**, **`🗑 Delete Sheet`**) to organize data across multiple tabs.
- Reference cells on another sheet using `SheetName!Cell` syntax (e.g., `=Sales!B6` or `=SUMIF(Sales!A2:A5,"Drinks",Sales!B2:B5)`).
- **💾 Save .xlsx** exports every sheet tab into a multi-sheet `.xlsx` workbook, and **📂 Open .xlsx** imports all tabs!

## Complete Supported Formula Library (32+ Functions)
- **Math & Statistics**: `SUM`, `AVERAGE`/`AVG`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `MEDIAN`, `PRODUCT`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `ABS`, `SQRT`, `POWER`, `MOD`, `INT`, `PI`
- **Conditional & Logical**: `IF`, `AND`, `OR`, `NOT`, `IFERROR`, `SUMIF`, `COUNTIF`, `AVERAGEIF`
- **Text**: `CONCAT`, `UPPER`, `LOWER`, `TRIM`, `LEN`, `LEFT`, `RIGHT`, `MID`, plus `&` concatenation
- **Lookup**: `VLOOKUP`, `INDEX`, `MATCH`
- **Financial**: `PMT(rate, nper, pv)` (loan payment), `FV(rate, nper, pmt, pv)` (compound savings future value)

## Pivot Tables, Sorting & Charts
- Click **🔄 Pivot Table** to group rows by any column (`A–H`) and summarize values by **SUM**, **AVG**, or **COUNT**!
- Click **↕ Sort A→Z** to alphabetize data rows cleanly.
- Toggle the live chart between **Bar**, **Line**, and **Pie** views!
