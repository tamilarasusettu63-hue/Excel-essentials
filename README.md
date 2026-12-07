# Excel Essentials – Clean a Messy Sales Sheet

**Module:** Data Analytics, Module 3 (Level 1)
**Tools used:** Microsoft Excel / Google Sheets

## What I did
I took a messy sales sheet and cleaned it step by step.

1. **Removed duplicates:** the raw sheet had 15 rows. 3 rows were repeated orders (ORD-1001, ORD-1002, ORD-1003), so I removed them. 12 rows were left.
2. **Fixed the dates:** dates were written in four different styles (`12-03-2025`, `March 13, 2025`, `2025/03/14`, `15 Mar 2025`). I turned them into real dates and used one format: `DD-MMM-YYYY`.
3. **Split columns:** I removed extra spaces, fixed the capital letters, and split `Customer Name` into `First Name` and `Last Name`.
4. **Used VLOOKUP:** I joined the sales data with the `Products` sheet to bring in `Product Name` and `Unit Price`:
   `=VLOOKUP(E2,Products!$A$2:$C$7,2,FALSE)`
5. **Added a Total column:** `Total = Unit Price × Quantity`, and a grand total at the bottom with `SUM`.

## What I learned
- Remove Duplicates keeps the first row and deletes repeats, so I should always keep a "before" copy.
- A date is only a real date if Excel can calculate with it. Text dates sort and filter wrongly.
- Text to Columns and TRIM make names clean and easy to split.
- VLOOKUP needs `FALSE` at the end for an exact match, and the lookup value must be in the first column of the table.
- A lookup formula joins two tables, so I do not have to type prices by hand.

## Files
| File | What it is |
|---|---|
| `sales_before.xlsx` | Original messy sheet |
| `sales_after.xlsx` | Cleaned sheet with formulas |
| `screenshots/` | Proof images (before, after, formulas, lookup table) |

## Screenshots
**Before (messy):**
![Before](screenshots/01_before_messy_data.png)

**After (clean):**
![After](screenshots/02_after_clean_data.png)

**VLOOKUP and Total formulas:**
![Formulas](screenshots/03_vlookup_formulas.png)

**Products lookup table:**
![Products](screenshots/04_products_lookup_table.png)
