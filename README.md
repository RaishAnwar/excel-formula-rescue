# Excel Formula Rescue

Your sheet shows #REF!, #VALUE!, or a total you cannot trust. I find the exact broken formula, fix it, and prove the new total reconciles.

This is a self-built demo with fictional data. It is not client work.

## Proof in this repo

- `excel-formula-rescue-demo.xlsx` with 60 fictional orders and 4 planted formula bugs
- BROKEN sheet: wrong VLOOKUP column (#VALUE!), deleted-column #REF!, SUMIFS with refunds included (total inflated to $13,564.98), text-date criteria returning 0
- FIXED sheet: INDEX + MATCH lookup, guarded discount total, paid-only revenue $8,958.69, November paid revenue $4,907.81
- CHECKS sheet: 5 reconciliation checks, all PASS after recalculation
- `verify_workbook.py` recalculates the workbook and asserts every check passes

Run it:

```bash
python3 verify_workbook.py
# PASS 5/5 checks, paid total 8958.69 November 4907.81 paid orders 42
```

## What I fix

VLOOKUP, XLOOKUP, INDEX/MATCH, SUMIF, SUMIFS, COUNTIFS, IF and nested IF, date criteria, #REF! / #VALUE! / #N/A errors, duplicate counting, and totals that do not match the source data.

## How it works

Send the file (or a copy with sensitive columns removed), tell me which cell is wrong and what the right answer should be. I return the fixed file with a short note on what was broken and a check cell so you can verify the total yourself.

Free sample: message me one broken formula and I will tell you the cause before you order.
