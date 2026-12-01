# Sales report automation

**Problem:** A shop exports sales from 5 places (two tills, a webshop, a market stall, and a staff spreadsheet). Every file uses different column names, date formats and decimal separators, and some contain duplicate rows. Someone spends 1–2 hours every week copying them into one report by hand.

**Solution:** One command merges all exports into a clean, formatted Excel report in about 2 seconds.

```
python merge_report.py input/ sales_report.xlsx
```

```
Read 162 rows from 5 files -> 138 clean rows (24 blanks/duplicates removed)
Total revenue: 112,993.00
Report saved to sales_report.xlsx
```

## What it handles
- Different column names (`Qty`, `quantity`, `Amount`, `Antal` → `quantity`)
- 5 date formats (`2026-11-02`, `02/11/2026`, `02.11.2026` and so on)
- Comma and semicolon separated files, and decimal commas (`189,00`)
- Inconsistent product spelling (`GRINDER`, ` grinder `)
- Duplicate rows from double exports, and blank lines

## The report
| Sheet | Contents |
| --- | --- |
| Summary | Units and revenue per product, with a bar chart |
| By source | Revenue per till, shop or channel |
| By week | Revenue per ISO week |
| All sales | Every cleaned row, sorted by date |

<!-- Add a screenshot of the Summary sheet here: ![Summary](screenshot.png) -->

## Run it yourself
```
pip install -r requirements.txt
python make_sample_data.py   # creates 5 messy sample files in input/
python merge_report.py
```

**Har du brug for noget lignende?** Fast pris fra 1.800 kr., klar på få dage. [Skriv til mig](mailto:johanasgerpryds@gmail.com) · 30 25 35 93 · Kolding
