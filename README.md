# xltool

**Stop cleaning spreadsheets by hand.**

`xltool` is a single-file CLI that does the four things that eat your week: merge tables, remove duplicates, convert formats, and report on data quality. No Excel. No formulas. Three commands.

```bash
# merge three months of export files (column names auto-aligned, source marked)
python xltool.py merge -i jan.csv feb.csv mar.csv -o all.xlsx

# remove duplicates by business key
python xltool.py dedupe -i all.xlsx -k order_id -o clean.xlsx

# quality report: rows, missing values, duplicate rows
python xltool.py report -i clean.xlsx
```

---

## Why this exists

Every month the same ritual: pull a dozen department spreadsheets, reconcile column names that don't match, find the same order entered twice, discover a column nobody filled in.

Doing it by hand takes an hour and guarantees mistakes. `xltool` turns it into three commands and gives you the same numbers every time.

---

## Commands

| Command | What it does | Details |
|---|---|---|
| `merge` | Combine multiple tables | Aligns columns by name, fills missing columns with blanks, adds a `__source_file` column |
| `dedupe` | Remove duplicates | By key column(s) or whole row; keep first or last |
| `convert` | Format conversion | Excel ↔ CSV, handles CJK encodings (utf-8-sig / gbk) |
| `report` | Data overview | Row/column counts, per-column missing values, duplicate rows |

---

## Install

```bash
pip install pandas openpyxl
```

One dependency. Python 3.8+.

---

## What it looks like running

```
$ python xltool.py merge -i jan.csv feb.csv mar.csv -o all.xlsx
  read jan.csv                        44 rows x 5 cols
  read feb.csv                        52 rows x 6 cols
  read mar.csv                        44 rows x 5 cols

  merged: 140 rows -> 128 after removing 12 exact duplicates
  wrote all.xlsx

$ python xltool.py dedupe -i all.xlsx -k order_id -o clean.xlsx
  dedupe by order_id: 128 -> 120 rows (8 removed)
  wrote clean.xlsx

$ python xltool.py report -i clean.xlsx

  file: clean.xlsx
  shape: 120 rows x 7 cols
  exact duplicate rows: 0

  columns:
    name                    filled   missing   dtype
    order_id                120      0         str
    customer                120      0         str
    product                 120      0         str
    quantity                120      0         int64
    unit_price              120      0         int64
    __source_file           120      0         str
    notes                   17       103       str
```

---

## Design notes

**1. Column sets don't have to match**

January and March have 5 columns; February has a sixth (`notes`). `merge` aligns by column name via `concat(sort=False)`, so nothing shifts out of place.

**2. CJK encodings handled**

CSV files here come in `utf-8-sig`, `gbk`, and plain `utf-8`. The tool tries each in order, and writes `utf-8-sig` so Excel opens the output without mojibake.

**3. Two layers of de-duplication**

- `merge` drops **exact** duplicate rows (the "someone uploaded the same file twice" case)
- `dedupe` then removes duplicates by **business key** (`order_id`), which catches the same order entered by two people

**4. Errors that name the fix**

```
Column not found: order_no
Available columns: order_id, customer, product, quantity, unit_price, __source_file, notes
```

---

## Structure

```
xltool/
├── xltool.py           # main program (~200 lines, single file)
├── requirements.txt
├── examples/           # sample monthly sales data
└── make_examples.py    # regenerates the sample data and runs the tool end to end
```

---

## Roadmap

- Split one table into many by a column value
- Join tables on a key (orders + customers)
- Scheduled daily merge + report

---

## License

MIT
