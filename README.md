# 📊 CSV Data Analyser

> **Load, explore, filter and aggregate any CSV — without writing a single line of code.**

A desktop data-analysis tool built with Python: dark-themed interface, automatic column typing,
type-aware filters, grouped aggregations, frequency tables and one-click export to CSV or Excel.

![Main view — loaded dataset, column-type badges and analysis panels](docs/screenshot.png)

| | | |
|:---:|:---:|:---:|
| **Filtered result** | **Group analysis** | **Value counts** |
| ![Filtered result](docs/screenshot1.png) | ![Group analysis](docs/screenshot2.png) | ![Value counts](docs/screenshot.png) |

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![CustomTkinter](https://img.shields.io/badge/GUI-CustomTkinter-1E3A5F)](https://github.com/TomSchimansky/CustomTkinter)
[![Tests](https://img.shields.io/badge/tests-53%20passed-brightgreen)](test.py)
[![License](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

---

## Table of contents

- [Why this project](#why-this-project)
- [Features](#features)
- [Quick start](#quick-start)
- [Usage](#usage)
- [How it works](#how-it-works)
- [Public API (`main.py`)](#public-api-mainpy)
- [Project structure](#project-structure)
- [Testing](#testing)
- [Roadmap](#roadmap)
- [Known limitations](#known-limitations)
- [Changelog](#changelog)
- [Author](#author)

---

## Why this project

Most CSV viewers only *display* data. This one **interprets** it:

- **Logic lives apart from the interface.** `main.py` is pure Python (no GUI import); `gui.py` only orchestrates it. Every rule can therefore be tested in a fraction of a second, without opening a window.
- **It survives dirty data.** Blank lines, ragged rows, extra delimiters, Excel-encoded files (BOM), empty cells and `n/a` / `null` / `nan` markers are handled instead of crashing.
- **Every number is reproducible.** Filters, counts and group averages are applied through the same audited functions that the test suite exercises.

---

## Features

| Area | Capability | Behaviour |
|---|---|---|
| **Load** | `📁 Load CSV File` | Reads any `.csv`, previews it, shows **Rows / Columns / Column Types** badges |
| **Typing** | Automatic | Each column becomes `numeric`, `text` or `unknown` (a single non-numeric value makes it `text`) |
| **Measure** | `Σ Average` | Ignores blanks and non-numeric cells → `None` when nothing is usable |
| | `⬆ Maximum` / `⬇ Minimum` | Returns one value **and** the full list of tied rows |
| | `# Count Values` | Frequency table `Value │ Count │ Share (%)` |
| **Explore** | `🔍 Search` | Exact match, case- and space-insensitive (not substring) |
| | `▽ Apply Filter` | `==` `!=` `>` `<` `>=` `<=` — numbers compared numerically, text compared as lower-cased strings |
| **Aggregate** | `📊 Group Analysis` | Average of a numeric column, grouped by any column |
| **Reset** | `↺ Reset Table` | Restores the originally loaded dataset in one click |
| **Export** | `📥 Export` → CSV **or** Excel | Exports the *currently displayed* result; Excel output is styled (header fill, white bold text, autofilter, frozen header, auto width) |

Every action reports its outcome directly in the button label (`Found: 3`, `Σ Average: 17.42`, `Invalid filter`, `No valid values`) — the app never fails silently and never crashes on an empty selection.

---

## Quick start

```bash
# 1. get the sources
git clone https://github.com/PHAREL-D/Csv_Data_Analyzer.git
cd Csv_Data_Analyzer

# 2. create an isolated environment (recommended)
python -m venv .venv
.venv\Scripts\activate        # Windows
# source .venv/bin/activate   # macOS / Linux

# 3. install the 3 runtime dependencies
pip install -r requirements.txt

# 4. launch
python gui.py
```

**Requirements:** Python ≥ 3.10 · `customtkinter` · `tksheet` · `openpyxl`
(`csv`, `math`, `os`, `tempfile` come from the standard library — nothing else to install.)

---

## Usage

1. Click **📁 Load CSV File** and pick a file — the bundled `students.csv` is a safe playground.
2. Check the **Column Types** badges: they tell you which columns Average / Min / Max can handle.
3. Choose a column in **Basic Calculations** → Average, Maximum, Minimum or Count Values.
4. Narrow the data down with **Search & Filter**, or summarise it with **👥 Group Analysis**.
5. `↺ Reset Table` anytime to go back to the source data.
6. **⬇️ Export** saves exactly what the preview shows — *what you see is what you export*.

---

## How it works

### Pipeline

```
CSV file ──▶ load_csv() ──▶ (rows, header) ──▶ detect_column_types() ──▶ {column: type}
                                  │                                          │
                                  ▼                                          ▼
                     average / extreme_value / extreme_rows      filter_data (type-aware)
                     search / grouped_average / count_by_column ──▶ GUI table ──▶ Export
```

The GUI keeps the **original dataset** (`self.liste` / `self.header`) as the single source of truth and treats the table as a *view* (`current_data` / `current_headers`). That is why re-running *Count Values* — or exporting right after it — always works.

### Design decisions worth knowing

| Decision | Rationale |
|---|---|
| Headers are normalised (`strip()` + `lower()`) at load time | `"City"`, `" city "` and `"city"` can never silently refer to two different columns |
| A shared missing-value vocabulary `"" / n/a / null / nan / unknown` | Statistics skip them instead of computing on garbage; `count_by_column` groups them under **`(empty)`** so `Count` always sums to the row count and `Share` totals 100 % |
| `average` / `extreme_*` return `None` when no value is usable | The interface shows a clear label instead of displaying a misleading `0` |
| `extreme_rows` returns **all** tied rows | A tie is a result, not an error to be resolved arbitrarily |
| `math.isfinite` guard on every conversion | `inf` / `nan` can never leak into a mean or a minimum |
| Defensive parsing in `load_csv` | `utf-8-sig` removes Excel's BOM; ragged lines emit a warning and are kept, not dropped; a missing or empty file returns `(None, None)` instead of raising |

---

## Public API (`main.py`)

| Function | Returns | Notable behaviour |
|---|---|---|
| `load_csv(path)` | `(rows, header)` \| `(None, None)` | Normalises headers; warns on short/long lines |
| `detect_column_types(rows, header)` | `dict` column → `numeric` \| `text` \| `unknown` | Missing values ignored during detection |
| `average(rows, column, header)` | `float` \| `None` | Skips missing / non-numeric / non-finite |
| `extreme_value(rows, column, header, "min"\|"max")` | `float` \| `None` | Raises on an unknown operation |
| `extreme_rows(rows, column, header, op)` | `list[list]` | Every tie is returned |
| `search(rows, header, column, value)` | `list[list]` | Exact, case- and space-insensitive |
| `filter_data(rows, header, column, operator, value, types)` | `list[list]` | Numeric: all 6 operators. Text: comparison operators too (lexicographic, case-insensitive). Missing values are excluded |
| `grouped_average(rows, header, group, value)` | `dict` group → average | Groups with no usable value are omitted |
| `count_by_column(rows, header, column)` | `dict` value → frequency | Case/space-insensitive **column** lookup; values lower-cased; blanks → `(empty)` |

> 💡 **Note:** automatic case-insensitive *column* resolution currently applies to `filter_data` and `count_by_column`. The other functions expect the exact header name as produced by `load_csv` — which is exactly how the GUI calls them.

---

## Project structure

```
Csv_Data_Analyzer/
├── gui.py               # Desktop UI (CustomTkinter + tksheet) — no calculation logic
├── main.py              # Analysis logic — no GUI import
├── test.py              # 53 tests, fixtures written to a temp directory
├── students.csv         # Sample dataset — safe to experiment
├── requirements.txt     # customtkinter · tksheet · openpyxl
├── .gitignore
├── docs/
│   ├── screenshot.png   # Main view
│   ├── screenshot1.png  # Filtered result
│   └── screenshot2.png  # Group analysis
├── LICENSE              # MIT
└── README.md
```

---

## Testing

```bash
python test.py                    # built-in runner → "53/53 tests passed"
python -m pytest test.py -v        # or under pytest (plain test_* functions)
```

The suite creates its own CSV fixtures in a temporary directory (no file left behind) and covers:

| Group | What is asserted |
|---|---|
| **A · Loading** | Header lower-casing/stripping, row count, blank cells, **BOM not polluting the first header**, missing file, empty file, header-only file, ragged lines kept with a warning, commas inside quoted fields |
| **B · Typing** | Numeric vs text detection, one entry per column |
| **C · Average** | Blank cells skipped, text column → `None`, decimals and negatives |
| **D · Extremes** | Ties preserved, min/max consistency between `extreme_value` and `extreme_rows` |
| **E · Search** | Exact match, substring not matched, case- and space-insensitivity, no-match |
| **F · Filters** | All 6 operators, equality on text, rejection of invalid operators and non-numeric operands, missing values never returned, source never mutated |
| **G · Counts** | Exact frequencies, column-name case tolerance, totals = row count, `(empty)` bucket, sentinel values (`n/a`, `NULL`, `unknown`, `NaN`), value lower-casing |
| **H · Groups** | Correct per-group averages, returns a `dict` |
| **I · Pipelines** | `filter → count`, `search → filter → count`, summary shape `[value, count, share]`, same operation run twice yields the same result |

---

## Roadmap

- [ ] Charts (histogram / bar chart) with matplotlib
- [ ] Sorting by clicking a column header
- [ ] Cross-column conditions (`AND` / `OR` filter builder)
- [ ] Undo history for successive filters
- [ ] Light / dark theme toggle
- [ ] Drag-and-drop a CSV onto the window
- [ ] Standalone executable (PyInstaller)
- [ ] CI with GitHub Actions (`python test.py` on every push)

---

## Known limitations

- **Search is an exact match**, not a "contains" search.
- **Filters/search handle one column at a time** — no combined criteria yet.
- **Case-insensitive column lookup is not universal** (only `filter_data` and `count_by_column` resolve it).
- **Values are lower-cased when counted**, so `"Paris"` and `"paris"` merge into one bucket (usually the desired behaviour).
- **Files are loaded fully into memory** — very large CSVs are not streamed.
- **`↺ Reset Table` restores the data**, not the text typed in the search/filter fields.

---

## Changelog

### v1.2 — documentation & test hardening
- 53-test suite with isolated temporary fixtures, including BOM, quoting and ragged-line cases
- README rewritten to match the real behaviour (functions, operators, `Share` definition)

### v1.1 — reliability pass
- Normalised headers, crash-free type-aware filtering with explicit errors
- `(empty)` bucket for missing values · guarded actions before a file is loaded · single source of truth for the table view

### v1.0 — first release
- Load, preview, type badges, average / min / max, search, filter, group average, CSV & Excel export

---

## Author

Built by **Youmbi Broyel Pharel** as a personal / portfolio project to practise structured Python, desktop GUI design and clean repository habits.

- GitHub: [@PHAREL-D](https://github.com/PHAREL-D)
- Project: [Csv_Data_Analyzer](https://github.com/PHAREL-D/Csv_Data_Analyzer)

Distributed under the [MIT License](LICENSE).
