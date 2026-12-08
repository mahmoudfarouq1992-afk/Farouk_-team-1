> **Private repository:** This folder may contain team performance and visit data. Keep the repository private and do not add credentials, cookies, or tokens.

# Manager day-plan sheet generator

Builds the single-page manager sheet (one day, one row per medical rep) from the
reps' day-by-day plan workbook, then renders a landscape PNG screenshot of it.

Two scripts:

| file | what it does |
| --- | --- |
| `build_manager_plan.py` | reads the plan workbook, writes the manager sheet for one date |
| `render_plan_screenshot.py` | renders any sheet xlsx to a single landscape PNG |

## Inputs

Both live in the same folder as the scripts:

- `plan-sheet.xlsx` - the reps' plan, one worksheet per rep (`hamdy`, `mounir`,
  `Tawfeek`, `adel`, `Hesham`, `Ahmed`). Columns: A date, B day, C rep name,
  D AM time, E AM pharmacy, F AM accounts, G PM time, H PM pharmacy, I PM area.
  Dates run down from row 3; Thursday and Friday have no rows.
- `manager-sheet-template.xlsx` - the sheet as the manager receives it, used as
  the layout/style template. Row 3 holds the headers (date, day, Rep Name,
  time, AM pharmacy, Am, Time, PM pharmacy, PM); rows 4-9 are the reps in this
  order: Hamdy, Mounir, Tawfeek, Adel, Hesham, Ahmed; row 10 is the Objective
  row.

## Usage

```bash
python3 build_manager_plan.py 2026-12-08 /tmp/manager-plan-08-dec.xlsx
python3 render_plan_screenshot.py /tmp/manager-plan-08-dec.xlsx /tmp/manager-plan-08-dec.png
```

`build_manager_plan.py` prints every value it wrote per rep, plus `BLANK`,
`MISSING` and `SWAP FIXED` notes, so a run can be checked without opening the
file.

## How it works

The template's `styles.xml` carries a font `family` value above what openpyxl
accepts, so `load_workbook` fails on it. The generator therefore copies the
template byte-for-byte and rewrites only the cells it needs inside
`xl/worksheets/sheet1.xml`, keeping each cell's existing style index. Number
cells stay numbers, text goes in as inline strings, and everything else in the
package is untouched.

The screenshot renderer makes a throwaway copy with a landscape fit-to-one-page
page setup, converts it to PDF with LibreOffice, rasterises page 1 with
`pdftoppm`, and trims the white margin. The delivered workbook keeps its own
print settings.

## Rules baked in

- Rep names on the Objective row are written in English (Mounir, Hamdy, Adel,
  Hesham, Tawfeek, Ahmed), never Arabic.
- Time cells that arrive as text (`10,5`) are normalised to numbers (`10.5`) so
  they right-align like the rest.
- Mounir's plan rows have his PM time and PM pharmacy swapped in the source
  sheet (the time column holds a name, the pharmacy column holds a number).
  The generator detects this and writes them in the same order as the other
  reps: PM time, PM pharmacy, PM area.
- Blank plan cells stay blank. Nothing is filled in by guesswork.

## Source-data quirks worth knowing

- `long` and `meeting` appear as literal values in some reps' AM cells (Adel
  especially). They are copied as-is; they look like shorthand for a
  long-visit day or a team meeting.
- Saturday and Sunday rows are often half filled (one half of the day empty).
- The Objective row is the manager's own row: the time cell stays empty, the
  AM and PM name cells carry whoever he is out with, and the cell to the right
  carries a one-word label.
