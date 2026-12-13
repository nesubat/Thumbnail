# PDF Thumbnails for Excel

Puts artwork thumbnails from PDF files on a network drive next to job numbers in an open Excel workbook, with a clickable link to each PDF.

You select the job numbers in Excel and run the script. It finds each job's artwork PDF, draws small previews of its pages and places them **in the cells** beside the job numbers. When a job number appears more than once, the pages are shared out across those rows.

---

## Features

- **Works on the open workbook.** It connects to the Excel window you're using. The file can be saved anywhere, or not saved at all.
- **Vertical or horizontal layouts.** Job numbers can run down a column or across a row.
- **Thumbnails placed in cells** (Excel's *Place in Cell*), so they move and sort with the row. If your Excel doesn't support that, they're placed over the cell instead.
- **Several pages in one cell** are arranged in the grid that fills the cell best. Pages are turned 90° when that makes them clearly bigger, and each one is labelled p1, p2 and so on.
- **Shares pages out using a Sets column or row.** For example, "Set of 2" gets 2 pages, and blank sets split what's left equally.
- **Fast on large PDFs (200 MB+).** It only reads the pages it needs, at low resolution, and caches them on the PC. Later runs only touch new or changed PDFs.
- **Highlights problems.** A job number that appears several times is marked amber. A page count that doesn't add up is marked CHECK in pink. A missing PDF is shown in red.
- **Cleans up job numbers.** It removes stray and non-breaking spaces, line breaks and invisible characters, turns long dashes into `-`, and makes letters upper case.
- **Splits merged cells.** A job number merged over several cells is split and the number is written into every cell.
- **Safe to re-run.** It finds the Thumbnail and Links columns or rows from an earlier run, warns you, and replaces them instead of adding more.

---

## Requirements

- Windows with Microsoft Excel. *Place in Cell* needs Excel 365 or Excel 2024.
- Python 3.9 or later.
- Access to the drive that holds the artwork, for example a mapped `P:` drive.

```bash
py -m pip install -r requirements.txt
```

or

```bash
py -m pip install pymupdf pillow pywin32
```

---

## Usage

1. Open the workbook in Excel.
2. **Select all the job-number cells** you want done, for example `C3:C40` or `B5:M5`. Only the selected cells are used, and blank cells are skipped.
3. Run:

```bash
py pdf_thumbs.py v      # vertical: job numbers run down a column
py pdf_thumbs.py h      # horizontal: job numbers run across a row
py pdf_thumbs.py help   # show the full help
```

`vertical` and `horizontal` also work, and running with nothing after the file name does vertical.

A popup shows what the script found and what it will change. Click **Yes** to continue. When it finishes, a summary shows how many thumbnails were placed, how many need checking and how many weren't found.

> Save the workbook as **.xlsx** afterwards. Pictures in cells are lost in .xls and .csv files.

---

## Layouts

### Vertical

Sets are read from the column **to the right** of the job numbers. Two new columns, **Thumbnail** and **Links**, are inserted after the sets column.

| Job number  | Sets     | Thumbnail | Links                          |
|-------------|----------|-----------|--------------------------------|
| J456789-01  | Set of 2 | 🖼️        | Kind 1 of 4 - p1-2 - open PDF  |
| J456789-01  | Set of 4 | 🖼️        | Kind 2 of 4 - p3-6 - open PDF  |
| J456789-01  |          | 🖼️        | Kind 3 of 4 - p7 - open PDF    |
| J456789-01  |          | 🖼️        | Kind 4 of 4 - p8 - open PDF    |

### Horizontal

Sets are read from the row **below** the job numbers. Two new rows, **Thumbnail** and **Links**, are inserted **above** the job numbers. Their labels go in the cell to the left of the first job number.

|           |                 |                 |                |                |
|-----------|-----------------|-----------------|----------------|----------------|
| Thumbnail | 🖼️              | 🖼️              | 🖼️             | 🖼️             |
| Links     | Kind 1 of 4 - p1-2 | Kind 2 of 4 - p3-6 | Kind 3 of 4 - p7 | Kind 4 of 4 - p8 |
| Job       | J456789-01      | J456789-01      | J456789-01     | J456789-01     |
| Sets      | Set of 2        | Set of 4        |                |                |

---

## How pages are shared out

| Situation | Result |
|---|---|
| Job appears **once** | All pages of the PDF go in that cell. If its set says a different page count, it's marked CHECK. |
| Job appears **several times** | Pages are given out in order, top to bottom or left to right. |
| Row has a clear set (`Set of 2`, `4`) | That row gets that many pages. |
| Row's set is blank or unclear | The pages that are left are shared equally among these rows. |
| Pages don't share out exactly | Every row shows **all** pages and is marked **CHECK**. |

Examples:

- 8 pages with sets `Set of 2, Set of 4, blank, blank` gives p1-2, p3-6, p7, p8.
- 10 pages over 5 rows with no sets gives p1-2, p3-4, p5-6, p7-8, p9-10.
- 7 pages over 5 rows with no sets gives CHECK.

Pages are only shared among the cells you **selected**.

---

## Finding the PDF

By default, a job's artwork is expected at:

```
P:\<job number>\Client\PDF\Single-Section_0
```

This can be a folder of PDFs or a file called `Single-Section_0.pdf`.

- **Bare job numbers** such as `J486586`: if that folder doesn't exist, the script tries `J486586-*` folders. It only uses one if exactly one of them has a PDF.
- **Several PDFs in a folder:** the newest is used, and this is noted in the Links cell.

---

## Configuration

The settings are at the top of `pdf_thumbs.py`:

| Setting | Default | Purpose |
|---|---|---|
| `PATH_TEMPLATE` | `P:\{job}\Client\PDF\Single-Section_0` | Where a job's artwork lives. `{job}` is replaced by the job number. |
| `DRIVE_ROOT` | `P:\` | Folder searched for `<job>-*` when the job number is bare |
| `ROTATE_TO_FIT` | `True` | Turn pages 90° when that fills the cell better |
| `MIN_ROW_HEIGHT_PT` | `90` | Minimum height of thumbnail rows. Rows are never made smaller. |
| `MIN_COL_WIDTH_PT` | `130` | Minimum width of thumbnail columns. Columns are never made smaller. |
| `PAGE_RENDER_PX` | `600` | Resolution of each cached page |
| `MAX_IMAGE_PX` | `900` | Long side of the picture placed in a cell |
| `JPEG_QUALITY` | `85` | Quality of the placed pictures, which affects workbook size |
| `WORKERS` | `4` | Number of PDFs processed at the same time |
| `CACHE_DIR` | `%LOCALAPPDATA%\PdfThumbCache` | Where page previews are cached. It's safe to delete. |

---

## Troubleshooting

**"Couldn't find Excel with a workbook open"**
- Click into Excel once, then run the script again.
- The terminal and Excel must both be "Run as administrator", or both not.
- End leftover **Excel** background processes in Task Manager.
- If several Excel windows are open, the script lists them in the terminal and asks which one to use.

**Script can't connect even though Excel is open:** you may be typing in a cell. Press Enter or Esc first.

**Pictures sit over the cells instead of in them:** your Excel version doesn't support *Place in Cell* from scripts. The pictures are still sized to fit and move with the cells.

**Something is marked CHECK:** the PDF's page count doesn't match the sets or the number of rows. Open the PDF from the Links cell and adjust the sets.

---

## Notes

- Splitting merged cells and inserting columns or rows can't be undone with Ctrl+Z. Work on a copy if you need the original layout.
- Job numbers are cleaned up only for finding the PDFs. The text in your cells is left as it is.
- The previews are low-resolution and for visual reference only. They aren't colour-accurate proofs.
