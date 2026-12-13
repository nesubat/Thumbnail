r"""
pdf_thumbs.py - put artwork thumbnails from the P: drive next to job numbers in Excel.

USAGE
  py pdf_thumbs.py v   (or vertical)     job numbers run DOWN a column
  py pdf_thumbs.py h   (or horizontal)   job numbers run ACROSS a row
  py pdf_thumbs.py help                  show this help
  (no word = vertical)

ONE-TIME SETUP
  py -m pip install pymupdf pillow pywin32

BEFORE RUNNING
  1. Open the workbook in Excel (it can be saved anywhere, or not saved yet).
  2. Select ALL the job-number cells you want done (e.g. C3:C40 for vertical,
     B5:M5 for horizontal). Only the selected cells are used; blank cells in
     the selection are skipped. If the selection cuts through a merged job
     cell, it is widened to cover the whole merged cell.
  3. Don't be typing in a cell. Save as .xlsx afterwards (pictures in cells are
     lost in .xls / .csv).

LAYOUT - VERTICAL
       C (job)       D (sets)     E (new)      F (new)
       Job number    Sets         Thumbnail    Links
       J456789-01    Set of 2     [image]      Kind 1 of 4 - p1-2 - open PDF
  - Sets are read from the column RIGHT NEXT TO the job numbers.
  - Two columns, "Thumbnail" and "Links", are inserted after the sets column.

LAYOUT - HORIZONTAL
       Thumbnail   [image]      [image]      ...    <- new row
       Links       Kind 1 of 4  Kind 2 of 4  ...    <- new row
                   J456789-01   J456789-01   ...    (job numbers)
                   Set of 2     Set of 4     ...    (sets)
  - Sets are read from the row RIGHT BELOW the job numbers.
  - Two rows, "Thumbnail" and "Links", are inserted ABOVE the job numbers
    (labels go in the cell to the left of the first job number, if there is one).

RE-RUNNING
  If the Thumbnail/Links columns (or rows) from an earlier run are already
  there, the script warns you and, if you say Yes, REPLACES them instead of
  inserting new ones.

HOW PAGES ARE SHARED OUT
  - Job appears once: all pages of the PDF go in that one cell.
    (If its set says a different number of pages, it is marked CHECK.)
  - Job appears several times: rows are given pages in order, top-to-bottom
    (vertical) or left-to-right (horizontal).
      * A row with a clear set ("Set of 2", "2", "set of 4 ") gets that many pages.
      * Rows with a blank or unclear set share the remaining pages equally.
      Example: 8 pages, sets = Set of 2, Set of 4, blank, blank
               -> p1-2, p3-6, p7, p8
      Example: 10 pages, all sets blank, 5 rows -> p1-2, p3-4, ... p9-10
  - If the pages can't be shared out exactly (sets add up to more or less
    than the PDF, or the leftover doesn't divide evenly), every row shows ALL
    pages and its Links cell is marked CHECK in pink.
  - The Links cell says "Kind x of y" (amber) when a job appears more than once.

JOB NUMBER CLEAN-UP
  Spaces anywhere (including non-breaking ones), line breaks and invisible
  characters are removed, long dashes become "-", letters become upper case:
  "  j486586 – 01 " -> "J486586-01".

MERGED CELLS
  A job number merged over several rows (vertical) or columns (horizontal) is
  split and the job number written into every cell; each counts as a separate
  row/kind. A merged set cell is split the same way (its value goes to every
  cell). Splitting can't be undone with Ctrl+Z.

FINDING THE PDF
  P:\<job>\Client\PDF\Single-Section_0  (a folder of PDFs, or a .pdf of that name)
  - Bare job number (J486586): if no such folder, J486586-* folders are tried;
    used only if exactly one has a PDF.
  - Several PDFs in a folder: the newest is used and noted in Links.

THUMBNAILS
  Pages are drawn at low resolution and cached in %LOCALAPPDATA%\PdfThumbCache,
  so only new/changed PDFs are read from the network next time. Several pages
  in one cell are laid out to fill the cell, turned 90 degrees when that is
  clearly bigger (ROTATE_TO_FIT), and labelled p1, p2 ...

IF EXCEL ISN'T FOUND
  - Click into Excel once, then run again.
  - Terminal and Excel must both be "Run as administrator", or both not.
  - End leftover "Excel" background processes in Task Manager.
"""

import glob
import hashlib
import math
import os
import re
import shutil
import sys
import tempfile
import time
from concurrent.futures import ProcessPoolExecutor, as_completed

import pymupdf as fitz  # PyMuPDF
from PIL import Image, ImageDraw, ImageFont

# ------------------------------------------------------------------ settings
# {job} is replaced by the job number from the cell. Single-Section_0 may be a
# folder of PDFs or a file called Single-Section_0.pdf - both are handled.
PATH_TEMPLATE = r"P:\{job}\Client\PDF\Single-Section_0"
DRIVE_ROOT = "P:\\"            # where job folders live (used for bare job numbers)

ROTATE_TO_FIT = True           # turn pages 90 degrees when that fills the cell better
MIN_ROW_HEIGHT_PT = 90         # rows are made at least this tall (never shrunk)
MIN_COL_WIDTH_PT = 130         # thumbnail column made at least this wide (never shrunk)
PAGE_RENDER_PX = 600           # long side of each cached page render
MAX_IMAGE_PX = 900             # long side of the picture placed in a cell
JPEG_QUALITY = 85
WORKERS = 4                    # PDFs processed at the same time
CACHE_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(),
                         "PdfThumbCache")

# Excel colours are BGR integers
def _rgb(r, g, b):
    return r + g * 256 + b * 65536

FILL_MULTI = _rgb(255, 230, 153)   # amber: job has several kinds
FILL_CHECK = _rgb(255, 199, 206)   # pink: page count doesn't split evenly
FILL_MISSING = _rgb(255, 199, 206)
FONT_RED = _rgb(156, 0, 6)

# ------------------------------------------------------------------ finding PDFs

def _pdfs_in(path):
    if os.path.isdir(path):
        pdfs = glob.glob(os.path.join(glob.escape(path), "*.pdf"))
        if not pdfs:
            pdfs = glob.glob(os.path.join(glob.escape(path), "**", "*.pdf"), recursive=True)
        return pdfs
    if os.path.isfile(path + ".pdf"):
        return [path + ".pdf"]
    if path.lower().endswith(".pdf") and os.path.isfile(path):
        return [path]
    return []


def find_pdf(job):
    """Return (pdf_path or None, note)."""
    note = ""
    pdfs = _pdfs_in(PATH_TEMPLATE.format(job=job))
    if not pdfs and not re.search(r"-\d+$", job):
        # Bare job number (J486586): look for J486586-01, -02 ... folders
        hits = []
        for folder in sorted(glob.glob(os.path.join(DRIVE_ROOT, glob.escape(job) + "-*"))):
            sub = os.path.basename(folder)
            found = _pdfs_in(PATH_TEMPLATE.format(job=sub))
            if found:
                hits.append((sub, found))
        if len(hits) == 1:
            pdfs = hits[0][1]
            note = f"found under {hits[0][0]}"
        elif len(hits) > 1:
            return None, ("several folders match (" + ", ".join(h[0] for h in hits)
                          + ") - use the full job number")
    if not pdfs:
        return None, "no PDF in " + PATH_TEMPLATE.format(job=job)
    pdfs.sort(key=os.path.getmtime, reverse=True)
    if len(pdfs) > 1:
        note = (note + "; " if note else "") + f"{len(pdfs)} PDFs in folder - used newest"
    return pdfs[0], note


# ------------------------------------------------------------------ page sharing

def parse_set(v):
    """'Set of 2' -> 2, 4 -> 4, blank / unclear ('2 x set of 4') -> None."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return int(v) if v == int(v) and v > 0 else None
    nums = re.findall(r"\d+", str(v))
    if len(nums) == 1 and int(nums[0]) > 0:
        return int(nums[0])
    return None


def assign_pages(n_pages, sets):
    """sets: one parsed set (int or None) per occurrence, in order.
    Return (list of page-index lists, problem text or None)."""
    every = list(range(n_pages))
    n = len(sets)
    if n == 1:
        s = sets[0]
        if s is not None and s != n_pages:
            return [every], f"set of {s} but PDF has {n_pages} pages"
        return [every], None
    known = sum(s for s in sets if s)
    blanks = sum(1 for s in sets if not s)
    rest = n_pages - known
    problem = None
    if blanks == 0 and rest != 0:
        problem = f"sets add up to {known} pages but PDF has {n_pages}"
    elif rest < 0:
        problem = f"sets add up to {known} pages but PDF has {n_pages}"
    elif blanks and (rest == 0 or rest % blanks):
        problem = (f"{rest} page(s) left for {blanks} row(s) without a clear set"
                   if known else f"{n_pages} pages don't split evenly over {n} rows")
    if problem:
        return [every[:] for _ in sets], problem
    each = rest // blanks if blanks else 0
    out, p = [], 0
    for s in sets:
        k = s or each
        out.append(every[p:p + k])
        p += k
    return out, None


def page_label(pages):
    if len(pages) == 1:
        return f"p{pages[0] + 1}"
    return f"p{pages[0] + 1}-{pages[-1] + 1}"


# ------------------------------------------------------------------ rendering

# ------------------------------------------------------------------ rendering

def get_page_image(doc, pdf, stat, idx):
    os.makedirs(CACHE_DIR, exist_ok=True)
    key = hashlib.sha1(f"{pdf}|{stat.st_mtime}|{stat.st_size}|{idx}|{PAGE_RENDER_PX}"
                       .encode("utf-8")).hexdigest()[:24]
    cached = os.path.join(CACHE_DIR, key + ".png")
    if os.path.isfile(cached):
        try:
            return Image.open(cached).convert("RGB")
        except Exception:
            pass
    page = doc.load_page(idx)
    r = page.rect
    zoom = PAGE_RENDER_PX / max(r.width, r.height, 1)
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    tmp = cached + f".{os.getpid()}.tmp"
    img.save(tmp, "PNG")
    os.replace(tmp, cached)
    return img


def plan_grid(sizes, W, H, gap, allow_rotate):
    """Pick columns x rows (and rotation) that shows the pages biggest."""
    n = len(sizes)
    best = None
    for rotate in ([False, True] if allow_rotate else [False]):
        dims = [(h, w) if rotate else (w, h) for w, h in sizes]
        for cols in range(1, n + 1):
            rows = math.ceil(n / cols)
            tw = (W - gap * (cols + 1)) / cols
            th = (H - gap * (rows + 1)) / rows
            if tw <= 1 or th <= 1:
                continue
            area = sum(min(tw / w, th / h) ** 2 * w * h for w, h in dims)
            score = area * (0.9 if rotate else 1.0)   # only rotate for a clear gain
            if best is None or score > best[0]:
                best = (score, cols, rows, tw, th, rotate)
    return best[1:]


def _font(size):
    for name in ("arialbd.ttf", "arial.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except Exception:
            continue
    return ImageFont.load_default()


def compose(images, cell_w_pt, cell_h_pt, labels=None):
    aspect = max(cell_w_pt, 1) / max(cell_h_pt, 1)
    if aspect >= 1:
        W, H = MAX_IMAGE_PX, max(1, round(MAX_IMAGE_PX / aspect))
    else:
        W, H = max(1, round(MAX_IMAGE_PX * aspect)), MAX_IMAGE_PX
    gap = max(4, min(W, H) // 60)
    cols, rows, tw, th, rotate = plan_grid([im.size for im in images], W, H, gap, ROTATE_TO_FIT)
    canvas = Image.new("RGB", (W, H), "white")
    draw = ImageDraw.Draw(canvas)
    font = _font(max(12, int(min(tw, th) / 9))) if labels else None
    # centre the whole grid
    used_rows = math.ceil(len(images) / cols)
    y0 = (H - (used_rows * th + (used_rows + 1) * gap)) / 2
    for i, im in enumerate(images):
        if rotate:
            im = im.rotate(90, expand=True)
        c, r = i % cols, i // cols
        s = min(tw / im.width, th / im.height)
        nw, nh = max(1, int(im.width * s)), max(1, int(im.height * s))
        im = im.resize((nw, nh), Image.LANCZOS)
        x = int(gap + c * (tw + gap) + (tw - nw) / 2)
        y = int(y0 + gap + r * (th + gap) + (th - nh) / 2)
        canvas.paste(im, (x, y))
        draw.rectangle([x - 1, y - 1, x + nw, y + nh], outline=(170, 170, 170))
        if labels:
            t = labels[i]
            bx = draw.textbbox((0, 0), t, font=font)
            pw, ph = bx[2] - bx[0] + 8, bx[3] - bx[1] + 6
            draw.rectangle([x, y, x + pw, y + ph], fill=(0, 0, 0))
            draw.text((x + 4 - bx[0], y + 3 - bx[1]), t, fill=(255, 255, 255), font=font)
    return canvas



def process_job(job, sets, cell_sizes, out_dir):
    """Worker: one unique job number -> one result per occurrence."""
    n = len(cell_sizes)
    try:
        pdf, note = find_pdf(job)
        if not pdf:
            return job, [dict(img=None, pdf=None, status="missing",
                              text=f"NOT FOUND - {note}") for _ in range(n)]
        stat = os.stat(pdf)
        with fitz.open(pdf) as doc:
            n_pages = doc.page_count
            if n_pages == 0:
                raise ValueError("PDF has no pages")
            groups, problem = assign_pages(n_pages, sets)
            images, results = {}, []
            safe = re.sub(r"[^A-Za-z0-9_-]", "_", job)
            for k, (pages, (w, h)) in enumerate(zip(groups, cell_sizes)):
                for p in pages:
                    if p not in images:
                        images[p] = get_page_image(doc, pdf, stat, p)
                labels = [f"p{p + 1}" for p in pages] if len(pages) > 1 else None
                comp = compose([images[p] for p in pages], w, h, labels)
                out = os.path.join(out_dir, f"{safe}_{k}.jpg")
                comp.save(out, "JPEG", quality=JPEG_QUALITY)
                kind = f"Kind {k + 1} of {n} - " if n > 1 else ""
                if problem:
                    text = f"CHECK: {kind}{problem}, all pages shown - open PDF"
                    status = "check"
                elif n == 1:
                    text = f"Open PDF ({n_pages} page{'s' if n_pages > 1 else ''})"
                    status = "ok"
                else:
                    text = f"{kind}{page_label(pages)} - open PDF"
                    status = "multi"
                if note:
                    text += f" ({note})"
                results.append(dict(img=out, pdf=pdf, status=status, text=text))
            return job, results
    except Exception as e:
        return job, [dict(img=None, pdf=None, status="missing",
                          text=f"ERROR - {type(e).__name__}: {e}") for _ in range(n)]

# ------------------------------------------------------------------ Excel side

def msgbox(text, yes_no=False):
    import ctypes
    flags = 0x40000 | (0x4 | 0x20 if yes_no else 0x40)   # topmost, yes/no+question or info
    return ctypes.windll.user32.MessageBoxW(0, text, "PDF thumbnails", flags) == 6


def insert_picture(xl, ws, cell, path):
    """Place picture in the cell; fall back to a floating picture sized to the cell.

    Excel's InsertPictureInCell puts the picture into the SELECTED cell, whatever
    range it is called on, so the target cell is selected first every time.
    """
    for attempt in range(2):
        try:
            cell.Select()
            xl.Selection.InsertPictureInCell(path)
            return True
        except Exception:
            time.sleep(0.3)
    shp = ws.Shapes.AddPicture(path, False, True, cell.Left, cell.Top, -1, -1)
    shp.LockAspectRatio = True
    s = min(cell.Width / shp.Width, cell.Height / shp.Height)
    shp.Width = shp.Width * s
    shp.Left = cell.Left + (cell.Width - shp.Width) / 2
    shp.Top = cell.Top + (cell.Height - shp.Height) / 2
    shp.Placement = 1  # move and size with cells
    return False


def _as_column(values):
    if not isinstance(values, tuple):
        return [values]
    return [row[0] if isinstance(row, tuple) else row for row in values]


_JUNK = dict.fromkeys(map(ord, "   ​‌‍﻿\t\r\n "), None)
_DASHES = dict.fromkeys(map(ord, "‐‑‒–—−"), "-")


def clean_job(v):
    """'  j486586 – 01 ' -> 'J486586-01'. Removes all spaces (normal and
    non-breaking), line breaks and invisible characters; turns odd dashes into '-'."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).translate(_JUNK).translate(_DASHES).upper()



def pick_excel():
    """Find running Excel windows. Excel doesn't always register itself where
    GetActiveObject looks (opened by double-click, focus never left it), so open
    workbooks are also looked up one by one in the Running Object Table."""
    import pythoncom
    import win32com.client as win32
    apps = {}

    def add(app):
        try:
            if app.Name != "Microsoft Excel" or not app.Visible or app.Workbooks.Count == 0:
                return
            apps.setdefault(int(app.Hwnd), app)
        except Exception:
            pass

    try:
        add(win32.GetActiveObject("Excel.Application"))
    except Exception:
        pass
    try:
        rot = pythoncom.GetRunningObjectTable()
        ctx = pythoncom.CreateBindCtx(0)
        for mk in rot.EnumRunning():
            try:
                obj = rot.GetObject(mk).QueryInterface(pythoncom.IID_IDispatch)
                add(win32.Dispatch(obj).Application)
            except Exception:
                continue
    except Exception:
        pass

    found = list(apps.values())
    if not found:
        msgbox("Couldn't find Excel with a workbook open.\n\n"
               "- Open the workbook, click into Excel once, then run again.\n"
               "- Don't run the terminal 'as Administrator' unless Excel is too.\n"
               "- In Task Manager, end any extra 'Excel' background processes.")
        return None
    if len(found) == 1:
        return found[0]
    print("\nSeveral Excel windows are open:")
    for i, app in enumerate(found, 1):
        try:
            name = f"{app.ActiveWorkbook.Name}  /  {app.ActiveSheet.Name}"
        except Exception:
            name = "(unknown)"
        print(f"  {i}. {name}")
    while True:
        ans = input(f"Which one? (1-{len(found)}): ").strip()
        if ans.isdigit() and 1 <= int(ans) <= len(found):
            return found[int(ans) - 1]



THUMB_HEADER = "Thumbnail"
LINKS_HEADER = "Links"
_OUR_LINK = re.compile(r"^(Open PDF|Kind \d|CHECK:|NOT FOUND|ERROR)")


def _flat(values):
    if not isinstance(values, tuple):
        return [values]
    out = []
    for row in values:
        out.extend(row if isinstance(row, tuple) else [row])
    return out


class Line:
    """Cells along the job numbers. 'pos' runs along the line (rows when
    vertical, columns when horizontal); 'off' moves across it (0 = job numbers,
    +1 = sets, and the thumbnail / links lines)."""

    def __init__(self, ws, vertical, line, start, end):
        self.ws, self.v, self.line, self.start, self.end = ws, vertical, line, start, end

    def cell(self, off, pos):
        if self.v:
            return self.ws.Cells(pos, self.line + off)
        return self.ws.Cells(self.line + off, pos)

    def span(self, off, a=None, b=None):
        a = self.start if a is None else a
        b = self.end if b is None else b
        return self.ws.Range(self.cell(off, a), self.cell(off, b))

    def positions(self):
        return range(self.start, self.end + 1)

    def merge_info(self, ma):
        if self.v:
            return ma.Row, ma.Rows.Count
        return ma.Column, ma.Columns.Count

    def read(self, off):
        """Values along a line, with merged blocks' value given to every cell.
        Returns (values, merged blocks [(top, n, address)])."""
        rng = self.span(off)
        vals = _flat(rng.Value)
        merged = []
        if rng.MergeCells is not False:            # True or mixed
            p = self.start
            while p <= self.end:
                c = self.cell(off, p)
                if c.MergeCells:
                    ma = c.MergeArea
                    top, n = self.merge_info(ma)
                    v = ma.Cells(1, 1).Value
                    if n > 1:
                        merged.append((top, n, ma.Address))
                    for q in range(max(top, self.start), min(top + n - 1, self.end) + 1):
                        vals[q - self.start] = v
                    p = top + n
                else:
                    p += 1
        return vals, merged

    def split(self, off, blocks, done):
        for top, n, addr in blocks:
            if addr in done:
                continue
            ma = self.ws.Range(addr)
            v = ma.Cells(1, 1).Value
            ma.UnMerge()
            self.span(off, top, top + n - 1).Value = v
            done.add(addr)

    def unmerge_line(self, off):
        if self.span(off).MergeCells is not False:
            for p in self.positions():
                c = self.cell(off, p)
                if c.MergeCells:
                    c.MergeArea.UnMerge()


def setup_line(ws, sel, vertical):
    area = sel.Areas(1)
    top_cell = area.Cells(1, 1)
    one_block = area.Count == 1 or (top_cell.MergeCells and
                                     area.Address == top_cell.MergeArea.Address)
    if vertical:
        if not one_block and area.Columns.Count != 1:
            return None, "Select job numbers in ONE column only (or run with 'horizontal')."
        line, start = area.Column, area.Row
        end = start + area.Rows.Count - 1
    else:
        if not one_block and area.Rows.Count != 1:
            return None, "Select job numbers in ONE row only (or run with 'vertical')."
        line, start = area.Row, area.Column
        end = start + area.Columns.Count - 1
    L = Line(ws, vertical, line, start, end)
    # stretch to cover merged job blocks cut by the selection
    a, _ = L.merge_info(L.cell(0, start).MergeArea)
    b, n = L.merge_info(L.cell(0, end).MergeArea)
    L.start, L.end = min(start, a), max(end, b + n - 1)
    return L, None


def _label_cell(L, off):
    """Where the 'Thumbnail' / 'Links' label sits: header row above (vertical)
    or the cell left of the first job number (horizontal)."""
    if L.start <= 1:
        return None
    return L.cell(off, L.start - 1)


def _is_ours(L, off_thumb, off_link):
    """Are the thumbnail/links lines from an earlier run already there?"""
    if not L.v and L.line + off_thumb < 1:
        return False
    t, k = _label_cell(L, off_thumb), _label_cell(L, off_link)
    if t is not None and str(t.Value or "").strip() == THUMB_HEADER \
            and str(k.Value or "").strip() == LINKS_HEADER:
        return True
    texts = [str(v).strip() for v in _flat(L.span(off_link).Value) if v not in (None, "")]
    return bool(texts) and all(_OUR_LINK.match(t) for t in texts)


def main():
    args = [a.lower().strip("-/") for a in sys.argv[1:]]
    if args and args[0] in ("help", "?"):
        print(__doc__)
        return
    mode = args[0] if args else "vertical"
    if mode in ("v", "vert"):
        mode = "vertical"
    if mode in ("h", "horiz", "hor"):
        mode = "horizontal"
    if mode not in ("vertical", "horizontal"):
        print(f"Unknown option '{mode}'. Use: py pdf_thumbs.py v | h | help")
        return
    vertical = mode == "vertical"
    print(f"Mode: {mode}")

    try:
        import win32com.client  # noqa: F401
    except ImportError:
        print("Missing pywin32. Run:  py -m pip install pymupdf pillow pywin32")
        return
    xl = pick_excel()
    if xl is None:
        return
    try:
        sel = xl.Selection
        ws = sel.Worksheet
    except Exception:
        msgbox("Select the job-number cells in Excel first.\n"
               "(If you're editing a cell, press Enter or Esc first.)")
        return

    L, err = setup_line(ws, sel, vertical)
    if err:
        msgbox(err)
        return
    OFF_THUMB, OFF_LINK = (2, 3) if vertical else (-2, -1)

    job_vals, job_merged = L.read(0)
    set_vals, set_merged = L.read(1)
    occ = [(p, clean_job(j), parse_set(s))
           for p, j, s in zip(L.positions(), job_vals, set_vals)]
    occ = [o for o in occ if o[1]]
    if not occ:
        msgbox("No job numbers found in the selected cells.")
        return
    unique = {}
    for p, job, s in occ:
        unique.setdefault(job, []).append((p, s))

    reuse = _is_ours(L, OFF_THUMB, OFF_LINK)
    job_addr = L.span(0).Address.replace("$", "")
    text = f"{len(occ)} job numbers ({len(unique)} different) in {job_addr}.\n"
    text += ("Sets read from the column to the right.\n\n" if vertical
             else "Sets read from the row below.\n\n")
    existing = 0
    shapes_to_remove = []
    if reuse:
        thumb_rng, link_rng = L.span(OFF_THUMB), L.span(OFF_LINK)
        existing = sum(1 for v in _flat(thumb_rng.Value) + _flat(link_rng.Value)
                       if v not in (None, ""))
        for shp in ws.Shapes:
            try:
                tl = shp.TopLeftCell
                pos, other = (tl.Row, tl.Column) if vertical else (tl.Column, tl.Row)
                if other == L.line + OFF_THUMB and L.start <= pos <= L.end:
                    shapes_to_remove.append(shp.Name)
            except Exception:
                pass
        where = (thumb_rng.Address.replace("$", "") + " / " + link_rng.Address.replace("$", ""))
        text += (f"WARNING: Thumbnail and Links from an earlier run are already in {where} "
                 f"({existing} filled cell(s), {len(shapes_to_remove)} floating picture(s)).\n"
                 "They will be REPLACED.\n\n")
    elif vertical:
        text += "Two new columns, Thumbnail and Links, will be inserted after the sets column.\n\n"
    else:
        text += f"Two new rows, Thumbnail and Links, will be inserted above row {L.line}.\n\n"
    n_merged = len(job_merged) + len(set_merged)
    if n_merged:
        text += (f"{n_merged} merged cell(s) in the job/sets lines will be split, with "
                 "their value filled into every cell.\n\n")
    text += "Continue?"
    if not msgbox(text, yes_no=True):
        return

    t0 = time.time()
    xl.StatusBar = "PDF thumbnails: preparing..."
    ws.Activate()

    # ---- split merged job / sets cells (before any rows move)
    done = set()
    L.split(0, job_merged, done)
    L.split(1, set_merged, done)

    # ---- insert or reuse the Thumbnail / Links lines
    if reuse:
        for name in shapes_to_remove:
            try:
                ws.Shapes(name).Delete()
            except Exception:
                pass
        for off in (OFF_THUMB, OFF_LINK):
            L.unmerge_line(off)
            rng = L.span(off)
            rng.Hyperlinks.Delete()
            rng.ClearContents()
            rng.Interior.ColorIndex = -4142
    else:
        if vertical:
            ws.Range(ws.Cells(1, L.line + 2), ws.Cells(1, L.line + 3)).EntireColumn.Insert()
        else:
            ws.Range(ws.Cells(L.line, 1), ws.Cells(L.line + 1, 1)).EntireRow.Insert()
            L.line += 2
        for off in (OFF_THUMB, OFF_LINK):
            L.span(off).Interior.ColorIndex = -4142
    for off, label in ((OFF_THUMB, THUMB_HEADER), (OFF_LINK, LINKS_HEADER)):
        c = _label_cell(L, off)
        if c is not None:
            c.Value = label
            c.Font.Bold = True

    # ---- make thumbnail cells a usable size
    if vertical:
        tcol = ws.Columns(L.line + OFF_THUMB)
        if tcol.Width < MIN_COL_WIDTH_PT:
            tcol.ColumnWidth = tcol.ColumnWidth * MIN_COL_WIDTH_PT / max(tcol.Width, 1)
        ws.Columns(L.line + OFF_LINK).ColumnWidth = 30
        for p, _, _ in occ:
            if ws.Rows(p).RowHeight < MIN_ROW_HEIGHT_PT:
                ws.Rows(p).RowHeight = MIN_ROW_HEIGHT_PT
    else:
        trow = ws.Rows(L.line + OFF_THUMB)
        if trow.RowHeight < MIN_ROW_HEIGHT_PT:
            trow.RowHeight = MIN_ROW_HEIGHT_PT
        for p, _, _ in occ:
            c = ws.Columns(p)
            if c.Width < MIN_COL_WIDTH_PT:
                c.ColumnWidth = c.ColumnWidth * MIN_COL_WIDTH_PT / max(c.Width, 1)
    sizes = {}
    for p, _, _ in occ:
        c = L.cell(OFF_THUMB, p)
        sizes[p] = (c.Width, c.Height)

    # ---- render in parallel
    out_dir = tempfile.mkdtemp(prefix="pdfthumbs_")
    results, done_n = {}, 0
    print(f"Processing {len(unique)} PDFs...")
    with ProcessPoolExecutor(max_workers=WORKERS) as pool:
        futs = [pool.submit(process_job, job, [s for _, s in ps],
                            [sizes[p] for p, _ in ps], out_dir)
                for job, ps in unique.items()]
        for f in as_completed(futs):
            job, res = f.result()
            for (p, _), item in zip(unique[job], res):
                results[p] = item
            done_n += 1
            msg = f"PDF thumbnails: read {done_n}/{len(unique)} PDFs"
            print(msg)
            try:
                xl.StatusBar = msg
            except Exception:
                pass

    # ---- write to Excel
    xl.ScreenUpdating = False
    fallbacks = 0
    counts = {"ok": 0, "multi": 0, "check": 0, "missing": 0}
    try:
        for i, (p, job, _) in enumerate(occ, 1):
            item = results[p]
            counts[item["status"]] += 1
            cell = L.cell(OFF_THUMB, p)
            info = L.cell(OFF_LINK, p)
            if item["img"]:
                if not insert_picture(xl, ws, cell, item["img"]):
                    fallbacks += 1
            if item["pdf"]:
                ws.Hyperlinks.Add(info, item["pdf"], "", item["pdf"], item["text"])
            else:
                info.Value = item["text"]
            if item["status"] == "multi":
                info.Interior.Color = FILL_MULTI
            elif item["status"] in ("check", "missing"):
                info.Interior.Color = FILL_CHECK
                info.Font.Color = FONT_RED
            info.WrapText = True
            info.VerticalAlignment = -4108  # centre
            if i % 10 == 0:
                xl.StatusBar = f"PDF thumbnails: placing {i}/{len(occ)}"
        if not vertical:
            try:
                ws.Rows(L.line + OFF_LINK).AutoFit()
            except Exception:
                pass
    finally:
        try:
            L.span(0).Select()          # give the user back their selection
        except Exception:
            pass
        xl.ScreenUpdating = True
        xl.StatusBar = False
        shutil.rmtree(out_dir, ignore_errors=True)

    summary = (f"Done in {time.time() - t0:.0f} s.\n\n"
               f"{counts['ok'] + counts['multi']} placed"
               f" ({counts['multi']} are one of several kinds)\n"
               f"{counts['check']} need checking (pages/sets didn't add up)\n"
               f"{counts['missing']} not found / errors")
    if fallbacks:
        summary += (f"\n\n{fallbacks} picture(s) were placed OVER the cell instead of in it "
                    "(this Excel doesn't support Place in Cell from scripts).")
    print(summary)
    msgbox(summary)


if __name__ == "__main__":
    main()
