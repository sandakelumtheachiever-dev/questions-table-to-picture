"""
Quiz table -> PNG maker (v2)

Keep this file in the "Order pics" folder, next to nothing else it needs.
It finds "Orders Main.xlsx" in the folder above (your My Drive), reads every
quiz table, and for a table named e.g. "2027 Quiz 421" it saves

        <My Drive>\\2027\\421\\421.png

A table named "2028 Quiz 136" goes to  <My Drive>\\2028\\136\\136.png

Tables whose ANSWER column still has blanks are skipped (answers not typed
in yet), so a half-finished table never overwrites a good picture.
"""
import argparse
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont

# ---------------- SETTINGS (normally no need to touch) ----------------
EXCEL_NAME = "Orders Main.xlsx"
SERIES_FOLDERS = ("2027", "2028")   # 2026 is finished, so it is ignored
IMAGE_FORMAT = "png"                # "png" or "jpg"
CREATE_MISSING_FOLDERS = False      # True = make the number folder if it doesn't exist
SHEET_NAME = None                   # None = first sheet
# -----------------------------------------------------------------------

# ===================== LOOK OF THE PICTURE (edit here) =====================
# Colours are (Red, Green, Blue), each number 0-255.
GREEN = (126, 211, 107)      # header row colour
BLUE = (130, 199, 230)       # QUIZ NO column colour
FANCY = True                 # True = polished look, False = plain Excel look
ZEBRA = (244, 247, 244)      # very light stripe on every 2nd row (fancy only)
GRID = (60, 60, 60)          # grid lines when FANCY = False
GRID_SOFT = (175, 175, 175)  # lighter grid lines when FANCY = True
OUTER = (70, 70, 70)         # outer frame + line under the header (fancy only)
WHITE = (255, 255, 255)
BLACK = (0, 0, 0)
# ===========================================================================

FONT_CANDIDATES = [
    r"C:\Windows\Fonts\calibri.ttf",
    r"C:\Windows\Fonts\arial.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/Library/Fonts/Arial.ttf",
]

LABEL_RE = re.compile(r"(20\d\d)\D+?(\d{1,4})")


BOLD_CANDIDATES = [
    r"C:\Windows\Fonts\calibrib.ttf",
    r"C:\Windows\Fonts\arialbd.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/Library/Fonts/Arial Bold.ttf",
]


def load_font(size, bold=False):
    for p in (BOLD_CANDIDATES if bold else []) + FONT_CANDIDATES:
        if os.path.exists(p):
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()


def txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def is_yellow(cell):
    try:
        rgb = cell.fill.fgColor.rgb
        return isinstance(rgb, str) and rgb.upper().endswith("FFFF00")
    except Exception:
        return False


def find_blocks(ws):
    merged_value = {}
    for mr in ws.merged_cells.ranges:
        v = ws.cell(mr.min_row, mr.min_col).value
        for r in range(mr.min_row, mr.max_row + 1):
            for c in range(mr.min_col, mr.max_col + 1):
                merged_value[(r, c)] = v

    def val(r, c):
        if r < 1 or c < 1:
            return None
        v = ws.cell(r, c).value
        return v if v is not None else merged_value.get((r, c))

    bands = []
    for r in range(1, ws.max_row + 1):
        for c in range(1, min(ws.max_column, 30) + 1):
            cell = ws.cell(r, c)
            if is_yellow(cell) and txt(cell.value):
                bands.append((r, txt(cell.value)))
                break
    if not bands:
        for r in range(1, ws.max_row + 1):
            for c in range(1, min(ws.max_column, 30) + 1):
                t = txt(ws.cell(r, c).value)
                if re.match(r"^[A-Za-z]{3,9}\s+\d{1,2}\s*[-–]\s*\d{1,2}$", t):
                    bands.append((r, t))
                    break

    def band_for(row):
        name = "No date band"
        for br, bt in bands:
            if br <= row:
                name = bt
        return name

    def find_label(r, end_row, first, last):
        # 1) merged / plain cell to the left of the table
        for lc in range(first - 1, max(first - 6, 0), -1):
            for lr in range(r, end_row):
                v = txt(val(lr, lc))
                if v and LABEL_RE.search(v):
                    return v
        # 2) a title just above the table
        for ar in (r - 1, r - 2):
            for lc in range(max(first - 5, 1), last + 1):
                v = txt(ws.cell(ar, lc).value)   # real cell only, never a merged label of the table above
                if v and LABEL_RE.search(v):
                    return v
        return ""

    blocks = []
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            if txt(ws.cell(r, c).value).upper() != "STAFF":
                continue
            has_qn = c > 1 and txt(ws.cell(r, c - 1).value).upper() == "QUIZ NO"
            first = c - 1 if has_qn else c
            last = None
            for cc in range(c, min(c + 8, ws.max_column) + 1):
                if txt(ws.cell(r, cc).value).upper() == "CHECKING":
                    last = cc
                    break
            if last is None:
                continue
            rows = []
            rr = r + 1
            while rr <= ws.max_row:
                vals = [txt(ws.cell(rr, cc).value) for cc in range(first, last + 1)]
                if not any(vals) or any(v.upper() == "STAFF" for v in vals):
                    break
                rows.append(vals)
                rr += 1
            if not rows:
                continue
            label = find_label(r, rr, first, last)
            m = LABEL_RE.search(label) if label else None
            blocks.append(dict(
                header_row=r, first_col=first, last_col=last,
                header=[txt(ws.cell(r, cc).value) for cc in range(first, last + 1)],
                rows=rows, label=label, band=band_for(r), has_quiz_no=has_qn,
                series=m.group(1) if m else None,
                number=str(int(m.group(2))) if m else None,
            ))
    blocks.sort(key=lambda b: (b["header_row"], b["first_col"]))
    return blocks, bands


def answers_complete(b):
    try:
        ai = [h.upper() for h in b["header"]].index("ANSWER")
    except ValueError:
        return True
    return all(row[ai] for row in b["rows"])


def render(block, path, scale=2):
    font = load_font(15 * scale)
    hfont = load_font(15 * scale, bold=FANCY)
    pad_x, pad_y = 8 * scale, 5 * scale
    if FANCY:
        pad_y = 6 * scale
    header, data = block["header"], block["rows"]
    ncols = len(header)
    quiz_col = 0 if block["has_quiz_no"] else -1
    center_cols = {i for i, h in enumerate(header) if h.upper() in ("QUIZ NO", "ANSWER")}
    dummy = ImageDraw.Draw(Image.new("RGB", (10, 10)))

    def w(t, f=font):
        return dummy.textbbox((0, 0), t, font=f)[2]

    widths = []
    for i in range(ncols):
        longest = max([w(header[i], hfont)] + [w(r[i]) for r in data])
        widths.append(longest + 2 * pad_x)
    for i in center_cols:
        widths[i] = max(widths[i], 70 * scale)
    th = dummy.textbbox((0, 0), "Ag", font=font)[3]
    row_h = th + 2 * pad_y
    W, H = sum(widths) + 1, row_h * (len(data) + 1) + 1
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    grid = GRID_SOFT if FANCY else GRID

    def cell(ci, ri, text, bg):
        x0, y0 = sum(widths[:ci]), ri * row_h
        d.rectangle([x0, y0, x0 + widths[ci], y0 + row_h], fill=bg, outline=grid)
        f = hfont if ri == 0 else font
        tw = w(text, f)
        if ci in center_cols and ri > 0:
            tx = x0 + (widths[ci] - tw) / 2
        elif ci == quiz_col and ri > 0:
            tx = x0 + widths[ci] - pad_x - tw
        else:
            tx = x0 + pad_x
        d.text((tx, y0 + pad_y - 2 * scale), text, font=f, fill=BLACK)

    for ci, h in enumerate(header):
        cell(ci, 0, h, GREEN)
    for ri, row in enumerate(data, start=1):
        stripe = FANCY and ri % 2 == 0
        for ci, t in enumerate(row):
            bg = BLUE if ci == quiz_col else (ZEBRA if stripe else WHITE)
            cell(ci, ri, t, bg)

    if FANCY:
        lw = 2 * scale
        d.line([0, row_h, W, row_h], fill=OUTER, width=lw)          # under the header
        d.rectangle([0, 0, W - 1, H - 1], outline=OUTER, width=lw)  # outer frame

    title = f"{block['series']} Quiz {block['number']}"
    tfont = load_font(17 * scale, bold=FANCY)
    tb = dummy.textbbox((0, 0), title, font=tfont)
    strip_h = (tb[3] - tb[1]) + 2 * pad_y + 4 * scale
    out = Image.new("RGB", (max(W, tb[2] + 2 * pad_x), H + strip_h), WHITE)
    ImageDraw.Draw(out).text((pad_x, pad_y), title, font=tfont, fill=BLACK)
    out.paste(img, (0, strip_h))
    if path.suffix.lower() in (".jpg", ".jpeg"):
        out.save(path, quality=95)
    else:
        out.save(path)


def main():
    here = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=str(here.parent), help="folder holding Orders Main.xlsx and the 2027/2028 folders")
    ap.add_argument("--band", help='only this date band, e.g. "Dec 14-20"')
    ap.add_argument("--all", action="store_true", help="every date band, not just the latest")
    ap.add_argument("--series", choices=SERIES_FOLDERS, help="only touch this series (2027 or 2028); the other is left completely alone")
    ap.add_argument("--force", action="store_true", help="save even if some answers are blank")
    ap.add_argument("--preview", action="store_true", help="show what would happen, save nothing")
    a = ap.parse_args()

    root = Path(a.root)
    excel = root / EXCEL_NAME
    if not excel.exists():
        sys.exit(f"Can't find {EXCEL_NAME} in:\n  {root}\n"
                 f"Keep this script inside the 'Order pics' folder, which sits next to the Excel file.")

    tmp = os.path.join(tempfile.mkdtemp(), "copy.xlsx")
    shutil.copy2(excel, tmp)
    wb = load_workbook(tmp, data_only=True)
    ws = wb[SHEET_NAME] if SHEET_NAME else wb.worksheets[0]

    blocks, bands = find_blocks(ws)
    if not blocks:
        sys.exit("No quiz tables found (looked for green STAFF/CHECKING headers).")

    def norm(t):
        return re.sub(r"[\s]+", "", t.replace("\u2013", "-").replace("\u2014", "-")).lower()

    if a.band:
        blocks = [b for b in blocks if norm(b["band"]) == norm(a.band)]
        if not blocks:
            print("No date band called '%s'. Bands in the sheet:" % a.band)
            for _, bt in bands:
                print("   " + bt)
            sys.exit(1)
    elif not a.all and bands:
        latest = bands[-1][1]
        blocks = [b for b in blocks if b["band"] == latest]
        print(f"Date band: {latest}   (add --all for every week)\n")
    if not blocks:
        sys.exit("No tables matched that date band.")

    saved, problems = 0, []
    for b in blocks:
        where = f"table at rows {b['header_row']}-{b['header_row'] + len(b['rows'])}, column {b['first_col']}"
        if not b["series"]:
            problems.append(f"? Couldn't read a quiz name like '2027 Quiz 421' for the {where}")
            continue
        name = f"{b['series']} Quiz {b['number']}"
        if b["series"] not in SERIES_FOLDERS:
            continue
        if a.series and b["series"] != a.series:
            continue   # other series: never touched
        if not answers_complete(b) and not a.force:
            problems.append(f"- {name}: answers not all filled in yet, skipped")
            continue
        series_dir = root / b["series"]
        quiz_dir = series_dir / b["number"]
        if not series_dir.is_dir():
            problems.append(f"! {name}: folder '{series_dir}' doesn't exist")
            continue
        if not quiz_dir.is_dir():
            if CREATE_MISSING_FOLDERS and not a.preview:
                quiz_dir.mkdir()
            else:
                problems.append(f"! {name}: no folder named '{b['number']}' inside {b['series']}, skipped")
                continue
        target = quiz_dir / f"{b['number']}.{IMAGE_FORMAT}"
        if a.preview:
            print(f"would save  {name}  ->  {target}")
        else:
            render(b, target)
            print(f"saved  {name}  ->  {target}")
        saved += 1

    scope = f"{a.series} " if a.series else ""
    print(f"\n{'Would save' if a.preview else 'Saved'} {saved} {scope}picture(s).")
    if problems:
        print("\nNeeds your attention:")
        for p in problems:
            print("  " + p)


if __name__ == "__main__":
    main()
