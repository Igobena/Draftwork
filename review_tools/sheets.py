"""Pack the comment pictures into a few large sheets, so the review page loads ~20 files, not hundreds.
Every picture sits in a fixed 4:3 cell; the page shows one cell with CSS background-position."""
import os

from drawing_review_analyzer import fitz

COLS, ROWS = 4, 5
CELL_W, CELL_H = 560, 420
PER_SHEET = COLS * ROWS


def build(pictures, out_dir, quality=70):
    """pictures: [(id, jpg_path or None)] in page order -> {id: dict(sheet, col, row)}"""
    for f in os.listdir(out_dir):
        if f.startswith("sheet_") and f.endswith(".jpg"):
            os.remove(os.path.join(out_dir, f))
    where, n = {}, 0
    for s in range(0, len(pictures), PER_SHEET):
        chunk = pictures[s:s + PER_SHEET]
        doc = fitz.open()
        page = doc.new_page(width=COLS * CELL_W, height=ROWS * CELL_H)
        page.draw_rect(page.rect, color=None, fill=(1, 1, 1))
        name = f"sheet_{s // PER_SHEET:03d}.jpg"
        for i, (cid, path) in enumerate(chunk):
            col, row = i % COLS, i // COLS
            if path and os.path.exists(path):
                rect = fitz.Rect(col * CELL_W, row * CELL_H, (col + 1) * CELL_W, (row + 1) * CELL_H)
                page.insert_image(rect, filename=path, keep_proportion=True)
                where[cid] = dict(sheet=f"crops/{name}", col=col, row=row)
        pix = page.get_pixmap(matrix=fitz.Matrix(1, 1))
        open(os.path.join(out_dir, name), "wb").write(pix.tobytes("jpg", jpg_quality=quality))
        doc.close()
        n += 1
    return where, n
