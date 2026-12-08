#!/usr/bin/env python3
"""
Drawing Review Analyzer
=======================
Reads checked drawing PDFs (Bluebeam / Adobe / Foxit comments), turns the
reviewer markups into logged "correction items", classifies each one, and
keeps a running history workbook that scores drafters and reviewers over time.

Install once:
    pip install pymupdf openpyxl

Run:
    python drawing_review_analyzer.py "D:/Checked Drawings"          (folder, searched recursively)
    python drawing_review_analyzer.py a.pdf b.pdf --report My_Report.xlsx

Every run:
  1. reads every PDF given,
  2. merges what it finds into the report workbook (default Drawing_Review_Report.xlsx),
     keeping everything already logged and every manual edit in the yellow columns,
  3. rebuilds the Summary / Reviewers / Trend sheets from the full history.

Re-running on the same PDF never double-counts: items are keyed on each comment's
unique PDF id (/NM), not on the file name, so renaming "OPEN-..." to "DONE-..." is fine.

Feed it the clean checked drawings too (no comments). They count as
"right first time" and keep the percentages honest.

Categories and keywords: review_criteria.txt (next to this script; or --criteria <file>).
Shared with drafter_feedback.py, so the report and the feedback PDF always agree. Edit the text
file, not the code. The report's 'Settings' sheet only shows them. Quick test: python check_criteria.py
Who drew it: the name in the file name (DONE-Syukri-..., RAINER-...) wins; otherwise the revision
table, PDF author or title block.
People: map raw PDF / login names ("GBAPAC\\syukri_s", "SYUKRI_s") to one person in 'Settings'.
"""
import argparse
import math
import os
import re
import shutil
import sys
from collections import OrderedDict
from datetime import datetime, date

try:
    import pymupdf as fitz
except ImportError:  # older PyMuPDF
    try:
        import fitz
    except ImportError:
        sys.exit("PyMuPDF is missing. Install with:  pip install pymupdf openpyxl")
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:
    sys.exit("openpyxl is missing. Install with:  pip install pymupdf openpyxl")

# =============================================================== CONFIG
REPORT_DEFAULT = "Drawing_Review_Report.xlsx"
GROUP_SECONDS = 180    # a markup made within 3 min of a written note ...
GROUP_DISTANCE = 250   # ... and within ~250 pt (~9 cm on A3) of it belongs to that note
HEADER_SNAP = 30       # a note this close to a material heading = comment on the whole section
MAXR = 5000            # formula ranges cover this many rows

# GB54[STD-B]-407-04-A  /  GB54[STD-B]-407-04-BOTTOM PANEL
PART_LABEL_RE = re.compile(r"[A-Z]{1,4}\d{2,3}\[[^\]]+\]-\d{3}-\d{2}-[A-Za-z0-9][A-Za-z0-9 \-]*")
PART_CODE_RE = re.compile(r"\d{3}-\d{2}-[A-Za-z0-9]+")
MATERIAL_WORD_RE = re.compile(r"(?i)\b(ply|plywood|teak|veneer|formica|laminate|mdf|solid|oak|"
                              r"alumin\w*|stainless|acrylic|corian|glass)\b")
PROCESS_STAMP_RE = re.compile(r"(?i)issue|approv|controlled|release|construction|void|supersed|received")
SCREENSHOT_STAMP_RE = re.compile(r"(?i)clipboard|image|snapshot|picture|photo")
FILE_STATUS_RE = re.compile(r"^(DONE|OPEN|WIP|PENDING|CHECKED|REVIEWED|CLOSED|HOLD|TODO)(?=[-_ ])", re.I)
DATE_RE = re.compile(r"\b\d{1,2}[-/. ](?:[A-Za-z]{3,9}|\d{1,2})[-/. ]\d{2,4}\b")
SHAPE_TYPES = {"Circle", "Square", "Polygon", "Ink", "FreeText"}
QUAD_TYPES = {"Highlight", "Underline", "StrikeOut", "Squiggly"}

TITLE_FIELDS = ["TITLE", "DRAWN", "CHECKED", "APPROVED", "BOAT NUMBER", "DRAWING NUMBER",
                "REVISION", "DATE ISSUED", "DATE CREATED"]
ALL_LABELS = set(TITLE_FIELDS) | {"FILE", "PAGE", "SHEET SIZE", "SHEET SCALE", "REV. CODE",
                                  "DATE ISSUE", "DESCRIPTION", "REVISE BY", "REVISED BY"}

NO_TEXT_CATEGORY = "No written comment"
UNCLASSIFIED = "Unclassified"
# Categories and keywords live in review_criteria.txt (next to this script, or --criteria <file>).
# They are used by this script AND by drafter_feedback.py, so the report and the feedback PDF agree.
CRITERIA_DEFAULT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "review_criteria.txt")
CRITERIA_FIELD_RE = re.compile(r"^(severity|weight|advice|keywords)\s*:\s*(.*)$", re.I)


def parse_criteria(path=None):
    """review_criteria.txt -> (header text, [dict(name, sev, weight, advice, kw=[(line no, keyword)])]).
    The raw file structure, used by load_criteria and by review_tools/learn_criteria.py."""
    path = path or CRITERIA_DEFAULT
    if not os.path.exists(path):
        sys.exit(f"Criteria file not found: {path}. "
                 f"Keep review_criteria.txt next to the scripts, or pass --criteria <file>.")
    text = open(path, encoding="utf-8-sig").read()
    header = text[:text.find("\n[") + 1] if "\n[" in text else ""
    cats, cur, in_kw = [], None, False
    for n, raw in enumerate(text.splitlines(), 1):
        if raw.startswith("#") or not raw.strip():
            continue
        line = raw.strip()
        m = re.fullmatch(r"\[(.+)\]", line)
        if m:
            cur = dict(name=m.group(1).strip(), sev="Review", weight=1, advice="", kw=[])
            cats.append(cur)
            in_kw = False
            continue
        if cur is None:
            print(f"  ! {os.path.basename(path)} line {n}: text before the first [Category] ignored: {line}")
            continue
        m = CRITERIA_FIELD_RE.match(line)
        if m and not raw[:1].isspace():
            field, val = m.group(1).lower(), m.group(2).strip()
            in_kw = field == "keywords"
            if field == "severity":
                cur["sev"] = val or "Review"
            elif field == "weight":
                try:
                    w = float(val)
                    cur["weight"] = int(w) if w.is_integer() else w
                except ValueError:
                    print(f"  ! {os.path.basename(path)} line {n}: weight '{val}' is not a number, using 1")
            elif field == "advice":
                cur["advice"] = val
            elif val:                       # "keywords: hinge" on the same line
                cur["kw"].append((n, val))
            continue
        if in_kw:
            cur["kw"].append((n, line))
        else:
            print(f"  ! {os.path.basename(path)} line {n}: not understood (keywords must come after "
                  f"'keywords:'): {line}")
    return header, cats


def load_criteria(path=None):
    """review_criteria.txt -> [(Category, Severity, Weight, keyword regex, advice)], in priority order."""
    path = path or CRITERIA_DEFAULT
    _, cats = parse_criteria(path)
    out, seen = [], set()
    for c in cats:
        if c["name"] in seen:
            print(f"  ! {os.path.basename(path)}: category '{c['name']}' appears twice; the second is ignored")
            continue
        seen.add(c["name"])
        good = []
        for n, k in c["kw"]:
            try:
                re.compile(k)
                good.append(f"(?:{k})")
            except re.error as e:
                print(f"  ! {os.path.basename(path)} line {n}: keyword '{k}' in [{c['name']}] is not valid "
                      f"({e}); skipped")
        if c["name"] in (NO_TEXT_CATEGORY, UNCLASSIFIED):
            good = []
        out.append((c["name"], c["sev"], c["weight"], "|".join(good), c["advice"]))
    for special in (NO_TEXT_CATEGORY, UNCLASSIFIED):     # always present, always last
        if special not in seen:
            out.append((special, "Review", 1, "", ""))
    out.sort(key=lambda c: c[0] in (NO_TEXT_CATEGORY, UNCLASSIFIED))
    return out


# =============================================================== HELPERS
def pdf_date(s):
    m = re.match(r"D:(\d{4})(\d{2})(\d{2})(\d{2})?(\d{2})?(\d{2})?", s or "")
    if not m:
        return None
    return datetime(*[int(x) if x else 0 for x in m.groups()])


def parse_date(s):
    s = (s or "").strip()
    for fmt in ("%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y", "%d/%m/%y", "%d.%m.%Y", "%d %b %Y", "%d-%m-%Y", "%d-%m-%y"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def rdist(a, b):
    dx = max(b.x0 - a.x1, a.x0 - b.x1, 0)
    dy = max(b.y0 - a.y1, a.y0 - b.y1, 0)
    return math.hypot(dx, dy)


def _union(rects):
    out = fitz.Rect(rects[0])
    for r in rects[1:]:
        out |= r
    return out


def one_line(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


FILE_STATUS_WORDS_RE = re.compile(r"(?i)\b(DONE|OPEN|IN REVIEW|WIP|PENDING|CHECKED|REVIEWED|CLOSED|HOLD|TODO)\b")


def file_name_person(fname):
    """'DONE - RAINER - GB5427-...', 'DONE-Syukri-GB54[STD-A]-...', 'Rainer GB5426-...' -> the name.
    Only the part before the drawing number (first 'GB') is looked at, minus status words."""
    stem = re.sub(r"\s*\(\d+\)\s*$", "", os.path.splitext(fname)[0])
    i = stem.upper().find("GB")
    if i <= 0 or not re.search(r"[\s\-_]$", stem[:i]):     # 'raGB5427-...' is a typo, not a name
        return ""
    words = re.findall(r"[A-Za-z]{2,}", FILE_STATUS_WORDS_RE.sub(" ", stem[:i]))
    return words[0] if len(words) == 1 else ""


def clean_name_key(raw):
    s = str(raw or "").strip()
    if not s:
        return ""
    s = s.split("\\")[-1]                              # GBAPAC\syukri_s -> syukri_s
    s = re.sub(r"\(.*?\)", "", s).strip()              # drop (GBM278)
    s = re.sub(r"(?i)^(last save by|drawn|checked|approved)\s*:?\s*", "", s)
    s = re.sub(r"_[A-Za-z]$", "", s)                   # syukri_s -> syukri
    return s.strip().lower()


class People:
    """Maps any raw name to one display name, using the Settings 'People' table."""

    def __init__(self, rows):
        self.rows = OrderedDict()                      # key -> [person, role]
        for key, person, role in rows:
            k = clean_name_key(key)
            if k:
                self.rows[k] = [person or "", role or ""]

    def __call__(self, raw, role=""):
        k = clean_name_key(raw)
        if not k:
            return ""
        if k not in self.rows:
            self.rows[k] = ["", ""]
        if role and role not in self.rows[k][1].split(", "):
            self.rows[k][1] = ", ".join(x for x in (self.rows[k][1], role) if x)
        person = self.rows[k][0]
        return person if person else (k.upper() if len(k) <= 3 else k.title())


class Classifier:
    def __init__(self, categories):
        self.cats = []
        for name, sev, weight, pattern, *_ in categories:
            rx = None
            if pattern:
                try:
                    rx = re.compile(pattern, re.I)
                except re.error as e:
                    print(f"  ! Bad keyword pattern for '{name}' ({e}); category skipped for auto-matching")
            self.cats.append((name, sev, weight, rx, pattern or ""))

    def __call__(self, text):
        text = one_line(text)
        if not text:
            return NO_TEXT_CATEGORY
        for name, _, _, rx, _ in self.cats:
            if rx is not None and rx.search(text):
                return name
        return UNCLASSIFIED


# =============================================================== PDF READING
def page_lines(page, hidden_rects):
    out = []
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            spans = l["spans"]
            t = one_line(" ".join(s["text"] for s in spans))
            if not t:
                continue
            r = fitz.Rect(l["bbox"])
            if any(r.intersects(h) for h in hidden_rects):  # text hidden under a whiteout
                continue
            out.append(dict(
                text=t, rect=r, horiz=abs(l["dir"][1]) < 0.01,
                bold=any(s["flags"] & 16 or "bold" in s["font"].lower() for s in spans),
                size=max(s["size"] for s in spans)))
    return out


def words_in(page, rect):
    ws = [w for w in page.get_text("words")
          if rect.contains(fitz.Point((w[0] + w[2]) / 2, (w[1] + w[3]) / 2))]
    return one_line(" ".join(w[4] for w in ws))[:80]


def title_block(lines):
    labels = {}
    for L in lines:
        t = L["text"].rstrip(":").strip().upper()
        if t in TITLE_FIELDS and t not in labels:
            labels[t] = L

    def is_label(L):
        return L["text"].rstrip(":").strip().upper() in ALL_LABELS or L["text"].endswith(":")

    def value(name, maxlen=30):
        L = labels.get(name)
        if not L:
            return ""
        r, best = L["rect"], None
        for C in lines:
            if C is L or is_label(C) or not C["horiz"]:
                continue
            t, c = C["text"], C["rect"]
            if "\\" in t or len(t) > maxlen:
                continue
            if not (r.x0 - 15 <= c.x0 <= r.x1 + 60 and r.y0 - 3 <= c.y0 <= r.y1 + 18):
                continue
            d = rdist(r, c)
            if best is None or d < best[0]:
                best = (d, t)
        return best[1] if best else ""

    return {f: value(f, 80 if f == "TITLE" else 30) for f in TITLE_FIELDS}


def revision_rows(lines):
    """Rows like:  B | 13-Jul-26 | Revise Panel 407-04-A ... | Syukri"""
    headers = [L for L in lines if L["text"].upper() in ("DESCRIPTION", "REV. CODE", "REV")]
    rows, used = [], set()
    for L in lines:
        if id(L) in used or not L["horiz"] or not DATE_RE.fullmatch(L["text"]):
            continue
        if not any(abs(h["rect"].y0 - L["rect"].y0) < 150 for h in headers):
            continue
        yc = (L["rect"].y0 + L["rect"].y1) / 2
        row = sorted([C for C in lines if C["horiz"] and abs((C["rect"].y0 + C["rect"].y1) / 2 - yc) < 3
                      and abs(C["rect"].x0 - L["rect"].x0) < 300], key=lambda C: C["rect"].x0)
        i = row.index(L)
        code = row[i - 1]["text"] if i > 0 and len(row[i - 1]["text"]) <= 3 else ""
        after = row[i + 1:]
        if not code and len(after) < 1:
            continue
        by = after[-1]["text"] if len(after) >= 2 and len(after[-1]["text"]) <= 20 else ""
        desc = " ".join(C["text"] for C in (after[:-1] if by else after))
        rows.append(dict(rev=code, date=L["text"], dt=parse_date(L["text"]), desc=desc, by=by))
        used.update(id(C) for C in row)
    return rows


def annotation_role(doc, a, content):
    tname = a.type[1]
    subj = a.info.get("subject") or ""
    try:
        name = (doc.xref_get_key(a.xref, "Name")[1] or "").replace("#23", "#").lstrip("/")
    except Exception:
        name = ""
    if name == "null":
        name = ""
    if a.irt_xref:
        try:
            state = doc.xref_get_key(a.xref, "State")[1]
        except Exception:
            state = "null"
        return ("Status" if state not in ("null", "", None) else "Reply"), name, \
               (state.strip("()") if state not in ("null", "", None) else "")
    if tname == "Stamp":
        if PROCESS_STAMP_RE.search(name + " " + subj):
            return "Approval stamp", name, ""
        if SCREENSHOT_STAMP_RE.search(name + " " + subj):
            return ("Comment" if content else "Screenshot"), name, ""
    fill = (a.colors or {}).get("fill") or []
    if tname in ("Square", "Polygon", "FreeText", "Circle") and not content and fill and min(fill) >= 0.95:
        return "Whiteout", name, ""
    return ("Comment" if content else "Markup"), name, ""


def analyse_pdf(path, people, classify):
    doc = fitz.open(path)
    fname = os.path.basename(path)
    meta = doc.metadata or {}
    raw, lines_by_page = [], {}

    # Second copy used only for reading drawing text. MuPDF renders annotation appearances
    # into page text, so a FreeText callout's own words would otherwise be read as drawing text.
    tdoc = fitz.open(path)
    for i in range(len(tdoc)):
        tdoc.xref_set_key(tdoc[i].xref, "Annots", "null")   # in-memory only, the PDF file is not changed

    # ---------- annotations
    for page in doc:
        tpage = tdoc[page.number]
        recs = []
        for a in page.annots() or []:
            if a.type[1] in ("Popup", "Link", "Widget"):
                continue
            info = a.info
            content = one_line(info.get("content"))
            role, stamp_name, state = annotation_role(doc, a, content)
            target = ""
            if a.type[1] in SHAPE_TYPES and role in ("Markup", "Comment"):
                target = words_in(tpage, a.rect)
            elif a.type[1] in QUAD_TYPES:
                target = words_in(tpage, a.rect)
            recs.append(dict(
                xref=a.xref, irt=a.irt_xref, page=page.number + 1, type=a.type[1],
                subject=info.get("subject") or "", stamp=stamp_name, author=info.get("title") or "",
                created=pdf_date(info.get("creationDate")), modified=pdf_date(info.get("modDate")),
                content=content, role=role, state=state, rect=fitz.Rect(a.rect), target=target,
                nm=info.get("id") or "", item=None))
        hidden = [r["rect"] for r in recs if r["role"] == "Whiteout"]
        lines_by_page[page.number + 1] = (page_lines(tpage, hidden), tpage)
        raw.extend(recs)

    # ---------- drawing info
    all_lines = [L for p in sorted(lines_by_page) for L in lines_by_page[p][0]]
    tb = title_block(lines_by_page[1][0]) if lines_by_page else {}
    revs = revision_rows(lines_by_page[1][0]) if lines_by_page else []
    mtitle = meta.get("title") or ""

    rev = tb.get("REVISION") or ""
    if not re.fullmatch(r"[A-Z0-9]{1,3}", rev):
        m = re.search(r"REV[\s_\-]*([A-Z0-9]{1,3})\b", mtitle + " " + fname, re.I)
        rev = m.group(1).upper() if m else ""
    dwg_no = tb.get("DRAWING NUMBER") or ""
    if not re.search(r"\d", dwg_no):
        m = re.search(r"(\d{3}-\d{2})", mtitle) or re.search(r"(\d{3}-\d{2})", fname)
        # last resort: file name without the OPEN-/DONE- status prefix, so renaming doesn't change the key
        stem = FILE_STATUS_RE.sub("", os.path.splitext(fname)[0]).lstrip("-_ ")
        dwg_no = m.group(1) if m else (stem or os.path.splitext(fname)[0])
    title = tb.get("TITLE") or re.sub(r"(?i)\s*-\s*rev\s*\w+$", "", mtitle)
    standard = tb.get("BOAT NUMBER") or ""

    hull = ""
    m = re.search(r"(?<![A-Za-z0-9])(GB\d{2})-?(\d{2})(?!\d)", fname)
    if m:
        hull = f"{m.group(1)}-{m.group(2)}"
    else:
        for L in all_lines:
            m = re.fullmatch(r"GB\d{2}-\d{2}", L["text"])
            if m:
                hull = m.group(0)
                break

    latest = next((r for r in revs if r["rev"] == rev), None) or \
        (max(revs, key=lambda r: r["dt"] or datetime.min) if revs else None)

    m_status = FILE_STATUS_RE.match(fname)
    file_status = m_status.group(1).upper() if m_status else ""
    fn_person = file_name_person(fname)

    # The file name is the team's convention for who drew it (DONE-Syukri-..., RAINER-...).
    # The revision table often names whoever revised the STD drawing, not the hull drafter.
    if fn_person:
        drafter_raw, drafter_src = fn_person, "File name"
    elif latest and latest["by"]:
        drafter_raw, drafter_src = latest["by"], f"Revision table (Rev {latest['rev']})"
    elif meta.get("author"):
        drafter_raw, drafter_src = meta["author"], "PDF author"
    elif tb.get("DRAWN"):
        drafter_raw, drafter_src = tb["DRAWN"], "Title block DRAWN"
    else:
        drafter_raw, drafter_src = "", "Not found"
    drafter = people(drafter_raw, "Drafter") or "(unknown)"

    issue_dt = parse_date(tb.get("DATE ISSUED"))
    approvals = sorted([r for r in raw if r["role"] == "Approval stamp" and r["created"]],
                       key=lambda r: r["created"])
    approval_dt = approvals[0]["created"] if approvals else None
    approved_by = people(approvals[0]["author"], "Approver") if approvals else ""

    parts_bold = {L["text"].upper() for L in all_lines if L["bold"] and PART_LABEL_RE.fullmatch(L["text"])}
    parts_any = {L["text"].upper() for L in all_lines if PART_LABEL_RE.fullmatch(L["text"])}
    parts_detailed = len(parts_bold or parts_any)

    dkey = f"{dwg_no}|{standard}|{hull}|REV {rev}"

    # ---------- group markups into correction items
    for r in raw:
        if r["role"] in ("Comment", "Markup", "Screenshot", "Reply", "Status"):
            people(r["author"], "Reviewer" if r["role"] not in ("Reply", "Status") else "")
    items = []
    anchors = [r for r in raw if r["role"] == "Comment"]
    for a in anchors:
        a["item"] = dict(anchor=a, members=[a], replies=[], status=None)
        items.append(a["item"])
    for m in sorted([r for r in raw if r["role"] in ("Markup", "Screenshot")],
                    key=lambda r: r["created"] or datetime.min):
        best = None
        pool = anchors + [it["anchor"] for it in items if it["anchor"]["role"] != "Comment"]
        for c in pool:
            if c["page"] != m["page"] or c["author"] != m["author"] or not (c["created"] and m["created"]):
                continue
            dt = abs((c["created"] - m["created"]).total_seconds())
            d = rdist(c["rect"], m["rect"])
            if dt <= GROUP_SECONDS and d <= GROUP_DISTANCE:
                score = dt / GROUP_SECONDS + d / GROUP_DISTANCE
                if best is None or score < best[0]:
                    best = (score, c)
        if best:
            m["item"] = best[1]["item"]
            m["item"]["members"].append(m)
        else:
            m["item"] = dict(anchor=m, members=[m], replies=[], status=None)
            items.append(m["item"])
    by_xref = {r["xref"]: r for r in raw}
    for r in raw:
        if r["role"] in ("Reply", "Status"):
            parent = by_xref.get(r["irt"])
            while parent is not None and parent.get("item") is None and parent.get("irt"):
                parent = by_xref.get(parent["irt"])
            if parent is not None and parent.get("item") is not None:
                it = parent["item"]
                r["item"] = it
                if r["role"] == "Status":
                    if it["status"] is None or (r["created"] or datetime.min) >= (it["status"]["created"] or datetime.min):
                        it["status"] = r
                else:
                    it["replies"].append(r)

    # ---------- describe each item
    out_items = []
    items.sort(key=lambda it: (it["anchor"]["created"] or datetime.min, it["anchor"]["page"]))
    for n, it in enumerate(items, 1):
        a = it["anchor"]
        lines, page = lines_by_page[a["page"]]
        targets = [m for m in it["members"] if m["target"]]
        focus = fitz.Rect(targets[0]["rect"]) if targets else fitz.Rect(a["rect"])
        for t in targets[1:]:
            focus |= t["rect"]
        marked = " / ".join(OrderedDict.fromkeys(m["target"] for m in targets))

        body = sorted(L["size"] for L in lines) or [10]
        big = body[len(body) // 2] * 1.2
        headers = [L for L in lines if L["horiz"] and len(L["text"]) <= 60 and MATERIAL_WORD_RE.search(L["text"])
                   and not PART_LABEL_RE.search(L["text"]) and (L["size"] >= big or L["bold"])]
        labels = [L for L in lines if PART_LABEL_RE.fullmatch(L["text"])]
        labels = [L for L in labels if L["bold"]] or labels

        section, snap = "", False
        above = [h for h in headers if h["rect"].y0 <= focus.y1 + 5]
        if above:
            h = min(above, key=lambda h: rdist(h["rect"], focus))
            if rdist(h["rect"], focus) <= 400:
                section = h["text"]
                snap = rdist(h["rect"], a["rect"]) <= HEADER_SNAP
        part = ""
        if snap:
            part = "(whole section)"
        else:
            below = [L for L in labels if L["rect"].y0 >= focus.y0 - 15] or labels
            if below:
                L = min(below, key=lambda L: rdist(L["rect"], focus))
                if rdist(L["rect"], focus) <= 250:
                    part = L["text"]

        comment = a["content"]
        change = ""
        if marked and re.fullmatch(r"\d+(\.\d+)?", marked):
            m = re.search(r"(\d+(?:\.\d+)?)\s*mm", comment, re.I) or \
                re.search(r"(?:make|to|=)\s*(\d+(?:\.\d+)?)", comment, re.I)
            if m:
                old, new = float(marked), float(m.group(1))
                change = f"{marked} -> {m.group(1)} ({new - old:+g})"

        code_m = PART_CODE_RE.search(part)
        revised_part = ""
        if code_m and latest:
            revised_part = "Yes" if re.search(re.escape(code_m.group(0)) + r"\b", latest["desc"]) else "No"

        created = a["created"]
        types = [("Screenshot" if m["role"] == "Screenshot" else m["type"]) for m in it["members"]]
        replies = " | ".join(f"{people(r['author'])}: {r['content']}" for r in it["replies"] if r["content"])
        st = it["status"]
        item_key = f"{dkey}#{a['nm'] or a['xref']}"
        for m in it["members"] + it["replies"] + ([st] if st else []):
            m["item_key"] = item_key

        out_items.append({
            "Ref": f"{dwg_no}-{rev}-{hull or 'NA'}-{n:02d}",
            "Drawing No": dwg_no, "Rev": rev, "Hull": hull,
            "Reviewer": people(a["author"]),
            "Date Raised": created, "Page": a["page"], "Part": part, "Section / Heading": section,
            "Marked Text": marked, "Comment": comment, "Change": change,
            "After Approval": ("Yes" if created and approval_dt and created > approval_dt else
                               ("No" if approval_dt else "")),
            "Part Revised In This Rev": revised_part,
            "Days After Issue": (created.date() - issue_dt.date()).days if created and issue_dt else None,
            "Markups": ", ".join(f"{t} x{types.count(t)}" if types.count(t) > 1 else t
                                 for t in OrderedDict.fromkeys(types)),
            "Replies": replies,
            "Status": st["state"] if st else "",
            "Status Date": st["created"] if st else None,
            "Drawing Key": dkey, "Item Key": item_key, "Source File": fname,
            # private fields (not written to the workbook): used by drafter_feedback.py
            "_nm": a["nm"], "_xref": a["xref"],
            "_area": tuple(_union([m["rect"] for m in it["members"]])),
        })

    raw_rows = [{
        "Annot Key": f"{dkey}#{r['nm'] or r['xref']}", "Drawing Key": dkey,
        "Item Key": r.get("item_key", ""), "Page": r["page"], "Type": r["type"], "Subject": r["subject"],
        "Stamp Name": r["stamp"], "Author": r["author"], "Person": people(r["author"]), "Role": r["role"],
        "Created": r["created"], "Modified": r["modified"], "Content": r["content"],
        "Target Text": r["target"], "Source File": fname} for r in raw]

    reviewers = list(OrderedDict.fromkeys([i["Reviewer"] for i in out_items] +
                                          ([approved_by] if approved_by else [])))
    drawing = {
        "Drawing Key": dkey, "Drawing No": dwg_no, "Title": title, "Standard": standard, "Hull": hull,
        "Rev": rev, "Rev Date": latest["dt"] if latest else None,
        "Rev Description": latest["desc"] if latest else "",
        "Drafter (Auto)": drafter, "Drafter Source": drafter_src,
        "Drawn By (Title Block)": tb.get("DRAWN", ""), "Checked By (Title Block)": tb.get("CHECKED", ""),
        "Date Issued": issue_dt, "Approved By": approved_by, "Approval Date": approval_dt,
        "Parts Detailed": parts_detailed, "Reviewers": ", ".join(reviewers), "File Status": file_status,
        "Source File": fname, "Last Analysed": datetime.now().replace(microsecond=0),
    }
    doc.close()
    tdoc.close()
    return drawing, out_items, raw_rows


# =============================================================== WORKBOOK
LOG_COLS = [  # (header, kind, width)   kind: auto | user | formula
    ("Ref", "auto", 20), ("Drawing No", "auto", 11), ("Rev", "auto", 5), ("Hull", "auto", 9),
    ("Drafter", "formula", 12), ("Reviewer", "auto", 12), ("Date Raised", "auto", 15),
    ("Month", "formula", 9), ("Page", "auto", 5), ("Part", "auto", 26), ("Section / Heading", "auto", 28),
    ("Marked Text", "auto", 11), ("Comment", "auto", 34), ("Change", "auto", 16),
    ("Auto Category", "auto", 22), ("Category Override", "user", 22), ("Final Category", "formula", 22),
    ("Severity", "formula", 9), ("Counts Against Drafter", "user", 10), ("Weight", "formula", 7),
    ("After Approval", "auto", 9), ("Part Revised In This Rev", "auto", 10), ("Days After Issue", "auto", 8),
    ("Markups", "auto", 22), ("Replies", "auto", 24), ("Status", "auto", 10), ("Status Date", "auto", 15),
    ("Days To Close", "formula", 8), ("Root Cause / Notes", "user", 30),
    ("Drawing Key", "auto", 30), ("Item Key", "auto", 34), ("Source File", "auto", 44),
]
DRAW_COLS = [
    ("Drawing Key", "auto", 30), ("Drawing No", "auto", 11), ("Title", "auto", 34), ("Standard", "auto", 13),
    ("Hull", "auto", 9), ("Rev", "auto", 5), ("Rev Date", "auto", 11), ("Rev Description", "auto", 40),
    ("Drafter (Auto)", "auto", 12), ("Drafter Source", "auto", 20), ("Drafter Override", "user", 13),
    ("Drafter", "formula", 12), ("Drawn By (Title Block)", "auto", 9), ("Checked By (Title Block)", "auto", 9),
    ("Date Issued", "auto", 11), ("Approved By", "auto", 11), ("Approval Date", "auto", 15),
    ("Parts Detailed", "auto", 8), ("Reviewers", "auto", 20), ("File Status", "auto", 8),
    ("Corrections", "formula", 10), ("Major", "formula", 7), ("Weighted Score", "formula", 9),
    ("Right First Time", "formula", 9), ("Source File", "auto", 44), ("Last Analysed", "auto", 15),
]
RAW_COLS = [("Annot Key", 34), ("Drawing Key", 30), ("Item Key", 34), ("Page", 5), ("Type", 10),
            ("Subject", 13), ("Stamp Name", 12), ("Author", 12), ("Person", 11), ("Role", 14),
            ("Created", 15), ("Modified", 15), ("Content", 30), ("Target Text", 12), ("Source File", 44)]

F_BODY = Font(name="Arial", size=10)
F_HEAD = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name="Arial", size=14, bold=True, color="1F3864")
F_NOTE = Font(name="Arial", size=9, italic=True, color="595959")
FILL_HEAD = PatternFill("solid", fgColor="1F3864")
FILL_USER_HEAD = PatternFill("solid", fgColor="BF8F00")
FILL_USER = PatternFill("solid", fgColor="FFFF99")
FILL_TOTAL = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DT_FMT, D_FMT = "dd-mmm-yy hh:mm", "dd-mmm-yy"
DATE_COLS = {"Date Raised": DT_FMT, "Status Date": DT_FMT, "Approval Date": DT_FMT, "Created": DT_FMT,
             "Modified": DT_FMT, "Last Analysed": DT_FMT, "Rev Date": D_FMT, "Date Issued": D_FMT}


def read_table(ws, header_row=1):
    rows = list(ws.iter_rows(min_row=header_row, values_only=True))
    if not rows:
        return []
    hdr = [str(h).strip() if h is not None else "" for h in rows[0]]
    return [{h: v for h, v in zip(hdr, r) if h} for r in rows[1:] if any(v is not None for v in r)]


def load_existing(path):
    state = dict(log=[], drawings=[], raw=[], people=[])
    if not os.path.exists(path):
        return state
    wb = load_workbook(path)
    if "Correction Log" in wb.sheetnames:
        state["log"] = read_table(wb["Correction Log"])
    if "Drawings" in wb.sheetnames:
        state["drawings"] = read_table(wb["Drawings"])
    if "Raw Annotations" in wb.sheetnames:
        state["raw"] = read_table(wb["Raw Annotations"])
    if "Settings" in wb.sheetnames:
        ws = wb["Settings"]
        # Categories always come from review_criteria.txt; the sheet only displays them.
        ppl = []
        for row in ws.iter_rows(min_row=5, values_only=True):
            if len(row) > 7 and row[5]:
                ppl.append((str(row[5]), str(row[6] or ""), str(row[7] or "")))
        state["people"] = ppl
    return state


def merge(old_rows, new_rows, key, cols):
    """Upsert new rows; keep user columns of existing rows."""
    user = [c[0] for c in cols if c[1] == "user"]
    keep = [c[0] for c in cols if c[1] != "formula"]
    out = OrderedDict((r.get(key), {k: r.get(k) for k in keep}) for r in old_rows if r.get(key))
    for r in new_rows:
        prev = out.get(r[key], {})
        row = {k: r.get(k) for k in keep}
        for u in user:
            if prev.get(u) not in (None, ""):
                row[u] = prev[u]
        out[r[key]] = row
    return list(out.values())


def style_header(ws, row, ncols, user_cols=()):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = F_HEAD
        cell.fill = FILL_USER_HEAD if c in user_cols else FILL_HEAD
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = BORDER
    ws.row_dimensions[row].height = 32


def write_table(ws, cols, rows, formulas):
    """cols: list of (header, kind, width); formulas: {header: fn(r) -> str}"""
    names = [c[0] for c in cols]
    user_idx = [i + 1 for i, c in enumerate(cols) if c[1] == "user"]
    ws.append(names)
    style_header(ws, 1, len(cols), user_idx)
    for i, r in enumerate(rows, start=2):
        for j, (h, kind, _) in enumerate(cols, start=1):
            v = formulas[h](i) if kind == "formula" else r.get(h)
            cell = ws.cell(row=i, column=j, value=v)
            cell.font = F_BODY
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=h in ("Comment", "Replies", "Rev Description",
                                                                        "Root Cause / Notes", "Title", "Part",
                                                                        "Section / Heading"))
            if kind == "user":
                cell.fill = FILL_USER
            if h in DATE_COLS:
                cell.number_format = DATE_COLS[h]
    for j, c in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(j)].width = c[2]
    ws.freeze_panes = "B2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(rows) + 1}"


def L(cols, name):
    return get_column_letter([c[0] for c in cols].index(name) + 1)


def build_report(path, log, drawings, raw, categories, people):
    wb = Workbook()
    wb.remove(wb.active)
    ws_sum = wb.create_sheet("Summary")
    ws_log = wb.create_sheet("Correction Log")
    ws_drw = wb.create_sheet("Drawings")
    ws_rev = wb.create_sheet("Reviewers")
    ws_trd = wb.create_sheet("Trend")
    ws_raw = wb.create_sheet("Raw Annotations")
    ws_set = wb.create_sheet("Settings")

    ncat = len(categories)
    S_CAT = f"Settings!$A$5:$A${4 + ncat}"
    S_SEV = f"Settings!$B$5:$B${4 + ncat}"
    S_WT = f"Settings!$C$5:$C${4 + ncat}"

    def lr(name):   # log range
        c = L(LOG_COLS, name)
        return f"'Correction Log'!${c}$2:${c}${MAXR}"

    def dr(name):   # drawings range
        c = L(DRAW_COLS, name)
        return f"Drawings!${c}$2:${c}${MAXR}"

    # ---------- Settings
    ws_set["A1"] = "Settings"
    ws_set["A1"].font = F_TITLE
    ws_set["A2"] = ("Categories (read only): first keyword pattern that matches the comment wins (top to bottom). "
                    "Weight 0 = not an error. To change them, edit review_criteria.txt and re-run; "
                    "edits made here are overwritten on the next run.")
    ws_set["F2"] = "People: one row per raw name found in PDFs. Type the real name in 'Person' to merge aliases."
    for c in ("A2", "F2"):
        ws_set[c].font = F_NOTE
    for j, h in enumerate(["Category", "Severity", "Weight", "Keyword Pattern (regex)"], 1):
        ws_set.cell(row=4, column=j, value=h)
    for j, h in enumerate(["Name Key", "Person", "Seen As"], 6):
        ws_set.cell(row=4, column=j, value=h)
    style_header(ws_set, 4, 8, user_cols=(7,))
    ws_set.cell(row=4, column=5).fill = PatternFill(fill_type=None)
    for i, (name, sev, w, pat, *_) in enumerate(categories, start=5):
        for j, v in enumerate([name, sev, w, pat], 1):
            cell = ws_set.cell(row=i, column=j, value=v)
            cell.font, cell.border = F_BODY, BORDER
    for i, (k, (person, role)) in enumerate(people.rows.items(), start=5):
        for j, v in enumerate([k, person, role], 6):
            cell = ws_set.cell(row=i, column=j, value=v)
            cell.font, cell.border = F_BODY, BORDER
            if j == 7:
                cell.fill = FILL_USER
    for col, w in zip("ABCDEFGH", (26, 10, 8, 70, 3, 16, 16, 22)):
        ws_set.column_dimensions[col].width = w

    # ---------- Correction Log
    c = {h: L(LOG_COLS, h) for h, _, _ in LOG_COLS}
    dk_d, drafter_d = L(DRAW_COLS, "Drawing Key"), L(DRAW_COLS, "Drafter")
    log_f = {
        "Drafter": lambda r: (f'=IFERROR(INDEX(Drawings!${drafter_d}$2:${drafter_d}${MAXR},'
                              f'MATCH({c["Drawing Key"]}{r},Drawings!${dk_d}$2:${dk_d}${MAXR},0)),"")'),
        "Month": lambda r: f'=IF({c["Date Raised"]}{r}="","",TEXT({c["Date Raised"]}{r},"yyyy-mm"))',
        "Final Category": lambda r: (f'=IF(TRIM({c["Category Override"]}{r})<>"",'
                                     f'TRIM({c["Category Override"]}{r}),{c["Auto Category"]}{r})'),
        "Severity": lambda r: f'=IFERROR(INDEX({S_SEV},MATCH({c["Final Category"]}{r},{S_CAT},0)),"Review")',
        "Weight": lambda r: (f'=IF(UPPER(TRIM({c["Counts Against Drafter"]}{r}))="NO",0,'
                             f'IFERROR(INDEX({S_WT},MATCH({c["Final Category"]}{r},{S_CAT},0)),1))'),
        "Days To Close": lambda r: (f'=IF(AND({c["Status Date"]}{r}<>"",{c["Date Raised"]}{r}<>""),'
                                    f'ROUND({c["Status Date"]}{r}-{c["Date Raised"]}{r},1),"")'),
    }
    for r in log:
        if r.get("Counts Against Drafter") in (None, ""):
            r["Counts Against Drafter"] = "Yes"
    write_table(ws_log, LOG_COLS, log, log_f)
    dv = DataValidation(type="list", formula1=f"={S_CAT}", allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws_log.add_data_validation(dv)
    ws_log.add_data_validation(dv2)
    dv.add(f"{c['Category Override']}2:{c['Category Override']}{MAXR}")
    dv2.add(f"{c['Counts Against Drafter']}2:{c['Counts Against Drafter']}{MAXR}")

    # ---------- Drawings
    d = {h: L(DRAW_COLS, h) for h, _, _ in DRAW_COLS}
    drw_f = {
        "Drafter": lambda r: f'=IF(TRIM({d["Drafter Override"]}{r})<>"",TRIM({d["Drafter Override"]}{r}),{d["Drafter (Auto)"]}{r})',
        "Corrections": lambda r: f'=COUNTIFS({lr("Drawing Key")},$A{r},{lr("Weight")},">0")',
        "Major": lambda r: f'=COUNTIFS({lr("Drawing Key")},$A{r},{lr("Severity")},"Major",{lr("Weight")},">0")',
        "Weighted Score": lambda r: f'=SUMIFS({lr("Weight")},{lr("Drawing Key")},$A{r})',
        "Right First Time": lambda r: f'=IF({d["Corrections"]}{r}=0,"Yes","No")',
    }
    write_table(ws_drw, DRAW_COLS, drawings, drw_f)

    # ---------- Raw annotations
    write_table(ws_raw, [(h, "auto", w) for h, w in RAW_COLS], raw, {})

    # ---------- Summary (drafters)
    drafters = sorted({(r.get("Drafter Override") or r.get("Drafter (Auto)") or "(unknown)") for r in drawings})
    ws = ws_sum
    ws["A1"] = "Drawing Review: Drafter Performance"
    ws["A1"].font = F_TITLE
    ws["A2"] = (f'="Built from "&COUNTA({lr("Item Key")})&" correction items on "'
                f'&COUNTA({dr("Drawing Key")})&" checked drawings."')
    ws["A2"].font = F_NOTE
    ws["A3"] = ("Read per drawing, not totals. Small samples swing a lot. Yellow columns in 'Correction Log' and "
                "'Drawings' are yours to edit (category override, 'counts against drafter' = No for client/design "
                "changes, drafter override); the script keeps them on every re-run.")
    ws["A3"].font = F_NOTE
    hdr = ["Drafter", "Drawings Checked", "Drawings With Corrections", "Right First Time %", "Corrections Counted",
           "Corrections / Drawing", "Major", "Weighted Score / Drawing", "Parts Detailed", "Corrections / 10 Parts",
           "Caught After Approval", "On Parts Revised In Same Rev", "Avg Days To Close"]
    top = 5
    for j, h in enumerate(hdr, 1):
        ws.cell(row=top, column=j, value=h)
    style_header(ws, top, len(hdr))
    ws.row_dimensions[top].height = 44
    first = top + 1
    for i, p in enumerate(drafters):
        r = first + i
        f = [p,
             f'=COUNTIFS({dr("Drafter")},$A{r})',
             f'=COUNTIFS({dr("Drafter")},$A{r},{dr("Corrections")},">0")',
             f'=IFERROR(1-C{r}/B{r},"")',
             f'=COUNTIFS({lr("Drafter")},$A{r},{lr("Weight")},">0")',
             f'=IFERROR(E{r}/B{r},"")',
             f'=COUNTIFS({lr("Drafter")},$A{r},{lr("Severity")},"Major",{lr("Weight")},">0")',
             f'=IFERROR(SUMIFS({lr("Weight")},{lr("Drafter")},$A{r})/B{r},"")',
             f'=SUMIFS({dr("Parts Detailed")},{dr("Drafter")},$A{r})',
             f'=IFERROR(E{r}/I{r}*10,"")',
             f'=COUNTIFS({lr("Drafter")},$A{r},{lr("After Approval")},"Yes",{lr("Weight")},">0")',
             f'=COUNTIFS({lr("Drafter")},$A{r},{lr("Part Revised In This Rev")},"Yes",{lr("Weight")},">0")',
             f'=IFERROR(AVERAGEIFS({lr("Days To Close")},{lr("Drafter")},$A{r}),"")']
        for j, v in enumerate(f, 1):
            ws.cell(row=r, column=j, value=v)
    last = first + max(len(drafters), 1) - 1
    tot = last + 1
    totals = ["TOTAL", f"=SUM(B{first}:B{last})", f"=SUM(C{first}:C{last})", f'=IFERROR(1-C{tot}/B{tot},"")',
              f"=SUM(E{first}:E{last})", f'=IFERROR(E{tot}/B{tot},"")', f"=SUM(G{first}:G{last})",
              f'=IFERROR(SUMIFS({lr("Weight")},{lr("Weight")},">0")/B{tot},"")', f"=SUM(I{first}:I{last})",
              f'=IFERROR(E{tot}/I{tot}*10,"")', f"=SUM(K{first}:K{last})", f"=SUM(L{first}:L{last})",
              f'=IFERROR(AVERAGE({lr("Days To Close")}),"")']
    for j, v in enumerate(totals, 1):
        cell = ws.cell(row=tot, column=j, value=v)
        cell.font = Font(name="Arial", size=10, bold=True)
        cell.fill = FILL_TOTAL
    for r in range(first, tot + 1):
        for j in range(1, len(hdr) + 1):
            cell = ws.cell(row=r, column=j)
            cell.border = BORDER
            if r != tot:
                cell.font = F_BODY
            cell.number_format = {4: "0%", 6: "0.00", 8: "0.00", 10: "0.00", 13: "0.0"}.get(j, "0")
            if j == 1:
                cell.number_format = "General"

    # category matrix
    cat_names = [c[0] for c in categories]
    mtop = tot + 3
    ws.cell(row=mtop - 1, column=1, value="Corrections by category (counted items only)").font = \
        Font(name="Arial", size=11, bold=True, color="1F3864")
    for j, h in enumerate(["Drafter"] + cat_names + ["Total"], 1):
        ws.cell(row=mtop, column=j, value=h)
    style_header(ws, mtop, len(cat_names) + 2)
    ws.row_dimensions[mtop].height = 44
    for i, p in enumerate(drafters):
        r = mtop + 1 + i
        ws.cell(row=r, column=1, value=p)
        for j, cname in enumerate(cat_names, 2):
            hc = get_column_letter(j)
            ws.cell(row=r, column=j,
                    value=f'=COUNTIFS({lr("Drafter")},$A{r},{lr("Final Category")},{hc}${mtop},{lr("Weight")},">0")')
        ws.cell(row=r, column=len(cat_names) + 2,
                value=f"=SUM(B{r}:{get_column_letter(len(cat_names) + 1)}{r})")
        for j in range(1, len(cat_names) + 3):
            ws.cell(row=r, column=j).font = F_BODY
            ws.cell(row=r, column=j).border = BORDER
    ws.column_dimensions["A"].width = 16
    for j in range(2, max(len(hdr), len(cat_names) + 2) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 13
    ws.freeze_panes = "B6"

    if drafters:
        ch = BarChart()
        ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
        ch.title = "Corrections by category per drafter"
        ch.y_axis.title = "Corrections"
        ch.height, ch.width = 9, 22
        data = Reference(ws, min_col=2, max_col=len(cat_names) + 1, min_row=mtop, max_row=mtop + len(drafters))
        ch.add_data(data, titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=mtop + 1, max_row=mtop + len(drafters)))
        ws.add_chart(ch, f"A{mtop + len(drafters) + 3}")

    # ---------- Reviewers
    reviewers = sorted({r.get("Reviewer") for r in log if r.get("Reviewer")} |
                       {r.get("Approved By") for r in drawings if r.get("Approved By")})
    ws = ws_rev
    ws["A1"] = "Reviewers"
    ws["A1"].font = F_TITLE
    ws["A2"] = "How much each checker catches, and how clearly they write it up."
    ws["A2"].font = F_NOTE
    rh = ["Reviewer", "Items Raised", "Drawings Touched", "Items / Drawing", "Major Items",
          "Markups With No Written Comment", "Approval Stamps Applied", "Items Raised After Approval"]
    for j, h in enumerate(rh, 1):
        ws.cell(row=4, column=j, value=h)
    style_header(ws, 4, len(rh))
    ws.row_dimensions[4].height = 44
    for i, p in enumerate(reviewers):
        r = 5 + i
        f = [p, f'=COUNTIFS({lr("Reviewer")},$A{r})',
             f'=COUNTIFS({dr("Reviewers")},"*"&$A{r}&"*")',
             f'=IFERROR(B{r}/C{r},"")',
             f'=COUNTIFS({lr("Reviewer")},$A{r},{lr("Severity")},"Major")',
             f'=COUNTIFS({lr("Reviewer")},$A{r},{lr("Auto Category")},"{NO_TEXT_CATEGORY}")',
             f'=COUNTIFS({dr("Approved By")},$A{r})',
             f'=COUNTIFS({lr("Reviewer")},$A{r},{lr("After Approval")},"Yes")']
        for j, v in enumerate(f, 1):
            cell = ws.cell(row=r, column=j, value=v)
            cell.font, cell.border = F_BODY, BORDER
            if j == 4:
                cell.number_format = "0.00"
    ws.column_dimensions["A"].width = 16
    for j in range(2, len(rh) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 14

    # ---------- Trend
    months = sorted({r["Date Raised"].strftime("%Y-%m") for r in log if isinstance(r.get("Date Raised"), datetime)})
    ws = ws_trd
    ws["A1"] = "Trend: counted corrections per month"
    ws["A1"].font = F_TITLE
    ws["A2"] = "Month = when the reviewer raised the comment."
    ws["A2"].font = F_NOTE
    for j, h in enumerate(["Month"] + drafters + ["Total"], 1):
        ws.cell(row=4, column=j, value=h)
    style_header(ws, 4, len(drafters) + 2)
    for i, mth in enumerate(months):
        r = 5 + i
        ws.cell(row=r, column=1, value=mth)
        for j in range(2, len(drafters) + 2):
            hc = get_column_letter(j)
            ws.cell(row=r, column=j,
                    value=f'=COUNTIFS({lr("Month")},$A{r},{lr("Drafter")},{hc}$4,{lr("Weight")},">0")')
        ws.cell(row=r, column=len(drafters) + 2,
                value=f'=COUNTIFS({lr("Month")},$A{r},{lr("Weight")},">0")')
        for j in range(1, len(drafters) + 3):
            ws.cell(row=r, column=j).font = F_BODY
            ws.cell(row=r, column=j).border = BORDER
    ws.column_dimensions["A"].width = 10
    if months and drafters:
        ch = BarChart()
        ch.type = "col"
        ch.title = "Corrections per month"
        ch.height, ch.width = 8, 18
        ch.add_data(Reference(ws, min_col=2, max_col=len(drafters) + 1, min_row=4, max_row=4 + len(months)),
                    titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=4 + len(months)))
        ws.add_chart(ch, f"A{len(months) + 7}")

    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# =============================================================== MAIN
def collect_pdfs(paths):
    out = []
    for p in paths:
        if os.path.isdir(p):
            for root, _, files in os.walk(p):
                out += [os.path.join(root, f) for f in files if f.lower().endswith(".pdf")]
        elif p.lower().endswith(".pdf") and os.path.exists(p):
            out.append(p)
        else:
            print(f"  ! Skipped (not a PDF or not found): {p}")
    return sorted(set(out))


def apply_review_decisions(log):
    """Decisions made in the review page (review_data/decisions/latest.json) fill the report's own columns:
    Exclude -> Counts Against Drafter = No; a category you changed -> Category Override; your note -> Notes.
    Pending comments stay as they are (the report keeps the whole history)."""
    try:
        from review_tools import decisions
        dec = decisions.load()
    except Exception as e:                     # the review tools are optional for this script
        print(f"  (review decisions not used: {e})")
        return
    if not dec:
        return
    n = 0
    for r in log:
        d = dec.get(r.get("Item Key"))
        if not d or d.get("decision") == "pending":
            continue
        r["Counts Against Drafter"] = "No" if d["decision"] == "exclude" else "Yes"
        r["Category Override"] = d["category"] if d.get("category_changed") else ""
        if d.get("note"):
            r["Root Cause / Notes"] = d["note"]
        n += 1
    print(f"  Review decisions applied to {n} comment(s) (from {decisions.info()['exported_at']})")


def main():
    ap = argparse.ArgumentParser(description="Log and score drawing review comments from checked PDFs.")
    ap.add_argument("paths", nargs="+", help="PDF files and/or folders")
    ap.add_argument("--report", default=REPORT_DEFAULT, help=f"history workbook (default {REPORT_DEFAULT})")
    ap.add_argument("--criteria", default=CRITERIA_DEFAULT, help="categories / keywords file "
                    "(default review_criteria.txt next to this script)")
    args = ap.parse_args()

    pdfs = collect_pdfs(args.paths)
    if not pdfs:
        sys.exit("No PDFs found.")
    if os.path.exists(args.report):        # fail now, not after reading every PDF
        try:
            with open(args.report, "r+b"):
                pass
        except PermissionError:
            sys.exit(f"Cannot write {args.report}: it is open in Excel (or read-only). Close it and run again.")
    state = load_existing(args.report)
    people = People(state["people"])
    categories = load_criteria(args.criteria)
    classify = Classifier(categories)

    new_draw, new_items, new_raw = [], [], []
    for pdf in pdfs:
        try:
            dwg, items, raw = analyse_pdf(pdf, people, classify)
        except Exception as e:
            print(f"  ! Could not read {os.path.basename(pdf)}: {e}")
            continue
        new_draw.append(dwg)
        new_items += items
        new_raw += raw
        print(f"\n{dwg['Drawing No']} Rev {dwg['Rev']} {dwg['Hull']}  |  drafter: {dwg['Drafter (Auto)']} "
              f"({dwg['Drafter Source']})  |  {len(items)} item(s)")
        for it in items:
            print(f"   - [{classify(it['Comment'])}] {it['Reviewer']}: {it['Comment'] or '(markup only)'}"
                  f"  @ {it['Part'] or it['Section / Heading'] or 'page ' + str(it['Page'])}")

    log = merge(state["log"], new_items, "Item Key", LOG_COLS)
    for r in log:                              # re-classify everything with the current criteria
        r["Auto Category"] = classify(r.get("Comment"))
    apply_review_decisions(log)
    drawings = merge(state["drawings"], new_draw, "Drawing Key", DRAW_COLS)
    raw = merge(state["raw"], new_raw, "Annot Key", [(h, "auto", w) for h, w in RAW_COLS])

    if os.path.exists(args.report):
        shutil.copy2(args.report, os.path.splitext(args.report)[0] + ".backup.xlsx")
    build_report(args.report, log, drawings, raw, categories, people)
    print(f"\nSaved {args.report}: {len(drawings)} drawing(s), {len(log)} correction item(s) in history.")


if __name__ == "__main__":
    main()
