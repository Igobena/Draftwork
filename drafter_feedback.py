#!/usr/bin/env python3
"""
Drafter Feedback
================
Reads every checked drawing PDF in a folder, splits them by drafter and produces,
for each drafter:

  * <Drafter> - Drawing Review.xlsx   overview, every drawing, the history of each drawing, every correction
  * <Drafter> - Feedback.pdf          feedback report with a picture of every marked-up area

Uses drawing_review_analyzer.py for everything shared (keep both files in the same folder):
PDF reading and who drew it. Categories and keywords come from review_criteria.txt (shared).

Run:
    python drafter_feedback.py history
    python drafter_feedback.py history --drafters Syukri Rainer --out feedback

Who drew it:  the name in the file name (DONE-Syukri-..., RAINER-...). If the file name has no name,
the revision table / PDF author is used. Only drawings by one of --drafters get a report.

Your review decisions (review page -> review_tools/import_labels.py -> review_data/decisions/latest.json):
  * Excluded comments are left out. Your category is used where you changed it.
  * A drawing is only included once ALL its comments have a decision (it is "ready").
  * Notes you ticked "show in feedback PDF" are printed under the comment.
  * --draft: also include pending comments (automatic category); the PDF is marked DRAFT.

Optional personal notes: feedback_notes/<Drafter>.txt is printed in the PDF under "Checker's notes".
Plain paragraphs; lines starting with "- " become bullets.
"""
import argparse
import html
import io
import os
import re
import sys
from collections import Counter, OrderedDict, defaultdict
from datetime import datetime, timedelta

import drawing_review_analyzer as dra
from drawing_review_analyzer import fitz
from review_tools import decisions
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

DRAFTERS_DEFAULT = ["Syukri", "Rainer"]
NO_TEXT = dra.NO_TEXT_CATEGORY
UNCLASSIFIED = dra.UNCLASSIFIED

# One category list for everything: review_criteria.txt (loaded in main(), see --criteria).
# (Category, Severity, Weight, keyword regex, advice)
CATEGORIES, CAT, classify = [], {}, None


def use_criteria(path=None):
    global CATEGORIES, CAT, classify
    CATEGORIES = dra.load_criteria(path)
    CAT = {c[0]: c for c in CATEGORIES}
    classify = dra.Classifier(CATEGORIES)


# =============================================================== FILE NAMES
STATUS_RE = re.compile(r"(?i)\b(DONE|OPEN|IN REVIEW|WIP|PENDING|CHECKED|REVIEWED|CLOSED|HOLD|TODO)\b")


def parse_file_name(fname):
    """DONE-Syukri-GB5427-GB54[STD-B]-407-01-Forward Cabinet - REV B (2).PDF  (the drafter comes from
    drawing_review_analyzer.file_name_person, so both scripts agree)"""
    stem = os.path.splitext(fname)[0]
    stem = re.sub(r"\s*\(\d+\)\s*$", "", stem)                  # copy suffix (2)
    i = stem.upper().find("GB")
    prefix, rest = (stem[:i], stem[i:]) if i >= 0 else ("", stem)
    m = STATUS_RE.search(prefix)
    status = m.group(1).upper() if m else ""
    m = re.match(r"GB(\d{2})(\d{2})(?=[-\s])", rest)
    hull = f"GB{m.group(1)}-{m.group(2)}" if m else ""
    m = re.search(r"\[(STD-[A-Z])\]", rest)
    std = m.group(1) if m else ""
    m = re.search(r"(?<!\d)(\d{3}-\d{2})(?!\d)", rest)
    code = m.group(1) if m else ""
    rm = re.search(r"(?i)-\s*REV\s*([A-Z0-9]{0,3})\s*$", stem)
    rev = rm.group(1).upper() if rm else ""
    title = ""
    if m:
        end = rm.start() if rm else len(stem)
        title = stem[i + m.end() if i >= 0 else m.end():end].strip(" -_")
    return dict(status=status, hull=hull, std=std, code=code, rev=rev, title=title)


def match_drafter(name, drafters):
    n = (name or "").lower()
    return next((d for d in drafters if n and (n.startswith(d.lower()) or d.lower() in n)), "")


# =============================================================== COLLECT
def cat_info(name):
    """(name, severity, weight, pattern, advice); a category you created in the review page but that is
    not in review_criteria.txt yet counts as Review, weight 1."""
    return CAT.get(name) or (name, "Review", 1, "", "")


def apply_decisions(groups, dec, draft):
    """Your review-page decisions: drop excluded comments, use your category where you changed it,
    attach notes you ticked for the PDF. A drawing with pending comments is held back (not ready)
    unless draft=True. Returns (groups kept, groups held back)."""
    kept, held = [], []
    for g in groups:
        items, pending = [], 0
        for it in g["items"]:
            d = dec.get(it["Item Key"])
            state = d["decision"] if d else "pending"
            if state == "exclude":
                g["excluded"] += 1
                continue
            if state == "pending":
                pending += 1
            it["_reviewed"] = state != "pending"
            it["_mine"] = d["category"] if d and d.get("category_changed") else ""
            it["_note"] = d["note"] if d and d.get("note_in_pdf") and d.get("note") else ""
            items.append(it)
        g["items"], g["pending"] = items, pending
        (held if pending and not draft else kept).append(g)
    return kept, held


def finish(groups):
    for g in groups:
        for it in g["items"]:
            c = it.get("_mine") or classify(it["Comment"])
            info = cat_info(c)
            it["Category"], it["Severity"], it["Weight"] = c, info[1], info[2]
        g["items"].sort(key=lambda it: (it["Date Raised"] or datetime.min, it["Page"]))
        dates = [it["Date Raised"] for it in g["items"] if it["Date Raised"]]
        g["first"], g["last"] = (min(dates), max(dates)) if dates else (None, None)
        g["rounds"] = len({d.date() for d in dates})
        g["counted"] = [it for it in g["items"] if it["Weight"] > 0]
        g["major"] = sum(1 for it in g["counted"] if it["Severity"] == "Major")
        g["score"] = sum(it["Weight"] for it in g["items"])
        g["reviewers"] = list(OrderedDict.fromkeys(it["Reviewer"] for it in g["items"]))
    return groups


def collect(paths, drafters):
    pdfs = dra.collect_pdfs(paths)
    pdfs.sort(key=os.path.getmtime)      # newer copy wins when two files hold the same comment
    people = dra.People([])
    groups = OrderedDict()               # (person, code, where, rev) -> group
    unassigned = []
    for path in pdfs:
        fname = os.path.basename(path)
        try:
            dwg, items, _ = dra.analyse_pdf(path, people, dra.Classifier([]))
        except Exception as e:
            print(f"  ! Could not read {fname}: {e}")
            continue
        fn = parse_file_name(fname)
        # same drafter as the analyzer: file name first, then revision table / PDF author / title block
        person, how = match_drafter(dwg["Drafter (Auto)"], drafters), dwg["Drafter Source"]
        if not person:
            unassigned.append(f"{fname}  (found: {dwg['Drafter (Auto)']} from {dwg['Drafter Source']})")
            continue
        code = fn["code"] or (re.search(r"\d{3}-\d{2}", dwg["Drawing No"]) or [dwg["Drawing No"]])[0]
        where = fn["hull"] or dwg["Hull"] or (fn["std"] and f"STD {fn['std'][-1]}") or "Standard"
        rev = fn["rev"] or dwg["Rev"] or ""
        key = (person, code, where, rev)
        g = groups.setdefault(key, dict(
            person=person, code=code, where=where, rev=rev, std=fn["std"],
            title=fn["title"] or dwg["Title"], files=[], how=set(), status=set(), items=OrderedDict(),
            excluded=0))
        g["files"].append(path)
        g["how"].add(how)
        if fn["status"]:
            g["status"].add(fn["status"])
        for it in items:
            if it["Reviewer"].lower() == person.lower():      # drafter's own note on his drawing
                g["excluded"] += 1
                continue
            k = it["_nm"] or f"{fname}#{it['_xref']}"
            prev = g["items"].get(k)
            if prev and len(prev.get("Replies") or "") > len(it.get("Replies") or ""):
                continue
            it["_path"] = path
            g["items"][k] = it
        print(f"  {person:8} {code} {where:8} Rev {rev or '-':2} {len(items):3} item(s)  <- {fname}  [{how}]")
    for g in groups.values():
        g["items"] = list(g["items"].values())
    return list(groups.values()), unassigned


# =============================================================== STATS
def stats(groups):
    items = [it for g in groups for it in g["items"]]
    counted = [it for it in items if it["Weight"] > 0]
    cats = Counter(it["Category"] for it in counted)
    dates = [g["first"] for g in groups if g["first"]] + [g["last"] for g in groups if g["last"]]
    families = OrderedDict()
    for g in sorted(groups, key=lambda g: (g["code"], g["first"] or datetime.min)):
        families.setdefault(g["code"], []).append(g)
    weeks = OrderedDict()
    for g in sorted(groups, key=lambda g: g["first"] or datetime.max):
        if not g["first"]:
            continue
        monday = (g["first"] - timedelta(days=g["first"].weekday())).date()
        w = weeks.setdefault(monday, dict(drawings=0, counted=0))
        w["drawings"] += 1
        w["counted"] += len(g["counted"])
    n = len(groups)
    return dict(
        drawings=n, n_families=len(families), items=len(items), counted=len(counted),
        per_drawing=len(counted) / n if n else 0,
        major=sum(1 for it in counted if it["Severity"] == "Major"),
        rft=sum(1 for g in groups if not g["counted"]),
        no_text=sum(1 for it in items if it["Category"] == NO_TEXT),
        repeat=cats.get("Previous feedback not applied", 0),
        rounds=sum(g["rounds"] for g in groups) / n if n else 0,
        cats=cats, families=families, weeks=weeks,
        start=min(dates) if dates else None, end=max(dates) if dates else None,
        reviewers=Counter(it["Reviewer"] for it in items))


def label(g):
    return f"{g['code']} {g['title']}".strip()


def version(g):
    return f"{g['where']} Rev {g['rev'] or '-'}"


def fmt_d(d, with_time=False):
    return d.strftime("%d %b %Y %H:%M" if with_time else "%d %b %Y") if d else ""


# =============================================================== EXCEL
def write_excel(path, person, groups, st):
    wb = Workbook()
    ws = wb.active
    ws.title = "Overview"

    def header(ws, row, names, widths=None):
        for j, h in enumerate(names, 1):
            c = ws.cell(row=row, column=j, value=h)
            c.font, c.fill, c.border = dra.F_HEAD, dra.FILL_HEAD, dra.BORDER
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.row_dimensions[row].height = 30
        for j, w in enumerate(widths or [], 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    def body(ws, row, values, wrap=(), fmt=None):
        for j, v in enumerate(values, 1):
            c = ws.cell(row=row, column=j, value=v)
            c.font, c.border = dra.F_BODY, dra.BORDER
            c.alignment = Alignment(vertical="top", wrap_text=j in wrap)
            if fmt and j in fmt:
                c.number_format = fmt[j]

    ws["A1"] = f"Drawing review: {person}"
    ws["A1"].font = dra.F_TITLE
    ws["A2"] = f"Reviews from {fmt_d(st['start'])} to {fmt_d(st['end'])}.  Generated {fmt_d(datetime.now())}."
    ws["A2"].font = dra.F_NOTE
    kpis = [("Drawings checked", st["drawings"]), ("Different drawings (families)", st["n_families"]),
            ("Corrections counted", st["counted"]), ("Corrections per drawing", round(st["per_drawing"], 2)),
            ("Major corrections", st["major"]), ("Drawings with no corrections", st["rft"]),
            ("Previous feedback not applied", st["repeat"]), ("Markups with no written comment", st["no_text"]),
            ("Average review days per drawing", round(st["rounds"], 2))]
    header(ws, 4, ["Measure", "Value"], [36, 12, 12, 10])
    for i, (k, v) in enumerate(kpis, 5):
        body(ws, i, [k, v])

    top = 6 + len(kpis)
    ws.cell(row=top - 1, column=1, value="Corrections by category (counted only)").font = Font(name="Arial", bold=True)
    header(ws, top, ["Category", "Count", "%", "Severity"])
    rows = st["cats"].most_common()
    for i, (c, n) in enumerate(rows, top + 1):
        body(ws, i, [c, n, n / st["counted"] if st["counted"] else 0, cat_info(c)[1]], fmt={3: "0%"})
    if rows:
        ch = BarChart()
        ch.type, ch.title, ch.legend = "bar", "Corrections by category", None
        ch.height, ch.width = 8, 16
        ch.add_data(Reference(ws, min_col=2, min_row=top, max_row=top + len(rows)), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=top + 1, max_row=top + len(rows)))
        ch.y_axis.majorGridlines = None
        ws.add_chart(ch, "F4")

    wt = top + len(rows) + 3
    ws.cell(row=wt - 1, column=1, value="By week (week the drawing was first reviewed)").font = Font(name="Arial", bold=True)
    header(ws, wt, ["Week starting", "Drawings", "Corrections", "Per drawing"])
    for i, (wk, w) in enumerate(st["weeks"].items(), wt + 1):
        body(ws, i, [wk, w["drawings"], w["counted"], w["counted"] / w["drawings"]], fmt={1: "dd-mmm-yy", 4: "0.00"})

    # Drawings
    ws = wb.create_sheet("Drawings")
    cols = [("Drawing", 9), ("Title", 30), ("Hull / Std", 10), ("Rev", 5), ("Corrections", 11), ("Major", 7),
            ("Weighted", 9), ("No-text markups", 9), ("Not counted", 8), ("Review days", 8), ("First review", 12),
            ("Last review", 12), ("Reviewers", 22), ("Main issue", 30), ("File status", 10), ("Drafter from", 16),
            ("Files", 70)]
    header(ws, 1, [c[0] for c in cols], [c[1] for c in cols])
    for i, g in enumerate(sorted(groups, key=lambda g: g["first"] or datetime.max), 2):
        main = Counter(it["Category"] for it in g["counted"]).most_common(1)
        body(ws, i, [g["code"], g["title"], g["where"], g["rev"], len(g["counted"]), g["major"], g["score"],
                     sum(1 for it in g["items"] if it["Category"] == NO_TEXT),
                     len(g["items"]) - len(g["counted"]), g["rounds"], g["first"], g["last"],
                     ", ".join(g["reviewers"]), main[0][0] if main else "",
                     ", ".join(sorted(g["status"])), ", ".join(sorted(g["how"])),
                     "\n".join(os.path.basename(f) for f in g["files"])],
             wrap=(2, 13, 17), fmt={11: "dd-mmm-yy", 12: "dd-mmm-yy"})
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(len(groups), 1) + 1}"

    # Drawing History
    ws = wb.create_sheet("Drawing History")
    cols = [("Drawing", 9), ("Title", 30), ("Versions checked", 9), ("Versions (in order)", 40),
            ("Corrections per version", 22), ("Total corrections", 10), ("Per version", 9),
            ("Trend", 12), ("Most common issues", 45)]
    header(ws, 1, [c[0] for c in cols], [c[1] for c in cols])
    for i, (code, gs) in enumerate(st["families"].items(), 2):
        counts = [len(g["counted"]) for g in gs]
        trend = "" if len(gs) < 2 else ("Better" if counts[-1] < counts[0] else
                                         "Worse" if counts[-1] > counts[0] else "Same")
        cats = Counter(it["Category"] for g in gs for it in g["counted"]).most_common(3)
        body(ws, i, [code, gs[-1]["title"], len(gs), "\n".join(version(g) for g in gs),
                     " -> ".join(map(str, counts)), sum(counts), sum(counts) / len(gs), trend,
                     "\n".join(f"{c} ({n})" for c, n in cats)], wrap=(2, 4, 9), fmt={7: "0.0"})
    ws.freeze_panes = "C2"

    # Corrections
    ws = wb.create_sheet("Corrections")
    cols = [("Drawing", 9), ("Title", 24), ("Hull / Std", 10), ("Rev", 5), ("Reviewer", 11), ("Date", 15),
            ("Page", 5), ("Category", 26), ("Severity", 8), ("Counted", 8), ("Comment", 50), ("Marked Text", 14),
            ("Part", 24), ("Markups", 18), ("Replies", 30), ("Status", 10), ("Source File", 60)]
    header(ws, 1, [c[0] for c in cols], [c[1] for c in cols])
    i = 2
    for g in sorted(groups, key=lambda g: g["first"] or datetime.max):
        for it in g["items"]:
            body(ws, i, [g["code"], g["title"], g["where"], g["rev"], it["Reviewer"], it["Date Raised"], it["Page"],
                         it["Category"], it["Severity"], "Yes" if it["Weight"] > 0 else "No", it["Comment"],
                         it["Marked Text"], it["Part"], it["Markups"], it["Replies"], it["Status"],
                         os.path.basename(it["_path"])],
                 wrap=(2, 11, 15), fmt={6: "dd-mmm-yy hh:mm"})
            i += 1
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(i - 1, 1)}"

    # Categories guide
    ws = wb.create_sheet("Category Guide")
    header(ws, 1, ["Category", "Severity", "Weight", "Advice"], [34, 9, 8, 110])
    for i, (name, sev, w, _, adv) in enumerate(CATEGORIES, 2):
        body(ws, i, [name, sev, w, adv], wrap=(4,))
    wb.save(path)


# =============================================================== PDF
ACCENT = "#1F3864"
CSS = f"""
* {{ font-family: sans-serif; }}
body {{ font-size: 9.5pt; color: #222; }}
h1 {{ font-size: 20pt; color: {ACCENT}; margin: 0 0 2pt 0; }}
h2 {{ font-size: 13pt; color: {ACCENT}; margin: 14pt 0 5pt 0; border-bottom: 1px solid {ACCENT}; }}
h3 {{ font-size: 11pt; color: {ACCENT}; margin: 12pt 0 2pt 0; }}
p {{ margin: 3pt 0; }}
.sub {{ color: #666; font-size: 9pt; }}
.small {{ color: #666; font-size: 8pt; }}
table {{ border-collapse: collapse; width: 100%; }}
td, th {{ border: 1px solid #ccc; padding: 3pt; vertical-align: top; font-size: 8.5pt; text-align: left; }}
th {{ color: {ACCENT}; border-bottom: 1.5px solid {ACCENT}; }}
.kpi td {{ text-align: center; border: 1px solid #ccc; }}
.big {{ font-size: 16pt; font-weight: bold; color: {ACCENT}; }}
.cat {{ font-weight: bold; color: {ACCENT}; }}
.major {{ color: #B00020; font-weight: bold; }}
.quote {{ font-style: italic; color: #444; }}
.notes {{ padding: 6pt; border: 1px solid #E0C870; }}
.item td {{ border: none; border-bottom: 1px solid #ddd; }}
"""


def bar_chart_png(rows, width=520):
    """rows: [(label, value)] -> PNG bytes, horizontal bars drawn as SVG and rendered by MuPDF."""
    bh, gap, lw = 16, 6, 210
    vmax = max(v for _, v in rows) or 1
    h = len(rows) * (bh + gap) + 10
    parts = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{h}">',
             f'<rect width="{width}" height="{h}" fill="white"/>']
    for i, (lab, v) in enumerate(rows):
        y = 5 + i * (bh + gap)
        w = (width - lw - 40) * v / vmax
        parts.append(f'<text x="{lw - 6}" y="{y + bh - 4}" font-family="Arial" font-size="11" '
                     f'text-anchor="end" fill="#333">{html.escape(lab)}</text>')
        parts.append(f'<rect x="{lw}" y="{y}" width="{max(w, 1):.1f}" height="{bh}" fill="{ACCENT}" rx="2"/>')
        parts.append(f'<text x="{lw + w + 5:.1f}" y="{y + bh - 4}" font-family="Arial" font-size="11" '
                     f'fill="#333">{v}</text>')
    parts.append("</svg>")
    svg = fitz.open(stream="".join(parts).encode(), filetype="svg")
    return svg[0].get_pixmap(matrix=fitz.Matrix(2, 2)).tobytes("png")


def crop_png(doc_cache, it, width=700, quality=80):
    path = it["_path"]
    if path not in doc_cache:
        doc_cache[path] = fitz.open(path)
    page = doc_cache[path][it["Page"] - 1]
    area = fitz.Rect(it["_area"])
    pad = 35
    clip = fitz.Rect(area.x0 - pad, area.y0 - pad, area.x1 + pad, area.y1 + pad)
    # fixed 4:3 frame (same shape as the <img> box), at least 260 x 195 pt, centred on the marked area
    w = max(clip.width, clip.height * 4 / 3, 260)
    h = w * 3 / 4
    c = (clip.tl + clip.br) / 2
    clip = fitz.Rect(c.x - w / 2, c.y - h / 2, c.x + w / 2, c.y + h / 2)
    pr = page.rect                       # slide the frame back inside the page instead of cutting it
    clip += (max(pr.x0 - clip.x0, 0) - max(clip.x1 - pr.x1, 0), max(pr.y0 - clip.y0, 0) - max(clip.y1 - pr.y1, 0)) * 2
    clip &= pr
    if clip.is_empty:
        clip = pr
    zoom = min(3.0, width / max(clip.width, 1))
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip)
    return pix.tobytes("jpg", jpg_quality=quality) if hasattr(pix, "tobytes") else pix.tobytes("png")


def read_notes(notes_dir, person):
    p = os.path.join(notes_dir, f"{person}.txt")
    if not os.path.exists(p):
        return ""
    out, bullets = [], []
    for line in open(p, encoding="utf-8").read().splitlines() + [""]:
        s = line.strip()
        if s.startswith("- "):
            bullets.append(f"<li>{html.escape(s[2:])}</li>")
            continue
        if bullets:
            out.append("<ul>" + "".join(bullets) + "</ul>")
            bullets = []
        if s:
            out.append(f"<p>{html.escape(s)}</p>")
    return "".join(out)


def write_pdf(path, person, groups, st, notes_html, draft=False, held=0):
    arch = fitz.Archive()
    e = html.escape
    H = []
    H.append(f"<h1>Drawing Review Feedback{' (DRAFT)' if draft else ''}</h1>")
    H.append(f"<p class='sub'><b>{e(person)}</b> &#183; reviews from {fmt_d(st['start'])} to {fmt_d(st['end'])}"
             f" &#183; generated {fmt_d(datetime.now())}</p>")
    pend = sum(1 for g in groups for it in g["items"] if not it.get("_reviewed"))
    if draft and pend:
        H.append(f"<p class='major'>DRAFT: {pend} comment(s) in this report have not been reviewed by the checker "
                 f"yet; their category is automatic and may change.</p>")
    if held:
        H.append(f"<p class='small'>{held} drawing(s) still under review are not included yet.</p>")
    k = [(st["drawings"], "drawings checked"), (st["counted"], "corrections"),
         (f"{st['per_drawing']:.1f}", "corrections per drawing"), (st["major"], "major"),
         (f"{st['rft']}/{st['drawings']}", "with no corrections")]
    H.append("<table class='kpi'><tr>" + "".join(
        f"<td><span class='big'>{v}</span><br/>{t}</td>" for v, t in k) + "</tr></table>")

    # 1. summary
    top = [(c, n) for c, n in st["cats"].most_common() if c not in (NO_TEXT, UNCLASSIFIED)]
    H.append("<h2>1. Summary</h2>")
    H.append(f"<p>Across <b>{st['drawings']}</b> checked drawings ({st['n_families']} different drawings), reviewers "
             f"raised <b>{st['counted']}</b> corrections, <b>{st['per_drawing']:.1f}</b> per drawing. "
             f"<b>{st['rft']}</b> drawing(s) passed with no corrections.</p>")
    if top:
        H.append("<p>Most frequent topics: " + ", ".join(
            f"<b>{e(c)}</b> ({n}, {n / st['counted']:.0%})" for c, n in top[:3]) + ".</p>")
    if st["repeat"]:
        H.append(f"<p class='major'>{st['repeat']} comment(s) asked to apply feedback that had already been given "
                 f"before. This is the easiest one to fix: close every previous comment before resubmitting.</p>")
    if st["no_text"]:
        H.append(f"<p>{st['no_text']} markup(s) had no written comment. Each one is shown with a picture in "
                 f"section 5; if the reason is not obvious, ask the checker.</p>")
    weeks = list(st["weeks"].items())
    if len(weeks) >= 2:
        H.append("<p>Corrections per drawing by week first reviewed: " + ", ".join(
            f"{wk.strftime('%d %b')}: {w['counted'] / w['drawings']:.1f}" for wk, w in weeks) + ".</p>")

    # 2. categories
    H.append("<h2>2. What reviewers flag most</h2>")
    rows = st["cats"].most_common()
    if rows:
        arch.add(bar_chart_png(rows), "cats.png")
        H.append("<img src='cats.png' width='500'/>")
        H.append("<table><tr><th>Category</th><th>Count</th><th>%</th><th>Severity</th></tr>" + "".join(
            f"<tr><td>{e(c)}</td><td>{n}</td><td>{n / st['counted']:.0%}</td><td>{cat_info(c)[1]}</td></tr>"
            for c, n in rows) + "</table>")

    # 3. focus areas
    H.append("<h2>3. Focus areas</h2>")
    focus = top[:4]
    if not focus:
        H.append("<p>No recurring topic.</p>")
    for c, n in focus:
        ex = [it for g in groups for it in g["counted"] if it["Category"] == c and it["Comment"]]
        ex = sorted(OrderedDict((it["Comment"].lower(), it) for it in ex).values(),
                    key=lambda it: -len(it["Comment"]))[:3]      # most descriptive examples
        H.append(f"<h3>{e(c)} &#8212; {n} time(s)</h3><p>{e(cat_info(c)[4])}</p>")
        for it in ex:
            H.append(f"<p class='quote'>&#8220;{e(it['Comment'][:220])}&#8221; "
                     f"<span class='small'>({e(it['Reviewer'])}, {e(it.get('_label', ''))})"
                     f"</span></p>")

    if notes_html:
        H.append("<h2>4. Checker's notes</h2>")
        H.append(f"<div class='notes'>{notes_html}</div>")

    # history
    H.append(f"<h2>{5 if notes_html else 4}. Drawing history</h2>")
    H.append("<p class='small'>Every version of each drawing that was checked, in review order. "
             "Corrections = counted corrections on that version.</p>")
    H.append("<table><tr><th>Drawing</th><th>Versions checked</th><th>Corrections</th><th>Main issues</th></tr>")
    for code, gs in st["families"].items():
        cats = Counter(it["Category"] for g in gs for it in g["counted"]).most_common(2)
        H.append(f"<tr><td><b>{e(code)}</b> {e(gs[-1]['title'])}</td>"
                 f"<td>{'<br/>'.join(e(version(g)) + ' &#183; ' + (g['first'].strftime('%d %b %y') if g['first'] else '') for g in gs)}</td>"
                 f"<td>{'<br/>'.join(str(len(g['counted'])) for g in gs)}</td>"
                 f"<td>{'<br/>'.join(e(c) + f' ({n})' for c, n in cats)}</td></tr>")
    H.append("</table>")

    # checklist
    H.append(f"<h2>{6 if notes_html else 5}. Checklist before submitting a drawing</h2><ul>")
    for c, _ in focus:
        H.append(f"<li><b>{e(c)}:</b> {e(cat_info(c)[4])}</li>")
    H.append("<li><b>Previous comments:</b> every comment from the last check is answered in the PDF.</li></ul>")

    # drawing by drawing
    H.append(f"<h2 style='page-break-before: always'>{7 if notes_html else 6}. Drawing by drawing</h2>")
    cache, n_img = {}, 0
    for g in sorted(groups, key=lambda g: (g["code"], g["first"] or datetime.min)):
        H.append(f"<h3>{e(label(g))} &#8212; {e(version(g))}</h3>")
        H.append(f"<p class='small'>Reviewed {fmt_d(g['first'])}"
                 f"{' to ' + fmt_d(g['last']) if g['last'] and g['last'].date() != g['first'].date() else ''}"
                 f" by {e(', '.join(g['reviewers']) or '-')} &#183; <b>{len(g['counted'])}</b> correction(s), "
                 f"{g['major']} major &#183; files: {e(', '.join(os.path.basename(f) for f in g['files']))}</p>"
                 if g["items"] else
                 f"<p class='small'>No comments found &#183; files: "
                 f"{e(', '.join(os.path.basename(f) for f in g['files']))}</p>")
        if not g["items"]:
            continue
        H.append("<table class='item'>")
        for it in g["items"]:
            n_img += 1
            name = f"i{n_img}.jpg"
            try:
                arch.add(crop_png(cache, it), name)
                img = f"<img src='{name}' width='224' height='168'/>"
            except Exception as ex:
                img = f"<span class='small'>(no picture: {e(str(ex))})</span>"
            sev = "major" if it["Severity"] == "Major" and it["Weight"] > 0 else "cat"
            txt = [f"<span class='{sev}'>{e(it['Category'])}</span>"
                   f"{'' if it['Weight'] > 0 else ' <span class=small>(not counted)</span>'}",
                   f"<p>{e(it['Comment']) if it['Comment'] else '<i>(markup only, no written comment)</i>'}</p>"]
            if it["Change"]:
                txt.append(f"<p>Change: <b>{e(it['Change'])}</b></p>")
            if it.get("_note"):
                txt.append(f"<p><b>Checker's note:</b> {e(it['_note'])}</p>")
            if it["Part"] or it["Section / Heading"]:
                txt.append(f"<p class='small'>Part: {e(it['Part'] or it['Section / Heading'])}</p>")
            if it["Replies"]:
                txt.append(f"<p class='small'>Replies: {e(it['Replies'])}</p>")
            txt.append(f"<p class='small'>{e(it['Reviewer'])} &#183; {fmt_d(it['Date Raised'], True)} "
                       f"&#183; page {it['Page']}</p>")
            H.append(f"<tr><td width='240'>{img}</td><td>{''.join(txt)}</td></tr>")
        H.append("</table>")
    for d in cache.values():
        d.close()

    story = fitz.Story(html="<body>" + "".join(H) + "</body>", user_css=CSS, archive=arch)
    mediabox = fitz.paper_rect("a4")
    where = mediabox + (40, 45, -40, -45)
    buf = io.BytesIO()
    writer = fitz.DocumentWriter(buf)
    more = 1
    while more:
        dev = writer.begin_page(mediabox)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
    writer.close()

    doc = fitz.open("pdf", buf.getvalue())
    for i, page in enumerate(doc, 1):
        page.insert_text((40, page.rect.height - 22), f"{person} - Drawing Review Feedback", fontsize=7.5,
                         color=(0.45, 0.45, 0.45))
        page.insert_text((page.rect.width - 85, page.rect.height - 22), f"Page {i} of {len(doc)}",
                         fontsize=7.5, color=(0.45, 0.45, 0.45))
    doc.save(path, garbage=3, deflate=True)
    doc.close()


# =============================================================== MAIN
def main():
    ap = argparse.ArgumentParser(description="Per-drafter review history workbook and feedback PDF.")
    ap.add_argument("paths", nargs="+", help="PDF files and/or folders")
    ap.add_argument("--drafters", nargs="+", default=DRAFTERS_DEFAULT, help="drafter names (as in file names)")
    ap.add_argument("--out", default="feedback", help="output folder (default: feedback)")
    ap.add_argument("--notes", default="feedback_notes", help="folder with <Drafter>.txt notes (optional)")
    ap.add_argument("--criteria", default=dra.CRITERIA_DEFAULT, help="categories / keywords file "
                    "(default review_criteria.txt next to the scripts)")
    ap.add_argument("--draft", action="store_true", help="also include comments not yet reviewed in the "
                    "review page (automatic category), marked DRAFT")
    args = ap.parse_args()
    use_criteria(args.criteria)
    dec = decisions.load()
    info = decisions.info()
    if not dec and not args.draft:
        sys.exit("No review decisions yet (review_data/decisions/latest.json). Review the comments in the review "
                 "page, export, run review_tools/import_labels.py, or use --draft for a preview.")
    print(f"Decisions: {'export of ' + info['exported_at'] if info else 'none'}{'  |  DRAFT mode' if args.draft else ''}")

    print("Reading drawings...")
    groups, unassigned = collect(args.paths, args.drafters)
    groups, held_back = apply_decisions(groups, dec, args.draft)
    finish(groups)
    os.makedirs(args.out, exist_ok=True)
    for person in args.drafters:
        gs = [g for g in groups if g["person"] == person]
        held = [g for g in held_back if g["person"] == person]
        if not gs:
            print(f"\n{person}: no drawing ready for feedback ({len(held)} still with pending comments)")
            continue
        for g in gs:
            for it in g["items"]:
                it["_label"] = f"{g['code']} {g['where']}"
        st = stats(gs)
        xlsx = os.path.join(args.out, f"{person} - Drawing Review.xlsx")
        pdf = os.path.join(args.out, f"{person} - Feedback.pdf")
        try:
            write_excel(xlsx, person, gs, st)
            write_pdf(pdf, person, gs, st, read_notes(args.notes, person), args.draft, len(held))
        except PermissionError as ex:
            sys.exit(f"Cannot write {ex.filename}: close it (Excel / PDF viewer) and run again.")
        print(f"\n{person}: {st['drawings']} drawings, {st['counted']} corrections "
              f"({st['per_drawing']:.1f}/drawing)  ->  {xlsx}  |  {pdf}")
        if held:
            print("   held back (pending comments): " + ", ".join(f"{g['code']} {g['where']}" for g in held))
    if unassigned:
        print("\nNot assigned to anyone (add the name to the file name, or use --drafters):")
        for u in unassigned:
            print("   ", u)


if __name__ == "__main__":
    main()
