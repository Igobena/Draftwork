#!/usr/bin/env python3
"""
Export comments for the review page
===================================
Reads the checked drawing PDFs (read only, nothing is written to them), and writes:

    review_data/page/comments.json     every comment, grouped per drawing, with its auto category
                                       and the keyword that caused it
    review_data/page/crops/<id>.jpg    a picture of each marked-up area

Run:
    python review_tools/export_comments.py "#History"
    python review_tools/export_comments.py "#History" "D:/More Drawings"

Then ask Claude to publish (or update) the review page from review_data/page.
"""
import argparse
import json
import os
import sys
from collections import OrderedDict
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from review_tools import paths, ids, sheets  # noqa: E402
import drawing_review_analyzer as dra  # noqa: E402
import drafter_feedback as df  # noqa: E402

CROP_WIDTH, CROP_QUALITY = 560, 70


def read_all(folders):
    """-> OrderedDict drawing key -> drawing dict with its comments (newest copy of each comment wins)."""
    cats = dra.load_criteria()
    classify = dra.Classifier(cats)
    rx = {name: r for name, _, _, r, _ in classify.cats if r is not None}
    people = dra.People([])
    pdfs = dra.collect_pdfs(folders)
    pdfs.sort(key=os.path.getmtime)
    drawings = OrderedDict()
    for path in pdfs:
        fname = os.path.basename(path)
        try:
            dwg, items, _ = dra.analyse_pdf(path, people, classify)
        except Exception as e:
            print(f"  ! Could not read {fname}: {e}")
            continue
        fn = df.parse_file_name(fname)
        d = drawings.setdefault(dwg["Drawing Key"], dict(
            key=dwg["Drawing Key"], comments=OrderedDict(), files=[],
            code=fn["code"] or dwg["Drawing No"],
            title=fn["title"] or dwg["Title"] or "",
            where=fn["hull"] or dwg["Hull"] or (fn["std"] and f"STD {fn['std'][-1]}") or "Standard",
            rev=fn["rev"] or dwg["Rev"] or "",
        ))
        d["drafter"], d["drafter_from"] = dwg["Drafter (Auto)"], dwg["Drafter Source"]   # newest file wins
        if fname not in d["files"]:
            d["files"].append(fname)
        for it in items:
            prev = d["comments"].get(it["Item Key"])
            if prev and len(prev["_it"].get("Replies") or "") > len(it.get("Replies") or ""):
                continue
            text = dra.one_line(it["Comment"])
            auto = classify(text)
            m = rx[auto].search(text) if auto in rx else None
            it["_path"] = path
            d["comments"][it["Item Key"]] = dict(
                id=ids.comment_id(it["Item Key"]), item_key=it["Item Key"], page=it["Page"],
                reviewer=it["Reviewer"], date=it["Date Raised"].strftime("%Y-%m-%d %H:%M") if it["Date Raised"] else "",
                text=text, change=dra.one_line(it.get("Change")), part=it["Part"] or it["Section / Heading"] or "",
                replies=dra.one_line(it.get("Replies")), markups=it.get("Markups") or "",
                auto=auto, hit=m.group(0) if m else "", file=fname, _it=it)
    return cats, drawings


def main():
    ap = argparse.ArgumentParser(description="Export comments + pictures for the review page.")
    ap.add_argument("paths", nargs="+", help="PDF files and/or folders (read only)")
    args = ap.parse_args()
    paths.ensure()

    print("Reading drawings (read only)...")
    cats, drawings = read_all(args.paths)

    cache, out_dwgs, pics = {}, [], []
    for d in sorted(drawings.values(), key=lambda d: (d["drafter"].lower(), d["code"], d["where"], d["rev"])):
        comments = []
        for c in d["comments"].values():
            it = c.pop("_it")
            path = os.path.join(paths.CROP_CACHE, f"{c['id']}.jpg")
            if not os.path.exists(path):
                try:
                    open(path, "wb").write(df.crop_png(cache, it, CROP_WIDTH, CROP_QUALITY))
                except Exception as e:
                    print(f"  ! No picture for {c['file']} p{c['page']}: {e}")
                    path = None
            pics.append((c["id"], path))
            c["own"] = c["reviewer"].lower() == (d["drafter"] or "").lower()   # drafter's own note
            comments.append(c)
        comments.sort(key=lambda c: (c["date"], c["page"]))
        out_dwgs.append(dict(key=d["key"], code=d["code"], title=d["title"], where=d["where"], rev=d["rev"],
                             drafter=d["drafter"], drafter_from=d["drafter_from"], files=d["files"],
                             comments=comments))
    for doc in cache.values():
        doc.close()

    # pictures in page order, so one drawing's pictures share a sheet or two
    order = [(c["id"], dict(pics)[c["id"]]) for d in out_dwgs for c in d["comments"]]
    where, n_sheets = sheets.build(order, paths.CROPS)
    for d in out_dwgs:
        for c in d["comments"]:
            c["img"] = where.get(c["id"])
    data = dict(generated=datetime.now().strftime("%Y-%m-%d %H:%M"),
                sources=[os.path.basename(os.path.abspath(p)) for p in args.paths],
                grid=dict(cols=sheets.COLS, rows=sheets.ROWS),
                categories=[dict(name=c[0], severity=c[1], weight=c[2]) for c in cats],
                drawings=out_dwgs)
    with open(paths.PAGE_JSON, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=0)
    n = sum(len(d["comments"]) for d in out_dwgs)
    size = sum(os.path.getsize(os.path.join(paths.CROPS, x)) for x in os.listdir(paths.CROPS))
    print(f"\n{len(out_dwgs)} drawings, {n} comments, {len(where)} pictures in {n_sheets} sheets ({size / 1e6:.1f} MB)")
    print(f"-> {paths.PAGE_JSON}")


if __name__ == "__main__":
    main()
