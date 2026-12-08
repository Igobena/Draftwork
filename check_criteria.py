#!/usr/bin/env python3
"""
Check Criteria
==============
Fast test of review_criteria.txt while you tune it. Re-sorts every comment already logged in the
report (Drawing_Review_Report.xlsx, 'Correction Log') with the current criteria file. No PDFs are read,
so it takes seconds.

Run:
    python check_criteria.py                          counts per category + every Unclassified comment
    python check_criteria.py --show "Equipment"       comments in categories whose name contains "Equipment"
    python check_criteria.py --find "glass"           which category every comment containing "glass" lands in

Each run also lists the comments that changed category since the previous check.
Comments only reach the report after drawing_review_analyzer.py has read their PDF once.
"""
import argparse
import json
import os
import sys
from collections import Counter

import drawing_review_analyzer as dra
from openpyxl import load_workbook

LAST = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".check_criteria_last.json")


def main():
    ap = argparse.ArgumentParser(description="Test review_criteria.txt against the comments in the report.")
    ap.add_argument("--report", default=dra.REPORT_DEFAULT, help=f"report workbook (default {dra.REPORT_DEFAULT})")
    ap.add_argument("--criteria", default=dra.CRITERIA_DEFAULT, help="criteria file (default review_criteria.txt)")
    ap.add_argument("--show", help="list the comments of categories whose name contains this text")
    ap.add_argument("--find", help="list the comments containing this text, with their category")
    args = ap.parse_args()

    if not os.path.exists(args.report):
        sys.exit(f"{args.report} not found. Run drawing_review_analyzer.py on your PDFs first.")
    cats = dra.load_criteria(args.criteria)
    rx = {name: dra.re.compile(pat, dra.re.I) for name, _, _, pat, _ in cats if pat}
    weight = {c[0]: c[2] for c in cats}
    classify = dra.Classifier(cats)

    ws = load_workbook(args.report, read_only=True)["Correction Log"]
    rows = ws.iter_rows(values_only=True)
    head = list(next(rows))
    ci, ki, di = head.index("Comment"), head.index("Item Key"), head.index("Drawing No")
    items = []
    for r in rows:
        text = dra.one_line(r[ci])
        cat = classify(text)
        m = rx[cat].search(text) if cat in rx else None
        items.append(dict(key=r[ki], dwg=r[di], text=text, cat=cat, hit=m.group(0) if m else ""))

    n = len(items)
    counts = Counter(it["cat"] for it in items)
    print(f"\n{n} comments in {args.report}, sorted with {os.path.basename(args.criteria)}\n")
    for name, sev, w, _, _ in cats:
        k = counts.get(name, 0)
        print(f"  {k:4}  {k / n:5.0%}  {name}  ({sev}, weight {w})" if n else f"  {name}")

    def show(title, sel):
        print(f"\n{title} ({len(sel)}):")
        for it in sorted(sel, key=lambda it: (it["cat"], it["text"].lower())):
            hit = f"  <- '{it['hit']}'" if it["hit"] else ""
            print(f"  [{it['cat']}] {it['text'][:110] or '(no text)'}{hit}   ({it['dwg']})")

    if args.show:
        sel = [it for it in items if args.show.lower() in it["cat"].lower() and it["text"]]
        show(f"Comments in categories matching '{args.show}'", sel)
    if args.find:
        sel = [it for it in items if args.find.lower() in it["text"].lower()]
        show(f"Comments containing '{args.find}'", sel)
    if not args.show and not args.find:
        unc = Counter(it["text"] for it in items if it["cat"] == dra.UNCLASSIFIED)
        print(f"\nUnclassified comments ({sum(unc.values())}), add keywords for them if they should count somewhere:")
        for t, k in sorted(unc.items(), key=lambda x: x[0].lower()):
            print(f"  {t[:120]}" + (f"   (x{k})" if k > 1 else ""))

    now = {str(it["key"]): it["cat"] for it in items if it["key"]}
    if os.path.exists(LAST):
        before = json.load(open(LAST, encoding="utf-8"))
        moved = [it for it in items if before.get(str(it["key"]), it["cat"]) != it["cat"]]
        print(f"\nChanged since the last check ({len(moved)}):")
        for it in moved:
            print(f"  {before[str(it['key'])]}  ->  {it['cat']}:  {it['text'][:90] or '(no text)'}")
    json.dump(now, open(LAST, "w", encoding="utf-8"))
    counted = sum(1 for it in items if weight.get(it["cat"], 1) > 0)
    print(f"\nCounted as corrections: {counted} of {n}. Happy with it? Re-run drawing_review_analyzer.py "
          f"and drafter_feedback.py to update the report and the PDFs.")


if __name__ == "__main__":
    main()
