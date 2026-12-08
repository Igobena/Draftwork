#!/usr/bin/env python3
"""
Import the review page's exports
================================
The page's "Export decisions" button saves  review_decisions_<date>_<time>.json  to Downloads.
This script files every new one:

  * moves it into   review_data/decisions/history/      (every export is kept, never overwritten)
  * copies the newest to  review_data/decisions/latest.json   (what the other scripts use)
  * adds an entry to  review_data/decisions/export_log.json:  when it was exported and imported,
    the counts, and what changed since the previous export. The log also keeps the page's own
    timeline of every Export press (including cancelled ones).

Run:
    python review_tools/import_labels.py                      newest exports in Downloads
    python review_tools/import_labels.py path/to/file.json    a specific file
    python review_tools/import_labels.py --downloads D:/Other/Folder
"""
import argparse
import glob
import hashlib
import json
import os
import shutil
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from review_tools import paths, decisions  # noqa: E402


def sha(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def load_log():
    if os.path.exists(paths.EXPORT_LOG):
        with open(paths.EXPORT_LOG, encoding="utf-8") as f:
            log = json.load(f)
    else:
        log = {}
    log.setdefault("imports", [])
    log.setdefault("presses", [])
    return log


def diff(prev, cur):
    """What changed between two exports, per comment."""
    a = {r["id"]: r for r in prev.get("decisions", [])} if prev else {}
    out = dict(newly_reviewed=0, decision_changed=0, category_changed=0, note_changed=0, new_comments=0)
    for r in cur.get("decisions", []):
        p = a.get(r["id"])
        if p is None:
            out["new_comments"] += 1
            if r["decision"] != "pending":
                out["newly_reviewed"] += 1
            continue
        if p["decision"] == "pending" and r["decision"] != "pending":
            out["newly_reviewed"] += 1
        elif p["decision"] != r["decision"]:
            out["decision_changed"] += 1
        if p.get("category") != r.get("category"):
            out["category_changed"] += 1
        if (p.get("note") or "") != (r.get("note") or ""):
            out["note_changed"] += 1
    return out


def main():
    ap = argparse.ArgumentParser(description="File the review page's exports into review_data/decisions.")
    ap.add_argument("files", nargs="*", help="export files (default: all new ones in Downloads)")
    ap.add_argument("--downloads", default=paths.DOWNLOADS, help="where the page's exports are saved")
    args = ap.parse_args()
    paths.ensure()

    files = args.files or glob.glob(os.path.join(args.downloads, paths.EXPORT_PREFIX + "*.json"))
    if not files:
        sys.exit(f"No {paths.EXPORT_PREFIX}*.json found in {args.downloads}. Press 'Export decisions' in the page first.")
    log = load_log()
    done = {e["sha256"] for e in log["imports"]}

    todo = []
    for f in files:
        try:
            data = decisions.read_export(f)
        except Exception as e:
            print(f"  ! Skipped {os.path.basename(f)}: {e}")
            continue
        h = sha(f)
        if h in done:
            print(f"  = Already imported: {os.path.basename(f)} (left where it is)")
            continue
        todo.append((data.get("exported_at", ""), f, data, h))
    todo.sort()

    prev = decisions.read_export(paths.LATEST) if os.path.exists(paths.LATEST) else None
    for exported_at, f, data, h in todo:
        name = os.path.basename(f)
        dest = os.path.join(paths.HISTORY, name)
        stem, ext = os.path.splitext(name)
        k = 2
        while os.path.exists(dest):
            dest = os.path.join(paths.HISTORY, f"{stem}_{k}{ext}")
            k += 1
        if os.path.abspath(f).startswith(os.path.abspath(args.downloads)):
            shutil.move(f, dest)                  # out of Downloads, into the history
        else:
            shutil.copy2(f, dest)                 # a file given by hand stays where it was
        changes = diff(prev, data)
        log["imports"].append(dict(
            exported_at=exported_at, imported_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            file=os.path.relpath(dest, paths.DECISIONS), sha256=h,
            comments_generated=data.get("comments_generated"), counts=data.get("counts", {}),
            custom_categories=data.get("custom_categories", []), changes_since_previous=changes))
        seen = {p.get("id") for p in log["presses"]}
        log["presses"] += [p for p in data.get("presses", []) if p.get("id") not in seen]
        if not prev or exported_at >= prev.get("exported_at", ""):
            shutil.copy2(dest, paths.LATEST)
            prev = data
        c = data.get("counts", {})
        print(f"  + {name}  exported {exported_at}: {c.get('include', 0)} included, {c.get('exclude', 0)} excluded, "
              f"{c.get('pending', 0)} pending, {c.get('recategorised', 0)} re-categorised  |  since previous: "
              + ", ".join(f"{v} {k.replace('_', ' ')}" for k, v in changes.items() if v))

    log["presses"].sort(key=lambda p: p.get("pressed_at", ""))
    log["imports"].sort(key=lambda e: e.get("exported_at", ""))
    with open(paths.EXPORT_LOG, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2)
    if todo:
        print(f"\nlatest.json = export of {prev.get('exported_at')}.  Log: {paths.EXPORT_LOG}")


if __name__ == "__main__":
    main()
