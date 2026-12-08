#!/usr/bin/env python3
"""
Learn from your decisions
=========================
Uses your latest review-page decisions as the answer key and checks review_criteria.txt against them.
No model and no AI: it counts which keyword put each comment in which category, compared with what you
chose, and proposes plain keyword edits.

Writes to review_data/proposals/:
    review_criteria.proposed_<time>.txt   the criteria file with the proposed changes
    learn_report_<time>.md                score, where the keywords disagree with you, every change and why

A change is only proposed if it makes the score on your decisions better (never worse).
Your review_criteria.txt is not touched unless you pass --apply (the old file is kept in
review_data/criteria_history/ first).

Run:
    python review_tools/learn_criteria.py
    python review_tools/learn_criteria.py --apply
"""
import argparse
import os
import re
import shutil
import sys
from collections import Counter, defaultdict
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from review_tools import paths, decisions  # noqa: E402
import drawing_review_analyzer as dra  # noqa: E402

SPECIAL = (dra.NO_TEXT_CATEGORY, dra.UNCLASSIFIED)
STOP = set("""about above after again also always another because been before being below between both
change check could does doing done down drawing each from have here into just like make more most need
needs only other over please same should show some such than that their them then there these they this
those through under very want what when where which while will with would your page sure yes""".split())
WORD_RE = re.compile(r"[a-z][a-z\-]{3,}")


# ------------------------------------------------------------------ the model = the criteria blocks
def blocks_from_file(path):
    header, cats = dra.parse_criteria(path)
    blocks = []
    for c in cats:
        kws = []
        for _, k in c["kw"]:
            try:
                kws.append((k, re.compile(k, re.I)))
            except re.error:
                pass
        blocks.append(dict(name=c["name"], sev=c["sev"], weight=c["weight"], advice=c["advice"], kw=kws))
    return header, blocks


def predict(blocks, text):
    """-> (category, keyword that decided it)"""
    for b in blocks:
        if b["name"] in SPECIAL:
            continue
        for k, rx in b["kw"]:
            if rx.search(text):
                return b["name"], k
    return dra.UNCLASSIFIED, ""


def score(blocks, labels):
    return sum(1 for r in labels if predict(blocks, r["text"])[0] == r["truth"])


def copy_blocks(blocks):
    return [dict(b, kw=list(b["kw"])) for b in blocks]


def write_criteria(path, header, blocks, stamp):
    out = [header.rstrip("\n"), f"# Proposed by learn_criteria.py on {stamp} from your review decisions.", ""]
    special = [b for b in blocks if b["name"] in SPECIAL]
    for b in [b for b in blocks if b["name"] not in SPECIAL] + special:
        out += [f"[{b['name']}]", f"severity: {b['sev']}", f"weight: {b['weight']}", f"advice: {b['advice']}",
                "keywords:"] + [f"    {k}" for k, _ in b["kw"]] + [""]
    open(path, "w", encoding="utf-8").write("\n".join(out))


# ------------------------------------------------------------------ learning steps
def keyword_stats(blocks, labels):
    st = defaultdict(lambda: dict(right=0, wrong=0, wrong_to=Counter(), examples=[]))
    for r in labels:
        cat, kw = predict(blocks, r["text"])
        if not kw:
            continue
        s = st[(cat, kw)]
        if cat == r["truth"]:
            s["right"] += 1
        else:
            s["wrong"] += 1
            s["wrong_to"][r["truth"]] += 1
            if len(s["examples"]) < 3:
                s["examples"].append(r["text"])
    return st


def word_candidates(blocks, labels, min_support):
    """Words that keep showing up in comments you put in one category, rarely in others."""
    words_by = defaultdict(Counter)
    total = Counter()
    for r in labels:
        ws = set(WORD_RE.findall(r["text"].lower())) - STOP
        for w in ws:
            words_by[r["truth"]][w] += 1
            total[w] += 1
    missed = Counter()
    for r in labels:
        if predict(blocks, r["text"])[0] != r["truth"]:
            for w in set(WORD_RE.findall(r["text"].lower())) - STOP:
                missed[(r["truth"], w)] += 1
    out = []
    for (cat, w), n in missed.items():
        precision = words_by[cat][w] / total[w]
        if words_by[cat][w] >= min_support and precision >= 0.75:
            out.append((n, precision, cat, w))
    out.sort(reverse=True)
    return out


def learn(blocks, labels, min_support, log):
    base = score(blocks, labels)
    names = [b["name"] for b in blocks]

    # 1. categories you created in the review page
    new = sorted({r["truth"] for r in labels} - set(names))
    for name in new:
        pos = 1 if blocks and blocks[0]["name"] == "Not a correction" else 0
        blocks.insert(pos, dict(name=name, sev="Major", weight=2, advice="", kw=[]))
        log.append(f"NEW CATEGORY [{name}] (created in the review page; severity/weight/advice are defaults, "
                   f"check them)")

    # 2. remove keywords that are mostly wrong
    st = keyword_stats(blocks, labels)
    for (cat, kw), s in sorted(st.items(), key=lambda x: -x[1]["wrong"]):
        if s["wrong"] <= s["right"]:
            continue
        trial = copy_blocks(blocks)
        b = next(b for b in trial if b["name"] == cat)
        b["kw"] = [x for x in b["kw"] if x[0] != kw]
        new_score = score(trial, labels)
        if new_score > base:
            log.append(f"REMOVE  '{kw}' from [{cat}]: it was right {s['right']}x, wrong {s['wrong']}x "
                       f"(you chose {', '.join(f'{c} {n}x' for c, n in s['wrong_to'].most_common())}). "
                       f"Score {base} -> {new_score}. e.g. \"{s['examples'][0][:80]}\"")
            blocks[:], base = trial, new_score

    # 3. add words that point to the category you chose
    for n, precision, cat, w in word_candidates(blocks, labels, min_support):
        trial = copy_blocks(blocks)
        b = next(b for b in trial if b["name"] == cat)
        k = rf"\b{re.escape(w)}"
        if any(x[0] == k for x in b["kw"]):
            continue
        b["kw"].append((k, re.compile(k, re.I)))
        new_score = score(trial, labels)
        if new_score > base:
            log.append(f"ADD     '{k}' to [{cat}]: in {precision:.0%} of the comments containing '{w}' you chose "
                       f"[{cat}]. Score {base} -> {new_score}.")
            blocks[:], base = trial, new_score
    return base


# ------------------------------------------------------------------ main
def main():
    ap = argparse.ArgumentParser(description="Compare your review decisions with review_criteria.txt and propose edits.")
    ap.add_argument("--criteria", default=dra.CRITERIA_DEFAULT)
    ap.add_argument("--decisions", default=paths.LATEST, help="decisions file (default: latest import)")
    ap.add_argument("--out", default=paths.PROPOSALS)
    ap.add_argument("--min-support", type=int, default=2, help="a new keyword needs at least this many of your "
                    "comments behind it (default 2)")
    ap.add_argument("--apply", action="store_true", help="replace review_criteria.txt with the proposal "
                    "(the current file is kept in review_data/criteria_history/)")
    args = ap.parse_args()
    paths.ensure()
    os.makedirs(args.out, exist_ok=True)

    if not os.path.exists(args.decisions):
        sys.exit("No decisions yet. Export from the review page and run review_tools/import_labels.py first.")
    data = decisions.read_export(args.decisions)
    rows = data.get("decisions", [])
    labels = [dict(text=dra.one_line(r["text"]), truth=r["category"], auto=r["auto"], explicit=r.get("category_changed"))
              for r in rows if r.get("decision") == "include" and dra.one_line(r.get("text"))]
    skipped = Counter("excluded" if r["decision"] == "exclude" else "pending" if r["decision"] == "pending"
                      else "no text" for r in rows
                      if not (r.get("decision") == "include" and dra.one_line(r.get("text"))))
    if not labels:
        sys.exit("No included comments with text in the decisions yet: nothing to learn from.")

    header, blocks = blocks_from_file(args.criteria)
    before = score(blocks, labels)
    confusion = Counter((predict(blocks, r["text"])[0], r["truth"]) for r in labels)
    wrong_pairs = [(n, a, t) for (a, t), n in confusion.items() if a != t]
    wrong_pairs.sort(reverse=True)

    log = []
    after = learn(blocks, labels, args.min_support, log)
    stamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    prop = os.path.join(args.out, f"review_criteria.proposed_{stamp}.txt")
    rep = os.path.join(args.out, f"learn_report_{stamp}.md")
    write_criteria(prop, header, blocks, stamp)

    n = len(labels)
    md = [f"# Learning report {stamp}", "",
          f"Decisions: export of {data.get('exported_at')} ({os.path.basename(args.decisions)})", "",
          f"Comments used: **{n}** (included, with text). Not used: "
          + ", ".join(f"{v} {k}" for k, v in skipped.items()), "",
          f"Keywords agree with you: **{before}/{n} ({before / n:.0%})** now, **{after}/{n} ({after / n:.0%})** "
          f"with the proposal.", "",
          "## Where the keywords disagree with you (current criteria)", "",
          "| Keywords said | You chose | Times |", "|---|---|---|"]
    md += [f"| {a} | {t} | {k} |" for k, a, t in wrong_pairs[:25]] or ["| - | - | - |"]
    md += ["", "## Proposed changes", ""] + ([f"- {x}" for x in log] or ["- None: no change improves the score."])
    still = [r for r in labels if predict(blocks, r["text"])[0] != r["truth"]]
    md += ["", f"## Still different from you after the proposal ({len(still)})",
           "These need a keyword you choose, or a note on why the comment is special:", ""]
    md += [f"- [{predict(blocks, r['text'])[0]} -> {r['truth']}] {r['text'][:120]}" for r in still[:60]]
    open(rep, "w", encoding="utf-8").write("\n".join(md) + "\n")

    print(f"\nKeywords agree with you on {before}/{n} ({before / n:.0%}) comments; "
          f"with the proposal {after}/{n} ({after / n:.0%}).")
    for x in log:
        print("  " + x)
    print(f"\nReport:   {rep}\nProposal: {prop}")
    if args.apply:
        if not log:
            print("Nothing to apply.")
            return
        keep = os.path.join(paths.CRITERIA_HISTORY, f"review_criteria_{stamp}.txt")
        shutil.copy2(args.criteria, keep)
        shutil.copy2(prop, args.criteria)
        print(f"Applied. Previous criteria kept in {keep}")
    else:
        print("Nothing changed yet. Read the report, then run with --apply (or copy the proposal over "
              "review_criteria.txt yourself).")


if __name__ == "__main__":
    main()
