"""Your decisions from the review page (review_data/decisions/latest.json), for the other scripts.

    import review_tools.decisions as decisions
    dec = decisions.load()            # {} when nothing was imported yet
    d = dec.get(item_key)             # None = never reviewed
    d["decision"]                     # "include" / "exclude" / "pending"
    d["category"], d["note"], d["note_in_pdf"]
"""
import json
import os

from review_tools import paths

FORMAT = "drawing-review-decisions"


def read_export(path):
    """Read one export file; raises ValueError if it isn't one."""
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict) or data.get("format") != FORMAT:
        raise ValueError(f"{os.path.basename(path)} is not a review page export")
    return data


def load(path=None):
    """-> {item_key: decision row}. Empty dict when there is no latest.json yet."""
    path = path or paths.LATEST
    if not os.path.exists(path):
        return {}
    data = read_export(path)
    return {r["item_key"]: r for r in data.get("decisions", []) if r.get("item_key")}


def info(path=None):
    path = path or paths.LATEST
    if not os.path.exists(path):
        return None
    data = read_export(path)
    return dict(exported_at=data.get("exported_at"), counts=data.get("counts", {}), file=path)
