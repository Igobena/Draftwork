"""Where everything lives. Change folders here only."""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))     # the project folder
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

DATA = os.path.join(ROOT, "review_data")
PAGE = os.path.join(DATA, "page")                       # uploaded to the review page
PAGE_JSON = os.path.join(PAGE, "comments.json")
CROPS = os.path.join(PAGE, "crops")                     # picture sheets (20 pictures each) for the page
CROP_CACHE = os.path.join(DATA, "crops_cache")          # one picture per comment, reused between exports
DECISIONS = os.path.join(DATA, "decisions")
LATEST = os.path.join(DECISIONS, "latest.json")         # what the scripts use
HISTORY = os.path.join(DECISIONS, "history")            # every export ever, never overwritten
EXPORT_LOG = os.path.join(DECISIONS, "export_log.json")  # timeline of exports / imports
PROPOSALS = os.path.join(DATA, "proposals")             # learn_criteria output
CRITERIA_HISTORY = os.path.join(DATA, "criteria_history")  # criteria files replaced by --apply
DOWNLOADS = os.path.join(os.path.expanduser("~"), "Downloads")
EXPORT_PREFIX = "review_decisions_"                     # file name the page saves


def ensure():
    for d in (PAGE, CROPS, CROP_CACHE, HISTORY, PROPOSALS, CRITERIA_HISTORY):
        os.makedirs(d, exist_ok=True)
