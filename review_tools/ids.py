"""One stable id per comment, shared by every script and the review page.

The analyzer's Item Key is  <drawing no>|<standard>|<hull>|REV <rev>#<PDF annotation id>.
The annotation id (/NM) is written by Bluebeam/Acrobat and survives renaming (OPEN- -> DONE-) and
copies ("(2)"), so the same comment always gets the same id. The page needs a short, path-safe id,
so the key is hashed.
"""
import hashlib


def comment_id(item_key):
    return "c" + hashlib.sha1(str(item_key).encode("utf-8")).hexdigest()[:20]
