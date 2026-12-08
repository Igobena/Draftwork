# Draftwork

Turns checked drawing PDFs into drafter feedback. It reads reviewer markups (Bluebeam/Acrobat comments) without modifying the PDFs. Each comment is sorted into a category using an editable keyword file. It then produces a history report and per-drafter feedback PDFs. A review page lets you confirm the categories, and a script suggests keyword improvements from those decisions.

## Setup on a new computer

```
git clone https://github.com/Igobena/Draftwork.git
cd Draftwork
pip install pymupdf openpyxl
```

Drawings and outputs are **not** in git (company data). Copy the `#History` folder of PDFs and your `review_data/decisions/` folder over separately.

## Workflow

See [HOW_TO_REVIEW.txt](HOW_TO_REVIEW.txt). In short:

1. `python drawing_review_analyzer.py "#History"`: Excel history report.
2. `python review_tools/export_comments.py "#History"`: data for the review page.
3. Review each comment on the page, then press **Export decisions**.
4. `python review_tools/import_labels.py`: files the export in history and updates the log.
5. `python drafter_feedback.py "#History"`: feedback PDFs (add `--draft` before the review is complete).
6. `python review_tools/learn_criteria.py`: proposes keyword edits based on your decisions.

## Files you edit by hand

- `review_criteria.txt`: categories, severity, weight, advice and keywords.
- `feedback_notes/<Drafter>.txt`: personal notes per drafter.

PDFs are only ever read. No script edits or deletes them.
