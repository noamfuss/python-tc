# docx-diff

Compare two `.docx` documents and produce a tracked-changes (redline)
output. The result is a Word document where insertions and deletions are
marked with `w:ins` / `w:del` revision markup, so the changes can be
reviewed and accepted/rejected inside Microsoft Word or LibreOffice.

The output is a modified copy of the **old** document — its content is
rewritten to match the **new** document, with the differences wrapped in
tracked-change markup.

## Features

- Paragraph-level alignment with fuzzy matching and look-ahead (handles
  inserted and deleted paragraphs, not just in-place edits).
- Character-level diff inside matching paragraphs (word/letter granularity).
- Table support, including **merged cells**:
  - Horizontal merges (`gridSpan` / colspan)
  - Vertical merges (`vMerge` / rowspan)
- Each unique cell is diffed exactly once even when a merged cell appears
  at many grid positions, so no duplicated tracked changes.

## Install

Requires Python 3.10+.

```bash
# from the project directory
python -m venv .venv
source .venv/bin/activate
pip install -e .
```

or with [uv](https://github.com/astral-sh/uv):

```bash
uv venv
source .venv/bin/activate
uv pip install -e .
```

## Command-line usage

```bash
# writes <old>.compared.docx next to the old file
docx-diff old.docx new.docx

# explicit output path and author
docx-diff old.docx new.docx -o result.docx --author "Jane Doe"
```

## Library usage

```python
from docx_diff import compare_documents, compare_documents_to

# Option 1: auto-named output (<old>.compared.docx)
out_path = compare_documents("old.docx", "new.docx", author="Jane Doe")

# Option 2: explicit output path
compare_documents_to("old.docx", "new.docx", "result.docx", author="Jane Doe")
```

## How it works

1. **Body paragraphs** are aligned with a look-ahead fuzzy matcher
   (`_align_and_diff_paragraphs`). Matching paragraphs get a
   `difflib.SequenceMatcher` character diff; unmatched old paragraphs are
   marked deleted, unmatched new paragraphs are inserted.
2. **Tables** are diffed cell-by-cell (`_diff_table`). Merged cells are
   deduplicated via a `_seen_cells` set keyed on the underlying `<w:tc>`
   XML element, so a vertically/horizontally merged region is only
   processed once.
3. Insertions are created with `cell.add_paragraph()` (the python-docx
   API, which reliably targets the correct cell) and the new runs are
   wrapped in `<w:ins>` via `_wrap_para_runs_in_insertion`.

## Implementation notes

- Tracked changes are applied with the
  [`docx-revisions`](https://pypi.org/project/docx-revisions/) library
  plus python-docx's own `add_paragraph` API.
- Direct lxml `OxmlElement` tree mutations are **not** used for cell
  content — python-docx's `Document.save()` discards manually-appended
  `OxmlElement` nodes outside the proxy API. Always go through the
  python-docx API (`cell.add_paragraph`, `paragraph.add_run`, etc.).
- `Document.paragraphs` in python-docx returns only **body** paragraphs,
  not cell paragraphs, so the body-level diff never touches table cells.
- `_mark_paragraph_deleted` (from `docx-revisions`) silently skips empty
  paragraphs, so empty cells produce no `<w:del>`.

## Project layout

```
docx_diff/
    __init__.py     # public API: compare_documents, compare_documents_to
    __main__.py     # CLI entry point (docx-diff)
    comparer.py     # the comparison engine
pyproject.toml
```

## License

MIT
