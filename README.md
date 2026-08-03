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
- **JSON change export** (`collect_document_changes`): get every change as a
  list of structured records (one record per logical edit) for downstream
  processing / LLM ingestion, without writing any file.

## Install

Requires Python 3.10+.

```bash
# clone the repository
git clone https://github.com/noamfuss/python-tc.git docx-diff
cd docx-diff

python -m venv .venv
source .venv/bin/activate
pip install -e .
```

or with [uv](https://github.com/astral-sh/uv):

```bash
# clone the repository
git clone https://github.com/noamfuss/python-tc.git docx-diff
cd docx-diff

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

### In-memory mode (read-only file systems)

All input sources (`str`/`Path` paths, raw `bytes`, `BytesIO`) work in every
function. For environments with a **read-only file system** (serverless,
containers, Lambda), `compare_documents_to` also accepts an output **buffer**
or no output target at all — zero disk I/O:

```python
from io import BytesIO
from docx_diff import compare_documents_to, compare_documents

old = open("old.docx", "rb").read()   # or any bytes / BytesIO source
new = open("new.docx", "rb").read()

# Option A: write the result into a BytesIO buffer (rewound to position 0)
buf = BytesIO()
compare_documents_to(old, new, buf, author="Jane Doe")
result_bytes = buf.read()

# Option B: no output target -> the compared .docx is returned as bytes
result_bytes = compare_documents_to(old, new, None, author="Jane Doe")

# compare_documents returns bytes for in-memory inputs (no cwd write)
result_bytes = compare_documents(old, new, author="Jane Doe")
```

`compare_documents_to` returns `None` when given a path or buffer, and the
compared `.docx` as `bytes` when given `None`. With path inputs,
`compare_documents` still writes `<old>.compared.docx` next to the old file
and returns the output path.

### JSON change export

`collect_document_changes(old, new, author="Compare Tool")` compares the two
documents and returns a **list of change-record dicts** describing every
tracked change. It does **not** mutate or save anything — use it to inspect
or export the diff as JSON for downstream processing (e.g. feeding an LLM).

```python
import json
from docx_diff import collect_document_changes

changes = collect_document_changes("old.docx", "new.docx", author="Jane Doe")
print(json.dumps(changes, indent=2, ensure_ascii=False))
```

#### What to expect

- **One record per logical edit.** Adjacent word changes separated only by
  whitespace are merged into a single record (e.g. `"The cat sat"` →
  `"A dog stood"` is one `replace`). Edits separated by an *unchanged* word
  stay as distinct records. A `"this"` → `"that"` swap appearing three times
  in one paragraph yields three records.
- **Record schema:**

  ```json
  {
    "id": "9ca2c994-bc28-4fb0-8fd5-0a2eb2f0df0c",
    "type": "replace",
    "location": { "paragraph_index": 2 },
    "diff": {
      "old_text": "This",
      "new_text": "That"
    },
    "context": {
      "previous": "Real previous paragraph.",
      "current_before": "This is the current paragraph.",
      "current_after": "That is the current paragraph.",
      "next": "Real next paragraph."
    },
    "metadata": {
      "created_by": "Jane Doe",
      "created_at": "2026-07-14T10:09:38Z"
    }
  }
  ```

  Field notes:
  - `id` — a fresh `uuid4` per record.
  - `type` — `"replace"`, `"insert"`, or `"delete"`.
  - `location.paragraph_index` — the index of the changed paragraph in the
    *old* document (table-cell edits use `row * 100 + col` as a best-effort
    index). `location.section` / `location.heading` are omitted for now.
  - `diff.old_text` / `diff.new_text` — the before/after text of the edit
    (empty string for pure insert / delete).
  - `context.previous` / `context.next` — the text of the nearest
    **non-empty** neighboring paragraphs (blank paragraphs from e.g. `"\n\n"`
    are skipped; `""` if no neighbor exists). `context.current_before` /
    `context.current_after` are the full old/new text of the changed
    paragraph itself.
  - `metadata.created_by` / `metadata.created_at` — the supplied author and
    a UTC timestamp in `"%Y-%m-%dT%H:%M:%SZ"` form.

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
    __init__.py     # public API: compare_documents, compare_documents_to, collect_document_changes
    __main__.py     # CLI entry point (docx-diff)
    comparer.py     # the comparison engine
pyproject.toml
```

## License

MIT
