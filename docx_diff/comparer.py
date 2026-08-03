"""
docx_diff.comparer --- Core comparison engine.

Compares two python-docx Document objects, aligns paragraphs using
smart fuzzy matching with look-ahead, then applies tracked changes
(w:ins / w:del) via the docx-revisions library.

Character-level diff inside matching paragraphs is computed with
difflib.SequenceMatcher and applied right-to-left so offsets stay valid.
"""

from __future__ import annotations

import difflib
import datetime as dt
import time
import uuid
from io import BytesIO
from pathlib import Path
from typing import BinaryIO, List, Tuple, Optional, Union

from docx import Document as DocumentOpen
from docx.document import Document as _DocumentClass
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.table import Table as _Table, _Cell
from docx.text.paragraph import Paragraph

import docx_revisions  # noqa: F401
from docx_revisions import RevisionParagraph
from docx_revisions._helpers import revision_attrs, next_revision_id
from docx.oxml.parser import OxmlElement

# ---------------------------------------------------------------------------
#  Document-source type: accept str path, Path, raw bytes, or file-like object
# ---------------------------------------------------------------------------

DocSource = Union[str, Path, bytes, BinaryIO]


def _open_document(source: DocSource):
    """Open a python-docx Document from *source*.

    Accepts:
        * ``str`` / ``Path``  -- file path (opened on disk)
        * ``bytes``           -- raw .docx content (wrapped in ``BytesIO``)
        * ``BinaryIO``        -- any file-like object with a ``.read()`` method
    """
    if isinstance(source, (str, Path)):
        return DocumentOpen(str(source))
    if isinstance(source, bytes):
        return DocumentOpen(BytesIO(source))
    # Assume file-like object (BinaryIO) with .read()
    return DocumentOpen(source)

# ---------------------------------------------------------------------------
#  Constants
# ---------------------------------------------------------------------------

DEFAULT_AUTHOR="Compare Tool"
SIMILARITY_THRESHOLD = 0.4  # min ratio to treat as a matching pair

# ---------------------------------------------------------------------------
#  Change-record collection (JSON output)
# ---------------------------------------------------------------------------

def _make_change_record(
    type_: str,
    paragraph_index,
    old_text: str,
    new_text: str,
    current_before: str,
    current_after: str,
    previous: str,
    next_: str,
    author: str,
) -> dict:
    """Build a single change-record dict in the JSON output schema.

    ``next_`` is used (not ``next``) because ``next`` is a built-in.
    ``location.section`` / ``location.heading`` are intentionally omitted for
    now (document-structure inference is not yet implemented).
    """
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return {
        "id": str(uuid.uuid4()),
        "type": type_,
        "location": {"paragraph_index": paragraph_index},
        "diff": {"old_text": old_text, "new_text": new_text},
        "context": {
            "previous": previous,
            "current_before": current_before,
            "current_after": current_after,
            "next": next_,
        },
        "metadata": {"created_by": author, "created_at": now},
    }


def _nearest_non_empty(items, index: int, direction: int) -> str:
    """Scan *items* outward from *index* (direction -1 = back, +1 = fwd)
    and return the first stripped-non-empty paragraph text, or "" if none
    (end reached). Each item is a str or any object with a ``.text`` attr
    (e.g. a python-docx Paragraph). Used so LLM-context neighbors skip blank
    paragraphs produced by e.g. '\\n\\n'.
    """
    n = len(items)
    step = index + direction
    while 0 <= step < n:
        it = items[step]
        t = it if isinstance(it, str) else getattr(it, "text", "") or ""
        if t and t.strip():
            return t
        step += direction
    return ""


# ---------------------------------------------------------------------------
#  Entry-point API
# ---------------------------------------------------------------------------


def compare_documents_to(
    old_doc: DocSource,
    new_doc: DocSource,
    output_path: str | Path | BinaryIO | None = None,
    author: str = DEFAULT_AUTHOR,
) -> bytes | None:
    """Compare old_doc to new_doc and save the result (with tracked
    changes applied to the old document) to output_path.

    Accepts file paths (str, Path), raw bytes, or file-like objects
    (BytesIO) for the input documents.

    The output target can be:
        * ``str`` / ``Path``  -- file path on disk (returns ``None``)
        * ``BinaryIO``        -- any writable file-like object such as a
          ``BytesIO``; the buffer is filled and rewound to position 0 so
          it can be read directly (returns ``None``)
        * ``None``            -- fully in-memory: no filesystem access,
          the compared .docx is returned as ``bytes``

    The ``None`` mode makes this usable on read-only file systems (e.g.
    serverless / containerized environments) with bytes or BytesIO inputs.
    """
    old_document = _open_document(old_doc)
    new_document = _open_document(new_doc)
    _diff_document(old_document, new_document, author=author)
    if output_path is None:
        buf = BytesIO()
        old_document.save(buf)
        return buf.getvalue()
    if isinstance(output_path, (str, Path)):
        old_document.save(str(output_path))
        return None
    # file-like output buffer (BinaryIO)
    old_document.save(output_path)
    if hasattr(output_path, "seek"):
        output_path.seek(0)
    return None


def compare_documents(
    old_doc: DocSource,
    new_doc: DocSource,
    author: str = DEFAULT_AUTHOR,
) -> str | bytes:
    """Compare two documents and save the diff alongside the old file on
    disk (or return the compared .docx as ``bytes`` for in-memory sources).

    * Path inputs (str, Path)  -> writes ``<old>.compared.docx`` next to
      the old file, returns the output path as ``str``.
    * In-memory inputs (bytes, BinaryIO) -> no filesystem access; the
      compared .docx is returned as ``bytes`` (read-only-FS safe).
    """
    if isinstance(old_doc, (str, Path)):
        output_path = Path(old_doc).parent / f"{Path(old_doc).stem}.compared.docx"
        compare_documents_to(old_doc, new_doc, output_path, author=author)
        return str(output_path)
    result = compare_documents_to(old_doc, new_doc, None, author=author)
    assert result is not None  # output_path=None always returns bytes
    return result


def collect_document_changes(
    old_doc: DocSource,
    new_doc: DocSource,
    author: str = DEFAULT_AUTHOR,
) -> list:
    """Compare two documents and return a list of change-record dicts
    (JSON-serializable) describing every tracked change. This does NOT
    mutate or save anything -- use it to inspect/export diffs as JSON.

    Accepts file paths (str, Path), raw bytes, or file-like objects
    (BytesIO) for the input documents.
    """
    old_document = _open_document(old_doc)
    new_document = _open_document(new_doc)
    changes: list = []
    _diff_document(old_document, new_document, author=author, changes=changes)
    return changes

# ---------------------------------------------------------------------------
#  Document-level diff
# ---------------------------------------------------------------------------


def _diff_document(
    old_doc: _DocumentClass,
    new_doc: _DocumentClass,
    author: str = DEFAULT_AUTHOR,
    changes: list | None = None,
) -> None:
    """Apply tracked changes to old_doc to reflect new_doc.

    If *changes* is a list, change-records are collected into it (used by
    collect_document_changes). When None, no records are collected.
    """
    # body paragraphs
    _align_and_diff_paragraphs(list(old_doc.paragraphs), list(new_doc.paragraphs), old_doc, author, changes)
    # tables
    old_tables = list(old_doc.tables)
    new_tables = list(new_doc.tables)
    for t_idx in range(max(len(old_tables), len(new_tables))):
        if t_idx < len(old_tables) and t_idx < len(new_tables):
            _diff_table(old_tables[t_idx], new_tables[t_idx], author, changes)
        elif t_idx < len(old_tables):
            _mark_table_deleted(old_tables[t_idx], author, changes)

# ---------------------------------------------------------------------------
#  Smart paragraph alignment (fuzzy + look-ahead)
# ---------------------------------------------------------------------------


def _similarity(a: str, b: str) -> float:
    """Return similarity with short-string prefix/suffix boost."""
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    shorter, longer = (a, b) if len(a) <= len(b) else (b, a)
    if len(shorter) >= 2:
        if longer.startswith(shorter) or longer.endswith(shorter):
            return 0.85
    return difflib.SequenceMatcher(None, a, b).ratio()


def _align_and_diff_paragraphs(
    old_paras: List[Paragraph],
    new_paras: List[Paragraph],
    old_doc: _DocumentClass,
    author: str,
    changes: list | None = None,
) -> None:
    """Align paragraphs with look-ahead for insertions/deletions.

    If *changes* is a list, one change-record is collected per edit site.
    ``paragraph_index`` is the original-document index of the paragraph being
    changed (loop index into old_paras before alignment shifts it).
    """
    orig_old_len = len(old_paras)
    i = 0
    j = 0

    while i < orig_old_len and j < len(new_paras):
        ot = old_paras[i].text
        nt = new_paras[j].text
        prev_text = _nearest_non_empty(old_paras, i, -1)
        next_text = _nearest_non_empty(old_paras, i, +1)
        if ot == nt:
            i += 1
            j += 1
            continue
        sim = _similarity(ot, nt)
        if sim >= SIMILARITY_THRESHOLD:
            if ot != nt:
                rp = RevisionParagraph.from_paragraph(old_paras[i])
                _apply_char_diff_to_paragraph(rp, ot, nt, author, changes, i, prev_text, next_text)
            i += 1
            j += 1
        elif (j + 1 < len(new_paras)
              and _similarity(ot, new_paras[j + 1].text) >= SIMILARITY_THRESHOLD):
            _insert_paragraph_after(old_paras,
                                    old_paras[i - 1] if i > 0 else None,
                                    new_paras[j].text, author, changes, i, prev_text, next_text)
            j += 1
        elif (i + 1 < orig_old_len
              and _similarity(old_paras[i + 1].text, nt) >= SIMILARITY_THRESHOLD):
            _mark_paragraph_deleted(old_paras[i], author, changes, i, prev_text, next_text)
            i += 1
        else:
            _mark_paragraph_deleted(old_paras[i], author, changes, i, prev_text, next_text)
            _insert_paragraph_after(old_paras, old_paras[i], nt, author, changes, i, prev_text, next_text)
            i += 1
            j += 1

    while i < orig_old_len:
        if old_paras[i].text:
            prev_text = _nearest_non_empty(old_paras, i, -1)
            next_text = _nearest_non_empty(old_paras, i, +1)
            _mark_paragraph_deleted(old_paras[i], author, changes, i, prev_text, next_text)
        i += 1
    # Track the last original paragraph for placing extras at end
    last_ref = old_paras[orig_old_len - 1] if orig_old_len > 0 else None
    while j < len(new_paras):
        inserted = _insert_paragraph_after(old_paras, last_ref,
                                           new_paras[j].text, author, changes, orig_old_len, "", "")
        if inserted is not None:
            last_ref = inserted
        j += 1

# ---------------------------------------------------------------------------
#  Per-paragraph character-level diff
# ---------------------------------------------------------------------------


def _token_edits_merged(old_text: str, new_text: str) -> list:
    """Compute token-level edits between *old_text* and *new_text*.

    Returns a list of ``(old_start, old_end, new_sub, tag)`` tuples where the
    character span ``[old_start, old_end)`` of *old_text* is replaced by
    *new_sub* (``tag`` is ``"replace"``, ``"delete"`` or ``"insert"``).

    Tokenization splits on a capturing whitespace regex so joined token spans
    reproduce the original text exactly. Adjacent edits whose separating gap
    is whitespace-only on BOTH the old and new sides are merged into one span,
    so one logical phrase edit is not fragmented into many tiny runs while
    genuinely separate edits (split by an unchanged word) stay distinct.

    This single edit list drives BOTH the .docx tracked-changes markup and the
    JSON change-records, guaranteeing they never disagree.
    """
    import re

    def _prefix_lengths(toks):
        out = []
        acc = 0
        for t in toks:
            out.append(acc)
            acc += len(t)
        return out

    def _span(prefix, toks, i1, i2):
        if i2 <= i1:
            anchor = prefix[i1] if i1 < len(toks) else (prefix[-1] + len(toks[-1]) if toks else 0)
            return anchor, anchor
        start = prefix[i1]
        end = prefix[i2 - 1] + len(toks[i2 - 1])
        return start, end

    old_toks = re.split(r"(\s+)", old_text)
    new_toks = re.split(r"(\s+)", new_text)
    old_pre = _prefix_lengths(old_toks)
    new_pre = _prefix_lengths(new_toks)

    sm = difflib.SequenceMatcher(None, old_toks, new_toks, autojunk=False)
    raw: list = []  # [old_s, old_e, new_s, new_e, tag]
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        o_s, o_e = _span(old_pre, old_toks, i1, i2)
        n_s, n_e = _span(new_pre, new_toks, j1, j2)
        raw.append([o_s, o_e, n_s, n_e, tag])

    merged: list = []
    for e in raw:
        o_s, o_e, n_s, n_e, tag = e
        if merged:
            m = merged[-1]
            old_gap = old_text[m[1]:o_s]
            new_gap = new_text[m[3]:n_s]
            if old_gap.strip() == "" and new_gap.strip() == "":
                m[1] = o_e
                m[3] = n_e
                continue
        merged.append([o_s, o_e, n_s, n_e, tag])

    return [(o_s, o_e, new_text[n_s:n_e], tag) for (o_s, o_e, n_s, n_e, tag) in merged]


def _insert_tracked_at_offset(
    rp: RevisionParagraph,
    offset: int,
    text: str,
    author: str,
) -> None:
    """Insert *text* as a tracked insertion at character *offset*.

    ``RevisionParagraph.add_tracked_insertion`` always APPENDS to the end of
    the paragraph, which is wrong for a prepend or a mid-paragraph insertion.
    This helper places the ``w:ins`` element at the correct run boundary
    (splitting a run if *offset* falls inside one) so the inserted text lands
    exactly where it belongs in the original text.

    *offset* is interpreted against the ``"original"`` text view: the lengths
    of existing ``w:r`` runs and ``w:del`` deletions count, but prior
    ``w:ins`` insertions do not -- matching how ``replace_tracked_at`` indexes
    when called with ``index_mode="original"``.
    """
    from docx_revisions._helpers import make_ins_element, next_revision_id

    p = rp._p
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    ins_el = make_ins_element(text, author, next_revision_id(p), now)

    children = list(p)
    cum = 0
    insert_idx = len(children)  # default: append
    split_at = None  # (child_index, split_offset_within_run)
    for idx, child in enumerate(children):
        tag = child.tag
        if tag.endswith("}r"):
            length = sum(len(t.text or "") for t in child.iter(qn("w:t")))
            if cum <= offset <= cum + length:
                if offset == cum:
                    insert_idx = idx
                else:
                    split_at = (idx, offset - cum)
                    insert_idx = idx
                break
            cum += length
        elif tag.endswith("}del"):
            cum += sum(len(t.text or "") for t in child.iter(qn("w:delText")))
        # w:ins, hyperlink, etc.: do not advance the original-text cursor.

    if split_at is not None:
        idx, pos = split_at
        run = children[idx]
        full = "".join(t.text or "" for t in run.iter(qn("w:t")))
        before, after = full[:pos], full[pos:]
        # Build the "after" run, preserving the original run's properties.
        new_r = OxmlElement("w:r")
        rpr = run.find(qn("w:rPr"))
        if rpr is not None:
            new_r.append(rpr.__copy__())
        new_t = OxmlElement("w:t")
        new_t.text = after
        if after.startswith(" ") or after.endswith(" "):
            new_t.set(qn("xml:space"), "preserve")
        new_r.append(new_t)
        # Truncate the original run to the "before" part.
        old_t = run.find(qn("w:t"))
        if old_t is not None:
            old_t.text = before
            if before.startswith(" ") or before.endswith(" "):
                old_t.set(qn("xml:space"), "preserve")
        p.insert(idx + 1, new_r)
        insert_idx = idx + 1  # w:ins goes between the two halves

    p.insert(insert_idx, ins_el)


def _apply_char_diff_to_paragraph(
    rp: RevisionParagraph,
    old_text: str,
    new_text: str,
    author: str,
    changes: list | None = None,
    paragraph_index: int | None = None,
    prev_text: str = "",
    next_text: str = "",
) -> None:
    """Apply a clean, readable diff as tracked changes.

    The .docx markup is driven by the SAME token-level edits used for the JSON
    change-records (``_token_edits_merged``). Each logical edit becomes one
    ``w:del`` + ``w:ins`` pair via ``RevisionParagraph.replace_tracked_at``,
    applied right-to-left so character offsets stay valid. This avoids the old
    char-by-char interleaving that produced unreadable output such as
    ``text ~t~*ot*. ~e~*he*~xt~*r*text``.

    When *changes* is a list, one JSON change-record is collected per logical
    edit (e.g. a "may"->"shall" swap is ONE record, not one per character).
    """
    if not old_text and not new_text:
        return
    if not old_text:
        _safe_call(rp.add_tracked_insertion, text=new_text, author=author)
        if changes is not None:
            changes.append(_make_change_record(
                "insert", paragraph_index, "", new_text,
                "", new_text, prev_text, next_text, author))
        return
    if not new_text:
        _safe_call(rp.add_tracked_deletion, start=0, end=len(old_text), author=author)
        if changes is not None:
            changes.append(_make_change_record(
                "delete", paragraph_index, old_text, "",
                old_text, "", prev_text, next_text, author))
        return
    edits = _token_edits_merged(old_text, new_text)
    # Apply each logical edit as a tracked replace. We use offset-based
    # ``replace_tracked_at`` with ``index_mode="original"`` (which indexes
    # against the stable original text, skipping prior insertions and keeping
    # prior deletions) applied right-to-left so character offsets stay valid
    # and only the SPECIFIC occurrence at each span is touched -- unlike a
    # text-search replace, which would hit every identical substring.
    for old_start, old_end, new_sub, _tag in reversed(edits):
        if old_start >= old_end and not new_sub:
            continue
        if old_start >= old_end:
            # Pure insertion: place it at the correct offset, not at the end.
            _insert_tracked_at_offset(rp, old_start, new_sub, author)
        else:
            _safe_call(rp.replace_tracked_at, start=old_start, end=old_end,
                       replace_text=new_sub, author=author, index_mode="original")
    # JSON change-records (same logical edits).
    if changes is not None:
        for old_start, old_end, new_sub, tag in edits:
            ot = old_text[old_start:old_end]
            nt = new_sub
            if ot == "" and nt == "":
                continue
            t = "insert" if ot == "" else "delete" if nt == "" else "replace"
            changes.append(_make_change_record(
                t, paragraph_index, ot, nt,
                old_text, new_text, prev_text, next_text, author))


def _safe_call(fn, **kwargs):
    try:
        fn(**kwargs)
    except (ValueError, IndexError, TypeError, AttributeError):
        pass


# ---------------------------------------------------------------------------
#  Paragraph-level operations
# ---------------------------------------------------------------------------


def _mark_paragraph_deleted(
    para: Paragraph,
    author: str,
    changes: list | None = None,
    paragraph_index: int | None = None,
    prev_text: str = "",
    next_text: str = "",
) -> None:
    text = para.text
    if not text:
        return
    try:
        rp = RevisionParagraph.from_paragraph(para)
        rp.add_tracked_deletion(start=0, end=len(text), author=author)
        if changes is not None:
            changes.append(_make_change_record(
                "delete", paragraph_index, text, "",
                text, "", prev_text, next_text, author))
    except (ValueError, Exception):
        pass


def _insert_paragraph_after(
    old_paras: List[Paragraph],
    after_para: Paragraph | None,
    text: str,
    author: str,
    changes: list | None = None,
    paragraph_index: int | None = None,
    prev_text: str = "",
    next_text: str = "",
) -> Paragraph | None:
    if not text:
        return None
    body = _get_document_body(after_para) if after_para else None
    new_para = _get_or_create_doc(after_para).add_paragraph(text)
    new_p = new_para._p
    if body is not None and after_para is not None:
        ref_p = after_para._p
        body.remove(new_p)
        try:
            ref_idx = list(body).index(ref_p)
            body.insert(ref_idx + 1, new_p)
        except ValueError:
            body.append(new_p)
    _wrap_para_runs_in_insertion(new_para, author)
    old_paras.append(new_para)
    if changes is not None:
        changes.append(_make_change_record(
            "insert", paragraph_index, "", text,
            "", text, prev_text, next_text, author))
    return new_para


def _get_document_body(para: Paragraph | None):
    if para is None:
        return None
    from docx.oxml.ns import qn
    elem = para._p
    while elem is not None:
        parent = elem.getparent()
        if parent is not None and parent.tag == qn("w:body"):
            return parent
        elem = parent
    return None


def _get_or_create_doc(para: Paragraph | None):
    if para is None:
        from docx import Document
        return Document()
    return para.part.document


def _wrap_para_runs_in_insertion(para: Paragraph, author: str) -> None:
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    p = para._p
    rev_id = next_revision_id(p)
    for child in list(p):
        tag = child.tag
        if tag.endswith("}r") or tag.endswith("}hyperlink"):
            ins = OxmlElement("w:ins", attrs=revision_attrs(rev_id, author, now))
            rev_id += 1
            idx = list(p).index(child)
            p.insert(idx, ins)
            ins.append(p[idx + 1])

# ---------------------------------------------------------------------------
#  Table diff
# ---------------------------------------------------------------------------


def _diff_table(old_table: _Table, new_table: _Table, author: str, changes: list | None = None) -> None:
    old_rows = list(old_table.rows)
    new_rows = list(new_table.rows)
    # Track TC (cell) XML elements that have already been diffed across ALL
    # (row, col) positions.  Merged cells (colspan/rowspan) cause the same
    # <w:tc> element to appear at many positions, so diff each unique cell
    # exactly once.
    _seen_cells: set = set()
    # Guard against different <w:tc> elements that share the same <w:p>
    # child (corrupt/malformed OOXML documents).
    _seen_paras: set = set()
    for r_idx in range(max(len(old_rows), len(new_rows))):
        if r_idx < len(old_rows) and r_idx < len(new_rows):
            old_cells = list(old_rows[r_idx].cells)
            new_cells = list(new_rows[r_idx].cells)
            for c_idx in range(max(len(old_cells), len(new_cells))):
                if c_idx < len(old_cells) and c_idx < len(new_cells):
                    tc = old_cells[c_idx]._tc
                    if tc in _seen_cells:
                        continue
                    _seen_cells.add(tc)
                    _diff_cell(old_cells[c_idx], new_cells[c_idx], author, _seen_paras, changes, r_idx * 100 + c_idx)
                elif c_idx < len(old_cells):
                    _mark_cell_deleted(old_cells[c_idx], author, changes, r_idx * 100 + c_idx)
                else:
                    _insert_cell_tracked(old_rows[r_idx], new_cells[c_idx], author, changes, r_idx * 100 + c_idx)
        elif r_idx < len(old_rows):
            for cell in old_rows[r_idx].cells:
                _mark_cell_deleted(cell, author, changes, r_idx * 100)
        else:
            _insert_row_tracked(old_table, new_rows[r_idx], author, changes, r_idx * 100)


def _diff_cell(old_cell: _Cell, new_cell: _Cell, author: str, _seen_paras: set | None = None, changes: list | None = None, paragraph_index: int = 0) -> None:
    """Diff a single table cell in place.

    Uses the SAME in-place character diff as body paragraphs
    (RevisionParagraph + _apply_char_diff_to_paragraph): only the actually
    changed characters are wrapped in w:ins / w:del.

    The previous implementation instead appended the new text as a fresh
    paragraph (insertion) and marked the old paragraph deleted -- so a
    one-word edit rendered as the ENTIRE cell being deleted and re-added,
    which produced spurious "changes" (and, across merged cells, false
    positives across the whole merged region).

    paragraph_index is preserved for the JSON change-records (carried in by
    the caller as r_idx*100 + c_idx); it is only an opaque key and is not
    used for the in-place tracked-change application.
    """
    old_ps = list(old_cell.paragraphs)
    new_ps = list(new_cell.paragraphs)
    for p_idx in range(max(len(old_ps), len(new_ps))):
        prev_text = _nearest_non_empty(old_ps, p_idx, -1)
        next_text = _nearest_non_empty(old_ps, p_idx, +1)
        if p_idx < len(old_ps) and p_idx < len(new_ps):
            p_elem = old_ps[p_idx]._p
            ot, nt = old_ps[p_idx].text, new_ps[p_idx].text
            if _seen_paras is not None and p_elem in _seen_paras:
                # This <w:p> is shared by a merged cell already diffed; skip.
                continue
            if ot == nt:
                # Identical -- nothing to do. (Still mark seen so merged
                # twins don't re-process it.)
                if _seen_paras is not None:
                    _seen_paras.add(p_elem)
                continue
            if _seen_paras is not None:
                _seen_paras.add(p_elem)
            # In-place character-level diff (same as body paragraphs).
            rp = RevisionParagraph.from_paragraph(old_ps[p_idx])
            _apply_char_diff_to_paragraph(
                rp, ot, nt, author, changes, paragraph_index, prev_text, next_text)
        elif p_idx < len(old_ps):
            # Paragraph exists only in old -> delete it.
            _mark_paragraph_deleted(old_ps[p_idx], author, changes, paragraph_index, prev_text, next_text)
        else:
            # Paragraph exists only in new -> insert it.
            text = new_ps[p_idx].text or " "
            p = old_cell.add_paragraph(text)
            try:
                _wrap_para_runs_in_insertion(p, author)
                if changes is not None:
                    changes.append(_make_change_record(
                        "insert", paragraph_index, "", text,
                        "", text, prev_text, next_text, author))
            except Exception:
                pass


def _mark_cell_deleted(cell: _Cell, author: str, changes: list | None = None, paragraph_index: int = 0) -> None:
    paras = list(cell.paragraphs)
    for p_idx, para in enumerate(paras):
        prev_text = _nearest_non_empty(paras, p_idx, -1)
        next_text = _nearest_non_empty(paras, p_idx, +1)
        _mark_paragraph_deleted(para, author, changes, paragraph_index, prev_text, next_text)


def _mark_cell_inserted(cell: _Cell, author: str) -> None:
    """Mark a cell's paragraphs as tracked insertions (on the cell itself, no structure change)."""
    for para in cell.paragraphs:
        if para.text:
            try:
                _wrap_para_runs_in_insertion(para, author)
            except Exception:
                pass


def _insert_cell_tracked(old_row, new_cell: _Cell, author: str, changes: list | None = None, paragraph_index: int = 0) -> None:
    """Add a new cell to *old_row* as a tracked insertion, cloning from *new_cell*.

    Called when the new table has more columns than the old one in a matching row.
    """
    from docx.oxml.parser import OxmlElement
    # Build a new <w:tc> with the content from new_cell
    src_tc = new_cell._tc
    new_tc = OxmlElement("w:tc")
    # Reuse width/properties from source if present
    for child in list(src_tc):
        tag = child.tag
        if "}tcPr" in tag or "}tcBorders" in tag or "}tcWidth" in tag or "}shd" in tag:
            new_tc.append(child.__deepcopy__({}))
    # Deep-copy all <w:p> children from source
    for child in src_tc:
        if "}p" in child.tag and "}tc" not in child.tag:
            new_tc.append(child.__deepcopy__({}))
    if not list(new_tc):
        # Fallback: create an empty paragraph
        from docx.oxml.parser import OxmlElement as OE
        new_tc.append(OE("w:p"))
    old_row._tr.append(new_tc)

    # Wrap runs in tracked insertion for all paragraphs in the new cell
    # Access via the last cell of the row (the one we just appended)
    from docx.table import _Cell
    new_cell_obj = _Cell(new_tc, old_row)
    for para in new_cell_obj.paragraphs:
        if para.text:
            try:
                _wrap_para_runs_in_insertion(para, author)
                if changes is not None:
                    changes.append(_make_change_record(
                        "insert", paragraph_index, "", para.text,
                        "", para.text, "", "", author))
            except Exception:
                pass


def _insert_row_tracked(old_table: _Table, src_row, author: str, changes: list | None = None, paragraph_index: int = 0) -> None:
    """Add a row to *old_table* as a tracked insertion from *src_row*."""
    from docx.oxml.ns import qn
    tbl = old_table._tbl
    src_tr = src_row._tr
    new_tr = src_tr.__deepcopy__({})
    tbl.append(new_tr)
    for cell in list(old_table.rows[-1].cells):
        for para in cell.paragraphs:
            text = para.text
            if not text:
                continue
            try:
                _wrap_para_runs_in_insertion(para, author)
                if changes is not None:
                    changes.append(_make_change_record(
                        "insert", paragraph_index, "", text,
                        "", text, "", "", author))
            except Exception:
                pass


def _mark_table_deleted(table: _Table, author: str, changes: list | None = None) -> None:
    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            _mark_cell_deleted(cell, author, changes, row_idx * 100)
