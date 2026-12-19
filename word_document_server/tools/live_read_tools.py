"""COM-based read, comment, and revision tools for Microsoft Word.

These tools operate on documents currently open in Word via COM automation.
They provide read access and comment/revision management for locked files
that python-docx cannot open.
"""

import json
import re
import sys
import time
from difflib import SequenceMatcher
from typing import List, Optional

from word_document_server.defaults import DEFAULT_AUTHOR, DEFAULT_INITIALS
from word_document_server.core.word_com import describe_error, format_error_json, set_author, restore_author
# macOS JXA dispatch
_MAC_AVAILABLE = __import__('sys').platform == 'darwin'



# ---------------------------------------------------------------------------
# Paragraph snapshot helpers (in-memory, per-session)
# ---------------------------------------------------------------------------

_paragraph_snapshots: dict[str, dict] = {}


def _doc_key(doc) -> str:
    """Return a stable, case-insensitive key for an open COM document."""
    return doc.Name.lower()


# A paragraph ends at "\r"; a table-cell / end-of-row paragraph ends at "\r\x07".
_PARA_END = re.compile("\r\x07?")


def _bulk_paragraph_texts(doc):
    """Read every paragraph's text with one COM call per section.

    Doc.Paragraphs(i) walks the collection from the start on every call, so a
    per-index loop is O(n^2) in COM round-trips. Splitting each section's text
    on paragraph marks gives the same strings. Returns None if the split does
    not line up with Paragraphs.Count, so callers can fall back.
    """
    texts = []
    for sec in doc.Sections:
        parts = _PARA_END.split(sec.Range.Text)
        if parts and parts[-1] == "":
            parts.pop()
        texts.extend(parts)
    return texts if len(texts) == doc.Paragraphs.Count else None



def _page_count(doc) -> int:
    """Page count after forcing layout.

    Word lays pages out in the background (hidden Word especially), and
    ComputeStatistics(wdStatisticPages) returns only the pages laid out so
    far: one 290-page test document reported 6, 178 or 290 pages. Repaginate()
    finishes the layout first; it is near-free once the layout is current.
    """
    try:
        doc.Repaginate()
    except Exception:
        pass
    return doc.ComputeStatistics(2)  # wdStatisticPages

def _read_paragraphs(doc) -> list[dict]:
    """Read all paragraphs from *doc* and return as a list of dicts."""
    texts = _bulk_paragraph_texts(doc)
    if texts is None:
        # Enumerator is O(n); doc.Paragraphs(i) is O(i) per call.
        texts = [p.Range.Text for p in doc.Paragraphs]
    return [{"index": i, "text": t.rstrip("\r\x07")} for i, t in enumerate(texts, 1)]


def _store_snapshot(doc, paragraphs: list[dict]) -> None:
    """Cache *paragraphs* for later diffing."""
    _paragraph_snapshots[_doc_key(doc)] = {
        "timestamp": time.time(),
        "paragraphs": paragraphs,
    }


def _get_snapshot(doc) -> dict | None:
    """Return the stored snapshot for *doc*, or None."""
    return _paragraph_snapshots.get(_doc_key(doc))


# ---------------------------------------------------------------------------
# Snapshot / diff tools
# ---------------------------------------------------------------------------


async def word_live_take_snapshot(filename: str = None) -> str:
    """[Requires Word open — Windows or macOS] Store a snapshot of the current document text for later diffing.

    Call this to set a baseline without returning the full text.
    Subsequent calls to word_live_get_diff will compare against this snapshot.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON confirmation with paragraph count and timestamp.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_get_text
        import json as _json
        result = _json.loads(mac_get_text(filename=filename))
        paras = [{"index": p["index"] + 1, "text": p["text"].rstrip("\r\x07")} for p in result["paragraphs"]]
        doc_name = (filename or "active").lower()
        _paragraph_snapshots[doc_name] = {"timestamp": time.time(), "paragraphs": paras}
        return _json.dumps({"success": True, "document": filename or "active", "paragraph_count": len(paras), "snapshot_timestamp": _paragraph_snapshots[doc_name]["timestamp"], "message": "Snapshot stored. Use word_live_get_diff to see changes."}, ensure_ascii=False)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)
        paras = _read_paragraphs(doc)
        _store_snapshot(doc, paras)
        snap = _get_snapshot(doc)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "paragraph_count": len(paras),
            "snapshot_timestamp": snap["timestamp"] if snap else None,
            "message": "Snapshot stored. Use word_live_get_diff to see changes.",
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_get_diff(filename: str = None) -> str:
    """[Windows only] Return only the paragraphs that changed since the last snapshot.

    Compares the current document text against the most recent snapshot
    (created by word_live_take_snapshot). Returns added, modified, and
    deleted paragraphs with their indices.

    If no snapshot exists, returns an error prompting a snapshot first.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with keys: added, modified, deleted, unchanged_count,
        snapshot_age_seconds, and current_paragraph_count.
    """
    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        snap = _get_snapshot(doc)
        if snap is None:
            return json.dumps({
                "error": "No snapshot exists for this document. "
                         "Call word_live_take_snapshot first.",
            })

        old_paras = snap["paragraphs"]
        new_paras = _read_paragraphs(doc)

        old_texts = [p["text"] for p in old_paras]
        new_texts = [p["text"] for p in new_paras]

        matcher = SequenceMatcher(None, old_texts, new_texts)

        added: list[dict] = []
        modified: list[dict] = []
        deleted: list[dict] = []
        unchanged = 0

        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == "equal":
                unchanged += (j2 - j1)
            elif tag == "replace":
                for k in range(max(i2 - i1, j2 - j1)):
                    old_idx = i1 + k if (i1 + k) < i2 else None
                    new_idx = j1 + k if (j1 + k) < j2 else None
                    if old_idx is not None and new_idx is not None:
                        modified.append({
                            "paragraph_index": new_idx + 1,
                            "old_text": old_texts[old_idx],
                            "new_text": new_texts[new_idx],
                        })
                    elif new_idx is not None:
                        added.append({
                            "paragraph_index": new_idx + 1,
                            "text": new_texts[new_idx],
                        })
                    else:
                        deleted.append({
                            "old_paragraph_index": old_idx + 1,
                            "text": old_texts[old_idx],
                        })
            elif tag == "insert":
                for j in range(j1, j2):
                    added.append({
                        "paragraph_index": j + 1,
                        "text": new_texts[j],
                    })
            elif tag == "delete":
                for i in range(i1, i2):
                    deleted.append({
                        "old_paragraph_index": i + 1,
                        "text": old_texts[i],
                    })

        # Update snapshot to current state after diffing
        _store_snapshot(doc, new_paras)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "snapshot_age_seconds": round(time.time() - snap["timestamp"], 1),
            "current_paragraph_count": len(new_paras),
            "previous_paragraph_count": len(old_paras),
            "unchanged_count": unchanged,
            "added": added,
            "modified": modified,
            "deleted": deleted,
            "has_changes": bool(added or modified or deleted),
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_snapshot_status(filename: str = None) -> str:
    """[Windows only] Check whether a snapshot exists for the document and how old it is.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with has_snapshot, age_seconds, and paragraph_count.
    """
    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)
        snap = _get_snapshot(doc)

        if snap is None:
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "has_snapshot": False,
            })

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "has_snapshot": True,
            "age_seconds": round(time.time() - snap["timestamp"], 1),
            "paragraph_count": len(snap["paragraphs"]),
        })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


# ---------------------------------------------------------------------------
# Original read tools
# ---------------------------------------------------------------------------


async def word_live_get_text(filename: str = None) -> str:
    """Get all text from an open Word document, paragraph by paragraph.

    For documents with more than 200 paragraphs, only the first 3 pages are
    returned along with total page count. Use word_live_get_page_text to read
    specific pages of large documents.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with paragraphs list.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_get_text, mac_get_info, mac_get_page_text
        info = json.loads(mac_get_info(filename=filename))
        total_pages = info.get("pages", 1)
        if total_pages > 5:
            result = json.loads(mac_get_page_text(filename=filename, page=1, end_page=3))
            result["truncated"] = True
            result["total_pages"] = total_pages
            result["message"] = (
                f"Document has {total_pages} pages. "
                f"Showing first 3 pages only. Use word_live_get_page_text(page=N, end_page=M) "
                f"to read specific pages."
            )
            return json.dumps(result, ensure_ascii=False)
        return mac_get_text(filename=filename)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        total_paras = doc.Paragraphs.Count

        # Large document safety cap: return first 3 pages instead of all
        if total_paras > 200:
            total_pages = _page_count(doc)
            result = json.loads(await word_live_get_page_text(filename, 1, 3))
            result["truncated"] = True
            result["total_paragraphs"] = total_paras
            result["total_pages"] = total_pages
            result["message"] = (
                f"Document has {total_paras} paragraphs across {total_pages} pages. "
                f"Showing first 3 pages only. Use word_live_get_page_text(page=N, end_page=M) "
                f"to read specific pages."
            )
            return json.dumps(result, ensure_ascii=False)

        paragraphs = _read_paragraphs(doc)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "paragraph_count": len(paragraphs),
            "paragraphs": paragraphs,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


def _compact_item(info: dict, fields: Optional[List[str]] = None, omit_defaults: bool = False) -> dict:
    """Filter fields and optionally omit default/empty values from a paragraph dict."""
    explicit = set(fields) if fields else set()
    if omit_defaults:
        filtered = {}
        for k, v in info.items():
            if k == "index" or k in explicit:
                filtered[k] = v
                continue
            if v is None or v == "" or v == 0 or v == [] or (k == "style" and v == "Normal"):
                continue
            filtered[k] = v
    else:
        filtered = info
    if fields:
        return {k: v for k, v in filtered.items() if k in explicit}
    return filtered


_COMPACT_PRESET_FIELDS = {
    "index", "text_preview", "style", "list_string", "list_type", "list_level",
    "left_indent_pt", "first_line_indent_pt", "space_before_pt", "space_after_pt",
    "line_spacing", "line_spacing_rule", "alignment", "page_break_before", "keep_with_next",
    "in_table", "table_index", "row", "col", "is_row_end_mark",
}


async def word_live_get_paragraph_format(
    filename: Optional[str] = None,
    start_paragraph: int = None,
    end_paragraph: int = None,
    include_runs: bool = False,
    fields: Optional[List[str]] = None,
    omit_defaults: bool = False,
    text_preview_chars: Optional[int] = None,
    include_table_info: bool = False,
    exclude_tables: bool = False,
    styles: Optional[List[str]] = None,
    compact: bool = False,
    use_xml_fast_path: bool = True,
) -> str:
    """[Requires Word open — Windows or macOS] Inspect paragraph formatting properties for diagnostics.

    Returns detailed formatting info for each paragraph in the range. Essential for
    debugging layout issues like unexpected page breaks (caused by keep_with_next chains),
    broken list formatting, wrong styles, or inconsistent fonts.

    On Windows, uses a single-IPC ``WordOpenXML`` fast-path (``engine="xml"``) with
    ``styles.xml`` inheritance (including table styles), ``numbering.xml`` list indents
    and sequential ``list_string`` evaluation when ``use_xml_fast_path=True``,
    ``include_runs=False``, and live-only fields (``char_start``, ``char_end``) are not
    explicitly requested. Automatically falls back to live Word COM (``engine="com_fallback"``)
    if XML is unavailable, fails to parse, has an unresolved ``list_string`` when needed,
    or its paragraph count differs from ``doc.Paragraphs.Count``.

    Supports token-efficient filtering via `compact=True` (enables `omit_defaults=True`,
    uses a concise structural preset without `tab_stops` unless explicitly requested in
    `fields`, and defaults `text_preview_chars` to 50), `fields`, `omit_defaults=True`
    (omits None, False, 0, 0.0, "", [], and style=="Normal" unless listed in `fields`),
    `text_preview_chars`, `exclude_tables=True` (skip table paragraphs), and `styles`
    (filter to matching style names). Includes ruler properties (`left_indent_pt`,
    `first_line_indent_pt`, deduplicated custom `tab_stops`), accurate list numbering
    styles (`list_type`), and table cell metadata (`in_table`, `table_index`, `row`,
    `col`, `is_row_end_mark`) when `include_table_info=True` or automatically when a
    cell mark (`\\u0007`) is present.

    Args:
        filename: Document name or path (None = active document).
        start_paragraph: First paragraph (1-indexed, required).
        end_paragraph: Last paragraph (1-indexed, defaults to start_paragraph).
        include_runs: Include per-run (word-level) formatting detail (default False).
        fields: Optional list of field names to keep in each paragraph dict.
        omit_defaults: If True, omit default/empty values to shrink JSON payload.
        text_preview_chars: Max characters for text_preview (default 80, or 50 when compact=True).
        include_table_info: Include table/cell location metadata (auto-enabled on \\u0007).
        exclude_tables: If True, skip paragraphs located inside Word tables (Windows).
        styles: Optional list of style names to include, case-insensitive (e.g. ["Heading 1", "Heading 2"]) (Windows).
        compact: If True, enable `omit_defaults=True`, shorten default `text_preview_chars` to 50,
            and restrict output to a concise structural preset excluding `tab_stops` unless `fields`
            is provided explicitly (Windows).
        use_xml_fast_path: If True (default), parse WordOpenXML in memory when safe and fall back to COM otherwise (Windows).

    Returns:
        JSON with formatting details per paragraph and ``engine`` ("xml" or "com_fallback").
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_get_paragraph_format
        return mac_get_paragraph_format(filename=filename, start_paragraph=start_paragraph, end_paragraph=end_paragraph, include_runs=include_runs)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    if start_paragraph is None:
        return json.dumps({"error": "start_paragraph is required (1-indexed)"})

    if end_paragraph is None:
        end_paragraph = start_paragraph

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        total_paras = doc.Paragraphs.Count
        if start_paragraph < 1 or end_paragraph > total_paras:
            return json.dumps({
                "error": f"Range {start_paragraph}-{end_paragraph} out of bounds (doc has {total_paras} paragraphs)"
            })

        ALIGN_NAMES = {0: "left", 1: "center", 2: "right", 3: "justify", 4: "distribute"}
        SPACING_RULE_NAMES = {
            0: "single", 1: "1.5_lines", 2: "double",
            3: "at_least", 4: "exactly", 5: "multiple",
        }

        results = []
        eff_fields = None
        if fields is not None:
            eff_fields = [("text_preview" if f == "text" else f) for f in fields]
            if include_table_info:
                for tf in ("in_table", "table_index", "row", "col", "is_row_end_mark"):
                    if tf not in eff_fields:
                        eff_fields.append(tf)
        eff_omit_defaults = True if compact else omit_defaults
        preview_limit = (50 if compact else 80) if text_preview_chars is None else max(0, int(text_preview_chars))
        style_filter = {s.lower() for s in styles if s} if styles is not None else None
        live_only_fields = {"char_start", "char_end"}
        wants_live_only = bool(eff_fields and any(f in live_only_fields for f in eff_fields))

        if use_xml_fast_path and not include_runs and not wants_live_only:
            try:
                from word_document_server.core.word_xml import (
                    extract_body_paragraphs, get_doc_word_open_xml, parse_flat_opc,
                )

                xml_str = get_doc_word_open_xml(doc)
                if xml_str:
                    parts = parse_flat_opc(xml_str)
                    xml_paras = extract_body_paragraphs(parts, include_row_end_marks=True)
                    if len(xml_paras) == total_paras:
                        slice_paras = xml_paras[start_paragraph - 1 : end_paragraph]
                        needs_list_string = bool(eff_fields is None or "list_string" in eff_fields or compact)
                        has_unresolved = needs_list_string and any(
                            xp.get("list_string_unresolved") for xp in slice_paras
                        )
                        if not has_unresolved:
                            for xp in slice_paras:
                                if exclude_tables and xp["in_table"]:
                                    continue
                                if style_filter is not None and xp["style"].lower() not in style_filter:
                                    continue
                                txt = xp["text"]
                                preview = "" if preview_limit == 0 else (
                                    txt[:preview_limit] + ("..." if len(txt) > preview_limit else "")
                                )
                                info = {
                                    "index": xp["index"],
                                    "text_preview": preview,
                                    "style": xp["style"],
                                    "font_name": xp["font_name"],
                                    "font_size": xp["font_size"],
                                    "bold": xp["bold"],
                                    "italic": xp["italic"],
                                    "alignment": xp["alignment"],
                                    "space_before_pt": xp["space_before_pt"],
                                    "space_after_pt": xp["space_after_pt"],
                                    "line_spacing": xp["line_spacing"],
                                    "line_spacing_rule": xp["line_spacing_rule"],
                                    "page_break_before": xp["page_break_before"],
                                    "keep_with_next": xp["keep_with_next"],
                                    "keep_together": xp["keep_together"],
                                    "left_indent_pt": xp["left_indent_pt"],
                                    "first_line_indent_pt": xp["first_line_indent_pt"],
                                    "tab_stops": xp["tab_stops"],
                                    "font_color": xp["font_color"],
                                }
                                if xp["list_type"] is not None:
                                    info["list_type"] = xp["list_type"]
                                    info["list_level"] = xp["list_level"]
                                if xp.get("list_string") is not None:
                                    info["list_string"] = xp["list_string"]
                                if xp["highlight_color"] is not None:
                                    info["highlight_color"] = xp["highlight_color"]
                                if include_table_info or xp["in_table"]:
                                    info["in_table"] = xp["in_table"]
                                    if xp["in_table"]:
                                        info["table_index"] = xp["table_index"]
                                        info["row"] = xp["row"]
                                        info["col"] = xp["col"]
                                        info["is_row_end_mark"] = xp["is_row_end_mark"]
                                if compact and fields is None:
                                    info = {k: v for k, v in info.items() if k in _COMPACT_PRESET_FIELDS}
                                results.append(_compact_item(info, fields=eff_fields, omit_defaults=eff_omit_defaults))
                            return json.dumps({
                                "success": True,
                                "document": doc.Name,
                                "engine": "xml",
                                "paragraphs": results,
                            }, ensure_ascii=False)
            except Exception:
                results = []

        table_starts = None
        # One span instead of doc.Paragraphs(i) per index (each is O(i) in Word).
        span = doc.Range(doc.Paragraphs(start_paragraph).Range.Start,
                         doc.Paragraphs(end_paragraph).Range.End)
        for i, para in enumerate(span.Paragraphs, start_paragraph):
            rng = para.Range
            fmt = para.Format
            raw_text = rng.Text
            has_cell_mark = "\u0007" in raw_text
            if exclude_tables:
                in_tbl = has_cell_mark
                if not in_tbl:
                    try:
                        info_val = rng.Information(12)  # wdWithInTable
                        in_tbl = (info_val is True or info_val == -1)
                    except Exception:
                        pass
                if in_tbl:
                    continue
            style_str = str(rng.Style) if rng.Style else ""
            if style_filter is not None and style_str.lower() not in style_filter:
                continue
            text = raw_text.rstrip("\r\x07")
            if preview_limit == 0:
                preview = ""
            else:
                preview = text[:preview_limit] + ("..." if len(text) > preview_limit else "")

            info = {
                "index": i,
                "text_preview": preview,
                "char_start": rng.Start,
                "char_end": rng.End,
                "style": style_str,
                "font_name": str(rng.Font.Name) if rng.Font.Name else "",
                "font_size": rng.Font.Size if rng.Font.Size else None,
                "bold": bool(rng.Font.Bold) if rng.Font.Bold != 9999999 else "mixed",
                "italic": bool(rng.Font.Italic) if rng.Font.Italic != 9999999 else "mixed",
                "alignment": ALIGN_NAMES.get(fmt.Alignment, str(fmt.Alignment)),
                "space_before_pt": fmt.SpaceBefore,
                "space_after_pt": fmt.SpaceAfter,
                "line_spacing": fmt.LineSpacing,
                "line_spacing_rule": SPACING_RULE_NAMES.get(fmt.LineSpacingRule, str(fmt.LineSpacingRule)),
                "page_break_before": bool(fmt.PageBreakBefore),
                "keep_with_next": bool(fmt.KeepWithNext),
                "keep_together": bool(fmt.KeepTogether),
                "left_indent_pt": fmt.LeftIndent if getattr(fmt, "LeftIndent", None) not in (None, 9999999) else 0.0,
                "first_line_indent_pt": fmt.FirstLineIndent if getattr(fmt, "FirstLineIndent", None) not in (None, 9999999) else 0.0,
            }

            # Custom tab stops
            TAB_ALIGN_NAMES = {0: "left", 1: "center", 2: "right", 3: "decimal", 4: "bar", 6: "list"}
            TAB_LEADER_NAMES = {0: "none", 1: "dots", 2: "dashes", 3: "lines", 4: "heavy", 5: "middle_dot"}
            tab_stops = []
            seen_tabs = set()
            try:
                ts_col = getattr(fmt, "TabStops", None)
                if ts_col is not None:
                    ts_count = getattr(ts_col, "Count", None)
                    ts_items = (ts_col(ti) for ti in range(1, ts_count + 1)) if isinstance(ts_count, int) else ts_col
                    for ts in ts_items:
                        if not getattr(ts, "CustomTab", True):
                            continue
                        pos_pt = float(ts.Position)
                        t_align = TAB_ALIGN_NAMES.get(ts.Alignment, str(ts.Alignment))
                        t_leader = TAB_LEADER_NAMES.get(ts.Leader, str(ts.Leader))
                        t_key = (round(pos_pt, 2), t_align, t_leader)
                        if t_key in seen_tabs:
                            continue
                        seen_tabs.add(t_key)
                        tab_stops.append({
                            "position_pt": pos_pt,
                            "alignment": t_align,
                            "leader": t_leader,
                        })
            except Exception:
                pass
            info["tab_stops"] = tab_stops

            try:
                col_val = rng.Font.Color
                if isinstance(col_val, int) and col_val not in (0, -16777216, 9999999):
                    info["font_color"] = f"#{col_val & 0xFF:02X}{(col_val >> 8) & 0xFF:02X}{(col_val >> 16) & 0xFF:02X}"
                else:
                    info["font_color"] = None
            except Exception:
                pass

            # List info (resolve WdListNumberStyle first so outline/multilevel Arabic is not misclassified)
            WD_LIST_TYPE = {
                1: "list_num_only", 2: "bullet", 3: "simple_number",
                4: "outline_number", 5: "mixed_number", 6: "picture_bullet",
            }
            WD_NUMBER_STYLE = {
                0: "arabic", 1: "upper_roman", 2: "lower_roman",
                3: "upper_letter", 4: "lower_letter", 23: "bullet", 255: "none",
            }
            try:
                lf = rng.ListFormat
                if lf.ListType > 0:
                    if lf.ListType == 2:
                        detected_type = "bullet"
                    elif lf.ListType == 6:
                        detected_type = "picture_bullet"
                    else:
                        detected_type = None
                        try:
                            ns = lf.ListTemplate.ListLevels(lf.ListLevelNumber).NumberStyle
                            if isinstance(ns, int) and ns in WD_NUMBER_STYLE:
                                detected_type = WD_NUMBER_STYLE[ns]
                        except Exception:
                            pass
                        if detected_type is None:
                            detected_type = WD_LIST_TYPE.get(lf.ListType, f"type_{lf.ListType}")
                    info["list_type"] = detected_type
                    info["list_level"] = lf.ListLevelNumber
                    info["list_string"] = lf.ListString
            except Exception:
                pass

            # Highlight
            try:
                info["highlight_color"] = rng.HighlightColorIndex
            except Exception:
                pass

            # Table cell metadata
            if include_table_info or has_cell_mark:
                in_table = False
                try:
                    in_table = bool(rng.Information(12))  # wdWithInTable
                except Exception:
                    in_table = has_cell_mark
                if has_cell_mark:
                    in_table = True
                info["in_table"] = in_table
                if in_table:
                    if table_starts is None:
                        try:
                            table_starts = {
                                doc.Tables(t).Range.Start: t
                                for t in range(1, doc.Tables.Count + 1)
                            }
                        except Exception:
                            table_starts = {}
                    t_idx = None
                    try:
                        if rng.Tables.Count > 0:
                            t_idx = table_starts.get(rng.Tables(1).Range.Start)
                    except Exception:
                        pass
                    row_idx = None
                    col_idx = None
                    is_row_end_mark = False
                    try:
                        if rng.Cells.Count > 0:
                            cell = rng.Cells(1)
                            row_idx = cell.RowIndex
                            col_idx = cell.ColumnIndex
                        elif has_cell_mark:
                            is_row_end_mark = True
                    except Exception:
                        if has_cell_mark and text == "":
                            is_row_end_mark = True
                    info["table_index"] = t_idx
                    info["row"] = row_idx
                    info["col"] = col_idx
                    info["is_row_end_mark"] = is_row_end_mark

            # Per-run formatting (word-level detail)
            if include_runs:
                try:
                    runs = []
                    current_run = None
                    for w_idx in range(1, rng.Words.Count + 1):
                        word = rng.Words(w_idx)
                        w_bold = word.Font.Bold
                        w_italic = word.Font.Italic
                        w_fname = str(word.Font.Name) if word.Font.Name else ""
                        w_fsize = word.Font.Size if word.Font.Size else None
                        fmt = {
                            "bold": bool(w_bold) if w_bold != 9999999 else "mixed",
                            "italic": bool(w_italic) if w_italic != 9999999 else "mixed",
                            "font_name": w_fname if w_fname != "9999999" else "mixed",
                            "font_size": w_fsize if w_fsize != 9999999 else "mixed",
                        }
                        if current_run and current_run["_fmt"] == fmt:
                            current_run["text"] += word.Text
                        else:
                            if current_run:
                                del current_run["_fmt"]
                                runs.append(current_run)
                            current_run = {"text": word.Text, **fmt, "_fmt": fmt}
                    if current_run:
                        del current_run["_fmt"]
                        runs.append(current_run)
                    info["runs"] = runs
                except Exception:
                    info["runs_error"] = "Could not read word-level formatting"

            if compact and fields is None:
                info = {k: v for k, v in info.items() if k in _COMPACT_PRESET_FIELDS}
            results.append(_compact_item(info, fields=eff_fields, omit_defaults=eff_omit_defaults))

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "engine": "com_fallback",
            "paragraphs": results,
        }, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_get_paragraph_format")


async def word_live_get_info(filename: str = None) -> str:
    """Get document info from an open Word document.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with document metadata (pages, words, paragraphs, sections, etc.).
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_get_info
        return mac_get_info(filename=filename)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        # wdStatistic constants
        WD_STAT_WORDS = 0
        WD_STAT_CHARACTERS = 3
        WD_STAT_LINES = 1

        info = {
            "name": doc.Name,
            "full_path": doc.FullName,
            "pages": _page_count(doc),
            "words": doc.ComputeStatistics(WD_STAT_WORDS),
            "characters": doc.ComputeStatistics(WD_STAT_CHARACTERS),
            "lines": doc.ComputeStatistics(WD_STAT_LINES),
            "paragraphs": doc.Paragraphs.Count,
            "sections": doc.Sections.Count,
            "tables": doc.Tables.Count,
            "comments": doc.Comments.Count,
            "track_revisions": doc.TrackRevisions,
            "saved": doc.Saved,
        }

        # Built-in properties (best effort)
        try:
            props = doc.BuiltInDocumentProperties
            info["author"] = str(props("Author").Value) if props("Author").Value else ""
            info["title"] = str(props("Title").Value) if props("Title").Value else ""
            info["subject"] = str(props("Subject").Value) if props("Subject").Value else ""
        except Exception:
            pass

        return json.dumps({"success": True, **info}, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_find_text(
    filename: Optional[str] = None,
    search_text: Optional[str] = None,
    match_case: bool = False,
    whole_word: bool = False,
    use_wildcards: bool = False,
    context_chars: int = 60,
    max_results: int = 50,
    find_text: Optional[str] = None,
) -> str:
    """Find text in an open Word document.

    Supports Word special characters when use_wildcards=True:
    ^m (manual page break), ^t (tab), ^p (paragraph mark), ^s (non-breaking space), and Word wildcard syntax.
    Note: whole_word is ignored when use_wildcards is True (Word limitation).

    Args:
        filename: Document name or path (None = active document).
        search_text: Text to search for. With use_wildcards=True, supports ^m, ^t, ^p, ^s and Word wildcards.
        match_case: Case-sensitive search.
        whole_word: Match whole words only (ignored when use_wildcards=True).
        use_wildcards: Enable Word wildcards and special characters (^m, ^t, ^p, ^s, etc.).
        context_chars: Characters of context before/after each match (default 60).
        max_results: Maximum number of matches to return.
        find_text: Optional alias for `search_text`.

    Returns:
        JSON with list of matches (position, context).
    """
    query = search_text if search_text is not None else (find_text or "")

    # Same control-byte hazard as replace_text: \x07 and other control
    # bytes corrupt Word's Find engine. Reject before issuing Find.Execute.
    # Runs before the platform branch so macOS is guarded too.
    from word_document_server.utils.text_safety import reject_control_chars
    try:
        reject_control_chars("search_text", query)
    except ValueError as e:
        return json.dumps({"error": str(e)})

    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_find_text
        return mac_find_text(filename=filename, search_text=query, match_case=match_case, whole_word=whole_word, use_wildcards=use_wildcards, context_chars=context_chars, max_results=max_results)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    if not query:
        return json.dumps({"error": "search_text is required"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        # COM-marshalling can fail intermittently after MCP reconnect on
        # property access (rng.Text, doc.Name). Wrap each access so a
        # single hiccup yields a partial result rather than aborting.
        def _safe_attr(obj, attr, default=None):
            try:
                return getattr(obj, attr)
            except Exception:
                return default

        matches = []
        partial_errors = []
        search_rng = doc.Content.Duplicate
        search_rng.Find.ClearFormatting()
        doc_end = _safe_attr(doc.Content, "End", -1)
        prev_end = -1

        while len(matches) < max_results:
            try:
                found = search_rng.Find.Execute(
                    FindText=query,
                    MatchCase=match_case,
                    MatchWholeWord=whole_word if not use_wildcards else False,
                    MatchWildcards=use_wildcards,
                    Forward=True,
                    Wrap=0,  # wdFindStop
                )
            except Exception as e:
                partial_errors.append(f"Find.Execute failed: {e}")
                break
            if not found:
                break

            found_start = _safe_attr(search_rng, "Start", -1)
            found_end = _safe_attr(search_rng, "End", -1)
            if not isinstance(found_end, int) or found_end <= prev_end:
                break
            prev_end = found_end

            try:
                context_rng = search_rng.Duplicate
                content_end = _safe_attr(doc.Content, "End", found_end)
                context_start = max(0, found_start - context_chars) if found_start >= 0 else 0
                context_end = min(content_end, found_end + context_chars) if found_end >= 0 else context_chars
                context_rng.SetRange(context_start, context_end)
                context_text = _safe_attr(context_rng, "Text", "<unreadable>")
            except Exception as e:
                context_text = f"<context unavailable: {e}>"

            matches.append({
                "start": found_start,
                "end": found_end,
                "text": _safe_attr(search_rng, "Text", "<unreadable>"),
                "context": context_text,
            })

            cur_doc_end = _safe_attr(doc.Content, "End", doc_end)
            if not isinstance(cur_doc_end, int) or cur_doc_end < 0:
                cur_doc_end = doc_end
            if isinstance(cur_doc_end, int) and cur_doc_end >= 0 and found_end >= cur_doc_end:
                break

            # Move past current match — guard against transient COM failures
            try:
                search_rng.SetRange(found_end, cur_doc_end)
            except Exception as e:
                partial_errors.append(f"advance past match failed: {e}")
                break

        result = {
            "success": True,
            "document": _safe_attr(doc, "Name", "<unknown>"),
            "search_text": query,
            "match_count": len(matches),
            "matches": matches,
        }
        if partial_errors:
            result["partial_errors"] = partial_errors
        return json.dumps(result, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_get_comments(filename: str = None) -> str:
    """Get all comments from an open Word document.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with list of comments (author, date, text, scope).
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_get_comments
        return mac_get_comments(filename=filename)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        comments = []
        for i in range(1, doc.Comments.Count + 1):
            c = doc.Comments(i)
            scope_text = ""
            try:
                scope_text = c.Scope.Text[:100] if c.Scope and c.Scope.Text else ""
            except Exception:
                pass

            # Collect replies (Word 2016+)
            replies = []
            try:
                for r_idx in range(1, c.Replies.Count + 1):
                    r = c.Replies(r_idx)
                    replies.append({
                        "index": r.Index,
                        "author": str(r.Author) if r.Author else "",
                        "date": str(r.Date) if r.Date else "",
                        "text": str(r.Range.Text) if r.Range and r.Range.Text else "",
                    })
            except Exception:
                pass  # Replies not supported in older Word versions

            comment_data = {
                "index": i,
                "author": str(c.Author) if c.Author else "",
                "date": str(c.Date) if c.Date else "",
                "text": str(c.Range.Text) if c.Range and c.Range.Text else "",
                "scope": scope_text,
            }
            if replies:
                comment_data["replies"] = replies
                comment_data["reply_count"] = len(replies)
            comments.append(comment_data)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "comment_count": len(comments),
            "comments": comments,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_add_comment(
    filename: str = None,
    start: int = None,
    end: int = None,
    paragraph_index: int = None,
    text: str = "",
    author: str = DEFAULT_AUTHOR,
) -> str:
    """Add a comment to an open Word document.

    Specify either start/end character positions or paragraph_index.
    If paragraph_index is given, the comment is attached to the entire paragraph.

    Args:
        filename: Document name or path (None = active document).
        start: Start character position.
        end: End character position.
        paragraph_index: 1-indexed paragraph to attach comment to.
        text: Comment text.
        author: Comment author name.

    Returns:
        JSON with result info.
    """
    # Control bytes (notably \x07) would be stored verbatim in the comment;
    # reject them. Runs before the platform branch so macOS is guarded too.
    from word_document_server.utils.text_safety import reject_control_chars
    try:
        reject_control_chars("text", text)
    except ValueError as e:
        return json.dumps({"error": str(e)})

    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_add_comment
        return mac_add_comment(filename=filename, start=start, end=end, paragraph_index=paragraph_index, text=text, author=author)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    if not text:
        return json.dumps({"error": "Comment text is required"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        # Determine the range to attach the comment to
        if paragraph_index is not None:
            if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                return json.dumps({
                    "error": f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})"
                })
            rng = doc.Paragraphs(paragraph_index).Range
        elif start is not None and end is not None:
            rng = doc.Range(start, end)
        else:
            return json.dumps({
                "error": "Provide either start/end positions or paragraph_index"
            })

        with undo_record(app, "MCP: Add Comment", doc):
            # Save and restore author
            prev_author = set_author(app, author, DEFAULT_INITIALS)
            try:
                comment = doc.Comments.Add(rng, text)
            finally:
                restore_author(app, prev_author)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "comment_index": comment.Index,
            # Report what Word stored, not what was requested.
            "author": str(comment.Author),
            "text": text[:100],
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_reply_to_comment(
    filename: str = None,
    comment_index: int = None,
    text: str = "",
    author: str = DEFAULT_AUTHOR,
) -> str:
    """[Windows only] Reply to an existing comment in an open Word document.

    Adds a threaded reply to a top-level comment. Requires Word 2016 or later.
    Use word_live_get_comments to find the comment_index.

    Args:
        filename: Document name or path (None = active document).
        comment_index: 1-indexed comment to reply to.
        text: Reply text.
        author: Reply author name.

    Returns:
        JSON with reply info.
    """
    # Control bytes (notably \x07) would be stored verbatim in the comment;
    # reject them.
    from word_document_server.utils.text_safety import reject_control_chars
    try:
        reject_control_chars("text", text)
    except ValueError as e:
        return json.dumps({"error": str(e)})

    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_reply_to_comment is not available on macOS — the AppleScript dictionary does not expose this feature"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    if comment_index is None:
        return json.dumps({"error": "comment_index is required"})
    if not text:
        return json.dumps({"error": "Reply text is required"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if comment_index < 1 or comment_index > doc.Comments.Count:
            return json.dumps({
                "error": f"comment_index {comment_index} out of range (1-{doc.Comments.Count})"
            })

        comment = doc.Comments(comment_index)

        with undo_record(app, "MCP: Reply to Comment", doc):
            prev_author = set_author(app, author, DEFAULT_INITIALS)
            try:
                reply = comment.Replies.Add(comment.Scope, text)
            except AttributeError:
                return json.dumps({
                    "error": "Comment replies require Word 2016 or later."
                })
            finally:
                restore_author(app, prev_author)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "comment_index": comment_index,
            "reply_text": text[:100],
            "reply_index": reply.Index,
            "author": str(reply.Author),
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_resolve_comment(
    filename: str = None,
    comment_index: int = None,
    resolve: bool = True,
) -> str:
    """[Windows only] Resolve or unresolve a comment in an open Word document.

    Marks a comment thread as resolved (Done) or re-opens it.
    Requires Word 2016 or later.

    Args:
        filename: Document name or path (None = active document).
        comment_index: 1-indexed comment to resolve/unresolve.
        resolve: True to resolve (mark done), False to unresolve (re-open).

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_resolve_comment is not available on macOS — the AppleScript dictionary does not expose this feature"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    if comment_index is None:
        return json.dumps({"error": "comment_index is required"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        if comment_index < 1 or comment_index > doc.Comments.Count:
            return json.dumps({
                "error": f"comment_index {comment_index} out of range (1-{doc.Comments.Count})"
            })

        comment = doc.Comments(comment_index)

        try:
            comment.Done = resolve
        except AttributeError:
            return json.dumps({
                "error": "Comment resolve/unresolve requires Word 2016 or later."
            })
        except Exception as e:
            if "not available" in str(e).lower():
                return json.dumps({
                    "error": "Comment.Done is not available — Word's Modern Comments "
                    "does not support programmatic resolve via COM. This is a known "
                    "Microsoft limitation with no COM workaround.",
                })
            raise

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "comment_index": comment_index,
            "resolved": resolve,
            "comment_text": str(comment.Range.Text)[:100] if comment.Range else "",
            "warning": "Comment.Done may not be visible in Modern Comments UI (M365 limitation)",
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_delete_comment(
    filename: str = None,
    comment_index: int = None,
    delete_all: bool = False,
    comment_indices: Optional[List[int]] = None,
) -> str:
    """Delete one, several, or all comments from an open Word document.

    Args:
        filename: Document name or path (None = active document).
        comment_index: 1-indexed comment to delete.
        delete_all: If True, delete all comments in the document in one undo record (Windows).
        comment_indices: Optional list of 1-indexed comments to delete in descending order (Windows).

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_delete_comment
        return mac_delete_comment(filename=filename, comment_index=comment_index)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    if not delete_all and comment_indices is None and comment_index is None:
        return json.dumps({"error": "Provide comment_index, comment_indices, or delete_all=True"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)
        total_comments = doc.Comments.Count

        if delete_all:
            indices_desc = list(range(total_comments, 0, -1))
            with undo_record(app, "MCP: Delete All Comments", doc):
                for idx in indices_desc:
                    doc.Comments(idx).Delete()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "deleted_count": len(indices_desc),
                "deleted_indices": indices_desc,
                "remaining_comments": doc.Comments.Count,
            }, ensure_ascii=False)

        if comment_indices is not None:
            if not isinstance(comment_indices, list) or not comment_indices:
                return json.dumps({"error": "comment_indices must be a non-empty list of 1-based integers"})
            unique_desc = sorted(set(int(x) for x in comment_indices), reverse=True)
            if unique_desc[-1] < 1 or unique_desc[0] > total_comments:
                return json.dumps({
                    "error": f"comment_indices out of range (1-{total_comments})"
                })
            with undo_record(app, "MCP: Delete Comments", doc):
                for idx in unique_desc:
                    doc.Comments(idx).Delete()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "deleted_count": len(unique_desc),
                "deleted_indices": unique_desc,
                "remaining_comments": doc.Comments.Count,
            }, ensure_ascii=False)

        if comment_index < 1 or comment_index > total_comments:
            return json.dumps({
                "error": f"comment_index {comment_index} out of range (1-{total_comments})"
            })

        comment = doc.Comments(comment_index)
        comment_text = str(comment.Range.Text)[:100] if comment.Range else ""

        with undo_record(app, "MCP: Delete Comment", doc):
            comment.Delete()

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "deleted_comment_index": comment_index,
            "deleted_comment_text": comment_text,
            "remaining_comments": doc.Comments.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_delete_comment")


async def word_live_list_revisions(filename: str = None) -> str:
    """List all tracked changes (revisions) in an open Word document.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with list of revisions (type, author, date, text).
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_list_revisions
        return mac_list_revisions(filename=filename)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        # Revision type names
        REV_TYPES = {
            1: "insert",
            2: "delete",
            3: "property",
            4: "paragraph_number",
            5: "display_field",
            6: "reconcile",
            7: "conflict",
            8: "style",
            9: "replace",
            10: "section_property",
            11: "table_property",
            12: "cell_insert",
            13: "cell_delete",
            14: "cell_merge",
        }

        revisions = []
        for i in range(1, doc.Revisions.Count + 1):
            rev = doc.Revisions(i)
            rev_text = ""
            try:
                rev_text = rev.Range.Text[:200] if rev.Range and rev.Range.Text else ""
            except Exception:
                pass

            revisions.append({
                "index": i,
                "type": REV_TYPES.get(rev.Type, f"unknown({rev.Type})"),
                "type_id": rev.Type,
                "author": str(rev.Author) if rev.Author else "",
                "date": str(rev.Date) if rev.Date else "",
                "text": rev_text,
            })

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "revision_count": len(revisions),
            "revisions": revisions,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_accept_revisions(
    filename: str = None,
    author: str = None,
    revision_ids: list = None,
) -> str:
    """Accept tracked changes in an open Word document.

    Args:
        filename: Document name or path (None = active document).
        author: Only accept revisions by this author.
        revision_ids: List of 1-indexed revision IDs to accept. If None + no author, accept all.

    Returns:
        JSON with count of accepted revisions.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_accept_revisions
        return mac_accept_revisions(filename=filename, author=author, revision_ids=revision_ids)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        with undo_record(app, "MCP: Accept Revisions", doc):
            if revision_ids is not None:
                # Accept specific revisions (process in reverse to preserve indices)
                accepted = 0
                for rid in sorted(revision_ids, reverse=True):
                    if 1 <= rid <= doc.Revisions.Count:
                        doc.Revisions(rid).Accept()
                        accepted += 1
                return json.dumps({
                    "success": True,
                    "document": doc.Name,
                    "accepted": accepted,
                    "mode": "specific_ids",
                })

            if author:
                # Accept revisions by author (iterate in reverse)
                accepted = 0
                for i in range(doc.Revisions.Count, 0, -1):
                    rev = doc.Revisions(i)
                    if str(rev.Author) == author:
                        rev.Accept()
                        accepted += 1
                return json.dumps({
                    "success": True,
                    "document": doc.Name,
                    "accepted": accepted,
                    "mode": f"by_author:{author}",
                })

            # Accept all
            total = doc.Revisions.Count
            doc.AcceptAllRevisions()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "accepted": total,
                "mode": "all",
            })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_reject_revisions(
    filename: str = None,
    author: str = None,
    revision_ids: list = None,
) -> str:
    """Reject tracked changes in an open Word document.

    Args:
        filename: Document name or path (None = active document).
        author: Only reject revisions by this author.
        revision_ids: List of 1-indexed revision IDs to reject. If None + no author, reject all.

    Returns:
        JSON with count of rejected revisions.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_reject_revisions
        return mac_reject_revisions(filename=filename, author=author, revision_ids=revision_ids)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        with undo_record(app, "MCP: Reject Revisions", doc):
            if revision_ids is not None:
                rejected = 0
                for rid in sorted(revision_ids, reverse=True):
                    if 1 <= rid <= doc.Revisions.Count:
                        doc.Revisions(rid).Reject()
                        rejected += 1
                return json.dumps({
                    "success": True,
                    "document": doc.Name,
                    "rejected": rejected,
                    "mode": "specific_ids",
                })

            if author:
                rejected = 0
                for i in range(doc.Revisions.Count, 0, -1):
                    rev = doc.Revisions(i)
                    if str(rev.Author) == author:
                        rev.Reject()
                        rejected += 1
                return json.dumps({
                    "success": True,
                    "document": doc.Name,
                    "rejected": rejected,
                    "mode": f"by_author:{author}",
                })

            total = doc.Revisions.Count
            doc.RejectAllRevisions()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "rejected": total,
                "mode": "all",
            })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_get_page_text(
    filename: str = None,
    page: int = 1,
    end_page: int = None,
    fields: Optional[List[str]] = None,
    omit_defaults: bool = False,
) -> str:
    """[Requires Word open — Windows or macOS] Get text from specific page(s) of an open Word document.

    Returns paragraphs on the requested page(s) with char_start/char_end offsets,
    plus `continues_from_prev_page` and `continues_to_next_page` flags when a paragraph
    spans a page boundary. Supports `fields` and `omit_defaults` for compact payloads.

    Args:
        filename: Document name or path (None = active document).
        page: Page number to read (1-indexed, required).
        end_page: Last page to read (inclusive). If None, reads only `page`.
        fields: Optional list of field names to keep in each paragraph dict.
        omit_defaults: If True, omit default/empty values (including False continuation flags).

    Returns:
        JSON with paragraphs list, each containing index, text, char_start, char_end, and boundary flags.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_get_page_text
        return mac_get_page_text(filename=filename, page=page, end_page=end_page)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    if page < 1:
        return json.dumps({"error": "page must be >= 1"})

    if end_page is not None and end_page < page:
        return json.dumps({"error": "end_page must be >= page"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        total_pages = _page_count(doc)

        if page > total_pages:
            return json.dumps({
                "error": f"Page {page} out of range (document has {total_pages} pages)"
            })

        if end_page is None:
            end_page = page

        if end_page > total_pages:
            end_page = total_pages

        # wdGoToPage=1, wdGoToAbsolute=1
        # Get start of requested page
        page_start_range = doc.GoTo(What=1, Which=1, Count=page)
        range_start = page_start_range.Start

        # Get start of page after end_page (or end of doc)
        if end_page < total_pages:
            next_page_range = doc.GoTo(What=1, Which=1, Count=end_page + 1)
            range_end = next_page_range.Start
        else:
            range_end = doc.Content.End

        # Collect paragraphs within the page range
        # Walk only the paragraphs overlapping the page range; find the
        # 1-based index of the first one without iterating from the top.
        span_paras = doc.Range(range_start, range_end).Paragraphs
        first_start = span_paras(1).Range.Start
        before = doc.Range(0, first_start).Paragraphs
        first_index = before.Count + 1
        if before.Last.Range.Start == first_start:  # range touched paragraph itself
            first_index -= 1

        paragraphs = []
        for i, para in enumerate(span_paras, first_index):
            p_start = para.Range.Start
            p_end = para.Range.End

            # Skip paragraphs entirely before our range
            if p_end <= range_start:
                continue
            # Stop once we pass our range
            if p_start >= range_end:
                break

            text = para.Range.Text.rstrip("\r\x07")
            p_info = {
                "index": i,
                "text": text,
                "char_start": p_start,
                "char_end": p_end,
                "continues_from_prev_page": p_start < range_start,
                "continues_to_next_page": p_end > range_end,
            }
            paragraphs.append(_compact_item(p_info, fields=fields, omit_defaults=omit_defaults))

        page_label = f"{page}" if page == end_page else f"{page}-{end_page}"
        return json.dumps({
            "success": True,
            "document": doc.Name,
            "pages": page_label,
            "total_pages": total_pages,
            "paragraph_count": len(paragraphs),
            "range_start": range_start,
            "range_end": range_end,
            "paragraphs": paragraphs,
        }, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_get_page_text")


async def word_live_get_undo_history(
    filename: str = None,
) -> str:
    """[Windows only] Get the undo stack names from an open Word document.

    Uses Word's CommandBars to read the undo dropdown list. Each MCP tool call
    that was wrapped with undo_record will appear as "MCP: <tool name>".
    Degrades gracefully if the undo list is not accessible.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with undo_entries list (most recent first) and count.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_get_undo_history is not available on macOS — the AppleScript dictionary does not expose this feature"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        entries = []
        try:
            # CommandBar control ID 128 = Undo split dropdown (Type=6)
            # Must specify Type=6 (msoControlSplitDropdown) — without it,
            # FindControl may return a plain button (Type=1) that lacks ListCount.
            undo_control = app.CommandBars.FindControl(Type=6, Id=128)
            if undo_control is not None:
                for i in range(1, undo_control.ListCount + 1):
                    entries.append(undo_control.List(i))
        except Exception:
            # Undocumented API — may not be available in all Word versions
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "undo_entries": [],
                "count": 0,
                "note": "Undo history not accessible in this Word version",
            })

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "undo_entries": entries,
            "count": len(entries),
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_audit_document(
    filename: Optional[str] = None,
    include_details: Optional[List[str]] = None,
    max_fonts: int = 15,
    max_colors: int = 20,
) -> str:
    """[Windows only] Run a fast in-memory structural audit on an open Word document via WordOpenXML.

    Reads the document's Flat-OPC XML directly from Word COM (``doc.WordOpenXML``) without
    modifying the document or touching files on disk, making it safe for unsaved documents
    (e.g., ``Document1``) and OneDrive/SharePoint files.

    Args:
        filename: Document name or path (None = active document).
        include_details: Optional subset of sections to include:
            ``"sections"``, ``"fonts"``, ``"colors"``, ``"tables"``, ``"images"``.
            Defaults to all sections when None.
        max_fonts: Maximum number of font usage entries to return (default 15).
        max_colors: Maximum number of color entries per category (default 20).

    Returns:
        JSON summary containing ``document``, ``pages``, ``paragraphs``, ``tables``,
        ``images``, ``sections_count``, requested detail blocks, and ``warnings``.
    """
    if sys.platform != "win32":
        return json.dumps({"error": "word_live_audit_document is only available on Windows"})

    try:
        from word_document_server.core.word_com import find_document, get_word_app
        from word_document_server.core.word_xml import audit_flat_opc, get_doc_word_open_xml

        app = get_word_app()
        doc = find_document(app, filename)
        xml_str = get_doc_word_open_xml(doc)
        if not xml_str:
            return json.dumps({
                "error": "Could not retrieve WordOpenXML from the open document.",
            })

        audit = audit_flat_opc(
            xml_str,
            include_details=include_details,
            max_fonts=max_fonts,
            max_colors=max_colors,
        )
        try:
            pages = _page_count(doc)
        except Exception:
            pages = None
        try:
            para_count = doc.Paragraphs.Count
        except Exception:
            para_count = audit["xml_paragraphs"]

        payload = {
            "success": True,
            "document": doc.Name,
            "pages": pages,
            "paragraphs": para_count,
            "tables": audit["tables"],
            "images": audit["images"],
            "sections_count": audit["sections_count"],
        }
        for key in ("sections", "fonts", "font_sizes_pt", "colors", "table_summaries", "image_summaries"):
            if key in audit:
                payload[key] = audit[key]
        payload["warnings"] = audit["warnings"]
        return json.dumps(payload, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_audit_document")


async def word_live_diagnose_layout(
    filename: str = None,
) -> str:
    """[Requires Word open — Windows or macOS] Scan an open Word document for common layout problems.

    On Windows, uses a single-IPC ``WordOpenXML`` fast-path (``engine="xml"``) with automatic
    fallback to live COM scanning (``engine="com_fallback"``) when XML is unavailable.

    Checks performed:
    1. keep_with_next chains: 5+ consecutive paragraphs with keep_with_next=true
       push content to the next page as a block (severity: high).
    2. Heading styles on body text: Heading style on paragraphs >100 chars (medium).
    3. PageBreakBefore on non-headings: may cause unexpected blank space (medium);
       skips ``TOC Heading`` which legitimately starts on a new page.
    4. Manual page break count: ^m characters found via XML or Find (info).
    5. Style summary: count of paragraphs per style, flags if >50% use Heading styles.

    Args:
        filename: Document name or path (None = active document).

    Returns:
        JSON with issues array, style_summary dict, issue_count, and ``engine``.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_diagnose_layout
        return mac_diagnose_layout(filename=filename)

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        def _evaluate_rows(rows):
            issues_out = []
            style_counts_out = {}
            kwn_chain_start = None
            kwn_chain_len = 0
            manual_breaks_out = 0

            for idx, style_name, text, kwn, pbb, mbreaks, is_row_end in rows:
                if is_row_end:
                    if kwn_chain_start is not None and kwn_chain_len >= 5:
                        issues_out.append({
                            "type": "keep_with_next_chain",
                            "severity": "high",
                            "start_paragraph": kwn_chain_start,
                            "end_paragraph": kwn_chain_start + kwn_chain_len - 1,
                            "length": kwn_chain_len,
                            "detail": f"{kwn_chain_len} consecutive keep_with_next paragraphs (may push content to next page)",
                        })
                    kwn_chain_start = None
                    kwn_chain_len = 0
                    continue
                manual_breaks_out += mbreaks
                style_counts_out[style_name] = style_counts_out.get(style_name, 0) + 1
                if kwn:
                    if kwn_chain_start is None:
                        kwn_chain_start = idx
                        kwn_chain_len = 1
                    else:
                        kwn_chain_len += 1
                else:
                    if kwn_chain_start is not None and kwn_chain_len >= 5:
                        issues_out.append({
                            "type": "keep_with_next_chain",
                            "severity": "high",
                            "start_paragraph": kwn_chain_start,
                            "end_paragraph": kwn_chain_start + kwn_chain_len - 1,
                            "length": kwn_chain_len,
                            "detail": f"{kwn_chain_len} consecutive keep_with_next paragraphs (may push content to next page)",
                        })
                    kwn_chain_start = None
                    kwn_chain_len = 0

                style_low = style_name.strip().lower()
                is_heading = style_low.startswith("heading") or style_name.startswith("Başlık")
                is_toc_heading = (style_low == "toc heading")
                if is_heading and len(text) > 100:
                    issues_out.append({
                        "type": "heading_on_body_text",
                        "severity": "medium",
                        "paragraph": idx,
                        "style": style_name,
                        "text_length": len(text),
                        "detail": f"{style_name} on {len(text)}-char paragraph (headings should be short)",
                    })
                if pbb and not is_heading and not is_toc_heading and idx > 1:
                    issues_out.append({
                        "type": "page_break_before_misuse",
                        "severity": "medium",
                        "paragraph": idx,
                        "style": style_name,
                        "detail": f"PageBreakBefore on non-heading paragraph (style: {style_name})",
                    })

            if kwn_chain_start is not None and kwn_chain_len >= 5:
                issues_out.append({
                    "type": "keep_with_next_chain",
                    "severity": "high",
                    "start_paragraph": kwn_chain_start,
                    "end_paragraph": kwn_chain_start + kwn_chain_len - 1,
                    "length": kwn_chain_len,
                    "detail": f"{kwn_chain_len} consecutive keep_with_next paragraphs (may push content to next page)",
                })
            return issues_out, style_counts_out, manual_breaks_out

        # XML fast-path (single IPC read)
        try:
            from word_document_server.core.word_xml import (
                extract_body_paragraphs, get_doc_word_open_xml, parse_flat_opc,
            )

            xml_str = get_doc_word_open_xml(doc)
            if xml_str:
                parts = parse_flat_opc(xml_str)
                xml_paras = extract_body_paragraphs(parts, include_row_end_marks=True)
                rows = [
                    (
                        xp["index"], xp["style"], xp["text"],
                        xp["keep_with_next"], xp["page_break_before"],
                        xp["manual_page_breaks"], xp.get("is_row_end_mark", False),
                    )
                    for xp in xml_paras
                ]
                issues, style_counts, manual_breaks = _evaluate_rows(rows)
                total_paras = len(xml_paras)
                if manual_breaks > 0:
                    issues.append({
                        "type": "manual_page_breaks",
                        "severity": "info",
                        "count": manual_breaks,
                        "detail": f"{manual_breaks} manual page break character(s) found",
                    })
                heading_count = sum(
                    v for k, v in style_counts.items()
                    if k.lower().startswith("heading") or k.startswith("Başlık")
                )
                if total_paras > 0 and heading_count > total_paras * 0.5:
                    issues.append({
                        "type": "excessive_heading_styles",
                        "severity": "high",
                        "heading_paragraphs": heading_count,
                        "total_paragraphs": total_paras,
                        "detail": f"{heading_count}/{total_paras} paragraphs use Heading styles (>50%)",
                    })
                return json.dumps({
                    "success": True,
                    "document": doc.Name,
                    "engine": "xml",
                    "total_paragraphs": total_paras,
                    "issues": issues,
                    "issue_count": len(issues),
                    "style_summary": style_counts,
                }, ensure_ascii=False)
        except Exception:
            pass

        # COM fallback
        total_paras = doc.Paragraphs.Count
        com_rows = []
        for i, para in enumerate(doc.Paragraphs, 1):
            fmt = para.Format
            rng = para.Range
            raw_txt = rng.Text
            is_row_end = False
            if raw_txt == "\r\x07":
                try:
                    is_row_end = (rng.Cells.Count == 0)
                except Exception:
                    is_row_end = False
            text = raw_txt.rstrip("\r\x07")
            style_name = str(rng.Style) if rng.Style else "Unknown"
            com_rows.append((i, style_name, text, bool(fmt.KeepWithNext), bool(fmt.PageBreakBefore), 0, is_row_end))

        issues, style_counts, _ = _evaluate_rows(com_rows)

        # Manual page break count via Find
        manual_breaks = 0
        try:
            find_rng = doc.Content.Duplicate
            find_rng.Find.ClearFormatting()
            prev_end = -1
            doc_end = getattr(doc.Content, "End", None)
            while find_rng.Find.Execute(FindText="^m", Forward=True, Wrap=0):
                cur_end = getattr(find_rng, "End", None)
                if not isinstance(cur_end, int) or cur_end <= prev_end:
                    break
                manual_breaks += 1
                prev_end = cur_end
                if isinstance(doc_end, int):
                    find_rng.SetRange(cur_end, doc_end)
                else:
                    break
        except Exception:
            pass
        if manual_breaks > 0:
            issues.append({
                "type": "manual_page_breaks",
                "severity": "info",
                "count": manual_breaks,
                "detail": f"{manual_breaks} manual page break character(s) found",
            })

        heading_count = sum(v for k, v in style_counts.items()
                           if k.lower().startswith("heading") or k.startswith("Başlık"))
        if total_paras > 0 and heading_count > total_paras * 0.5:
            issues.append({
                "type": "excessive_heading_styles",
                "severity": "high",
                "heading_paragraphs": heading_count,
                "total_paragraphs": total_paras,
                "detail": f"{heading_count}/{total_paras} paragraphs use Heading styles (>50%)",
            })

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "engine": "com_fallback",
            "total_paragraphs": total_paras,
            "issues": issues,
            "issue_count": len(issues),
            "style_summary": style_counts,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


_CORE_PROP_MAP = {
    "title": "Title",
    "subject": "Subject",
    "author": "Author",
    "keywords": "Keywords",
    "comments": "Comments",
    "category": "Category",
    "manager": "Manager",
    "company": "Company",
    "last_author": "Last Author",
}


async def word_live_set_core_properties(
    filename: str = None,
    title: str = None,
    subject: str = None,
    author: str = None,
    keywords: str = None,
    comments: str = None,
    category: str = None,
    manager: str = None,
    company: str = None,
    last_author: str = None,
) -> str:
    """[Windows only] Set Word document core/built-in properties (Title, Subject, Author, etc.).

    Equivalent to File > Info > Properties in the Word UI. Pass None for any
    field to leave it unchanged. Wrapped in undo_record so a single Ctrl+Z
    reverts every property in the call.

    Args:
        filename: Document name or path (None = active document).
        title: Document Title.
        subject: Document Subject.
        author: Author (current author / "Created by").
        keywords: Keywords (semicolon-separated by Word convention).
        comments: Free-form Comments.
        category: Category.
        manager: Manager.
        company: Company.
        last_author: "Last Author" (Last saved by).

    Returns:
        JSON {ok, document, changed: {field: {old, new}}, errors: {field: msg}}.
    """
    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import (
            get_word_app, find_document, undo_record,
        )

        app = get_word_app()
        doc = find_document(app, filename)

        inputs = {
            "title": title, "subject": subject, "author": author,
            "keywords": keywords, "comments": comments, "category": category,
            "manager": manager, "company": company, "last_author": last_author,
        }

        changes: dict = {}
        errors: dict = {}

        with undo_record(app, "MCP: Set Core Properties", doc):
            props = doc.BuiltInDocumentProperties
            for key, value in inputs.items():
                if value is None:
                    continue
                prop_name = _CORE_PROP_MAP[key]
                try:
                    raw_old = props(prop_name).Value
                    old = str(raw_old) if raw_old is not None else None
                except Exception:
                    old = None
                try:
                    props(prop_name).Value = value
                    changes[key] = {"old": old, "new": value}
                except Exception as e:
                    errors[key] = str(e)

        return json.dumps({
            "ok": len(errors) == 0,
            "document": doc.Name,
            "changed": changes,
            "errors": errors or None,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_list_open() -> str:
    """[Requires Word open — Windows or macOS] List all documents currently open in Microsoft Word.

    Returns JSON with list of open documents including name, full_path,
    pages, saved status, and whether it is the active document.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_list_open
        return mac_list_open()

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import collect_open_documents, get_word_app

        app = get_word_app()
        docs, count, count_err, index_errors, active_doc = collect_open_documents(app)

        if count_err is not None and not docs:
            return format_error_json(count_err, context="word_live_list_open")

        if count > 0 and not docs and index_errors:
            return format_error_json(index_errors[0][1], context="word_live_list_open")

        active_fullname = None
        if active_doc is not None:
            try:
                active_fullname = active_doc.FullName
            except Exception:
                active_fullname = None

        documents = []
        for idx, doc in enumerate(docs, 1):
            entry = {"index": idx}
            errors = []

            def _get(attr, transform=None):
                try:
                    val = getattr(doc, attr)
                    return transform(val) if transform else val
                except Exception as ex:
                    errors.append(f"{attr}: {ex}")
                    return None

            entry["name"] = _get("Name")
            entry["full_path"] = _get("FullName")
            entry["saved"] = _get("Saved", bool)
            entry["track_revisions"] = _get("TrackRevisions", bool)

            try:
                entry["pages"] = _page_count(doc)
            except Exception:
                entry["pages"] = None

            entry["active"] = (
                (active_doc is not None and doc is active_doc)
                or (active_fullname is not None and entry.get("full_path") == active_fullname)
            )
            if errors:
                entry["errors"] = errors
            documents.append(entry)

        payload = {
            "success": True,
            "count": len(documents),
            "documents": documents,
        }
        if index_errors and len(documents) < count:
            payload["partial_errors"] = [
                f"Documents({i}): {describe_error(err)}" for i, err in index_errors
            ]
        return json.dumps(payload, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_list_open")
