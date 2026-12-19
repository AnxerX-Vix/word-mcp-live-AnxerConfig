"""Live editing tools for Microsoft Word via COM automation.

These tools operate on documents that are currently open in Word,
providing real-time editing capabilities with optional tracked changes.
"""

import json
import os
import re
import sys
from typing import Any, Dict, List, Optional, Union

from word_document_server.defaults import DEFAULT_AUTHOR
from word_document_server.core.word_com import describe_error, format_error_json, set_author, restore_author
# macOS JXA dispatch
_MAC_AVAILABLE = __import__('sys').platform == 'darwin'


# Word COM constants
WD_STORY = 6

# Word COM InsertBefore/InsertAfter limit (~32K chars).
# We use 30000 as safe margin below 2^15-1 = 32767.
_INSERT_CHUNK_SIZE = 30000
_PT_PER_CM = 72.0 / 2.54
_LIST_NUMBER_STYLE_MAP = {
    "arabic": 0,
    "uppercase_roman": 1,
    "lowercase_roman": 2,
    "uppercase_letter": 3,
    "lowercase_letter": 4,
}
_TRAILING_CHAR_MAP = {"tab": 0, "space": 1, "none": 2}


def _set_range_text_chunked(rng, value: str) -> None:
    """Assign text to a Word Range, chunking past _INSERT_CHUNK_SIZE."""
    if len(value) <= _INSERT_CHUNK_SIZE:
        rng.Text = value
        return
    rng.Text = value[:_INSERT_CHUNK_SIZE]
    rng.Collapse(0)
    for i in range(_INSERT_CHUNK_SIZE, len(value), _INSERT_CHUNK_SIZE):
        rng.InsertAfter(value[i:i + _INSERT_CHUNK_SIZE])
        rng.Collapse(0)


async def word_live_insert_text(
    filename: str = None,
    text: str = "",
    position: str = "end",
    bookmark: str = None,
    track_changes: bool = False,
) -> str:
    """Insert text into an open Word document.

    Automatically chunks large text (>30K chars) to avoid Word COM limits.

    Args:
        filename: Document name or path (None = active document).
        text: Text to insert (no length limit — auto-chunked if needed). Supports `^l` for Word soft line breaks (`\\x0b`).
        position: "start", "end", "cursor", or character offset as string.
        bookmark: Insert after a named bookmark (overrides position).
        track_changes: Track the insertion as a revision.

    Returns:
        JSON with result info.
    """
    # Convert Word soft line break token (^l) before control-char validation.
    text = text.replace("^l", "\x0b")

    # Reject control bytes (notably \x07 cell separator) — inserting
    # these outside a real table creates invalid document state that
    # subsequent Find/Replace and table operations cannot recover from.
    # Runs before the platform branch so macOS is guarded too.
    from word_document_server.utils.text_safety import reject_control_chars
    try:
        reject_control_chars("text", text, allow_soft_break=True)
    except ValueError as e:
        return json.dumps({"error": str(e)})

    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_insert_text
        return mac_insert_text(filename=filename, text=text, position=position, bookmark=bookmark, track_changes=track_changes)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        # Convert literal escape sequences to actual characters.
        # MCP/JSON sends backslash-r as 2 chars; Word COM needs chr(13) for paragraph marks.
        text = text.replace("\\r\\n", "\r").replace("\\r", "\r").replace("\\n", "\r")

        with undo_record(app, "MCP: Insert Text", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)

            try:
                chunks = [text[i:i + _INSERT_CHUNK_SIZE]
                          for i in range(0, max(len(text), 1), _INSERT_CHUNK_SIZE)]

                if bookmark:
                    if not doc.Bookmarks.Exists(bookmark):
                        return json.dumps({"error": f"Bookmark '{bookmark}' not found"})
                    rng = doc.Bookmarks(bookmark).Range
                    for chunk in chunks:
                        rng.InsertAfter(chunk)
                        rng.Collapse(0)  # wdCollapseEnd
                elif position == "start":
                    # InsertBefore: reverse order so first chunk ends up first
                    for chunk in reversed(chunks):
                        doc.Range(0, 0).InsertBefore(chunk)
                elif position == "end":
                    for chunk in chunks:
                        end_pos = doc.Content.End - 1
                        rng = doc.Range(end_pos, end_pos)
                        rng.InsertAfter(chunk)
                elif position == "cursor":
                    for chunk in chunks:
                        app.Selection.TypeText(chunk)
                else:
                    try:
                        offset = int(position)
                    except ValueError:
                        return json.dumps(
                            {
                                "error": f"Invalid position: {position}. "
                                "Use 'start', 'end', 'cursor', or a character offset."
                            }
                        )
                    # InsertBefore at offset: reverse order so first chunk ends up at offset
                    for chunk in reversed(chunks):
                        doc.Range(offset, offset).InsertBefore(chunk)
            finally:
                if track_changes:
                    doc.TrackRevisions = prev_tracking
                    restore_author(app, prev_author)

        result = {
            "success": True,
            "document": doc.Name,
            "text_length": len(text),
            "position": position,
            "tracked": track_changes,
        }
        if len(chunks) > 1:
            result["chunks_used"] = len(chunks)
        return json.dumps(result)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_format_text(
    filename: str = None,
    start: int = None,
    end: int = None,
    start_paragraph: int = None,
    end_paragraph: int = None,
    bold: bool = None,
    italic: bool = None,
    underline: bool = None,
    strikethrough: bool = None,
    font_name: str = None,
    font_size: float = None,
    font_color: str = None,
    highlight_color: int = None,
    style_name: str = None,
    paragraph_alignment: str = None,
    page_break_before: bool = None,
    preserve_direct_formatting: bool = False,
    track_changes: bool = False,
    operations: Optional[List[Dict[str, Any]]] = None,
    suppress_screen_update: bool = True,
    whole_word: bool = False,
) -> str:
    """[Requires Word open — Windows or macOS] Format text in an open Word document: font, color, highlight, style, alignment, page breaks.
    Use this tool for any visual/formatting change that does NOT alter the text content itself.

    Supports single-range mode and high-throughput batch mode (`operations` list executed
    in a single undo record with optional `app.ScreenUpdating = False`).

    Addressing modes (provide one in single mode, or per item in `operations`):
    - start/end: Character positions (from word_live_find_text or word_live_get_page_text).
    - start_paragraph/end_paragraph: 1-indexed paragraph range (from word_live_get_text etc.).
    - find_text (in `operations`): Search text (`match_case` optional, `whole_word` optional, `find_all` default True).

    Args:
        filename: Document name or path (None = active document).
        start: Start character position.
        end: End character position.
        start_paragraph: First paragraph index (1-indexed). Alternative to start/end.
        end_paragraph: Last paragraph index (1-indexed, defaults to start_paragraph).
        bold: Set bold (True/False).
        italic: Set italic (True/False).
        underline: Set underline (True/False).
        strikethrough: Set strikethrough (True/False).
        font_name: Font family (e.g., "Arial", "Times New Roman").
        font_size: Font size in points (e.g., 12).
        font_color: Text color as "#RRGGBB" hex (e.g., "#FF0000" for red).
        highlight_color: Text highlight background color index (0=remove, 7=yellow, etc.).
        style_name: Apply a named Word style (e.g., "Heading 1", "Normal").
        paragraph_alignment: Paragraph alignment — "left", "center", "right", or "justify".
        page_break_before: Set or clear PageBreakBefore on paragraphs in range (True/False).
        preserve_direct_formatting: Preserve font/paragraph formatting and PageBreakBefore when changing style_name.
        track_changes: Track formatting changes as revisions.
        operations: Optional list of formatting operation dicts for batch execution (Windows).
            Each dict accepts target (`start`/`end`, `start_paragraph`/`end_paragraph`, or
            `find_text` + optional `match_case`/`whole_word`) and any format properties above.
        suppress_screen_update: Temporarily disable `app.ScreenUpdating` during batch execution (default True).
        whole_word: Match whole words only when using `find_text` in `operations` (default False).

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_format_text
        return mac_format_text(filename=filename, start=start, end=end, start_paragraph=start_paragraph, end_paragraph=end_paragraph, bold=bold, italic=italic, underline=underline, strikethrough=strikethrough, font_name=font_name, font_size=font_size, font_color=font_color, highlight_color=highlight_color, style_name=style_name, paragraph_alignment=paragraph_alignment, page_break_before=page_break_before, preserve_direct_formatting=preserve_direct_formatting, track_changes=track_changes)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        align_map = {"left": 0, "center": 1, "right": 2, "justify": 3}

        def _apply_format_to_range(rng, op: Dict[str, Any]) -> Optional[str]:
            op_style = op.get("style_name")
            op_preserve = bool(op.get("preserve_direct_formatting", False))
            saved_formats = []
            if op_preserve and op_style is not None:
                for para in rng.Paragraphs:
                    pr = para.Range
                    pf = para.Format
                    saved_formats.append({
                        "para": para,
                        "font_name": str(pr.Font.Name) if pr.Font.Name and pr.Font.Name != 9999999 else None,
                        "font_size": pr.Font.Size if pr.Font.Size and pr.Font.Size != 9999999 else None,
                        "bold": pr.Font.Bold if pr.Font.Bold != 9999999 else None,
                        "italic": pr.Font.Italic if pr.Font.Italic != 9999999 else None,
                        "strikethrough": pr.Font.StrikeThrough if pr.Font.StrikeThrough != 9999999 else None,
                        "alignment": pf.Alignment,
                        "space_before": pf.SpaceBefore,
                        "space_after": pf.SpaceAfter,
                        "line_spacing": pf.LineSpacing,
                        "line_spacing_rule": pf.LineSpacingRule,
                        "page_break_before": bool(pf.PageBreakBefore) if getattr(pf, "PageBreakBefore", None) not in (None, 9999999) else None,
                    })

            if op.get("bold") is not None:
                rng.Font.Bold = op["bold"]
            if op.get("italic") is not None:
                rng.Font.Italic = op["italic"]
            if op.get("underline") is not None:
                rng.Font.Underline = 1 if op["underline"] else 0
            if op.get("strikethrough") is not None:
                rng.Font.StrikeThrough = op["strikethrough"]
            if op.get("font_name") is not None:
                rng.Font.Name = op["font_name"]
            if op.get("font_size") is not None:
                rng.Font.Size = op["font_size"]
            if op.get("font_color") is not None:
                c = op["font_color"].lstrip("#")
                r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
                rng.Font.Color = r + (g << 8) + (b << 16)
            if op.get("highlight_color") is not None:
                rng.HighlightColorIndex = op["highlight_color"]
            if op_style is not None:
                if op_preserve:
                    target_style = doc.Styles(op_style)
                    target_has_list = getattr(target_style, "ListTemplate", None) is not None
                    for sf in saved_formats:
                        p = sf["para"]
                        p.Style = target_style
                        pr = p.Range
                        pf = p.Format
                        if not target_has_list:
                            lt_type = getattr(getattr(pr, "ListFormat", None), "ListType", 0)
                            if isinstance(lt_type, int) and lt_type > 0:
                                try:
                                    pr.ListFormat.RemoveNumbers()
                                except Exception:
                                    pass
                        if sf["font_name"] is not None:
                            pr.Font.Name = sf["font_name"]
                        if sf["font_size"] is not None:
                            pr.Font.Size = sf["font_size"]
                        if sf["bold"] is not None:
                            pr.Font.Bold = sf["bold"]
                        if sf["italic"] is not None:
                            pr.Font.Italic = sf["italic"]
                        if sf["strikethrough"] is not None:
                            pr.Font.StrikeThrough = sf["strikethrough"]
                        pf.Alignment = sf["alignment"]
                        pf.SpaceBefore = sf["space_before"]
                        pf.SpaceAfter = sf["space_after"]
                        pf.LineSpacingRule = sf["line_spacing_rule"]
                        pf.LineSpacing = sf["line_spacing"]
                        if sf["page_break_before"] is not None:
                            pf.PageBreakBefore = sf["page_break_before"]
                else:
                    rng.Style = op_style
            op_align = op.get("paragraph_alignment")
            if op_align is not None:
                al = align_map.get(op_align.lower())
                if al is None:
                    return f"Invalid alignment: {op_align}. Use: left, center, right, justify"
                for para in rng.Paragraphs:
                    para.Format.Alignment = al
            if op.get("page_break_before") is not None:
                for para in rng.Paragraphs:
                    para.Format.PageBreakBefore = op["page_break_before"]
            return None

        if operations is not None:
            if not isinstance(operations, list) or not operations:
                return json.dumps({"error": "operations must be a non-empty list of dicts"})
            ranges_formatted = 0
            with undo_record(app, "MCP: Batch Format Text", doc):
                prev_tracking = doc.TrackRevisions
                prev_author = None
                if track_changes:
                    doc.TrackRevisions = True
                    prev_author = set_author(app, DEFAULT_AUTHOR)
                if suppress_screen_update:
                    app.ScreenUpdating = False
                try:
                    total_paras = doc.Paragraphs.Count
                    for idx, op in enumerate(operations):
                        op_sp = op.get("start_paragraph")
                        op_ep = op.get("end_paragraph")
                        op_s = op.get("start")
                        op_e = op.get("end")
                        op_find = op.get("find_text")
                        if op_sp is not None:
                            if op_ep is None:
                                op_ep = op_sp
                            if op_sp < 1 or op_ep > total_paras:
                                return json.dumps({"error": f"operations[{idx}] paragraph range {op_sp}-{op_ep} out of bounds (1-{total_paras})"})
                            target_rng = doc.Range(doc.Paragraphs(op_sp).Range.Start, doc.Paragraphs(op_ep).Range.End)
                            err = _apply_format_to_range(target_rng, op)
                            if err:
                                return json.dumps({"error": err})
                            ranges_formatted += 1
                        elif op_s is not None and op_e is not None:
                            err = _apply_format_to_range(doc.Range(op_s, op_e), op)
                            if err:
                                return json.dumps({"error": err})
                            ranges_formatted += 1
                        elif op_find:
                            sr = doc.Content.Duplicate
                            sr.Find.ClearFormatting()
                            find_all = op.get("find_all", True)
                            match_case = bool(op.get("match_case", False))
                            whole_word_op = bool(op.get("whole_word", whole_word))
                            while sr.Find.Execute(FindText=op_find, MatchCase=match_case, MatchWholeWord=whole_word_op, Forward=True, Wrap=0):
                                if sr.Start == sr.End:
                                    break
                                err = _apply_format_to_range(sr.Duplicate, op)
                                if err:
                                    return json.dumps({"error": err})
                                ranges_formatted += 1
                                if not find_all:
                                    break
                                sr.Collapse(0)
                        else:
                            return json.dumps({"error": f"operations[{idx}] must specify start/end, start_paragraph/end_paragraph, or find_text"})
                finally:
                    if suppress_screen_update:
                        app.ScreenUpdating = True
                    if track_changes:
                        doc.TrackRevisions = prev_tracking
                        restore_author(app, prev_author)

            return json.dumps({
                "success": True,
                "document": doc.Name,
                "operations_executed": len(operations),
                "ranges_formatted": ranges_formatted,
                "tracked": track_changes,
            })

        # Resolve addressing mode (single-range)
        if start_paragraph is not None:
            if end_paragraph is None:
                end_paragraph = start_paragraph
            total_paras = doc.Paragraphs.Count
            if start_paragraph < 1 or end_paragraph > total_paras:
                return json.dumps({
                    "error": f"Paragraph range {start_paragraph}-{end_paragraph} out of bounds (doc has {total_paras} paragraphs)"
                })
            p_start = doc.Paragraphs(start_paragraph).Range.Start
            p_end = doc.Paragraphs(end_paragraph).Range.End
            rng = doc.Range(p_start, p_end)
            range_label = f"para {start_paragraph}-{end_paragraph}"
        elif start is not None and end is not None:
            rng = doc.Range(start, end)
            range_label = f"{start}-{end}"
        else:
            return json.dumps(
                {"error": "Provide start/end character positions OR start_paragraph/end_paragraph"}
            )

        single_op = {
            "bold": bold, "italic": italic, "underline": underline,
            "strikethrough": strikethrough, "font_name": font_name,
            "font_size": font_size, "font_color": font_color,
            "highlight_color": highlight_color, "style_name": style_name,
            "paragraph_alignment": paragraph_alignment,
            "page_break_before": page_break_before,
            "preserve_direct_formatting": preserve_direct_formatting,
        }

        with undo_record(app, "MCP: Format Text", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)

            try:
                err = _apply_format_to_range(rng, single_op)
                if err:
                    return json.dumps({"error": err})
            finally:
                if track_changes:
                    doc.TrackRevisions = prev_tracking
                    restore_author(app, prev_author)

        preview = rng.Text
        if len(preview) > 50:
            preview = preview[:50] + "..."

        return json.dumps(
            {
                "success": True,
                "document": doc.Name,
                "range": range_label,
                "text_preview": preview,
                "tracked": track_changes,
            }
        )

    except Exception as e:
        return format_error_json(e, context="word_live_format_text")


async def word_live_apply_list(
    filename: str = None,
    start_paragraph: int = None,
    end_paragraph: int = None,
    list_type: str = "bullet",
    level: int = 0,
    remove: bool = False,
    continue_previous: bool = False,
    number_format: dict = None,
    number_style: dict = None,
    start_at: dict = None,
    level_map: dict = None,
    track_changes: bool = False,
    font_color: str = None,
    outline_numbered: bool = True,
    number_position_cm: Optional[float] = None,
    text_position_cm: Optional[float] = None,
    trailing_character: Optional[str] = None,
) -> str:
    """[Requires Word open — Windows or macOS] Apply or remove bullet/numbered/multilevel list formatting on paragraphs.

    On Windows, when ``list_type="multilevel"`` and ``continue_previous=True``, scans backward
    before ``start_paragraph`` to reuse the previous compatible multilevel ``ListTemplate`` instead
    of creating a new template that resets numbering. Existing list level settings are preserved
    unless explicitly overridden by parameters. Explicit ``start_at`` values disable
    ``ContinuePreviousList`` so custom starting numbers are honored.

    Args:
        filename: Document name or path (None = active document).
        start_paragraph: First paragraph to format (1-indexed, required).
        end_paragraph: Last paragraph to format (1-indexed, defaults to start_paragraph).
        list_type: "bullet", "number", "outline", or "multilevel" (outline numbered).
        level: Indentation level (0 = first level, 1 = second level, etc.).
            For multilevel, this sets the default list level for all paragraphs.
            Use level_map instead for per-paragraph level control.
        remove: If True, removes list formatting from the range.
        continue_previous: If True, continues numbering from a previous list above.
        number_format: (multilevel only) Dict mapping level (int) to format string.
            Example: {1: "4.%1.", 2: "(%2)", 3: "(%3)"} → "4.1.", "(a)", "(i)"
            Keys are 1-indexed levels. If not provided on a new template, defaults to {1: "%1.", 2: "%1.%2."}.
        number_style: (multilevel only) Dict mapping level (int) to numbering style string.
            Styles: "arabic" (1,2,3), "lowercase_letter" (a,b,c), "uppercase_letter" (A,B,C),
            "lowercase_roman" (i,ii,iii), "uppercase_roman" (I,II,III).
            Example: {1: "arabic", 2: "lowercase_letter", 3: "lowercase_roman"}
            If a string is given instead of dict, applies same style to all levels.
            Default: "arabic" for all levels on a new template.
        start_at: (multilevel only) Dict mapping level (int) to starting number.
            Example: {1: 5} → numbering starts at 5.
            If not provided, starts at 1 on a new template.
        level_map: (multilevel only) Dict for per-paragraph list level. Two formats:
            1) {para_index (int): level (int)} — numeric paragraph indices.
            2) {heading_text (str): level (int)} — match by text, robust to index shifts.
               Mac-only: when keys are heading texts, matching is case-insensitive with
               apostrophe/whitespace normalization and supports startsWith fallback.
            Paragraphs not in the map stay at level 1 (or value of `level + 1`).
        track_changes: Track changes as revisions.
        font_color: (Mac multilevel only) Override font color on list-formatted paragraphs.
            Hex string like "#0D0D0D". Applied after list formatting to override Word's
            blue heading defaults when list templates link to heading styles.
        outline_numbered: (macOS/compatibility) Whether the multilevel template is outline numbered.
        number_position_cm: (Windows multilevel) Number position in centimeters. When omitted on a
            new template, defaults to 0.0 pt; when reusing a previous template, preserves existing value.
        text_position_cm: (Windows multilevel) Text indent position in centimeters. When omitted on a
            new template, defaults to 28.0 pt; when reusing a previous template, preserves existing value.
        trailing_character: (Windows multilevel) Trailing character after the number: "tab", "space",
            or "none". Sets TabPosition to 0.0 for "space"/"none" and to text position for "tab".

    Returns:
        JSON with result info, including ``reused_previous_template`` for multilevel lists
        and ``warnings`` when fallback behavior occurs.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_apply_list
        return mac_apply_list(
            filename=filename, start_paragraph=start_paragraph,
            end_paragraph=end_paragraph, list_type=list_type, level=level,
            remove=remove, continue_previous=continue_previous,
            number_format=number_format, number_style=number_style,
            start_at=start_at, level_map=level_map, track_changes=track_changes,
            font_color=font_color, outline_numbered=outline_numbered,
        )

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    if start_paragraph is None:
        return json.dumps({"error": "start_paragraph is required (1-indexed)"})

    if level < 0 or level > 8:
        return json.dumps({"error": f"level must be between 0 and 8, got {level}"})

    trailing_val = None
    if trailing_character is not None:
        trailing_val = _TRAILING_CHAR_MAP.get(trailing_character.lower())
        if trailing_val is None:
            return json.dumps({"error": f"Invalid trailing_character '{trailing_character}'. Use: tab, space, none"})

    if end_paragraph is None:
        end_paragraph = start_paragraph

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        total_paras = doc.Paragraphs.Count
        if start_paragraph < 1 or end_paragraph > total_paras:
            return json.dumps({
                "error": f"Paragraph range {start_paragraph}-{end_paragraph} out of bounds (doc has {total_paras} paragraphs)"
            })

        reused_previous_template = False
        warnings: List[str] = []

        with undo_record(app, "MCP: Apply List", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)

            try:
                formatted = 0

                if remove:
                    for i in range(start_paragraph, end_paragraph + 1):
                        doc.Paragraphs(i).Range.ListFormat.RemoveNumbers()
                        formatted += 1
                elif list_type == "multilevel":
                    lt = None
                    if continue_previous:
                        for prev_i in range(start_paragraph - 1, 0, -1):
                            try:
                                prev_lf = doc.Paragraphs(prev_i).Range.ListFormat
                                prev_lt = getattr(prev_lf, "ListTemplate", None)
                                if prev_lt is None:
                                    continue
                                is_compat = (
                                    getattr(prev_lt, "OutlineNumbered", False) is True
                                    or getattr(prev_lf, "ListType", 0) in (3, 4, 5)
                                )
                                if is_compat:
                                    _ = prev_lt.ListLevels(1)
                                    lt = prev_lt
                                    reused_previous_template = True
                                    break
                            except Exception:
                                continue
                        if lt is None:
                            warnings.append(
                                "No previous compatible multilevel ListTemplate found before "
                                "start_paragraph; created a new ListTemplate."
                            )

                    if lt is None:
                        lt = doc.ListTemplates.Add(OutlineNumbered=True)

                    # Normalize dict keys to int (JSON sends string keys)
                    nf_explicit = {int(k): v for k, v in number_format.items()} if number_format is not None else {}
                    nf = nf_explicit if reused_previous_template else ({int(k): v for k, v in (number_format or {1: "%1.", 2: "%1.%2."}).items()})
                    sa = {int(k): v for k, v in (start_at or {}).items()}
                    lm = {int(k): int(v) for k, v in (level_map or {}).items()}

                    if isinstance(number_style, dict):
                        ns_map = {int(k): _LIST_NUMBER_STYLE_MAP.get(str(v).lower(), 0) for k, v in number_style.items()}
                    elif isinstance(number_style, str):
                        style_levels = nf_explicit if (reused_previous_template and nf_explicit) else nf
                        if reused_previous_template and not style_levels:
                            style_levels = {level + 1: ""}
                        ns_map = {lvl: _LIST_NUMBER_STYLE_MAP.get(number_style.lower(), 0) for lvl in style_levels}
                    else:
                        ns_map = {}

                    sync_num_pt = None
                    sync_text_pt = None
                    has_geom_override = any(x is not None for x in (number_position_cm, text_position_cm, trailing_val))

                    if not reused_previous_template:
                        eff_num_pt = float(number_position_cm) * _PT_PER_CM if number_position_cm is not None else 0.0
                        eff_text_pt = float(text_position_cm) * _PT_PER_CM if text_position_cm is not None else 28.0
                        eff_tc = trailing_val if trailing_val is not None else 0
                        eff_tab_pt = 0.0 if eff_tc in (1, 2) else eff_text_pt
                        for lvl_num, fmt_str in nf.items():
                            lv = lt.ListLevels(int(lvl_num))
                            lv.NumberFormat = fmt_str
                            lv.NumberStyle = ns_map.get(int(lvl_num), 0)
                            lv.StartAt = sa.get(int(lvl_num), 1)
                            lv.Alignment = 0  # left
                            if trailing_val is not None:
                                lv.TrailingCharacter = trailing_val
                            lv.NumberPosition = eff_num_pt
                            lv.TextPosition = eff_text_pt
                            lv.TabPosition = eff_tab_pt
                            # Do NOT set LinkedStyle — avoids Heading style side effects
                        if number_position_cm is not None or text_position_cm is not None:
                            sync_num_pt = eff_num_pt
                            sync_text_pt = eff_text_pt
                    else:
                        # Preserve existing ListLevel settings; update only explicitly supplied fields
                        target_levels = sorted(
                            set(nf_explicit.keys())
                            | set(ns_map.keys())
                            | set(sa.keys())
                            | ({level + 1} if has_geom_override else set())
                        )
                        for lvl_num in target_levels:
                            lv = lt.ListLevels(int(lvl_num))
                            if lvl_num in nf_explicit:
                                lv.NumberFormat = nf_explicit[lvl_num]
                            if lvl_num in ns_map:
                                lv.NumberStyle = ns_map[lvl_num]
                            if lvl_num in sa:
                                lv.StartAt = sa[lvl_num]
                            if has_geom_override:
                                raw_tc = getattr(lv, "TrailingCharacter", None)
                                raw_np = getattr(lv, "NumberPosition", None)
                                raw_tp = getattr(lv, "TextPosition", None)
                                cur_tc = raw_tc if isinstance(raw_tc, int) and not isinstance(raw_tc, bool) else 0
                                cur_np = float(raw_np) if isinstance(raw_np, (int, float)) and not isinstance(raw_np, bool) else 0.0
                                cur_tp = float(raw_tp) if isinstance(raw_tp, (int, float)) and not isinstance(raw_tp, bool) else 0.0
                                eff_tc = trailing_val if trailing_val is not None else cur_tc
                                eff_np = float(number_position_cm) * _PT_PER_CM if number_position_cm is not None else cur_np
                                eff_tp = float(text_position_cm) * _PT_PER_CM if text_position_cm is not None else cur_tp
                                eff_tab = 0.0 if eff_tc in (1, 2) else eff_tp
                                if trailing_val is not None:
                                    lv.TrailingCharacter = trailing_val
                                if number_position_cm is not None:
                                    lv.NumberPosition = eff_np
                                if text_position_cm is not None:
                                    lv.TextPosition = eff_tp
                                if text_position_cm is not None or trailing_val is not None:
                                    lv.TabPosition = eff_tab
                                if number_position_cm is not None or text_position_cm is not None:
                                    sync_num_pt = eff_np
                                    sync_text_pt = eff_tp

                    # Apply template to the full range at once (not per-paragraph)
                    rng = doc.Range(
                        doc.Paragraphs(start_paragraph).Range.Start,
                        doc.Paragraphs(end_paragraph).Range.End,
                    )
                    rng.ListFormat.ApplyListTemplateWithLevel(
                        ListTemplate=lt,
                        ContinuePreviousList=bool(continue_previous and not sa),
                        ApplyTo=2,  # wdListApplyToSelection
                        DefaultListBehavior=0,
                    )
                    formatted = end_paragraph - start_paragraph + 1

                    # Set per-paragraph levels from level_map and optional explicit cm indents
                    default_lvl = level + 1 if level > 0 else 1
                    for i in range(start_paragraph, end_paragraph + 1):
                        para = doc.Paragraphs(i)
                        target_lvl = lm.get(i, default_lvl)
                        if target_lvl != 1:
                            para.Range.ListFormat.ListLevelNumber = target_lvl
                        if sync_text_pt is not None and sync_num_pt is not None:
                            try:
                                para.Format.LeftIndent = sync_text_pt
                                para.Format.FirstLineIndent = sync_num_pt - sync_text_pt
                            except Exception:
                                pass
                elif list_type == "outline":
                    target_level = level + 1
                    lt = app.ListGalleries(3).ListTemplates(1)
                    for i in range(start_paragraph, end_paragraph + 1):
                        para = doc.Paragraphs(i)
                        should_continue = (i > start_paragraph) or continue_previous
                        para.Range.ListFormat.ApplyListTemplateWithLevel(
                            ListTemplate=lt,
                            ContinuePreviousList=should_continue,
                            ApplyTo=0,
                            DefaultListBehavior=2,
                            ApplyLevel=target_level,
                        )
                        formatted += 1
                else:
                    # bullet or number
                    lt = app.ListGalleries(1 if list_type == "bullet" else 2).ListTemplates(1)
                    for i in range(start_paragraph, end_paragraph + 1):
                        para = doc.Paragraphs(i)
                        should_continue = (i > start_paragraph) or continue_previous
                        para.Range.ListFormat.ApplyListTemplate(
                            ListTemplate=lt,
                            ContinuePreviousList=should_continue,
                            ApplyTo=0,
                            DefaultListBehavior=2,
                        )
                        for _ in range(level):
                            para.Range.ListFormat.ListIndent()
                        formatted += 1
            finally:
                if track_changes:
                    doc.TrackRevisions = prev_tracking
                    restore_author(app, prev_author)

        action = "removed" if remove else f"applied {list_type}"
        res = {
            "success": True,
            "document": doc.Name,
            "action": action,
            "paragraphs": f"{start_paragraph}-{end_paragraph}",
            "count": formatted,
            "level": level,
            "tracked": track_changes,
        }
        if list_type == "multilevel" and not remove:
            res["reused_previous_template"] = reused_previous_template
        if warnings:
            res["warnings"] = warnings
        return json.dumps(res)

    except Exception as e:
        return format_error_json(e, context="word_live_apply_list")


async def word_live_setup_heading_numbering(
    filename: str = None,
    h1_paragraphs: list = None,
    h2_paragraphs: list = None,
    heading_map: dict = None,
    strip_manual_numbers: bool = True,
    h1_number_format: str = None,
    h2_number_format: str = None,
    font_name: str = None,
    h1_size: float = None,
    h2_size: float = None,
    bold: bool = None,
    alignment: str = None,
    font_color: str = None,
    h1_space_before: float = None,
    h1_space_after: float = None,
    h2_space_before: float = None,
    h2_space_after: float = None,
    line_spacing: float = None,
    h3_paragraphs: Optional[List[int]] = None,
    h3_number_format: Optional[str] = None,
    h3_font_size: Optional[float] = None,
    h3_bold: Optional[bool] = None,
    h3_space_before: Optional[float] = None,
    h3_space_after: Optional[float] = None,
    trailing_character: str = "tab",
    h1_number_style: Optional[str] = None,
    h2_number_style: Optional[str] = None,
    h3_number_style: Optional[str] = None,
    h1_number_position_cm: Optional[float] = None,
    h1_text_position_cm: Optional[float] = None,
    h2_number_position_cm: Optional[float] = None,
    h2_text_position_cm: Optional[float] = None,
    h3_number_position_cm: Optional[float] = None,
    h3_text_position_cm: Optional[float] = None,
    strip_letter_prefixes: Optional[bool] = None,
) -> str:
    r"""[Requires Word open — Windows or macOS] Set up auto-numbered headings with multilevel list (1. / 1.1 / 1.1.1).

    Creates a multilevel list template linked to Heading 1, Heading 2, and (optionally) Heading 3 styles.
    Default formats: Level 1 = "%1." (produces "1."), Level 2 = "%1.%2" (produces "1.1"),
    Level 3 = "%1.%2.%3" (produces "1.1.1").
    Custom formats supported — e.g., h1_number_format="MADDE %1 – " produces "MADDE 1 – ".
    On Windows, per-level numbering styles (`arabic`, `uppercase_letter`, `lowercase_letter`,
    `uppercase_roman`, `lowercase_roman`) and ruler positions in centimeters can be applied in
    a single call, with `LinkToListTemplate` and `ParagraphFormat` indent synchronization while
    preserving `PageBreakBefore` and `OutlineLevel`.

    Applies styles and numbering to the specified paragraphs, preserves existing PageBreakBefore flags,
    and optionally strips manual number prefixes. Recognizes:
    - Numeric: "1. ", "6.2. ", "10.3 " (regex: ^\d+(\.\d+)*\.?\s+)
    - MADDE: "MADDE 6 – ", "MADDE 10 - " (regex: ^MADDE\s+\d+\s*[–-]\s*)
    - Letter/Roman (when `strip_letter_prefixes=True`, or automatically when `strip_manual_numbers=True`
      and any `h*_number_style` is letter/roman): requires a `.` or `)` delimiter followed by whitespace
      (e.g., "A. ", "b) ", "II. ") so ordinary words like "A Study Case" or "API Gateway" are untouched.

    If any style parameter is provided, target Heading styles are customized before applying.
    If no style params are given, only numbering is applied (existing styles are preserved).

    Args:
        filename: Document name or path (None = active document).
        h1_paragraphs: List of 1-indexed paragraph numbers for Heading 1 (main sections).
        h2_paragraphs: List of 1-indexed paragraph numbers for Heading 2 (sub-sections).
        heading_map: Optional heading map (macOS).
        strip_manual_numbers: Remove leading number/MADDE prefix from headings (default True).
        h1_number_format: Custom Level 1 format (default "%1."). Use %1 for the number.
            Example: "MADDE %1 – " produces "MADDE 1 – ", "MADDE 2 – ", etc.
        h2_number_format: Custom Level 2 format (default "%1.%2"). Use %1 and %2.
            Example: "%1.%2." produces "1.1.", "1.2.", etc.
        font_name: Font family for heading styles (e.g., "Cambria").
        h1_size: Font size in points for Heading 1 (e.g., 13).
        h2_size: Font size in points for Heading 2 (e.g., 11).
        bold: Set bold on heading styles (True/False).
        alignment: Paragraph alignment — "left", "center", "right", "justify".
        font_color: Text color as "#RRGGBB" hex (e.g., "#0D0D0D").
        h1_space_before: Space before Heading 1 in points (e.g., 18).
        h1_space_after: Space after Heading 1 in points (e.g., 6).
        h2_space_before: Space before Heading 2 in points (e.g., 12).
        h2_space_after: Space after Heading 2 in points (e.g., 6).
        line_spacing: Line spacing in points for heading styles (e.g., 13.8 for 1.15x).
        h3_paragraphs: Optional list of 1-indexed paragraph numbers for Heading 3 (Windows).
        h3_number_format: Custom Level 3 format (default "%1.%2.%3") (Windows).
        h3_font_size: Font size in points for Heading 3 (Windows).
        h3_bold: Set bold on Heading 3 (overrides `bold` for Heading 3 if given) (Windows).
        h3_space_before: Space before Heading 3 in points (Windows).
        h3_space_after: Space after Heading 3 in points (Windows).
        trailing_character: Character inserted after heading number: "tab" (default, wdTrailingTab=0),
            "space" (wdTrailingSpace=1), or "none" (wdTrailingNone=2). Use "none" or "space" for
            centered headings (e.g., "BAB 1") so they do not shift left by a tab stop.
        h1_number_style: Level 1 numbering style ("arabic", "uppercase_letter", "lowercase_letter",
            "uppercase_roman", "lowercase_roman"). Defaults to "arabic" when None (Windows).
        h2_number_style: Level 2 numbering style. Defaults to "arabic" when None (Windows).
        h3_number_style: Level 3 numbering style. Defaults to "arabic" when None (Windows).
        h1_number_position_cm: Level 1 number position in centimeters (Windows).
        h1_text_position_cm: Level 1 text indent position in centimeters (Windows).
        h2_number_position_cm: Level 2 number position in centimeters (Windows).
        h2_text_position_cm: Level 2 text indent position in centimeters (Windows).
        h3_number_position_cm: Level 3 number position in centimeters (Windows).
        h3_text_position_cm: Level 3 text indent position in centimeters (Windows).
        strip_letter_prefixes: If True, strip delimiter-terminated letter/roman prefixes (e.g., "A. ",
            "b) ", "II. "). If None, enabled automatically when `strip_manual_numbers=True` and any
            `h*_number_style` is letter or roman (Windows).

    Returns:
        JSON with h1_applied, h2_applied, h3_applied, and stripped counts.
    """
    import re

    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_setup_heading_numbering
        return mac_setup_heading_numbering(
            filename=filename,
            h1_paragraphs=h1_paragraphs,
            h2_paragraphs=h2_paragraphs,
            heading_map=heading_map,
            strip_manual_numbers=strip_manual_numbers,
            h1_number_format=h1_number_format,
            h2_number_format=h2_number_format,
            font_name=font_name,
            h1_size=h1_size,
            h2_size=h2_size,
            bold=bold,
            alignment=alignment,
            font_color=font_color,
            h1_space_before=h1_space_before,
            h1_space_after=h1_space_after,
            h2_space_before=h2_space_before,
            h2_space_after=h2_space_after,
            line_spacing=line_spacing,
        )

    if sys.platform != "win32":
        return json.dumps({"error": "Live tools only on Windows"})

    if not h1_paragraphs and not h2_paragraphs and not h3_paragraphs:
        return json.dumps({"error": "Provide h1_paragraphs, h2_paragraphs, and/or h3_paragraphs"})

    trailing_val = _TRAILING_CHAR_MAP.get((trailing_character or "tab").lower())
    if trailing_val is None:
        return json.dumps({"error": f"Invalid trailing_character '{trailing_character}'. Use: tab, space, none"})

    for param_name, nstyle in (
        ("h1_number_style", h1_number_style),
        ("h2_number_style", h2_number_style),
        ("h3_number_style", h3_number_style),
    ):
        if nstyle is not None and nstyle.lower() not in _LIST_NUMBER_STYLE_MAP:
            valid = ", ".join(_LIST_NUMBER_STYLE_MAP.keys())
            return json.dumps({"error": f"Invalid {param_name} '{nstyle}'. Use: {valid}"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        def _find_para_text(doc, text):
            """Find paragraph text in doc body, return range or None."""
            search = text[:60] if len(text) > 60 else text
            if not search:
                return None
            rng = doc.Content.Duplicate
            rng.Find.ClearFormatting()
            rng.Find.Execute(
                FindText=search, Forward=True,
                MatchCase=True, MatchWholeWord=False, Wrap=0,
            )
            return rng if rng.Find.Found else None

        use_h3 = bool(h3_paragraphs) or any(
            p is not None for p in (
                h3_number_format, h3_font_size, h3_bold, h3_space_before, h3_space_after,
                h3_number_style, h3_number_position_cm, h3_text_position_cm,
            )
        )

        with undo_record(app, "MCP: Setup Heading Numbering", doc):
            # --- Optionally customize heading styles ---
            has_style_params = any(p is not None for p in [
                font_name, h1_size, h2_size, h3_font_size, bold, h3_bold,
                alignment, font_color,
                h1_space_before, h1_space_after, h2_space_before, h2_space_after,
                h3_space_before, h3_space_after, line_spacing,
            ])

            # These need to be defined unconditionally so the
            # _apply_direct_formatting closure (defined further down)
            # can reference them safely even when has_style_params=False.
            align_val = None
            color_int = None

            if has_style_params:
                align_map = {"left": 0, "center": 1, "right": 2, "justify": 3}
                align_val = align_map.get(alignment.lower()) if alignment else None

                if font_color:
                    c = font_color.lstrip("#")
                    r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
                    color_int = r + (g << 8) + (b << 16)

                style_specs = [
                    (-2, h1_size, bold, h1_space_before, h1_space_after),
                    (-3, h2_size, bold, h2_space_before, h2_space_after),
                ]
                if use_h3:
                    style_specs.append((
                        -4, h3_font_size, h3_bold if h3_bold is not None else bold,
                        h3_space_before, h3_space_after,
                    ))

                for style_id, size, is_bold, sp_before, sp_after in style_specs:
                    s = doc.Styles(style_id)
                    if font_name is not None:
                        s.Font.Name = font_name
                    if size is not None:
                        s.Font.Size = size
                    if is_bold is not None:
                        s.Font.Bold = is_bold
                        s.Font.Italic = False
                    if color_int is not None:
                        s.Font.Color = color_int
                    if align_val is not None:
                        s.ParagraphFormat.Alignment = align_val
                    if sp_before is not None:
                        s.ParagraphFormat.SpaceBefore = sp_before
                    if sp_after is not None:
                        s.ParagraphFormat.SpaceAfter = sp_after
                    if line_spacing is not None:
                        s.ParagraphFormat.LineSpacingRule = 5  # multiple
                        s.ParagraphFormat.LineSpacing = line_spacing
                    # H1 keeps with next (heading stays with first body para).
                    # H2/H3 do NOT — sub-clauses are often full paragraphs;
                    # chaining keep_with_next across them breaks page layout.
                    s.ParagraphFormat.KeepWithNext = (style_id == -2)
                    s.ParagraphFormat.KeepTogether = False

            # --- Create multilevel list template ---
            lt = doc.ListTemplates.Add(OutlineNumbered=True)
            h1_fmt = h1_number_format or "%1."
            h2_fmt = h2_number_format or "%1.%2"
            level_specs = [
                (1, -2, h1_fmt, "Heading 1", h1_number_style, h1_number_position_cm, h1_text_position_cm),
                (2, -3, h2_fmt, "Heading 2", h2_number_style, h2_number_position_cm, h2_text_position_cm),
            ]
            if use_h3:
                level_specs.append((
                    3, -4, h3_number_format or "%1.%2.%3", "Heading 3",
                    h3_number_style, h3_number_position_cm, h3_text_position_cm,
                ))

            custom_pos_levels = []
            for lvl_num, style_id, fmt_str, linked_style, nstyle, num_pos_cm, text_pos_cm in level_specs:
                lv = lt.ListLevels(lvl_num)
                lv.NumberFormat = fmt_str
                lv.NumberStyle = _LIST_NUMBER_STYLE_MAP[nstyle.lower()] if nstyle else 0
                lv.StartAt = 1
                lv.Alignment = 0  # left
                lv.TrailingCharacter = trailing_val
                if num_pos_cm is not None or text_pos_cm is not None:
                    num_pt = float(num_pos_cm) * _PT_PER_CM if num_pos_cm is not None else 0.0
                    default_text_pt = 0.0 if (trailing_val != 0 or len(fmt_str) > 5) else 28.0
                    text_pt = float(text_pos_cm) * _PT_PER_CM if text_pos_cm is not None else default_text_pt
                    lv.NumberPosition = num_pt
                    lv.TextPosition = text_pt
                    lv.TabPosition = 0.0 if trailing_val in (1, 2) else text_pt
                    custom_pos_levels.append((lvl_num, style_id, num_pt, text_pt))
                else:
                    lv.NumberPosition = 0
                    if trailing_val != 0 or len(fmt_str) > 5:
                        # Non-tab trailing or long format (e.g., "MADDE %1 – ") — no tab indent
                        lv.TextPosition = 0
                        lv.TabPosition = 0
                    else:
                        lv.TextPosition = 28  # ~1cm indent for text after number
                        lv.TabPosition = 28
                lv.LinkedStyle = linked_style

            # --- Apply styles to paragraphs ---
            h1_applied = 0
            h2_applied = 0
            h3_applied = 0
            restyle_failures = []

            all_heading_paras = []
            for idx in (h1_paragraphs or []):
                all_heading_paras.append((idx, -2))  # wdStyleHeading1
            for idx in (h2_paragraphs or []):
                all_heading_paras.append((idx, -3))  # wdStyleHeading2
            for idx in (h3_paragraphs or []):
                all_heading_paras.append((idx, -4))  # wdStyleHeading3
            all_heading_paras.sort(key=lambda x: x[0])

            # Preserve existing PageBreakBefore flags across style/list mutations
            saved_page_breaks = {}
            total_paras = doc.Paragraphs.Count
            for para_idx, _ in all_heading_paras:
                if 1 <= para_idx <= total_paras and para_idx not in saved_page_breaks:
                    try:
                        pb = doc.Paragraphs(para_idx).Format.PageBreakBefore
                        if pb != 9999999:
                            saved_page_breaks[para_idx] = bool(pb)
                    except Exception:
                        pass

            target_style = {-2: doc.Styles(-2), -3: doc.Styles(-3)}
            target_label = {-2: "Heading 1", -3: "Heading 2"}
            if use_h3:
                target_style[-4] = doc.Styles(-4)
                target_label[-4] = "Heading 3"

            def _apply_direct_formatting(rng, sid):
                """When has_style_params is True, mirror the heading-style
                customizations onto the range itself — this defeats any
                direct formatting inherited from a custom template style
                (e.g. "Font Style30/31") that would otherwise override the
                newly assigned Heading 1/2/3 style."""
                if not has_style_params:
                    return
                try:
                    if font_name is not None:
                        rng.Font.Name = font_name
                    size = {-2: h1_size, -3: h2_size, -4: h3_font_size}[sid]
                    if size is not None:
                        rng.Font.Size = size
                    is_bold = h3_bold if (sid == -4 and h3_bold is not None) else bold
                    if is_bold is not None:
                        rng.Font.Bold = is_bold
                        rng.Font.Italic = False
                    if color_int is not None:
                        rng.Font.Color = color_int
                    if align_val is not None:
                        rng.ParagraphFormat.Alignment = align_val
                    sp_b = {-2: h1_space_before, -3: h2_space_before, -4: h3_space_before}[sid]
                    sp_a = {-2: h1_space_after, -3: h2_space_after, -4: h3_space_after}[sid]
                    if sp_b is not None:
                        rng.ParagraphFormat.SpaceBefore = sp_b
                    if sp_a is not None:
                        rng.ParagraphFormat.SpaceAfter = sp_a
                    if line_spacing is not None:
                        rng.ParagraphFormat.LineSpacingRule = 5  # multiple
                        rng.ParagraphFormat.LineSpacing = line_spacing
                except Exception:
                    pass  # best-effort

            for para_idx, style_id in all_heading_paras:
                if para_idx < 1 or para_idx > doc.Paragraphs.Count:
                    restyle_failures.append({
                        "index": para_idx, "error": "out of range"
                    })
                    continue
                para = doc.Paragraphs(para_idx)
                # Capture the style we are about to overwrite, for diagnostics.
                try:
                    old_style = para.Style.NameLocal
                except Exception:
                    old_style = None
                text = para.Range.Text.rstrip("\r\x07")
                range_len = para.Range.End - para.Range.Start
                text_len = len(text)
                inflated = (range_len > text_len + 5)

                applied_via = None
                if not inflated:
                    # Normal paragraph — direct style assignment works.
                    try:
                        para.Range.ListFormat.RemoveNumbers()
                    except Exception:
                        pass
                    try:
                        para.Range.Style = target_style[style_id]
                        _apply_direct_formatting(para.Range, style_id)
                        applied_via = "para.Range.Style"
                    except Exception as e:
                        restyle_failures.append({
                            "index": para_idx,
                            "old_style": old_style,
                            "error": f"para.Range.Style assign failed: {e}",
                        })
                        continue
                else:
                    # Inflated Range (comments/fields extend it beyond text).
                    # Use Find to locate text, then Expand to full paragraph
                    # so the paragraph mark gets the style.
                    found = _find_para_text(doc, text)
                    if not found:
                        restyle_failures.append({
                            "index": para_idx,
                            "old_style": old_style,
                            "error": "inflated range and Find could not locate text",
                        })
                        continue
                    try:
                        found.ListFormat.RemoveNumbers()
                    except Exception:
                        pass
                    try:
                        # Expand found range to full paragraph (includes \r mark)
                        found.Expand(Unit=4)  # wdParagraph
                        found.Style = target_style[style_id]
                        _apply_direct_formatting(found, style_id)
                        applied_via = "find+expand.Style"
                    except Exception as e:
                        restyle_failures.append({
                            "index": para_idx,
                            "old_style": old_style,
                            "error": f"find+expand.Style assign failed: {e}",
                        })
                        continue

                # Verify the style actually took effect; some custom
                # template styles refuse to be overwritten silently.
                try:
                    new_style = para.Style.NameLocal
                except Exception:
                    new_style = None
                expected = target_label[style_id]
                if new_style and new_style != expected:
                    restyle_failures.append({
                        "index": para_idx,
                        "old_style": old_style,
                        "post_style": new_style,
                        "expected": expected,
                        "applied_via": applied_via,
                        "error": (
                            "style assignment did not stick — paragraph "
                            "still reports a different style. Direct "
                            "formatting was applied as fallback."
                        ),
                    })

                if style_id == -2:
                    h1_applied += 1
                elif style_id == -3:
                    h2_applied += 1
                else:
                    h3_applied += 1

            # --- Apply list template via LinkedStyle propagation ---
            # Apply list to FIRST heading paragraph only. Because the template
            # has LinkedStyle for Heading 1/2/3, Word auto-applies
            # the correct list level to ALL paragraphs with those styles.
            # This avoids per-paragraph Range issues (inflated Range.End
            # from comments/fields/bookmarks breaks per-paragraph approach).
            anchor_list = h1_paragraphs or h2_paragraphs or h3_paragraphs
            if anchor_list:
                first_anchor = doc.Paragraphs(sorted(anchor_list)[0])
                first_anchor.Range.ListFormat.ApplyListTemplateWithLevel(
                    ListTemplate=lt,
                    ContinuePreviousList=False,
                    DefaultListBehavior=1,
                )

            # Re-link and sync ParagraphFormat indents for levels with custom cm positions
            for lvl_num, style_id, num_pt, text_pt in custom_pos_levels:
                s = doc.Styles(style_id)
                pf = s.ParagraphFormat
                saved_outline = getattr(pf, "OutlineLevel", None)
                saved_pbb = getattr(pf, "PageBreakBefore", None)
                s.LinkToListTemplate(ListTemplate=lt, ListLevelNumber=lvl_num)
                if isinstance(saved_outline, int) and not isinstance(saved_outline, bool) and 1 <= saved_outline <= 10:
                    pf.OutlineLevel = saved_outline
                if isinstance(saved_pbb, (bool, int)):
                    pf.PageBreakBefore = saved_pbb
                pf.LeftIndent = text_pt
                pf.FirstLineIndent = num_pt - text_pt

            # --- Strip manual numbers / letter-roman prefixes ---
            has_alpha_roman = any(
                (st or "").lower() in ("uppercase_letter", "lowercase_letter", "uppercase_roman", "lowercase_roman")
                for st in (h1_number_style, h2_number_style, h3_number_style)
            )
            do_strip_letters = (
                strip_letter_prefixes
                if strip_letter_prefixes is not None
                else (strip_manual_numbers and has_alpha_roman)
            )
            stripped = 0
            if strip_manual_numbers or do_strip_letters:
                strip_patterns = []
                if strip_manual_numbers:
                    strip_patterns.extend([
                        r"^MADDE\s+\d+\s*[–\-]\s*",  # "MADDE 6 – ", "MADDE 10 - "
                        r"^\d+(\.\d+)*\.?\s+",         # "1. ", "6.2. ", "10.3 "
                    ])
                if do_strip_letters:
                    strip_patterns.extend([
                        r"^(?=[IVXLCDM])M{0,3}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})[\.\)][ \t]+",
                        r"^(?=[ivxlcdm])m{0,3}(?:cm|cd|d?c{0,3})(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})[\.\)][ \t]+",
                        r"^[A-Za-z][\.\)][ \t]+",
                    ])
                for para_idx, _ in all_heading_paras:
                    if para_idx < 1 or para_idx > doc.Paragraphs.Count:
                        continue
                    para = doc.Paragraphs(para_idx)
                    text = para.Range.Text.rstrip("\r\x07")
                    for pattern in strip_patterns:
                        m = re.match(pattern, text)
                        if m:
                            prefix_len = len(m.group(0))
                            range_len = para.Range.End - para.Range.Start
                            if range_len <= len(text) + 5:
                                # Normal — para.Range.Start is reliable
                                rng = doc.Range(
                                    para.Range.Start,
                                    para.Range.Start + prefix_len,
                                )
                            else:
                                # Inflated — find text to get real position
                                found = _find_para_text(doc, text)
                                if not found:
                                    break
                                rng = doc.Range(
                                    found.Start,
                                    found.Start + prefix_len,
                                )
                            rng.Delete()
                            stripped += 1
                            break

            # Restore PageBreakBefore after style/list mutations
            for para_idx, had_break in saved_page_breaks.items():
                try:
                    doc.Paragraphs(para_idx).Format.PageBreakBefore = had_break
                except Exception:
                    pass

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "h1_applied": h1_applied,
            "h2_applied": h2_applied,
            "h3_applied": h3_applied,
            "stripped": stripped,
            "restyle_failures": restyle_failures,
        })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_replace_text(
    filename: str = None,
    find_text: str = "",
    replace_text: str = "",
    match_case: bool = False,
    match_whole_word: bool = False,
    use_wildcards: bool = False,
    replace_all: bool = True,
    track_changes: bool = False,
    delete_empty_paragraph: bool = False,
) -> str:
    """[Requires Word open — Windows or macOS] Find and replace text across an open Word document.

    On Windows, searches and replaces across all document story ranges (doc.StoryRanges
    including NextStoryRange and ShapeRange text frames in headers, footers, footnotes,
    and textboxes) as well as the main body. When find_text or replace_text exceeds 250
    characters, automatically bypasses Word COM's 255-character Find & Replace limit using
    Range.Text assignment and chunking without raising 'String parameter too long'.
    Supports Word special characters: ^m (manual page break), ^t (tab), ^p (paragraph mark),
    ^s (non-breaking space), ^l (soft line break), and Word wildcard syntax (with use_wildcards=True).

    When ``delete_empty_paragraph=True`` (for example when removing manual page breaks via
    ``find_text="^m"``, ``replace_text=""``), tracks touched main-body paragraphs and deletes
    any that become completely empty in descending offset order. Skips table cells (``\\x07``
    or ``wdWithInTable``), section breaks (``\\x0c``), and the final paragraph of the document.
    When Track Changes is active, physical deletion is skipped and reported in ``warnings``.

    Args:
        filename: Document name or path (None = active document).
        find_text: Text to find (no 255-char limit on Windows). Supports ^l (soft line break), and with use_wildcards=True supports ^m, ^t, ^p, ^s and Word wildcards.
        replace_text: Replacement text (no 255-char limit on Windows). Supports ^l (soft line break). Use "" to delete matches.
        match_case: Case-sensitive search.
        match_whole_word: Match whole words only (ignored when use_wildcards=True).
        use_wildcards: Enable Word wildcards and special characters.
        replace_all: Replace all occurrences (True) or just the first one (False).
        track_changes: Track replacements as revisions.
        delete_empty_paragraph: If True, delete main-body paragraphs that become empty after replacement (Windows).

    Returns:
        JSON with count of replacements made, and ``empty_paragraphs_deleted`` when requested.
    """
    # Convert Word soft line break token (^l) to Chr(11) before control-char validation.
    replace_text = replace_text.replace("^l", "\x0b")
    if not use_wildcards:
        find_text = find_text.replace("^l", "\x0b")

    # Reject control bytes (notably \x07 cell separator) that can corrupt
    # Find/Replace and have historically caused full-document data loss.
    # Runs before the platform branch so macOS is guarded too.
    from word_document_server.utils.text_safety import reject_control_chars
    try:
        reject_control_chars("find_text", find_text, allow_soft_break=True)
        reject_control_chars("replace_text", replace_text, allow_soft_break=True)
    except ValueError as e:
        return json.dumps({"error": str(e)})

    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_replace_text
        return mac_replace_text(filename=filename, find_text=find_text, replace_text=replace_text, match_case=match_case, match_whole_word=match_whole_word, use_wildcards=use_wildcards, replace_all=replace_all, track_changes=track_changes)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    if not find_text:
        return json.dumps({"error": "find_text is required"})

    if replace_all and track_changes:
        return json.dumps({
            "error": "replace_all=True with track_changes=True causes an infinite loop "
            "(tracked deletions stay visible to Find, triggering endless re-replacement). "
            "Use replace_all=False — each unique text only needs one replacement."
        })

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        # Convert Word special characters to actual characters for rng.Text assignment
        processed = replace_text.replace("^p", "\r").replace("^t", "\t").replace("^m", "\x0c").replace("^s", "\u00a0").replace("^l", "\x0b")
        long_find = find_text.replace("^p", "\r").replace("^t", "\t").replace("^m", "\x0c").replace("^s", "\u00a0").replace("^l", "\x0b") if not use_wildcards else find_text

        touched_paras = []
        empty_paragraphs_deleted = 0
        warnings: List[str] = []

        def _replace_in_range(story_rng, remaining: int, track_empty: bool = False) -> int:
            if remaining <= 0:
                return 0
            replaced = 0
            if len(find_text) <= 250:
                rng = story_rng.Duplicate
                rng.Find.ClearFormatting()
                while replaced < remaining:
                    found = rng.Find.Execute(
                        FindText=find_text,
                        MatchCase=match_case,
                        MatchWholeWord=match_whole_word if not use_wildcards else False,
                        MatchWildcards=use_wildcards,
                        Forward=True,
                        Wrap=0,  # wdFindStop
                    )
                    if not found:
                        break
                    if rng.Start == rng.End:
                        rng.Start = rng.Start + 1
                        rng.End = story_rng.End
                        continue
                    _set_range_text_chunked(rng, processed)
                    if track_empty:
                        try:
                            touched_paras.append(rng.Paragraphs(1))
                        except Exception:
                            pass
                    replaced += 1
                    if not replace_all:
                        break
                    rng.Collapse(0)  # wdCollapseEnd — move past replacement
                return replaced

            # Long find_text (>250 chars): bypass Word's 255-char Find.Execute limit
            story_text = getattr(story_rng, "Text", None)
            if not isinstance(story_text, str) or not story_text:
                return 0
            flags = 0 if match_case else re.IGNORECASE
            pat = re.escape(long_find)
            if match_whole_word and not use_wildcards:
                pat = rf"\b{pat}\b"
            matches = list(re.finditer(pat, story_text, flags))
            if not matches:
                return 0
            if not replace_all:
                matches = matches[:1]
            elif len(matches) > remaining:
                matches = matches[:remaining]

            base_start = story_rng.Start
            for m in reversed(matches):
                target = story_rng.Duplicate
                target.SetRange(base_start + m.start(), base_start + m.end())
                cand_text = target.Text
                if isinstance(cand_text, str):
                    matched_ok = (cand_text == long_find) if match_case else (cand_text.lower() == long_find.lower())
                    if not matched_ok:
                        # Offset shifted by hidden field/object chars: jump via 200-char prefix
                        probe = story_rng.Duplicate
                        probe.Find.ClearFormatting()
                        if not probe.Find.Execute(
                            FindText=find_text[:200],
                            MatchCase=match_case,
                            MatchWholeWord=False,
                            MatchWildcards=False,
                            Forward=True,
                            Wrap=0,
                        ):
                            continue
                        target = story_rng.Duplicate
                        target.SetRange(probe.Start, min(story_rng.End, probe.Start + len(long_find)))
                _set_range_text_chunked(target, processed)
                if track_empty:
                    try:
                        touched_paras.append(target.Paragraphs(1))
                    except Exception:
                        pass
                replaced += 1
            return replaced

        with undo_record(app, "MCP: Replace Text", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            track_active = bool(track_changes or (not replace_all and prev_tracking))
            do_delete_empty = bool(delete_empty_paragraph and not track_active)
            if delete_empty_paragraph and track_active:
                warnings.append("delete_empty_paragraph was skipped because Track Changes is active.")

            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)
            elif replace_all and prev_tracking:
                # Issue #7: document has TrackRevisions on but caller wants
                # untracked replace_all — disable temporarily to prevent
                # infinite loop (tracked deletions stay visible to Find).
                doc.TrackRevisions = False

            try:
                count = 0
                MAX_REPLACEMENTS = 50_000  # safety ceiling
                seen_shapes = set()
                has_main_story = False

                try:
                    stories = list(doc.StoryRanges)
                except Exception:
                    stories = []

                for story in stories:
                    curr = story
                    while curr is not None and count < MAX_REPLACEMENTS:
                        is_main_story = (getattr(curr, "StoryType", None) == 1)
                        if is_main_story:
                            has_main_story = True
                        limit = 1 if not replace_all else (MAX_REPLACEMENTS - count)
                        count += _replace_in_range(curr, limit, track_empty=(do_delete_empty and is_main_story))
                        if not replace_all and count >= 1:
                            break
                        try:
                            if curr.ShapeRange.Count > 0:
                                for shp in curr.ShapeRange:
                                    seen_shapes.add(getattr(shp, "ID", None) or id(shp))
                                    if shp.TextFrame.HasText:
                                        limit = 1 if not replace_all else (MAX_REPLACEMENTS - count)
                                        count += _replace_in_range(shp.TextFrame.TextRange, limit)
                                        if not replace_all and count >= 1:
                                            break
                        except Exception:
                            pass
                        if not replace_all and count >= 1:
                            break
                        curr = curr.NextStoryRange
                    if not replace_all and count >= 1:
                        break

                if not has_main_story and (replace_all or count == 0):
                    limit = 1 if not replace_all else (MAX_REPLACEMENTS - count)
                    count += _replace_in_range(doc.Content, limit, track_empty=do_delete_empty)

                if replace_all or count == 0:
                    try:
                        for shp in doc.Shapes:
                            if (getattr(shp, "ID", None) or id(shp)) in seen_shapes:
                                continue
                            if shp.TextFrame.HasText:
                                limit = 1 if not replace_all else (MAX_REPLACEMENTS - count)
                                count += _replace_in_range(shp.TextFrame.TextRange, limit)
                                if not replace_all and count >= 1:
                                    break
                    except Exception:
                        pass

                if do_delete_empty and touched_paras:
                    unique_paras = {}
                    for p in touched_paras:
                        try:
                            p_rng = p.Range
                            p_start, p_end = p_rng.Start, p_rng.End
                            if isinstance(p_start, int) and isinstance(p_end, int):
                                unique_paras[(p_start, p_end)] = p
                        except Exception:
                            continue
                    doc_end = getattr(getattr(doc, "Content", None), "End", None)
                    for (p_start, p_end) in sorted(unique_paras.keys(), key=lambda k: k[0], reverse=True):
                        p = unique_paras[(p_start, p_end)]
                        try:
                            p_rng = p.Range
                            raw = p_rng.Text
                            if not isinstance(raw, str):
                                continue
                            if "\x07" in raw or "\x0c" in raw:
                                continue
                            try:
                                in_tbl = p_rng.Information(12)  # wdWithInTable
                                if in_tbl is True or in_tbl == -1:
                                    continue
                            except Exception:
                                pass
                            cur_end = p_rng.End
                            if isinstance(doc_end, int) and isinstance(cur_end, int) and cur_end >= doc_end:
                                continue
                            if raw.replace("\r", "").replace("\n", "").strip() == "":
                                p_rng.Delete()
                                empty_paragraphs_deleted += 1
                                if isinstance(doc_end, int):
                                    cur_doc_end = getattr(getattr(doc, "Content", None), "End", None)
                                    if isinstance(cur_doc_end, int):
                                        doc_end = cur_doc_end
                        except Exception:
                            continue
            finally:
                doc.TrackRevisions = prev_tracking
                if track_changes:
                    restore_author(app, prev_author)

        res = {
            "success": True,
            "document": doc.Name,
            "find_text": find_text,
            "replace_text": replace_text,
            "replacements": count,
            "replace_all": replace_all,
            "tracked": track_changes,
        }
        if delete_empty_paragraph:
            res["empty_paragraphs_deleted"] = empty_paragraphs_deleted
        if warnings:
            res["warnings"] = warnings
        return json.dumps(res, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_insert_paragraphs(
    filename: str = None,
    paragraphs: list = None,
    target_text: str = None,
    target_paragraph_index: int = None,
    position: str = "after",
    style: str = None,
    track_changes: bool = False,
    index_base: int = 1,
    operations: Optional[List[Dict[str, Any]]] = None,
    suppress_screen_update: bool = True,
) -> str:
    """[Windows only] Insert one or more paragraphs near a target paragraph in an open Word document.

    Targets by text match or 1-based paragraph index (default index_base=1, matching all other
    word_live_* tools; pass index_base=0 for legacy 0-based indexing). Inserts all paragraphs
    in forward input order inside a single undo record.

    Also supports batch insertion via ``operations``: all target indices and texts are validated
    before any COM mutation, then executed in descending index order (with ``"after"`` before
    ``"before"`` at identical indices) inside a single undo record with screen updates suppressed.

    Args:
        filename: Document name or path (None = active document).
        paragraphs: List of paragraph texts to insert (single-call mode). Each string becomes one Word paragraph.
        target_text: Text to search for (first matching paragraph). Mutually exclusive with target_paragraph_index.
        target_paragraph_index: 1-based paragraph index by default (or 0-based when index_base=0).
        position: 'before' or 'after' the target paragraph (default 'after').
        style: Style name for inserted paragraphs. None = "Normal" (avoids inheriting heading styles).
        track_changes: Track insertions as revisions.
        index_base: Index base for target_paragraph_index: 1 (default) or 0 (legacy compatibility).
        operations: Optional list of batch insertion dicts. Each dict supports ``paragraphs`` (required
            non-empty list of strings), ``target_paragraph_index`` (required int), and optional
            ``position`` (defaults to outer ``position``), ``index_base`` (defaults to outer ``index_base``),
            and ``style`` (defaults to outer ``style`` or ``"Normal"``).
        suppress_screen_update: If True, temporarily sets ``app.ScreenUpdating = False`` during batch
            execution and restores it in a ``finally`` block.

    Returns:
        JSON with result info including count of paragraphs inserted (and per-operation summary in batch mode).
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_insert_paragraphs is not yet implemented on macOS"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    if position not in ("before", "after"):
        return json.dumps({"error": f"position must be 'before' or 'after', got '{position}'"})

    if index_base not in (0, 1):
        return json.dumps({"error": f"index_base must be 0 or 1, got '{index_base}'"})

    from word_document_server.utils.text_safety import reject_control_chars

    def _insert_at_target(doc, target_para, para_list, pos, res_style) -> int:
        count_ins = 0
        if pos == "after":
            doc_end = getattr(getattr(doc, "Content", None), "End", None)
            t_end = getattr(target_para.Range, "End", None)
            if isinstance(doc_end, int) and isinstance(t_end, int) and t_end >= doc_end:
                rng = target_para.Range.Duplicate
                rng.Collapse(0)  # wdCollapseEnd
                for para_text in para_list:
                    rng.InsertParagraphAfter()
                    rng.Collapse(0)
                    rng.InsertBefore(para_text)
                    try:
                        rng.Style = res_style
                    except Exception:
                        pass
                    rng.Collapse(0)
                    count_ins += 1
            else:
                ins_pos = t_end
                for para_text in para_list:
                    rng = doc.Range(ins_pos, ins_pos)
                    rng.InsertAfter(f"{para_text}\r")
                    try:
                        rng.Style = res_style
                    except Exception:
                        pass
                    ins_pos = rng.End
                    count_ins += 1
        else:  # "before" — insert in forward order using advancing insertion offset
            ins_pos = target_para.Range.Start
            for para_text in para_list:
                rng = doc.Range(ins_pos, ins_pos)
                rng.InsertParagraphBefore()
                rng.Collapse(1)  # wdCollapseStart
                rng.InsertAfter(para_text)
                try:
                    rng.Style = res_style
                except Exception:
                    pass
                ins_pos = rng.Paragraphs(1).Range.End
                count_ins += 1
        return count_ins

    if operations is not None:
        if not isinstance(operations, list) or not operations:
            return json.dumps({"error": "operations must be a non-empty list of dicts"})
        try:
            from word_document_server.core.word_com import get_word_app, find_document, undo_record

            app = get_word_app()
            doc = find_document(app, filename)
            total_paras = doc.Paragraphs.Count

            validated = []
            invalid = []
            for orig_idx, op in enumerate(operations):
                if not isinstance(op, dict):
                    invalid.append({"operation_index": orig_idx, "error": "operation must be a dict"})
                    continue
                op_paras = op.get("paragraphs")
                if not op_paras or not isinstance(op_paras, list):
                    invalid.append({"operation_index": orig_idx, "error": "paragraphs must be a non-empty list of strings"})
                    continue
                try:
                    for pi, ptxt in enumerate(op_paras):
                        reject_control_chars(f"operations[{orig_idx}].paragraphs[{pi}]", ptxt)
                except ValueError as e:
                    invalid.append({"operation_index": orig_idx, "error": str(e)})
                    continue
                op_pos = op.get("position", position)
                if op_pos not in ("before", "after"):
                    invalid.append({"operation_index": orig_idx, "error": f"position must be 'before' or 'after', got '{op_pos}'"})
                    continue
                op_base = op.get("index_base", index_base)
                if op_base not in (0, 1):
                    invalid.append({"operation_index": orig_idx, "error": f"index_base must be 0 or 1, got '{op_base}'"})
                    continue
                t_idx = op.get("target_paragraph_index")
                if not isinstance(t_idx, int) or isinstance(t_idx, bool):
                    invalid.append({"operation_index": orig_idx, "error": "target_paragraph_index must be an integer"})
                    continue
                com_idx = t_idx if op_base == 1 else t_idx + 1
                if com_idx < 1 or com_idx > total_paras:
                    valid_range = f"1-{total_paras}" if op_base == 1 else f"0-{total_paras - 1}"
                    invalid.append({
                        "operation_index": orig_idx,
                        "error": f"target_paragraph_index {t_idx} out of range ({valid_range})",
                    })
                    continue
                op_style = op.get("style", style) or "Normal"
                validated.append((orig_idx, com_idx, t_idx, op_pos, op_style, op_paras))

            if invalid:
                return json.dumps({
                    "error": "One or more batch insert operations are invalid; no changes were made.",
                    "invalid_operations": invalid,
                }, ensure_ascii=False)

            # Higher index first; at same index run "after" before "before"; preserve input order via -orig_idx
            validated.sort(key=lambda item: (-item[1], 0 if item[3] == "after" else 1, -item[0]))

            total_inserted = 0
            results = []
            prev_screen = getattr(app, "ScreenUpdating", None)
            with undo_record(app, "MCP: Batch Insert Paragraphs", doc):
                prev_tracking = doc.TrackRevisions
                prev_author = None
                if suppress_screen_update:
                    try:
                        app.ScreenUpdating = False
                    except Exception:
                        pass
                if track_changes:
                    doc.TrackRevisions = True
                    prev_author = set_author(app, DEFAULT_AUTHOR)
                try:
                    for orig_idx, com_idx, t_idx, op_pos, op_style, op_paras in validated:
                        target_para = doc.Paragraphs(com_idx)
                        ins_count = _insert_at_target(doc, target_para, op_paras, op_pos, op_style)
                        total_inserted += ins_count
                        results.append({
                            "operation_index": orig_idx,
                            "target_paragraph_index": t_idx,
                            "position": op_pos,
                            "style": op_style,
                            "paragraphs_inserted": ins_count,
                        })
                finally:
                    doc.TrackRevisions = prev_tracking
                    if track_changes:
                        restore_author(app, prev_author)
                    if suppress_screen_update:
                        try:
                            app.ScreenUpdating = prev_screen if isinstance(prev_screen, bool) else True
                        except Exception:
                            pass

            return json.dumps({
                "success": True,
                "document": doc.Name,
                "operations_executed": len(results),
                "paragraphs_inserted": total_inserted,
                "results": results,
                "tracked": track_changes,
            }, ensure_ascii=False)
        except Exception as e:
            return format_error_json(e, context="word_live_insert_paragraphs")

    if not paragraphs or not isinstance(paragraphs, list):
        return json.dumps({"error": "paragraphs must be a non-empty list of strings"})

    if target_text is None and target_paragraph_index is None:
        return json.dumps({"error": "Provide either target_text or target_paragraph_index"})

    if target_text is not None and target_paragraph_index is not None:
        return json.dumps({"error": "Provide target_text or target_paragraph_index, not both"})

    # Same control-byte guard as insert_text (\x07 etc. corrupt the document).
    try:
        for i, para_text in enumerate(paragraphs):
            reject_control_chars(f"paragraphs[{i}]", para_text)
        reject_control_chars("target_text", target_text)
    except ValueError as e:
        return json.dumps({"error": str(e)})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        # Find the target paragraph
        total_paras = doc.Paragraphs.Count
        target_para = None

        if target_paragraph_index is not None:
            com_index = target_paragraph_index if index_base == 1 else target_paragraph_index + 1
            if com_index < 1 or com_index > total_paras:
                valid_range = f"1-{total_paras}" if index_base == 1 else f"0-{total_paras - 1}"
                return json.dumps({
                    "error": f"target_paragraph_index {target_paragraph_index} out of range ({valid_range})"
                })
            target_para = doc.Paragraphs(com_index)
        else:
            for para in doc.Paragraphs:
                para_text = para.Range.Text.rstrip("\r\x07")
                if target_text in para_text:
                    target_para = para
                    break
            if target_para is None:
                return json.dumps({"error": f"No paragraph found containing '{target_text}'"})

        resolved_style = style if style else "Normal"

        with undo_record(app, "MCP: Insert Paragraphs", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)

            try:
                inserted = _insert_at_target(doc, target_para, paragraphs, position, resolved_style)
            finally:
                doc.TrackRevisions = prev_tracking
                if track_changes:
                    restore_author(app, prev_author)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "paragraphs_inserted": inserted,
            "position": position,
            "style": resolved_style,
            "tracked": track_changes,
        }, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_insert_paragraphs")


async def word_live_add_table(
    filename: str = None,
    rows: int = 2,
    cols: int = 2,
    position: str = "end",
    data: list = None,
    style: Optional[str] = "Table Grid",
    autofit: str = "window",
    track_changes: bool = False,
) -> str:
    """Add a table to an open Word document.

    Args:
        filename: Document name or path.
        rows: Number of rows.
        cols: Number of columns.
        position: "start", "end", or character offset.
        data: Optional 2D list of cell data.
        style: Table style name. Default "Table Grid" (bordered).
            Use None or "" for no style.
        autofit: "window" (fit page width, default), "content" (fit cell content),
            "fixed" (fixed widths), or None for legacy behavior (no autofit).
        track_changes: Track as revision.

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_add_table
        return mac_add_table(filename=filename, rows=rows, cols=cols, position=position, data=data, style=style, autofit=autofit, track_changes=track_changes)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if position == "start":
            rng = doc.Range(0, 0)
        elif position == "end":
            end_pos = doc.Content.End - 1
            rng = doc.Range(end_pos, end_pos)
        else:
            try:
                offset = int(position)
            except ValueError:
                return json.dumps({"error": f"Invalid position: {position}"})

            # Reject offsets that would land the new table inside an
            # existing table's range — Word would silently merge the
            # new structure into the old, breaking both.
            for t in doc.Tables:
                try:
                    ts, te = t.Range.Start, t.Range.End
                except Exception:
                    continue
                if ts <= offset <= te:
                    return json.dumps({
                        "error": (
                            f"position offset {offset} falls within an existing "
                            f"table at range [{ts}, {te}]. Choose an offset "
                            f"outside any table, or use position='end'/'start'."
                        )
                    })

            # Reject offsets immediately after an orphan cell separator
            # (residue from a prior Table.Delete with scrub disabled);
            # adding a table at such a point fuses it with the residue.
            if offset > 0:
                try:
                    probe = doc.Range(offset - 1, offset).Text or ""
                except Exception:
                    probe = ""
                if probe == "\x07":
                    return json.dumps({
                        "error": (
                            f"position offset {offset} sits immediately after "
                            f"an orphan cell separator (\\x07). Run "
                            f"word_live_modify_table operation='delete_table' "
                            f"with scrub_orphans=True (the default) on the "
                            f"prior table, or use word_live_diagnose_layout "
                            f"to locate and clean separators."
                        )
                    })

            rng = doc.Range(offset, offset)

        with undo_record(app, "MCP: Add Table", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)

            try:
                # AutoFit behavior constants
                AUTOFIT_MAP = {
                    "window": (1, 2),   # wdWord9TableBehavior, wdAutoFitWindow
                    "content": (1, 1),  # wdWord9TableBehavior, wdAutoFitContent
                    "fixed": (0, 0),    # wdWord8TableBehavior, wdAutoFitFixed
                }

                if autofit and autofit.lower() in AUTOFIT_MAP:
                    default_behavior, autofit_behavior = AUTOFIT_MAP[autofit.lower()]
                    table = doc.Tables.Add(rng, rows, cols, default_behavior, autofit_behavior)
                else:
                    table = doc.Tables.Add(rng, rows, cols)

                # Apply table style
                if style:
                    try:
                        table.Style = doc.Styles(style)
                    except Exception:
                        pass  # Style not found; proceed without

                # Clear inherited PageBreakBefore on table cells and empty trailing paragraph
                # (e.g., when inserted at end right after a heading/TOC Heading)
                try:
                    table.Range.ParagraphFormat.PageBreakBefore = False
                except Exception:
                    pass
                try:
                    next_p = None
                    t_end = getattr(getattr(table, "Range", None), "End", None)
                    if isinstance(t_end, int) and not isinstance(t_end, bool):
                        try:
                            next_p = doc.Range(t_end, t_end).Paragraphs(1)
                        except Exception:
                            next_p = None
                    if next_p is None:
                        p_col = getattr(getattr(table, "Range", None), "Paragraphs", None)
                        p_cnt = getattr(p_col, "Count", None)
                        if isinstance(p_cnt, int) and p_cnt > 0:
                            next_p = p_col(p_cnt).Next()
                    if next_p is not None:
                        raw_next = getattr(getattr(next_p, "Range", None), "Text", None)
                        if isinstance(raw_next, str):
                            cleaned_next = raw_next.replace("\r", "").replace("\n", "").replace("\x07", "").replace("\x0c", "").strip()
                            if cleaned_next == "" and getattr(getattr(next_p, "Format", None), "PageBreakBefore", False) in (True, -1):
                                next_p.Format.PageBreakBefore = False
                except Exception:
                    pass

                if data:
                    for r_idx, row_data in enumerate(data):
                        if r_idx >= rows:
                            break
                        for c_idx, cell_val in enumerate(row_data):
                            if c_idx >= cols:
                                break
                            table.Cell(r_idx + 1, c_idx + 1).Range.Text = str(cell_val)
            finally:
                if track_changes:
                    doc.TrackRevisions = prev_tracking
                    restore_author(app, prev_author)

        return json.dumps(
            {
                "success": True,
                "document": doc.Name,
                "rows": rows,
                "cols": cols,
                "position": position,
                "style": style or None,
                "autofit": autofit or None,
                "tracked": track_changes,
            }
        )

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_format_table(
    filename: str = None,
    table_index: int = -1,
    border_style: str = None,
    cell_bold: list = None,
    cell_alignment: list = None,
    column_widths: list = None,
    table_alignment: str = None,
    cell_shading: list = None,
    autofit: str = None,
    repeat_header_rows: Optional[List[int]] = None,
    allow_row_break_across_pages: Optional[bool] = None,
    cell_vertical_alignment: Optional[str] = None,
    cell_padding_pt: Optional[Dict[str, float]] = None,
    borders: Optional[Dict[str, Any]] = None,
    operations: Optional[List[Dict[str, Any]]] = None,
    suppress_screen_update: bool = True,
) -> str:
    """[Windows only] Format one or more tables in an open Word document via COM.

    Supports border removal/per-side control (excluding diagonal X-borders unless explicitly
    requested), repeating header rows, row page-break control, cell vertical alignment,
    cell padding, cell bold/alignment/shading (with row/col 0 wildcards), column sizing,
    table alignment, and batch execution via `operations` in a single undo record.
    Use table_index=-1 for the last table, 1 for the first, etc.

    Args:
        filename: Document name or path (None = active document).
        table_index: 1-based table index, or -1 for the last table.
        border_style: Border style for all standard edges (top, bottom, left, right, inside_h,
            inside_v): "none", "single", "double", "dotted", "dashed", "thick".
            "none" removes all borders; diagonal borders are cleared unless set in `borders`.
        cell_bold: List of [row, col, bold] entries (1-indexed) to set bold on cell text.
            Row 0 = all rows, Col 0 = all cols.
        cell_alignment: List of [row, col, alignment] entries ("left", "center", "right", "justify").
            Row 0 = all rows, Col 0 = all cols.
        column_widths: List of column widths in points (1-indexed order).
        table_alignment: Table alignment on page: "left", "center", "right".
        cell_shading: List of [row, col, color_hex] entries. color_hex as "#RRGGBB".
            Row 0 = all rows, Col 0 = all cols.
        autofit: "window", "content", or "fixed".
        repeat_header_rows: Optional list of 1-based row indices to mark HeadingFormat=True.
        allow_row_break_across_pages: Allow/prevent table rows splitting across pages (True/False).
        cell_vertical_alignment: Vertical alignment for all cells: "top", "center", or "bottom".
        cell_padding_pt: Dict of padding in points with optional keys "top", "bottom", "left", "right".
        borders: Dict of per-side borders (`top`, `bottom`, `left`, `right`, `inside_h`, `inside_v`,
            `diagonal_down`, `diagonal_up`) mapped to True (single), False (none), or a border style name.
        operations: Optional list of table formatting operation dicts for batch execution in one
            undo record. Each dict may include `table_index` (default -1) and any formatting keys above.
        suppress_screen_update: Temporarily disable `app.ScreenUpdating` during batch execution (default True).

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_format_table is not yet implemented on macOS"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if doc.Tables.Count == 0:
            return json.dumps({"error": "Document has no tables"})

        BORDER_STYLES = {
            "none": 0,     # wdLineStyleNone
            "single": 1,   # wdLineStyleSingle
            "double": 7,   # wdLineStyleDouble
            "dotted": 3,   # wdLineStyleDot
            "dashed": 2,   # wdLineStyleDash
            "thick": 6,    # wdLineStyleThickThinSmallGap (thick)
        }
        STANDARD_BORDER_IDS = (-1, -2, -3, -4, -5, -6)
        DIAGONAL_BORDER_IDS = (-7, -8)  # wdBorderDiagonalDown, wdBorderDiagonalUp
        SIDE_IDS = {
            "top": -1, "left": -2, "bottom": -3, "right": -4,
            "inside_h": -5, "inside_v": -6,
            "diagonal_down": -7, "diagonal_up": -8,
        }
        AUTOFIT_MAP = {"window": 2, "content": 1, "fixed": 0}
        TABLE_ALIGN = {"left": 0, "center": 1, "right": 2}
        PARA_ALIGN = {"left": 0, "center": 1, "right": 2, "justify": 3}
        VALIGN_MAP = {"top": 0, "center": 1, "bottom": 3}
        PAD_ATTRS = {
            "top": "TopPadding", "bottom": "BottomPadding",
            "left": "LeftPadding", "right": "RightPadding",
        }

        def _iter_cells(tbl, r: int, c: int):
            rows_n, cols_n = tbl.Rows.Count, tbl.Columns.Count
            if r == 0 and c == 0:
                for ri in range(1, rows_n + 1):
                    for ci in range(1, cols_n + 1):
                        yield tbl.Cell(ri, ci)
            elif r == 0:
                if 1 <= c <= cols_n:
                    for ri in range(1, rows_n + 1):
                        yield tbl.Cell(ri, c)
            elif c == 0:
                if 1 <= r <= rows_n:
                    for ci in range(1, cols_n + 1):
                        yield tbl.Cell(r, ci)
            elif 1 <= r <= rows_n and 1 <= c <= cols_n:
                yield tbl.Cell(r, c)

        def _apply_table_format(tbl, op: Dict[str, Any]) -> tuple[list[str], Optional[str]]:
            actions = []
            op_border_style = op.get("border_style")
            op_borders = op.get("borders")
            explicit_diagonals = set()

            if op_border_style is not None:
                style_val = BORDER_STYLES.get(op_border_style.lower())
                if style_val is None:
                    return actions, f"Unknown border_style: {op_border_style}. Use: {list(BORDER_STYLES.keys())}"
                for bid in STANDARD_BORDER_IDS:
                    try:
                        tbl.Borders(bid).LineStyle = style_val
                    except Exception:
                        pass
                actions.append(f"borders={op_border_style}")

            op_autofit = op.get("autofit")
            if op_autofit is not None:
                af_val = AUTOFIT_MAP.get(op_autofit.lower())
                if af_val is not None:
                    tbl.AutoFitBehavior(af_val)
                    actions.append(f"autofit={op_autofit}")

            op_talign = op.get("table_alignment")
            if op_talign is not None:
                al_val = TABLE_ALIGN.get(op_talign.lower())
                if al_val is not None:
                    tbl.Rows.Alignment = al_val
                    actions.append(f"table_alignment={op_talign}")

            op_widths = op.get("column_widths")
            if op_widths is not None:
                for ci, width in enumerate(op_widths):
                    if ci < tbl.Columns.Count:
                        tbl.Columns(ci + 1).Width = float(width)
                actions.append(f"column_widths={op_widths}")

            op_bold = op.get("cell_bold")
            if op_bold is not None:
                for entry in op_bold:
                    r, c, bold_val = int(entry[0]), int(entry[1]), bool(entry[2])
                    for cell in _iter_cells(tbl, r, c):
                        cell.Range.Font.Bold = bold_val
                actions.append(f"cell_bold={len(op_bold)} entries")

            op_calign = op.get("cell_alignment")
            if op_calign is not None:
                for entry in op_calign:
                    r, c, align = int(entry[0]), int(entry[1]), str(entry[2]).lower()
                    al = PARA_ALIGN.get(align, 0)
                    for cell in _iter_cells(tbl, r, c):
                        cell.Range.ParagraphFormat.Alignment = al
                actions.append(f"cell_alignment={len(op_calign)} entries")

            op_shading = op.get("cell_shading")
            if op_shading is not None:
                for entry in op_shading:
                    r, c, color_hex = int(entry[0]), int(entry[1]), str(entry[2]).lstrip("#")
                    rr, gg, bb = int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
                    bgr = bb * 65536 + gg * 256 + rr
                    for cell in _iter_cells(tbl, r, c):
                        cell.Shading.BackgroundPatternColor = bgr
                actions.append(f"cell_shading={len(op_shading)} entries")

            if op_borders is not None:
                for side, spec in op_borders.items():
                    bid = SIDE_IDS.get(side.lower())
                    if bid is None:
                        continue
                    if bid in DIAGONAL_BORDER_IDS:
                        explicit_diagonals.add(bid)
                    ls = (1 if spec else 0) if isinstance(spec, bool) else BORDER_STYLES.get(str(spec).lower(), 1)
                    try:
                        tbl.Borders(bid).LineStyle = ls
                    except Exception:
                        pass
                actions.append(f"borders_sides={list(op_borders.keys())}")

            # Ensure diagonal X-borders stay off unless explicitly requested in `borders`
            if op_border_style is not None or op_borders is not None:
                for did in DIAGONAL_BORDER_IDS:
                    if did not in explicit_diagonals:
                        try:
                            tbl.Borders(did).LineStyle = 0
                        except Exception:
                            pass

            op_repeat = op.get("repeat_header_rows")
            if op_repeat is not None:
                for r_idx in op_repeat:
                    if 1 <= int(r_idx) <= tbl.Rows.Count:
                        tbl.Rows(int(r_idx)).HeadingFormat = -1
                actions.append(f"repeat_header_rows={op_repeat}")

            op_break = op.get("allow_row_break_across_pages")
            if op_break is not None:
                val = -1 if op_break else 0
                try:
                    tbl.Rows.AllowBreakAcrossPages = val
                except Exception:
                    for r_idx in range(1, tbl.Rows.Count + 1):
                        tbl.Rows(r_idx).AllowBreakAcrossPages = val
                actions.append(f"allow_row_break_across_pages={bool(op_break)}")

            op_valign = op.get("cell_vertical_alignment")
            if op_valign is not None:
                va = VALIGN_MAP.get(op_valign.lower())
                if va is None:
                    return actions, f"Invalid cell_vertical_alignment '{op_valign}'. Use: top, center, bottom"
                tbl.Range.Cells.VerticalAlignment = va
                actions.append(f"cell_vertical_alignment={op_valign}")

            op_pad = op.get("cell_padding_pt")
            if op_pad is not None:
                for k, v in op_pad.items():
                    attr = PAD_ATTRS.get(k.lower())
                    if attr and v is not None:
                        setattr(tbl, attr, float(v))
                actions.append(f"cell_padding_pt={op_pad}")

            return actions, None

        if operations is not None:
            if not isinstance(operations, list) or not operations:
                return json.dumps({"error": "operations must be a non-empty list of dicts"})
            results = []
            with undo_record(app, "MCP: Batch Format Table", doc):
                if suppress_screen_update:
                    app.ScreenUpdating = False
                try:
                    total_tables = doc.Tables.Count
                    for i, op in enumerate(operations):
                        op_idx = int(op.get("table_index", -1))
                        idx = op_idx if op_idx > 0 else total_tables
                        if idx < 1 or idx > total_tables:
                            return json.dumps({"error": f"operations[{i}] table_index {op_idx} out of range (1-{total_tables})"})
                        tbl = doc.Tables(idx)
                        actions, err = _apply_table_format(tbl, op)
                        if err:
                            return json.dumps({"error": err})
                        results.append({"table_index": idx, "actions": actions})
                finally:
                    if suppress_screen_update:
                        app.ScreenUpdating = True

            return json.dumps({
                "success": True,
                "document": doc.Name,
                "operations_executed": len(operations),
                "tables_formatted": len(results),
                "results": results,
            })

        idx = table_index if table_index > 0 else doc.Tables.Count
        if idx < 1 or idx > doc.Tables.Count:
            return json.dumps({"error": f"Table index {table_index} out of range (1-{doc.Tables.Count})"})

        tbl = doc.Tables(idx)
        single_op = {
            "border_style": border_style,
            "cell_bold": cell_bold,
            "cell_alignment": cell_alignment,
            "column_widths": column_widths,
            "table_alignment": table_alignment,
            "cell_shading": cell_shading,
            "autofit": autofit,
            "repeat_header_rows": repeat_header_rows,
            "allow_row_break_across_pages": allow_row_break_across_pages,
            "cell_vertical_alignment": cell_vertical_alignment,
            "cell_padding_pt": cell_padding_pt,
            "borders": borders,
        }

        with undo_record(app, "MCP: Format Table", doc):
            actions, err = _apply_table_format(tbl, single_op)
            if err:
                return json.dumps({"error": err})

        return json.dumps(
            {
                "success": True,
                "document": doc.Name,
                "table_index": idx,
                "rows": tbl.Rows.Count,
                "cols": tbl.Columns.Count,
                "actions": actions,
            }
        )

    except Exception as e:
        return format_error_json(e, context="word_live_format_table")


async def word_live_delete_text(
    filename: str = None,
    start: int = None,
    end: int = None,
    track_changes: bool = False,
    operations: Optional[List[Dict[str, Any]]] = None,
    paragraph_indices: Optional[List[int]] = None,
    suppress_screen_update: bool = True,
) -> str:
    """[Requires Word open — Windows or macOS] Delete text or full paragraphs from an open Word document.

    In single-range mode, deletes characters between ``start`` and ``end``. On Windows, also supports
    batch deletion via ``operations`` (list of ``{"start": int, "end": int}`` dicts) and/or
    ``paragraph_indices`` (list of 1-based paragraph indices to remove completely, including ``\\r``).
    In batch mode, all ranges are validated and resolved up front, overlapping ranges are merged,
    deletions are executed from highest offset to lowest inside a single undo record with screen
    updates suppressed, and the final paragraph mark of the document is protected from deletion.

    Args:
        filename: Document name or path (None = active document).
        start: Start character position (single-range mode).
        end: End character position (single-range mode).
        track_changes: Track deletion as a revision.
        operations: Optional list of ``{"start": int, "end": int}`` range dicts for batch deletion (Windows).
        paragraph_indices: Optional list of 1-based paragraph indices to delete completely (Windows).
        suppress_screen_update: If True, temporarily sets ``app.ScreenUpdating = False`` during batch
            deletion and restores it in a ``finally`` block.

    Returns:
        JSON with deleted text/range summary, plus ``skipped`` and ``warnings`` in batch mode when applicable.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_delete_text
        return mac_delete_text(filename=filename, start=start, end=end, track_changes=track_changes)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    if operations is not None or paragraph_indices is not None:
        if operations is not None and not isinstance(operations, list):
            return json.dumps({"error": "operations must be a list of {'start': int, 'end': int} dicts"})
        if paragraph_indices is not None and not isinstance(paragraph_indices, list):
            return json.dumps({"error": "paragraph_indices must be a list of 1-based integers"})
        if not operations and not paragraph_indices:
            return json.dumps({"error": "Provide non-empty operations and/or paragraph_indices"})

        try:
            from word_document_server.core.word_com import get_word_app, find_document, undo_record

            app = get_word_app()
            doc = find_document(app, filename)
            total_paras = doc.Paragraphs.Count
            doc_end = getattr(getattr(doc, "Content", None), "End", 0)

            # Validate every input before reading/mutating document ranges
            invalid = []
            for i, op in enumerate(operations or []):
                if not isinstance(op, dict):
                    invalid.append({"operation_index": i, "error": "operation must be a dict"})
                    continue
                s, e = op.get("start"), op.get("end")
                if not isinstance(s, int) or isinstance(s, bool) or not isinstance(e, int) or isinstance(e, bool):
                    invalid.append({"operation_index": i, "error": "start and end must be integers"})
                    continue
                if s < 0 or e <= s:
                    invalid.append({"operation_index": i, "error": f"invalid range {s}-{e} (require 0 <= start < end)"})
            for i, p_idx in enumerate(paragraph_indices or []):
                if not isinstance(p_idx, int) or isinstance(p_idx, bool) or p_idx < 1 or p_idx > total_paras:
                    invalid.append({
                        "paragraph_index_pos": i,
                        "error": f"paragraph_index {p_idx} out of range (1-{total_paras})",
                    })
            if invalid:
                return json.dumps({
                    "error": "One or more delete targets are invalid; no changes were made.",
                    "invalid_targets": invalid,
                }, ensure_ascii=False)

            raw_ranges: List[tuple[int, int]] = []
            skipped = []
            warnings: List[str] = []
            seen_paras = set()

            for p_idx in (paragraph_indices or []):
                if p_idx in seen_paras:
                    continue
                seen_paras.add(p_idx)
                p_rng = doc.Paragraphs(p_idx).Range
                p_start, p_end = int(p_rng.Start), int(p_rng.End)
                if p_idx == total_paras or (isinstance(doc_end, int) and doc_end > 0 and p_end >= doc_end):
                    msg = "Cannot delete the final paragraph mark of the document in Word COM."
                    skipped.append({"paragraph_index": p_idx, "range": f"{p_start}-{p_end}", "reason": msg})
                    warnings.append(f"Skipped paragraph {p_idx}: {msg}")
                    continue
                if p_start < p_end:
                    raw_ranges.append((p_start, p_end))

            for op in (operations or []):
                op_start, op_end = int(op["start"]), int(op["end"])
                if isinstance(doc_end, int) and doc_end > 0 and op_end >= doc_end:
                    if op_start >= doc_end - 1:
                        msg = "Cannot delete the final paragraph mark of the document in Word COM."
                        skipped.append({"range": f"{op_start}-{op_end}", "reason": msg})
                        warnings.append(f"Skipped range {op_start}-{op_end}: {msg}")
                        continue
                    clamped_end = doc_end - 1
                    warnings.append(
                        f"Clamped range {op_start}-{op_end} to {op_start}-{clamped_end} "
                        "to preserve the final paragraph mark."
                    )
                    op_end = clamped_end
                if op_start < op_end:
                    raw_ranges.append((op_start, op_end))

            # Sort ascending and merge overlapping/touching ranges
            merged: List[List[int]] = []
            for s, e in sorted(raw_ranges):
                if merged and s <= merged[-1][1]:
                    if e > merged[-1][1]:
                        merged[-1][1] = e
                else:
                    merged.append([s, e])

            deleted_ranges = []
            prev_screen = getattr(app, "ScreenUpdating", None)
            with undo_record(app, "MCP: Batch Delete Text", doc):
                prev_tracking = doc.TrackRevisions
                prev_author = None
                if suppress_screen_update:
                    try:
                        app.ScreenUpdating = False
                    except Exception:
                        pass
                if track_changes:
                    doc.TrackRevisions = True
                    prev_author = set_author(app, DEFAULT_AUTHOR)
                try:
                    for s, e in reversed(merged):
                        for ti in range(doc.Tables.Count, 0, -1):
                            tbl = doc.Tables(ti)
                            if tbl.Range.Start >= s and tbl.Range.End <= e:
                                tbl.Delete()
                        cur_doc_end = getattr(getattr(doc, "Content", None), "End", e)
                        rng = doc.Range(s, min(e, cur_doc_end))
                        if rng.Start < rng.End:
                            rng.Delete()
                            deleted_ranges.append(f"{s}-{e}")
                finally:
                    if track_changes:
                        doc.TrackRevisions = prev_tracking
                        restore_author(app, prev_author)
                    if suppress_screen_update:
                        try:
                            app.ScreenUpdating = prev_screen if isinstance(prev_screen, bool) else True
                        except Exception:
                            pass

            res = {
                "success": True,
                "document": doc.Name,
                "ranges_deleted": len(deleted_ranges),
                "deleted_ranges": deleted_ranges,
                "skipped": skipped,
                "tracked": track_changes,
            }
            if warnings:
                res["warnings"] = warnings
            return json.dumps(res, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": describe_error(e)})

    if start is None or end is None:
        return json.dumps(
            {"error": "Both 'start' and 'end' character positions are required"}
        )

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)
        rng = doc.Range(start, end)
        deleted_text = rng.Text

        with undo_record(app, "MCP: Delete Text", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)

            try:
                # Delete any table objects within the range first
                # (rng.Delete only removes text, leaving ghost table structure)
                for i in range(doc.Tables.Count, 0, -1):
                    tbl = doc.Tables(i)
                    if tbl.Range.Start >= start and tbl.Range.End <= end:
                        tbl.Delete()
                # Delete remaining text in the range
                rng = doc.Range(start, min(end, doc.Content.End))
                if rng.Start < rng.End:
                    rng.Delete()
            finally:
                if track_changes:
                    doc.TrackRevisions = prev_tracking
                    restore_author(app, prev_author)

        preview = deleted_text
        if len(preview) > 100:
            preview = preview[:100] + "..."

        return json.dumps(
            {
                "success": True,
                "document": doc.Name,
                "deleted_text": preview,
                "range": f"{start}-{end}",
                "tracked": track_changes,
            }
        )

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_modify_table(
    filename: str = None,
    table_index: int = 1,
    operation: str = "get_info",
    row: int = None,
    col: int = None,
    text: str = None,
    before_row: int = None,
    before_col: int = None,
    header: str = None,
    cells: list = None,
    start_row: int = None,
    start_col: int = None,
    end_row: int = None,
    end_col: int = None,
    autofit_mode: str = "content",
    accept_revisions: bool = False,
    track_changes: bool = False,
    scrub_orphans: bool = True,
    image_path: Optional[str] = None,
    width_cm: Optional[float] = None,
    height_cm: Optional[float] = None,
    alignment: Optional[str] = None,
    nested_rows: Optional[int] = None,
    nested_cols: Optional[int] = None,
    data: Optional[list] = None,
    operations: Optional[List[Dict[str, Any]]] = None,
    suppress_screen_update: bool = True,
) -> str:
    """[Requires Word open — Windows or macOS] Modify a table in an open Word document.

    Operations: get_info, set_cell, set_row, set_range, add_column, delete_column,
    add_row, delete_row, merge_cells, autofit, delete_table, insert_image_in_cell,
    add_nested_table.
    Also supports batch execution via `operations` in a single undo record.
    All row/col indices are 1-based (Word COM standard).

    Args:
        filename: Document name or path (None = active document).
        table_index: 1-based table index (default 1).
        operation: One of: get_info, set_cell, set_row, set_range, add_column,
            delete_column, add_row, delete_row, merge_cells, autofit, delete_table,
            insert_image_in_cell, add_nested_table.
        row: Row index for set_cell, set_row, delete_row, insert_image_in_cell, add_nested_table.
        col: Column index for set_cell, delete_column, insert_image_in_cell, add_nested_table.
        text: Text for set_cell.
        before_row: Insert row before this index (add_row). None = append at end.
        before_col: Insert column before this index (add_column). None = append at end.
        header: Header text for new column (add_column, placed in row 1).
        cells: List of cell values for set_row (1D) or set_range (2D). None values skip that cell.
            Also used for new row/column values (add_row, add_column).
        start_row: Start row for merge_cells or set_range (default 1).
        start_col: Start column for merge_cells or set_range (default 1).
        end_row: End row for merge_cells.
        end_col: End column for merge_cells.
        autofit_mode: 'content', 'window', or 'fixed' (autofit operation).
        accept_revisions: For set_cell/set_row/set_range — accept tracked changes before writing.
        track_changes: Track modifications as revisions.
        scrub_orphans: For delete_table — scrub orphan \\x07 separators (default True).
        image_path: Image file path for operation='insert_image_in_cell'.
        width_cm: Optional image width in cm for 'insert_image_in_cell'.
        height_cm: Optional image height in cm for 'insert_image_in_cell'.
        alignment: Optional cell paragraph alignment ('left', 'center', 'right', 'justify') for 'insert_image_in_cell'.
        nested_rows: Row count for operation='add_nested_table'.
        nested_cols: Column count for operation='add_nested_table'.
        data: Optional 2D cell data list for operation='add_nested_table' or 'set_range'.
        operations: Optional list of operation dicts for batch execution (Windows) in one undo record.
            Each dict accepts `operation`, optional `table_index` (defaults to top-level `table_index`),
            and operation-specific arguments (`row`, `col`, `text`, `cells`, `before_row`, etc.).
        suppress_screen_update: Temporarily disable `app.ScreenUpdating` during batch execution (default True).

    Returns:
        JSON with operation result.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_modify_table
        return mac_modify_table(filename=filename, table_index=table_index, operation=operation, row=row, col=col, text=text, before_row=before_row, cells=cells, track_changes=track_changes)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record
        from word_document_server.core import table_com

        app = get_word_app()
        doc = find_document(app, filename)

        # Per-call validation: re-read Tables.Count fresh in case a prior
        # MCP call (especially delete_table) reduced or zeroed the count.
        try:
            table_count = doc.Tables.Count
        except Exception as e:
            return json.dumps({
                "error": f"could not enumerate document tables: {e}"
            })

        if table_count == 0:
            return json.dumps({"error": "Document has no tables"})

        def _execute_table_op(tbl, op_name: str, p: Dict[str, Any]) -> tuple[Optional[dict], Optional[str]]:
            op_r = p.get("row")
            op_c = p.get("col")
            op_txt = p.get("text")
            op_cells = p.get("cells")
            op_data = p.get("data")
            op_acc = bool(p.get("accept_revisions", accept_revisions))

            if op_name == "set_cell":
                if op_r is None or op_c is None or op_txt is None:
                    return None, "set_cell requires row, col, and text"
                return table_com.set_cell(tbl, op_r, op_c, op_txt, accept_revisions=op_acc), None
            if op_name == "set_row":
                if op_r is None or not op_cells:
                    return None, "set_row requires row and cells (list of values)"
                return table_com.set_row(tbl, op_r, op_cells, accept_revisions=op_acc), None
            if op_name == "set_range":
                grid = op_cells if op_cells is not None else op_data
                if not grid:
                    return None, "set_range requires cells (2D list of values)"
                return table_com.set_range(
                    tbl, grid,
                    start_row=p.get("start_row") or 1,
                    start_col=p.get("start_col") or 1,
                    accept_revisions=op_acc,
                ), None
            if op_name == "add_column":
                return table_com.add_column(tbl, p.get("before_col"), p.get("header"), op_cells), None
            if op_name == "delete_column":
                if op_c is None:
                    return None, "delete_column requires col"
                return table_com.delete_column(tbl, op_c), None
            if op_name == "add_row":
                return table_com.add_row(tbl, p.get("before_row"), op_cells), None
            if op_name == "delete_row":
                if op_r is None:
                    return None, "delete_row requires row"
                return table_com.delete_row(tbl, op_r), None
            if op_name == "merge_cells":
                sr, sc, er, ec = p.get("start_row"), p.get("start_col"), p.get("end_row"), p.get("end_col")
                if not all(v is not None for v in [sr, sc, er, ec]):
                    return None, "merge_cells requires start_row, start_col, end_row, end_col"
                return table_com.merge_cells(tbl, sr, sc, er, ec), None
            if op_name == "autofit":
                return table_com.autofit(tbl, p.get("autofit_mode", "content")), None
            if op_name == "delete_table":
                return table_com.delete_table(tbl, scrub_orphans=bool(p.get("scrub_orphans", True))), None
            if op_name == "insert_image_in_cell":
                op_img = p.get("image_path")
                if op_r is None or op_c is None or not op_img:
                    return None, "insert_image_in_cell requires row, col, and image_path"
                if not (1 <= op_r <= tbl.Rows.Count and 1 <= op_c <= tbl.Columns.Count):
                    return None, f"Cell ({op_r}, {op_c}) out of bounds"
                abs_img = os.path.abspath(op_img)
                if not os.path.isfile(abs_img):
                    return None, f"Image file not found: {abs_img}"
                cell = tbl.Cell(op_r, op_c)
                cell_rng = cell.Range
                cell_rng.Collapse(1)
                ishp = cell_rng.InlineShapes.AddPicture(FileName=abs_img, LinkToFile=False, SaveWithDocument=True)
                op_w = p.get("width_cm")
                op_h = p.get("height_cm")
                if op_w is not None or op_h is not None:
                    ishp.LockAspectRatio = -1 if (op_w is None or op_h is None) else 0
                    if op_w is not None:
                        ishp.Width = float(op_w) * _PT_PER_CM
                    if op_h is not None:
                        ishp.Height = float(op_h) * _PT_PER_CM
                op_align = p.get("alignment")
                if op_align is not None:
                    cell.Range.ParagraphFormat.Alignment = {"left": 0, "center": 1, "right": 2, "justify": 3}.get(op_align.lower(), 0)
                return {"row": op_r, "col": op_c, "image_path": abs_img}, None
            if op_name == "add_nested_table":
                nr, nc = p.get("nested_rows"), p.get("nested_cols")
                if op_r is None or op_c is None or not nr or not nc:
                    return None, "add_nested_table requires row, col, nested_rows, and nested_cols"
                if not (1 <= op_r <= tbl.Rows.Count and 1 <= op_c <= tbl.Columns.Count):
                    return None, f"Cell ({op_r}, {op_c}) out of bounds"
                if int(nr) < 1 or int(nc) < 1:
                    return None, "nested_rows and nested_cols must be >= 1"
                cell_rng = tbl.Cell(op_r, op_c).Range
                cell_rng.Collapse(1)
                nested = doc.Tables.Add(cell_rng, int(nr), int(nc))
                if op_data:
                    for ri, rdata in enumerate(op_data):
                        if ri >= int(nr):
                            break
                        for ci, val in enumerate(rdata):
                            if ci >= int(nc):
                                break
                            if val is not None:
                                nested.Cell(ri + 1, ci + 1).Range.Text = str(val)
                return {"row": op_r, "col": op_c, "nested_rows": int(nr), "nested_cols": int(nc)}, None
            return None, (
                f"Unknown operation '{op_name}'. Use: get_info, set_cell, set_row, set_range, "
                "add_column, delete_column, add_row, delete_row, merge_cells, autofit, delete_table, "
                "insert_image_in_cell, add_nested_table"
            )

        if operations is not None:
            if not isinstance(operations, list) or not operations:
                return json.dumps({"error": "operations must be a non-empty list of dicts"})
            batch_results = []
            with undo_record(app, "MCP: Batch Modify Table", doc):
                prev_tracking = doc.TrackRevisions
                prev_author = None
                if track_changes:
                    doc.TrackRevisions = True
                    prev_author = set_author(app, DEFAULT_AUTHOR)
                if suppress_screen_update:
                    app.ScreenUpdating = False
                try:
                    for idx, item in enumerate(operations):
                        t_idx = int(item.get("table_index", table_index))
                        cur_count = doc.Tables.Count
                        if not (1 <= t_idx <= cur_count):
                            return json.dumps({"error": f"operations[{idx}] table_index {t_idx} out of range (1-{cur_count})"})
                        op_name = str(item.get("operation", "")).lower()
                        if op_name == "get_info":
                            res = table_com.get_info(doc.Tables(t_idx))
                            res["table_index"] = t_idx
                            res["operation"] = op_name
                            batch_results.append(res)
                            continue
                        res, err = _execute_table_op(doc.Tables(t_idx), op_name, item)
                        if err:
                            return json.dumps({"error": f"operations[{idx}]: {err}"})
                        res["table_index"] = t_idx
                        res["operation"] = op_name
                        batch_results.append(res)
                finally:
                    if suppress_screen_update:
                        app.ScreenUpdating = True
                    if track_changes:
                        doc.TrackRevisions = prev_tracking
                        restore_author(app, prev_author)
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "operations_executed": len(operations),
                "results": batch_results,
                "tracked": track_changes,
            }, ensure_ascii=False)

        if not (1 <= table_index <= table_count):
            return json.dumps({
                "error": (
                    f"table_index {table_index} out of range. Document has "
                    f"{table_count} table(s) (valid range: 1..{table_count}). "
                    f"If a prior delete_table reduced the count, call "
                    f"word_live_get_info to refresh."
                )
            })

        table = doc.Tables(table_index)
        op = operation.lower()

        # get_info is read-only — no undo record needed
        if op == "get_info":
            result = table_com.get_info(table)
            result["document"] = doc.Name
            result["table_index"] = table_index
            return json.dumps(result, ensure_ascii=False)

        single_params = {
            "row": row, "col": col, "text": text, "before_row": before_row,
            "before_col": before_col, "header": header, "cells": cells,
            "start_row": start_row, "start_col": start_col, "end_row": end_row,
            "end_col": end_col, "autofit_mode": autofit_mode,
            "accept_revisions": accept_revisions, "scrub_orphans": scrub_orphans,
            "image_path": image_path, "width_cm": width_cm, "height_cm": height_cm,
            "alignment": alignment, "nested_rows": nested_rows,
            "nested_cols": nested_cols, "data": data,
        }

        # All other operations are destructive
        with undo_record(app, "MCP: Modify Table", doc):
            prev_tracking = doc.TrackRevisions
            prev_author = None
            if track_changes:
                doc.TrackRevisions = True
                prev_author = set_author(app, DEFAULT_AUTHOR)

            try:
                result, err = _execute_table_op(table, op, single_params)
                if err:
                    return json.dumps({"error": err})
            finally:
                if track_changes:
                    doc.TrackRevisions = prev_tracking
                    restore_author(app, prev_author)

        result["success"] = True
        result["document"] = doc.Name
        result["table_index"] = table_index
        result["operation"] = op
        result["tracked"] = track_changes
        return json.dumps(result, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_undo(
    filename: str = None,
    times: int = 1,
) -> str:
    """[Requires Word open — Windows or macOS] Undo the last N operations in an open Word document.

    Each MCP destructive tool call is grouped as a single undo entry (e.g.,
    "MCP: Insert Text"). Calling undo(times=1) reverts the last MCP operation;
    undo(times=3) reverts the last three.

    Args:
        filename: Document name or path (None = active document).
        times: Number of undo steps (default 1).

    Returns:
        JSON with success status and number of undone steps.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_undo
        return mac_undo(filename=filename, times=times)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    if times < 1:
        return json.dumps({"error": "times must be >= 1"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        result = doc.Undo(times)

        return json.dumps({
            "success": bool(result),
            "document": doc.Name,
            "times_requested": times,
            "undo_result": bool(result),
        })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_save(
    filename: str = None,
    save_as: str = None,
) -> str:
    """Save an open Word document.

    Saves the document. Optionally saves to a new path with save_as.

    Args:
        filename: Document name or path (None = active document).
        save_as: Optional new file path to save as. If omitted, saves in place.

    Returns:
        JSON with save result.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_save
        return mac_save(filename=filename, save_as=save_as)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        if save_as:
            save_path = os.path.abspath(save_as)
            # Determine format from extension
            ext = os.path.splitext(save_path)[1].lower()
            format_map = {
                ".docx": 16,  # wdFormatXMLDocument
                ".doc": 0,    # wdFormatDocument
                ".pdf": 17,   # wdFormatPDF
                ".rtf": 6,    # wdFormatRTF
                ".txt": 2,    # wdFormatText
            }
            file_format = format_map.get(ext, 16)
            doc.SaveAs2(save_path, FileFormat=file_format)
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "saved_as": save_path,
                "format": ext,
            }, ensure_ascii=False)
        else:
            # Word silently skips Save() on a read-only document (no error,
            # nothing written), so check first instead of reporting success.
            if doc.ReadOnly:
                return json.dumps({
                    "error": f"'{doc.Name}' is open read-only in Word, so it cannot be saved "
                             "to its own path. Use save_as with a new path."
                }, ensure_ascii=False)
            doc.Save()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "path": doc.FullName,
            }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_toggle_track_changes(
    filename: str = None,
    enable: bool = None,
) -> str:
    """Toggle or set track changes mode on an open Word document.

    If enable is omitted, toggles the current state.

    Args:
        filename: Document name or path (None = active document).
        enable: True to enable, False to disable, None to toggle.

    Returns:
        JSON with the new track changes state.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_toggle_track_changes
        return mac_toggle_track_changes(filename=filename, enable=enable)

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        previous = bool(doc.TrackRevisions)
        if enable is None:
            doc.TrackRevisions = not previous
        else:
            doc.TrackRevisions = enable

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "previous_state": previous,
            "track_changes": bool(doc.TrackRevisions),
        })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_insert_image(
    filename: str = None,
    image_path: str = "",
    paragraph_index: int = None,
    position: str = "end",
    width_inches: float = None,
    height_inches: float = None,
    width_pt: float = None,
    height_pt: float = None,
    alignment: str = None,
    wrapping: str = None,
    border_style: str = None,
    border_width_pt: float = None,
    border_color: str = None,
    link_to_file: bool = False,
    own_paragraph: bool = True,
) -> str:
    """[Windows only] Insert an image into an open Word document.

    The image can be placed at a specific paragraph, at the start or end,
    or at a character offset position. When `paragraph_index` points to a
    non-empty paragraph and `own_paragraph=True` (default), a new paragraph is
    inserted above it so the image sits on its own paragraph instead of inline
    with the existing paragraph text.

    Args:
        filename: Document name or path (None = active document).
        image_path: Full path to the image file (PNG, JPG, BMP, etc.).
        paragraph_index: 1-indexed paragraph to insert before (image goes before the paragraph).
        position: "start", "end", or character offset as string. Only used if paragraph_index is None.
        width_inches: Optional width in inches (aspect ratio maintained if only one dimension given).
        height_inches: Optional height in inches.
        width_pt: Optional width in points (1 inch = 72 pt). Overrides width_inches if both given.
        height_pt: Optional height in points. Overrides height_inches if both given.
        alignment: Paragraph alignment for the image: "left", "center", "right". Default: unchanged.
        wrapping: Text wrapping style: "inline" (default), "square", "tight", "behind",
            "infront", "topbottom". Non-inline converts to a floating Shape.
        border_style: Border style around the image: "single", "double", "dotted", "dashed",
            "thick", "none". Default: no border.
        border_width_pt: Border line width in points (e.g. 1.0, 2.0). Default: 1.0.
        border_color: Border color as "#RRGGBB" hex string. Default: black (#000000).
        link_to_file: If True, links to the file instead of embedding it.
        own_paragraph: When True (default) and `paragraph_index` points to a non-empty paragraph,
            insert a dedicated paragraph above it so the image does not merge with existing text.

    Returns:
        JSON with image insertion result.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_insert_image is not yet implemented on macOS"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    if not image_path:
        return json.dumps({"error": "image_path is required"})

    abs_path = os.path.abspath(image_path)
    if not os.path.isfile(abs_path):
        return json.dumps({"error": f"Image file not found: {abs_path}"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        # Determine insertion range
        has_text = False
        if paragraph_index is not None:
            if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                return json.dumps({
                    "error": f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})"
                })
            target_para = doc.Paragraphs(paragraph_index)
            has_text = bool((target_para.Range.Text or "").rstrip("\r\x07").strip())
            rng = target_para.Range
            rng.Collapse(1)  # wdCollapseStart
        elif position == "start":
            rng = doc.Range(0, 0)
        elif position == "end":
            rng = doc.Range()
            rng.Collapse(0)  # wdCollapseEnd
        else:
            try:
                offset = int(position)
                rng = doc.Range(offset, offset)
            except (ValueError, TypeError):
                rng = doc.Range()
                rng.Collapse(0)

        # Resolve final size in points (pt params override inches params)
        final_w = None
        final_h = None
        if width_pt is not None:
            final_w = float(width_pt)
        elif width_inches is not None:
            final_w = float(width_inches) * 72.0
        if height_pt is not None:
            final_h = float(height_pt)
        elif height_inches is not None:
            final_h = float(height_inches) * 72.0

        # Wrapping style constants (wdWrapType)
        WRAP_STYLES = {
            "inline": None,       # keep as InlineShape
            "square": 0,          # wdWrapSquare
            "tight": 1,           # wdWrapTight
            "behind": 3,          # wdWrapBehind
            "infront": 4,         # wdWrapFront
            "topbottom": 2,       # wdWrapTopBottom
        }
        wrap_val = None
        if wrapping is not None:
            wrap_val = WRAP_STYLES.get(wrapping.lower())
            if wrapping.lower() != "inline" and wrap_val is None:
                return json.dumps({"error": f"Unknown wrapping: {wrapping}. Use: {list(WRAP_STYLES.keys())}"})

        # Border style constants
        BORDER_STYLES = {
            "none": 0,     # wdLineStyleNone
            "single": 1,   # wdLineStyleSingle
            "double": 7,   # wdLineStyleDouble
            "dotted": 3,   # wdLineStyleDot
            "dashed": 2,   # wdLineStyleDash
            "thick": 6,    # wdLineStyleThickThinSmallGap
        }

        # Alignment map
        ALIGN_MAP = {"left": 0, "center": 1, "right": 2}

        with undo_record(app, "MCP: Insert Image", doc):
            created_own_paragraph = False
            if paragraph_index is not None and own_paragraph and has_text:
                rng.InsertParagraphBefore()
                rng.Collapse(1)  # wdCollapseStart
                created_own_paragraph = True

            inline_shape = rng.InlineShapes.AddPicture(
                FileName=abs_path,
                LinkToFile=link_to_file,
                SaveWithDocument=not link_to_file,
            )

            # Resize if requested (preserves aspect ratio if only one dimension given)
            if final_w is not None and final_h is not None:
                inline_shape.Width = final_w
                inline_shape.Height = final_h
            elif final_w is not None:
                original_ratio = inline_shape.Height / inline_shape.Width
                inline_shape.Width = final_w
                inline_shape.Height = final_w * original_ratio
            elif final_h is not None:
                original_ratio = inline_shape.Width / inline_shape.Height
                inline_shape.Height = final_h
                inline_shape.Width = final_h * original_ratio

            result_width = inline_shape.Width
            result_height = inline_shape.Height
            result_wrapping = "inline"

            # Convert to floating Shape for non-inline wrapping
            if wrap_val is not None:
                float_shape = inline_shape.ConvertToShape()
                float_shape.WrapFormat.Type = wrap_val
                result_wrapping = wrapping.lower()
                result_width = float_shape.Width
                result_height = float_shape.Height

                # Apply border to floating shape
                if border_style is not None:
                    b_style = BORDER_STYLES.get(border_style.lower())
                    if b_style is None:
                        return json.dumps({"error": f"Unknown border_style: {border_style}. Use: {list(BORDER_STYLES.keys())}"})
                    b_width = float(border_width_pt) if border_width_pt else 1.0
                    # Parse border color
                    b_color = 0  # black
                    if border_color:
                        bc = border_color.lstrip("#")
                        rr, gg, bb = int(bc[0:2], 16), int(bc[2:4], 16), int(bc[4:6], 16)
                        b_color = bb * 65536 + gg * 256 + rr  # Word BGR
                    line = float_shape.Line
                    if b_style == 0:  # none
                        line.Visible = False
                    else:
                        line.Visible = True
                        DASH_MAP = {"single": 1, "double": 1, "dotted": 3, "dashed": 4, "thick": 1}
                        line.DashStyle = DASH_MAP.get(border_style.lower(), 1)
                        line.Weight = b_width
                        line.ForeColor.RGB = b_color
                        if border_style.lower() == "double":
                            line.Style = 3  # msoLineThinThin

                # Apply alignment for floating shape using relative positioning
                if alignment is not None:
                    al = alignment.lower()
                    if al in ALIGN_MAP:
                        # Use margin-relative positioning
                        float_shape.RelativeHorizontalPosition = 0  # wdRelativeHorizontalPositionMargin
                        float_shape.RelativeVerticalPosition = 2    # wdRelativeVerticalPositionParagraph
                        page_setup = doc.PageSetup
                        text_width = page_setup.PageWidth - page_setup.LeftMargin - page_setup.RightMargin
                        if al == "left":
                            float_shape.Left = 0
                        elif al == "right":
                            float_shape.Left = max(0, text_width - float_shape.Width)
                        else:  # center
                            float_shape.Left = max(0, (text_width - float_shape.Width) / 2)
            else:
                # Inline shape: apply border via inline shape borders
                if border_style is not None:
                    b_style = BORDER_STYLES.get(border_style.lower())
                    if b_style is None:
                        return json.dumps({"error": f"Unknown border_style: {border_style}. Use: {list(BORDER_STYLES.keys())}"})
                    b_width = float(border_width_pt) if border_width_pt else 1.0
                    b_color = 0  # black
                    if border_color:
                        bc = border_color.lstrip("#")
                        rr, gg, bb = int(bc[0:2], 16), int(bc[2:4], 16), int(bc[4:6], 16)
                        b_color = bb * 65536 + gg * 256 + rr
                    # Apply to all 4 borders of inline shape
                    for bid in [-1, -2, -3, -4]:  # top, left, bottom, right
                        try:
                            border = inline_shape.Borders(bid)
                            border.LineStyle = b_style
                            if b_style != 0:
                                border.LineWidth = b_width
                                border.Color = b_color
                        except Exception:
                            pass

                # Apply alignment for inline shape (set paragraph alignment)
                if alignment is not None:
                    al = ALIGN_MAP.get(alignment.lower())
                    if al is not None:
                        inline_shape.Range.ParagraphFormat.Alignment = al

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "image": os.path.basename(abs_path),
            "width_pt": result_width,
            "height_pt": result_height,
            "alignment": alignment or "unchanged",
            "wrapping": result_wrapping,
            "border": border_style or "none",
            "linked": link_to_file,
            "own_paragraph": created_own_paragraph,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_insert_cross_reference(
    filename: str = None,
    ref_type: str = "heading",
    ref_item: int = 1,
    ref_kind: str = "text",
    insert_position: str = "end",
    paragraph_index: int = None,
    insert_as_hyperlink: bool = True,
) -> str:
    """[Windows only] Insert a cross-reference to a heading, bookmark, figure, or table.

    Cross-references are live fields that update automatically (e.g., "see Section 2.1").

    Args:
        filename: Document name or path (None = active document).
        ref_type: Type of item to reference: "heading", "bookmark", "figure",
                  "table", "equation", "footnote", "endnote".
        ref_item: 1-indexed item number within that reference type.
        ref_kind: What to display: "text" (full text), "number" (label+number),
                  "number_no_context" (just number), "page" (page number),
                  "above_below" ("above" or "below").
        insert_position: "start", "end", or character offset. Used if paragraph_index is None.
        paragraph_index: Insert at the start of this 1-indexed paragraph.
        insert_as_hyperlink: If True, the reference is a clickable hyperlink.

    Returns:
        JSON with cross-reference result.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_insert_cross_reference is not yet implemented on macOS"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    # Map ref_type to Word constants (wdRefType)
    ref_type_map = {
        "heading": 1,        # wdRefTypeHeading
        "bookmark": 2,       # wdRefTypeBookmark
        "footnote": 3,       # wdRefTypeFootnote
        "endnote": 4,        # wdRefTypeEndnote
        "figure": 10,        # wdRefTypeFigure (SEQ Figure)
        "table": 11,         # wdRefTypeTable (SEQ Table)
        "equation": 12,      # wdRefTypeEquation
    }

    # Map ref_kind to Word constants (wdReferenceKind)
    ref_kind_map = {
        "text": 0,                 # wdContentText
        "number": 1,               # wdNumberFullContext
        "number_no_context": 2,    # wdNumberNoContext
        "number_relative": 3,      # wdNumberRelativeContext
        "page": 7,                 # wdPageNumber
        "above_below": 6,          # wdAboveBelow
    }

    ref_type_lower = ref_type.lower()
    if ref_type_lower not in ref_type_map:
        return json.dumps({
            "error": f"Invalid ref_type '{ref_type}'. Use: {', '.join(ref_type_map.keys())}"
        })

    ref_kind_lower = ref_kind.lower()
    if ref_kind_lower not in ref_kind_map:
        return json.dumps({
            "error": f"Invalid ref_kind '{ref_kind}'. Use: {', '.join(ref_kind_map.keys())}"
        })

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        # Move selection to insertion point
        if paragraph_index is not None:
            if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                return json.dumps({
                    "error": f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})"
                })
            rng = doc.Paragraphs(paragraph_index).Range
            rng.Collapse(1)  # wdCollapseStart
        elif insert_position == "start":
            rng = doc.Range(0, 0)
        elif insert_position == "end":
            rng = doc.Range()
            rng.Collapse(0)  # wdCollapseEnd
        else:
            try:
                offset = int(insert_position)
                rng = doc.Range(offset, offset)
            except (ValueError, TypeError):
                rng = doc.Range()
                rng.Collapse(0)

        rng.Select()

        with undo_record(app, "MCP: Insert Cross Reference", doc):
            app.Selection.InsertCrossReference(
                ReferenceType=ref_type_map[ref_type_lower],
                ReferenceKind=ref_kind_map[ref_kind_lower],
                ReferenceItem=ref_item,
                InsertAsHyperlink=insert_as_hyperlink,
            )

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "ref_type": ref_type,
            "ref_item": ref_item,
            "ref_kind": ref_kind,
            "as_hyperlink": insert_as_hyperlink,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_list_cross_reference_items(
    filename: str = None,
    ref_type: str = "heading",
) -> str:
    """[Windows only] List all available cross-reference targets of a given type.

    Use this to discover which headings, bookmarks, figures, tables, or custom
    caption labels can be referenced, and their 1-based index for use with
    word_live_insert_cross_reference.

    Args:
        filename: Document name or path (None = active document).
        ref_type: Type to list: "heading", "bookmark", "figure", "table", "equation",
                  "footnote", "endnote", or any caption label in app.CaptionLabels
                  (e.g., "Gambar", "Tabel", or a custom label).

    Returns:
        JSON with list of referenceable items and their indices.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_list_cross_reference_items is not yet implemented on macOS"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    valid_types = {"heading", "bookmark", "footnote", "endnote", "figure", "table", "equation"}
    ref_type_lower = ref_type.lower()

    try:
        from word_document_server.core.word_com import get_word_app, find_document

        app = get_word_app()
        doc = find_document(app, filename)

        custom_label = None
        if ref_type_lower not in valid_types:
            for cl in app.CaptionLabels:
                if cl.Name.lower() == ref_type_lower:
                    custom_label = cl.Name
                    break
            if custom_label is None:
                return json.dumps({
                    "error": f"Invalid ref_type '{ref_type}'. Use: {', '.join(sorted(valid_types))} or an existing Word caption label"
                })

        result = []

        if ref_type_lower == "heading":
            idx = 1
            for i, p in enumerate(doc.Paragraphs, 1):
                style_name = p.Style.NameLocal
                if style_name.startswith("Heading"):
                    text = p.Range.Text.strip()
                    if text:
                        result.append({
                            "index": idx,
                            "text": text,
                            "style": style_name,
                            "paragraph": i,
                        })
                        idx += 1

        elif ref_type_lower == "bookmark":
            for i in range(1, doc.Bookmarks.Count + 1):
                bm = doc.Bookmarks(i)
                text = bm.Range.Text.strip()[:100] if bm.Range else ""
                result.append({
                    "index": i,
                    "name": bm.Name,
                    "text": text,
                })

        elif ref_type_lower == "footnote":
            for i in range(1, doc.Footnotes.Count + 1):
                fn = doc.Footnotes(i)
                text = fn.Range.Text.strip()[:100]
                result.append({
                    "index": i,
                    "text": text,
                })

        elif ref_type_lower == "endnote":
            for i in range(1, doc.Endnotes.Count + 1):
                en = doc.Endnotes(i)
                text = en.Range.Text.strip()[:100]
                result.append({
                    "index": i,
                    "text": text,
                })

        else:
            # Caption-based items: built-in EN/ID aliases + any custom CaptionLabel
            if custom_label is not None:
                labels = (custom_label,)
            else:
                labels = {
                    "figure": ("Figure", "Gambar"),
                    "table": ("Table", "Tabel"),
                    "equation": ("Equation", "Persamaan"),
                }[ref_type_lower]
            labels_lower = tuple(lbl.lower() for lbl in labels)

            idx = 1
            for i, p in enumerate(doc.Paragraphs, 1):
                text = p.Range.Text.strip()
                if not text:
                    continue
                matched = text.lower().startswith(labels_lower)
                if not matched:
                    for fld in p.Range.Fields:
                        code = fld.Code.Text.strip().lower()
                        if code.startswith("seq ") and any(
                            code[4:].strip().startswith(lbl) for lbl in labels_lower
                        ):
                            matched = True
                            break
                if matched:
                    result.append({
                        "index": idx,
                        "text": text[:100],
                        "paragraph": i,
                    })
                    idx += 1

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "ref_type": ref_type,
            "items": result,
            "count": len(result),
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


# LaTeX-like command to Unicode math symbol mapping.
# Word's COM OMaths.Add + BuildUp doesn't process autocorrect entries,
# so we pre-convert commands like \int, \sum to their Unicode equivalents.
_UNICODE_MATH = {
    # Greek lowercase
    r"\alpha": "\u03B1", r"\beta": "\u03B2", r"\gamma": "\u03B3",
    r"\delta": "\u03B4", r"\epsilon": "\u03B5", r"\varepsilon": "\u03B5",
    r"\zeta": "\u03B6", r"\eta": "\u03B7", r"\theta": "\u03B8",
    r"\vartheta": "\u03D1", r"\iota": "\u03B9", r"\kappa": "\u03BA",
    r"\lambda": "\u03BB", r"\mu": "\u03BC", r"\nu": "\u03BD",
    r"\xi": "\u03BE", r"\pi": "\u03C0", r"\rho": "\u03C1",
    r"\sigma": "\u03C3", r"\varsigma": "\u03C2", r"\tau": "\u03C4",
    r"\upsilon": "\u03C5", r"\phi": "\u03C6", r"\varphi": "\u03D5",
    r"\chi": "\u03C7", r"\psi": "\u03C8", r"\omega": "\u03C9",
    # Greek uppercase
    r"\Gamma": "\u0393", r"\Delta": "\u0394", r"\Theta": "\u0398",
    r"\Lambda": "\u039B", r"\Xi": "\u039E", r"\Pi": "\u03A0",
    r"\Sigma": "\u03A3", r"\Upsilon": "\u03A5", r"\Phi": "\u03A6",
    r"\Psi": "\u03A8", r"\Omega": "\u03A9",
    # Operators / big operators
    r"\int": "\u222B", r"\iint": "\u222C", r"\iiint": "\u222D",
    r"\oint": "\u222E", r"\sum": "\u2211", r"\prod": "\u220F",
    r"\coprod": "\u2210",
    # Roots and radicals
    r"\sqrt": "\u221A", r"\cbrt": "\u221B",
    # Calculus / analysis
    r"\partial": "\u2202", r"\nabla": "\u2207",
    r"\infty": "\u221E",
    # Logic / set theory
    r"\forall": "\u2200", r"\exists": "\u2203", r"\nexists": "\u2204",
    r"\in": "\u2208", r"\notin": "\u2209",
    r"\subset": "\u2282", r"\supset": "\u2283",
    r"\subseteq": "\u2286", r"\supseteq": "\u2287",
    r"\cup": "\u222A", r"\cap": "\u2229",
    r"\emptyset": "\u2205",
    r"\neg": "\u00AC", r"\land": "\u2227", r"\lor": "\u2228",
    # Arithmetic / relations
    r"\pm": "\u00B1", r"\mp": "\u2213",
    r"\times": "\u00D7", r"\div": "\u00F7", r"\cdot": "\u22C5",
    r"\leq": "\u2264", r"\le": "\u2264",
    r"\geq": "\u2265", r"\ge": "\u2265",
    r"\neq": "\u2260", r"\ne": "\u2260",
    r"\approx": "\u2248", r"\equiv": "\u2261", r"\cong": "\u2245",
    r"\sim": "\u223C", r"\propto": "\u221D",
    r"\ll": "\u226A", r"\gg": "\u226B",
    # Arrows
    r"\rightarrow": "\u2192", r"\leftarrow": "\u2190",
    r"\leftrightarrow": "\u2194",
    r"\Rightarrow": "\u21D2", r"\Leftarrow": "\u21D0",
    r"\Leftrightarrow": "\u21D4",
    r"\uparrow": "\u2191", r"\downarrow": "\u2193",
    r"\mapsto": "\u21A6",
    # Dots
    r"\cdots": "\u22EF", r"\ldots": "\u2026", r"\vdots": "\u22EE",
    r"\ddots": "\u22F1",
    # Miscellaneous
    r"\angle": "\u2220", r"\degree": "\u00B0",
    r"\star": "\u22C6", r"\circ": "\u2218",
    r"\bullet": "\u2022", r"\diamond": "\u22C4",
    r"\triangle": "\u25B3",
    r"\hbar": "\u210F", r"\ell": "\u2113",
    r"\Re": "\u211C", r"\Im": "\u2124",
    r"\aleph": "\u2135",
    # Matrix (Word UnicodeMath uses ■ for matrix)
    r"\matrix": "\u25A0", r"\pmatrix": "\u25A0",
    # Function names (these stay as text but without backslash)
    r"\lim": "lim", r"\sin": "sin", r"\cos": "cos", r"\tan": "tan",
    r"\sec": "sec", r"\csc": "csc", r"\cot": "cot",
    r"\arcsin": "arcsin", r"\arccos": "arccos", r"\arctan": "arctan",
    r"\sinh": "sinh", r"\cosh": "cosh", r"\tanh": "tanh",
    r"\log": "log", r"\ln": "ln", r"\exp": "exp",
    r"\det": "det", r"\dim": "dim", r"\ker": "ker",
    r"\min": "min", r"\max": "max", r"\inf": "inf", r"\sup": "sup",
    r"\gcd": "gcd", r"\arg": "arg", r"\mod": "mod",
}

_UNICODE_MATH_PATTERN = re.compile(
    "(" + "|".join(re.escape(c) for c in sorted(_UNICODE_MATH.keys(), key=len, reverse=True)) + ")(?![a-zA-Z])"
)

_SUPERSCRIPT_CHARS = {
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
    "⁺": "+", "⁻": "-", "⁼": "=", "⁽": "(", "⁾": ")",
    "ⁿ": "n", "ⁱ": "i", "ᵏ": "k", "ᵐ": "m", "ᵗ": "t", "ˣ": "x", "ʸ": "y",
    "ᵃ": "a", "ᵇ": "b", "ᶜ": "c", "ᵈ": "d", "ᵉ": "e", "ᶠ": "f", "ᵍ": "g", "ʰ": "h",
    "ʲ": "j", "ˡ": "l", "ᵒ": "o", "ᵖ": "p", "ʳ": "r", "ˢ": "s", "ᵘ": "u", "ᵛ": "v", "ʷ": "w", "ᶻ": "z",
}
_SUBSCRIPT_CHARS = {
    "₀": "0", "₁": "1", "₂": "2", "₃": "3", "₄": "4", "₅": "5", "₆": "6", "₇": "7", "₈": "8", "₉": "9",
    "₊": "+", "₋": "-", "₌": "=", "₍": "(", "₎": ")",
    "ᵢ": "i", "ⱼ": "j", "ₖ": "k", "ₙ": "n", "ₘ": "m", "ₓ": "x",
    "ₐ": "a", "ₑ": "e", "ₒ": "o", "ₚ": "p", "ᵣ": "r", "ₛ": "s", "ₜ": "t", "ᵤ": "u", "ᵥ": "v",
}
_VULGAR_FRACTIONS = {
    "½": "1/2", "⅓": "1/3", "⅔": "2/3", "¼": "1/4", "¾": "3/4",
    "⅕": "1/5", "⅖": "2/5", "⅗": "3/5", "⅘": "4/5",
    "⅙": "1/6", "⅚": "5/6", "⅛": "1/8", "⅜": "3/8", "⅝": "5/8", "⅞": "7/8",
}
_UNICODE_SYMBOL_TOKENS = {
    "\u2212": "-",
    "∑": r"\sum", "∏": r"\prod", "∫": r"\int", "∬": r"\iint", "∭": r"\iiint", "∮": r"\oint",
    "√": r"\sqrt", "∛": r"\cbrt", "∞": r"\infty",
    "≤": r"\le", "≥": r"\ge", "≠": r"\ne", "≈": r"\approx", "≡": r"\equiv", "≅": r"\cong",
    "±": r"\pm", "∓": r"\mp", "×": r"\times", "÷": r"\div", "·": r"\cdot", "⋅": r"\cdot",
    "∂": r"\partial", "∇": r"\nabla",
    "→": r"\rightarrow", "←": r"\leftarrow", "↔": r"\leftrightarrow",
    "⇒": r"\Rightarrow", "⇐": r"\Leftarrow", "⇔": r"\Leftrightarrow",
}


def _normalize_unicode_math(text: str) -> str:
    """Convert Unicode superscripts, subscripts, vulgar fractions, and math symbols to UnicodeMath syntax."""
    if not text:
        return text
    out = []
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch in _SUPERSCRIPT_CHARS:
            buf = []
            while i < n and text[i] in _SUPERSCRIPT_CHARS:
                buf.append(_SUPERSCRIPT_CHARS[text[i]])
                i += 1
            s = "".join(buf)
            out.append(f"^{s}" if len(s) == 1 else f"^({s})")
        elif ch in _SUBSCRIPT_CHARS:
            buf = []
            while i < n and text[i] in _SUBSCRIPT_CHARS:
                buf.append(_SUBSCRIPT_CHARS[text[i]])
                i += 1
            s = "".join(buf)
            out.append(f"_{s}" if len(s) == 1 else f"_({s})")
        elif ch in _VULGAR_FRACTIONS:
            out.append(_VULGAR_FRACTIONS[ch])
            i += 1
        elif ch in _UNICODE_SYMBOL_TOKENS:
            tok = _UNICODE_SYMBOL_TOKENS[ch]
            out.append(tok)
            i += 1
            if tok.startswith("\\") and i < n and text[i].isascii() and text[i].isalpha():
                out.append(" ")
        else:
            out.append(ch)
            i += 1

    # Remove spaces around '/' before bracket matching so spaced fractions normalize cleanly.
    chars = list(re.sub(r"\s*/\s*", "/", "".join(out)))

    # Convert LaTeX _{...} / ^{...} to UnicodeMath _(...) / ^(...) while keeping standalone braces intact.
    brace_stack = []
    for idx, c in enumerate(chars):
        if c == "{" and idx > 0 and chars[idx - 1] in ("_", "^"):
            chars[idx] = "("
            brace_stack.append(True)
        elif c == "{":
            brace_stack.append(False)
        elif c == "}" and brace_stack:
            if brace_stack.pop():
                chars[idx] = ")"

    # Convert outermost [...] directly adjacent to '/' into (...) for Word UnicodeMath fraction grouping.
    m = len(chars)
    for idx, c in enumerate(chars):
        if c != "/":
            continue
        if idx > 0 and chars[idx - 1] == "]":
            depth = 0
            for j in range(idx - 1, -1, -1):
                if chars[j] == "]":
                    depth += 1
                elif chars[j] == "[":
                    depth -= 1
                    if depth == 0:
                        chars[j] = "("
                        chars[idx - 1] = ")"
                        break
        if idx + 1 < m and chars[idx + 1] == "[":
            depth = 0
            for j in range(idx + 1, m):
                if chars[j] == "[":
                    depth += 1
                elif chars[j] == "]":
                    depth -= 1
                    if depth == 0:
                        chars[idx + 1] = "("
                        chars[j] = ")"
                        break

    return "".join(chars)


def _prepare_equation_text(text: str, normalize_unicode: bool = True) -> str:
    """Normalize Unicode math notation (optional) and convert backslash commands to Unicode symbols."""
    prepared = _normalize_unicode_math(text) if normalize_unicode else text
    return _UNICODE_MATH_PATTERN.sub(lambda m: _UNICODE_MATH[m.group(1)], prepared)


def _find_paragraph_index(doc, rng) -> Optional[int]:
    """Return 1-based document paragraph index for a Word Range, or None."""
    try:
        p_rng = rng.Paragraphs(1).Range
        cnt = doc.Range(0, p_rng.End).Paragraphs.Count
        if isinstance(cnt, int) and cnt >= 1:
            return cnt
    except Exception:
        pass
    try:
        target_start = rng.Start
        for idx, para in enumerate(doc.Paragraphs, 1):
            if para.Range.Start <= target_start <= para.Range.End:
                return idx
    except Exception:
        pass
    return None


async def word_live_insert_equation(
    filename: Optional[str] = None,
    equation: str = "",
    paragraph_index: Optional[int] = None,
    position: str = "end",
    display_mode: Optional[bool] = None,
    find_text: Optional[str] = None,
    display_type: str = "display",
    equation_number: Optional[str] = None,
    normalize_unicode: bool = True,
    operations: Optional[List[Dict[str, Any]]] = None,
    suppress_screen_update: bool = True,
) -> str:
    """[Windows only] Insert or convert mathematical equations in an open Word document using UnicodeMath/OMML.

    Supports inserting standalone display/inline equations, converting existing inline math text
    via `find_text` (optionally scoped to `paragraph_index`), IEEE right-aligned `equation_number`
    tabs (e.g. `"(1)"`), automatic Unicode math normalization (`normalize_unicode=True`), and
    high-throughput batch `operations` executed in one undo record.

    Args:
        filename: Document name or path (None = active document).
        equation: Equation text in UnicodeMath or LaTeX-like syntax (optional if `find_text` is used).
        paragraph_index: 1-based paragraph index to insert after, or scope `find_text` replacement.
        position: "start" or "end" of document when `paragraph_index` and `find_text` are omitted.
        display_mode: Optional legacy flag (True = display/0, False = inline/1); overrides `display_type` when set.
        find_text: Existing text in the document (or target paragraph) to convert in-place to an OMath equation.
        display_type: "display" (WdOMathType=0, default) or "inline" (WdOMathType=1).
        equation_number: Optional IEEE equation label such as "(1)" placed with center + right tab stops.
        normalize_unicode: Convert Unicode superscripts, subscripts, fractions, and symbols before BuildUp (default True).
        operations: Optional list of equation dicts (`equation`, `find_text`, `paragraph_index`, `position`,
            `display_type`, `display_mode`, `equation_number`, `normalize_unicode`, `match_case`) for batch execution.
        suppress_screen_update: Temporarily disable `app.ScreenUpdating` during batch execution (default True).

    Returns:
        JSON with success status, inserted/converted equation count, and total `omath_count`.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_insert_equation is not yet implemented on macOS"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    def _resolve_omath_type(dt: Optional[str], dm: Optional[bool], default_inline: bool = False) -> tuple[int, Optional[str]]:
        if dm is not None:
            return (0 if dm else 1), None
        val = (dt or ("inline" if default_inline else "display")).lower()
        if val == "display":
            return 0, None  # wdOMathDisplay
        if val == "inline":
            return 1, None  # wdOMathInline
        return 0, f"Invalid display_type '{dt}'. Use: display, inline"

    def _add_omath(doc, target_rng, raw_eq: str, omath_type: int, norm: bool):
        eq_text = _prepare_equation_text(raw_eq, normalize_unicode=norm)
        target_rng.Text = eq_text
        added = doc.OMaths.Add(target_rng)
        if added is not None and isinstance(getattr(getattr(added, "OMaths", None), "Count", None), int) and added.OMaths.Count >= 1:
            om = added.OMaths(1)
        else:
            om = doc.OMaths(doc.OMaths.Count)
        om.Type = omath_type
        om.BuildUp()
        return om

    def _apply_one_equation(doc, op: Dict[str, Any]) -> tuple[bool, Optional[str]]:
        op_find = op.get("find_text")
        op_eq = op.get("equation") or ""
        op_pidx = op.get("paragraph_index")
        op_pos = op.get("position", "end")
        op_norm = bool(op.get("normalize_unicode", True))
        op_eq_num = op.get("equation_number")
        omath_type, err = _resolve_omath_type(op.get("display_type"), op.get("display_mode"), default_inline=bool(op_find))
        if err:
            return False, err

        if op_pidx is not None and (op_pidx < 1 or op_pidx > doc.Paragraphs.Count):
            return False, f"paragraph_index {op_pidx} out of range (1-{doc.Paragraphs.Count})"

        if op_find:
            sr = doc.Paragraphs(op_pidx).Range.Duplicate if op_pidx is not None else doc.Content.Duplicate
            sr.Find.ClearFormatting()
            found = sr.Find.Execute(
                FindText=op_find,
                MatchCase=bool(op.get("match_case", True)),
                Forward=True,
                Wrap=0,
            )
            if not found:
                return False, None  # skipped (not found)
            _add_omath(doc, sr, op_eq or op_find, omath_type, op_norm)
            return True, None

        if not op_eq or not str(op_eq).strip():
            return False, "equation text is required"

        if op_pidx is not None:
            rng = doc.Paragraphs(op_pidx).Range
            rng.Collapse(0)
            rng.InsertParagraphAfter()
            rng.Collapse(0)
        elif op_pos == "start":
            rng = doc.Paragraphs(1).Range
            rng.Collapse(1)
            rng.InsertParagraphBefore()
            rng = doc.Paragraphs(1).Range
            rng.Collapse(1)
        else:
            rng = doc.Content
            rng.Collapse(0)
            rng.InsertParagraphAfter()
            rng.Collapse(0)

        if op_eq_num:
            try:
                ps = doc.PageSetup
                text_width = float(ps.PageWidth - ps.LeftMargin - ps.RightMargin)
            except Exception:
                text_width = 468.0
            try:
                para = rng.Paragraphs(1)
                pf = para.Format
                pf.Alignment = 0
                pf.TabStops.ClearAll()
                pf.TabStops.Add(Position=text_width / 2.0, Alignment=1, Leader=0)  # center
                pf.TabStops.Add(Position=text_width, Alignment=2, Leader=0)        # right
            except Exception:
                pass
            rng.Text = "\t"
            rng.Collapse(0)
            om = _add_omath(doc, rng, op_eq, omath_type, op_norm)
            after_rng = om.Range.Duplicate
            after_rng.Collapse(0)
            after_rng.InsertAfter(f"\t{op_eq_num}")
        else:
            _add_omath(doc, rng, op_eq, omath_type, op_norm)
        return True, None

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if operations is not None:
            if not isinstance(operations, list) or not operations:
                return json.dumps({"error": "operations must be a non-empty list of dicts"})
            inserted = 0
            skipped = 0
            with undo_record(app, "MCP: Batch Insert Equations", doc):
                if suppress_screen_update:
                    app.ScreenUpdating = False
                try:
                    for idx, op in enumerate(operations):
                        ok, err = _apply_one_equation(doc, op)
                        if err:
                            return json.dumps({"error": f"operations[{idx}]: {err}"})
                        if ok:
                            inserted += 1
                        else:
                            skipped += 1
                finally:
                    if suppress_screen_update:
                        app.ScreenUpdating = True
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "operations_executed": len(operations),
                "equations_inserted": inserted,
                "skipped": skipped,
                "omath_count": doc.OMaths.Count,
            }, ensure_ascii=False)

        single_op = {
            "equation": equation,
            "paragraph_index": paragraph_index,
            "position": position,
            "display_mode": display_mode,
            "find_text": find_text,
            "display_type": display_type,
            "equation_number": equation_number,
            "normalize_unicode": normalize_unicode,
        }
        with undo_record(app, "MCP: Insert Equation", doc):
            ok, err = _apply_one_equation(doc, single_op)
            if err:
                return json.dumps({"error": err})
            if not ok:
                return json.dumps({"error": f"find_text '{find_text}' not found"})

        omath_type, _ = _resolve_omath_type(display_type, display_mode, default_inline=bool(find_text))
        return json.dumps({
            "success": True,
            "document": doc.Name,
            "equation": equation or find_text,
            "display_type": "display" if omath_type == 0 else "inline",
            "display_mode": omath_type == 0,
            "equation_number": equation_number,
            "omath_count": doc.OMaths.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_manage_equations(
    filename: Optional[str] = None,
    action: str = "list",
    equation_index: Optional[int] = None,
    equation_text: Optional[str] = None,
    display_type: Optional[str] = None,
    normalize_unicode: bool = True,
    plain_text: Optional[str] = None,
) -> str:
    """[Windows only] List, update, delete, or convert OMML equations in an open Word document.

    Operates on `doc.OMaths` using 1-based indices. Mutating actions (`update`, `delete`,
    `convert_to_text`) are wrapped in a single undoable Word record.

    Args:
        filename: Document name or path (None = active document).
        action: Operation to perform: "list", "update", "delete", or "convert_to_text".
        equation_index: 1-based OMath index (required for "update", "delete", and "convert_to_text").
        equation_text: Replacement equation text for action="update".
        display_type: Optional display mode for action="update": "display" (0) or "inline" (1).
        normalize_unicode: Normalize Unicode math symbols before BuildUp on "update" (default True).
        plain_text: Optional replacement plain text for action="convert_to_text" (defaults to existing equation text).

    Returns:
        JSON string with equation list or mutation result.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_manage_equations is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    act = (action or "list").lower()
    if act not in ("list", "update", "delete", "convert_to_text"):
        return json.dumps({"error": f"Invalid action '{action}'. Use: list, update, delete, convert_to_text"})

    if display_type is not None and display_type.lower() not in ("display", "inline"):
        return json.dumps({"error": f"Invalid display_type '{display_type}'. Use: display, inline"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)
        total = doc.OMaths.Count

        if act == "list":
            items = []
            for idx in range(1, total + 1):
                om = doc.OMaths(idx)
                txt = (getattr(om.Range, "Text", "") or "").rstrip("\r\x07")
                om_type = getattr(om, "Type", 0)
                items.append({
                    "index": idx,
                    "text": txt,
                    "display_type": "display" if om_type == 0 else "inline",
                    "paragraph_index": _find_paragraph_index(doc, om.Range),
                })
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "equations": items,
                "count": len(items),
            }, ensure_ascii=False)

        if equation_index is None or equation_index < 1 or equation_index > total:
            return json.dumps({"error": f"equation_index {equation_index} out of range (1-{total})"})

        om = doc.OMaths(equation_index)

        if act == "update":
            if equation_text is None and display_type is None:
                return json.dumps({"error": "Provide equation_text and/or display_type for action='update'"})
            with undo_record(app, f"MCP: Update Equation {equation_index}", doc):
                if equation_text is not None:
                    om.Range.Text = _prepare_equation_text(equation_text, normalize_unicode=normalize_unicode)
                if display_type is not None:
                    om.Type = 0 if display_type.lower() == "display" else 1
                om.BuildUp()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "update",
                "equation_index": equation_index,
                "display_type": "display" if getattr(om, "Type", 0) == 0 else "inline",
                "text": (getattr(om.Range, "Text", "") or "").rstrip("\r\x07"),
            }, ensure_ascii=False)

        if act == "delete":
            with undo_record(app, f"MCP: Delete Equation {equation_index}", doc):
                om.Range.Delete()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "delete",
                "deleted_index": equation_index,
                "omath_count": doc.OMaths.Count,
            }, ensure_ascii=False)

        # act == "convert_to_text"
        with undo_record(app, f"MCP: Convert Equation {equation_index} to Text", doc):
            rng = om.Range.Duplicate
            replacement = plain_text if plain_text is not None else (getattr(om.Range, "Text", "") or "").rstrip("\r\x07")
            om.Remove()
            rng.Text = replacement
        return json.dumps({
            "success": True,
            "document": doc.Name,
            "action": "convert_to_text",
            "equation_index": equation_index,
            "text": replacement,
            "omath_count": doc.OMaths.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


def _ensure_caption_label(app, label: str) -> None:
    """Register custom caption label in Word if not already present."""
    label_lower = label.lower()
    for cl in app.CaptionLabels:
        if cl.Name.lower() == label_lower:
            return
    app.CaptionLabels.Add(label)


def _set_line_spacing(para_fmt, lines: float) -> None:
    """Apply line spacing in multiples (1.0, 1.5, 2.0, or custom)."""
    if lines == 1.0:
        para_fmt.LineSpacingRule = 0  # wdLineSpaceSingle
    elif lines == 1.5:
        para_fmt.LineSpacingRule = 1  # wdLineSpace1pt5
    elif lines == 2.0:
        para_fmt.LineSpacingRule = 2  # wdLineSpaceDouble
    else:
        para_fmt.LineSpacingRule = 5  # wdLineSpaceMultiple
        para_fmt.LineSpacing = float(lines) * 12.0


async def word_live_insert_caption(
    filename: str = None,
    label: str = "Gambar",
    title: str = "",
    by_chapter: bool = True,
    chapter_number: Optional[int] = None,
    start_number: Optional[int] = None,
    target_mode: str = "index",
    target_index: int = -1,
    apply_to_all: bool = False,
    target_type: str = None,
    position: str = None,
    alignment: str = None,
    space_before: float = 0.0,
    space_after: float = 0.0,
    line_spacing: float = 1.0,
    adjacent_line_spacing: float = 1.5,
    keep_with_next: bool = None,
    font_name: str = None,
    font_size: float = None,
    bold: bool = None,
    italic: bool = None,
) -> str:
    """[Windows only] Insert a dynamic caption with STYLEREF/SEQ fields in an open Word document."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_insert_caption is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    align_map = {"left": 0, "center": 1, "right": 2, "justify": 3}
    label = (label or "Gambar").strip()
    is_table = (
        target_type.lower() == "table"
        if target_type
        else ("tabel" in label.lower() or "table" in label.lower())
    )
    eff_pos = (position or ("above" if is_table else "below")).lower()
    eff_align = (alignment or ("left" if is_table else "center")).lower()
    if eff_align not in align_map:
        return json.dumps({"error": f"Invalid alignment '{eff_align}'. Use: left, center, right, justify"})
    if eff_pos not in ("above", "below"):
        return json.dumps({"error": f"Invalid position '{eff_pos}'. Use: above, below"})
    eff_keep = (is_table if keep_with_next is None else keep_with_next)

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        def _write_caption(cap_para) -> str:
            try:
                cap_para.Style = doc.Styles(-35)  # wdStyleCaption
            except Exception:
                try:
                    cap_para.Style = doc.Styles("Caption")
                except Exception:
                    pass

            cap_rng = cap_para.Range
            cap_rng.Collapse(1)  # wdCollapseStart
            cap_rng.Text = f"{label} "
            r_switch = f" \\r {int(start_number)}" if start_number is not None else ""
            if chapter_number is not None:
                ins = doc.Range(cap_para.Range.End - 1, cap_para.Range.End - 1)
                ins.Text = f"{chapter_number}."
                ins = doc.Range(cap_para.Range.End - 1, cap_para.Range.End - 1)
                doc.Fields.Add(Range=ins, Type=-1, Text=f"SEQ {label} \\* ARABIC{r_switch}", PreserveFormatting=False)
            elif by_chapter:
                ins = doc.Range(cap_para.Range.End - 1, cap_para.Range.End - 1)
                doc.Fields.Add(Range=ins, Type=-1, Text="STYLEREF 1 \\s", PreserveFormatting=False)
                ins = doc.Range(cap_para.Range.End - 1, cap_para.Range.End - 1)
                ins.Text = "."
                ins = doc.Range(cap_para.Range.End - 1, cap_para.Range.End - 1)
                doc.Fields.Add(Range=ins, Type=-1, Text=f"SEQ {label} \\* ARABIC \\s 1", PreserveFormatting=False)
            else:
                ins = doc.Range(cap_para.Range.End - 1, cap_para.Range.End - 1)
                doc.Fields.Add(Range=ins, Type=-1, Text=f"SEQ {label} \\* ARABIC{r_switch}", PreserveFormatting=False)

            if title:
                ins = doc.Range(cap_para.Range.End - 1, cap_para.Range.End - 1)
                ins.Text = f" {title}"

            fmt = cap_para.Format
            fmt.Alignment = align_map[eff_align]
            fmt.SpaceBefore = float(space_before)
            fmt.SpaceAfter = float(space_after)
            fmt.KeepWithNext = bool(eff_keep)
            _set_line_spacing(fmt, line_spacing)

            font = cap_para.Range.Font
            if font_name is not None:
                font.Name = font_name
            if font_size is not None:
                font.Size = float(font_size)
            if bold is not None:
                font.Bold = bool(bold)
            if italic is not None:
                font.Italic = bool(italic)

            cap_para.Range.Fields.Update()

            adj = cap_para.Previous() if eff_pos == "above" else cap_para.Next()
            if adj is not None:
                _set_line_spacing(adj.Format, adjacent_line_spacing)

            return cap_para.Range.Text.strip()

        inserted = []
        skipped = 0

        with undo_record(app, "MCP: Insert Caption", doc):
            _ensure_caption_label(app, label)

            if target_mode.lower() == "cursor" and not apply_to_all:
                sel_rng = app.Selection.Range.Duplicate
                sel_rng.Collapse(1)
                sel_rng.InsertParagraphBefore()
                cap_para = sel_rng.Paragraphs(1)
                inserted.append(_write_caption(cap_para))
            else:
                coll = doc.Tables if is_table else doc.InlineShapes
                count = coll.Count
                if count == 0:
                    kind = "tables" if is_table else "inline shapes"
                    return json.dumps({"error": f"No {kind} found in document"})

                if apply_to_all:
                    indices = list(range(1, count + 1))
                else:
                    idx = count + 1 + target_index if target_index < 0 else target_index
                    if idx < 1 or idx > count:
                        return json.dumps({"error": f"target_index {target_index} out of range (1-{count})"})
                    indices = [idx]

                for idx in indices:
                    obj = coll(idx)
                    if is_table:
                        tbl_start = obj.Range.Start
                        if apply_to_all and tbl_start > 0:
                            prev_p = doc.Range(tbl_start - 1, tbl_start - 1).Paragraphs(1)
                            if _is_caption_para(prev_p, label):
                                skipped += 1
                                continue
                        if eff_pos == "above":
                            if tbl_start > 0:
                                prev_para = doc.Range(tbl_start - 1, tbl_start - 1).Paragraphs(1)
                                ins_pt = max(0, prev_para.Range.End - 1)
                                r = doc.Range(ins_pt, ins_pt)
                                r.InsertParagraphAfter()
                                cap_para = doc.Range(obj.Range.Start - 1, obj.Range.Start - 1).Paragraphs(1)
                            else:
                                obj.Rows(1).Range.Select()
                                app.Selection.SplitTable()
                                cap_para = doc.Paragraphs(1)
                        else:
                            ins_pos = obj.Range.End
                            rng = doc.Range(ins_pos, ins_pos)
                            rng.InsertParagraphAfter()
                            cap_para = rng.Paragraphs(rng.Paragraphs.Count)
                    else:
                        shape_para = obj.Range.Paragraphs(1)
                        if apply_to_all:
                            check_p = shape_para.Previous() if eff_pos == "above" else shape_para.Next()
                            if _is_caption_para(check_p, label):
                                skipped += 1
                                continue
                        rng = shape_para.Range.Duplicate
                        if eff_pos == "above":
                            rng.Collapse(1)
                            rng.InsertParagraphBefore()
                            cap_para = rng.Paragraphs(1)
                        else:
                            rng.InsertParagraphAfter()
                            cap_para = rng.Paragraphs(rng.Paragraphs.Count)

                    inserted.append(_write_caption(cap_para))

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "label": label,
            "by_chapter": by_chapter,
            "captions_inserted": len(inserted),
            "captions": inserted,
            "skipped": skipped,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_update_fields(filename: str = None) -> str:
    """[Windows only] Update all fields, story ranges, shapes, TOCs, and Tables of Figures."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_update_fields is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        stories_updated = 0
        toc_count = 0
        tof_count = 0

        with undo_record(app, "MCP: Update Fields", doc):
            doc.Fields.Update()

            for story in doc.StoryRanges:
                curr = story
                while curr is not None:
                    curr.Fields.Update()
                    stories_updated += 1
                    try:
                        if curr.ShapeRange.Count > 0:
                            for shp in curr.ShapeRange:
                                if shp.TextFrame.HasText:
                                    shp.TextFrame.TextRange.Fields.Update()
                    except Exception:
                        pass
                    curr = curr.NextStoryRange

            try:
                for shp in doc.Shapes:
                    if shp.TextFrame.HasText:
                        shp.TextFrame.TextRange.Fields.Update()
            except Exception:
                pass

            for toc in doc.TablesOfContents:
                toc.Update()
                toc_count += 1

            for tof in doc.TablesOfFigures:
                tof.Update()
                tof_count += 1

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "fields_count": doc.Fields.Count,
            "stories_updated": stories_updated,
            "toc_updated": toc_count,
            "tof_updated": tof_count,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_insert_toc(
    filename: str = None,
    toc_type: str = "toc",
    caption_label: str = None,
    upper_heading_level: int = 1,
    lower_heading_level: int = 3,
    position: str = "cursor",
    paragraph_index: int = None,
    use_hyperlinks: bool = True,
    include_page_numbers: bool = True,
    right_align_page_numbers: bool = True,
    action: str = "insert",
    toc_index: Optional[int] = None,
) -> str:
    """[Windows only] Insert, list, delete, or replace a Table of Contents, Table of Figures, or Table of Tables."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_insert_toc is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    toc_type_lower = (toc_type or "toc").lower()
    if toc_type_lower not in ("toc", "figures", "tables"):
        return json.dumps({"error": f"Invalid toc_type '{toc_type}'. Use: toc, figures, tables"})

    act = (action or "insert").lower()
    if act not in ("insert", "list", "delete", "replace"):
        return json.dumps({"error": f"Invalid action '{action}'. Use: insert, list, delete, replace"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)
        coll = doc.TablesOfContents if toc_type_lower == "toc" else doc.TablesOfFigures

        if act == "list":
            items = []
            for i in range(1, coll.Count + 1):
                entry = coll(i)
                item = {
                    "index": i,
                    "range_start": getattr(entry.Range, "Start", None),
                    "range_end": getattr(entry.Range, "End", None),
                    "text_preview": (getattr(entry.Range, "Text", "") or "").strip()[:120],
                }
                if toc_type_lower != "toc":
                    item["caption"] = getattr(entry, "Caption", None)
                items.append(item)
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "toc_type": toc_type_lower,
                "action": "list",
                "items": items,
                "count": len(items),
            }, ensure_ascii=False)

        if act == "delete":
            idx = toc_index if toc_index is not None else 1
            if idx < 1 or idx > coll.Count:
                return json.dumps({"error": f"toc_index {idx} out of range (1-{coll.Count})"})
            with undo_record(app, "MCP: Delete TOC", doc):
                coll(idx).Delete()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "toc_type": toc_type_lower,
                "action": "delete",
                "deleted_index": idx,
                "toc_count": doc.TablesOfContents.Count,
                "tof_count": doc.TablesOfFigures.Count,
            }, ensure_ascii=False)

        def _add_toc_at(rng) -> Optional[str]:
            if toc_type_lower == "toc":
                doc.TablesOfContents.Add(
                    Range=rng,
                    UseHeadingStyles=True,
                    UpperHeadingLevel=upper_heading_level,
                    LowerHeadingLevel=lower_heading_level,
                    UseHyperlinks=use_hyperlinks,
                    IncludePageNumbers=include_page_numbers,
                    RightAlignPageNumbers=right_align_page_numbers,
                )
                return None
            lbl = caption_label or ("Gambar" if toc_type_lower == "figures" else "Tabel")
            _ensure_caption_label(app, lbl)
            doc.TablesOfFigures.Add(
                Range=rng,
                Caption=lbl,
                IncludeLabel=True,
                UseHyperlinks=use_hyperlinks,
                IncludePageNumbers=include_page_numbers,
                RightAlignPageNumbers=right_align_page_numbers,
            )
            return lbl

        if act == "replace":
            idx = toc_index if toc_index is not None else 1
            if idx < 1 or idx > coll.Count:
                return json.dumps({"error": f"toc_index {idx} out of range (1-{coll.Count})"})
            if paragraph_index is not None and (paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count):
                return json.dumps({"error": f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})"})
            with undo_record(app, "MCP: Replace TOC", doc):
                target_obj = coll(idx)
                saved_pos = int(target_obj.Range.Start)
                target_obj.Delete()
                if paragraph_index is not None:
                    rng = doc.Paragraphs(paragraph_index).Range
                    rng.Collapse(1)
                else:
                    rng = doc.Range(saved_pos, saved_pos)
                label_used = _add_toc_at(rng)
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "toc_type": toc_type_lower,
                "action": "replace",
                "replaced_index": idx,
                "caption_label": label_used,
                "toc_count": doc.TablesOfContents.Count,
                "tof_count": doc.TablesOfFigures.Count,
            }, ensure_ascii=False)

        if paragraph_index is not None:
            if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                return json.dumps({
                    "error": f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})"
                })
            rng = doc.Paragraphs(paragraph_index).Range
            rng.Collapse(1)
        elif position == "start":
            rng = doc.Range(0, 0)
        elif position == "end":
            rng = doc.Range()
            rng.Collapse(0)
        else:  # "cursor"
            rng = app.Selection.Range
            rng.Collapse(1)

        with undo_record(app, "MCP: Insert TOC", doc):
            label_used = _add_toc_at(rng)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "toc_type": toc_type_lower,
            "action": "insert",
            "caption_label": label_used,
            "toc_count": doc.TablesOfContents.Count,
            "tof_count": doc.TablesOfFigures.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


def _parse_hex_color(color_rgb: str) -> int:
    """Convert '#RRGGBB' or 'RRGGBB' hex string to Word COM BGR integer."""
    c = color_rgb.strip().lstrip("#")
    if len(c) != 6:
        raise ValueError(f"Invalid color_rgb '{color_rgb}'. Expected 6-digit hex like '#000000'.")
    r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
    return r + (g << 8) + (b << 16)


async def word_live_manage_style(
    filename: Optional[str] = None,
    action: str = "list",
    style_name: Optional[str] = None,
    style_type: str = "paragraph",
    base_style: Optional[str] = None,
    next_paragraph_style: Optional[str] = None,
    font_name: Optional[str] = None,
    font_size: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    underline: Optional[bool] = None,
    color_rgb: Optional[str] = None,
    alignment: Optional[str] = None,
    line_spacing: Optional[float] = None,
    line_spacing_rule: Optional[str] = None,
    space_before: Optional[float] = None,
    space_after: Optional[float] = None,
    first_line_indent: Optional[float] = None,
    left_indent: Optional[float] = None,
    keep_with_next: Optional[bool] = None,
    keep_together: Optional[bool] = None,
    enable_numbering: Optional[bool] = None,
    number_prefix: Optional[str] = None,
    outline_level: Optional[Union[int, str]] = None,
    trailing_character: Optional[str] = None,
    number_position_cm: Optional[float] = None,
    text_position_cm: Optional[float] = None,
    tab_stops: Optional[List[Dict[str, Any]]] = None,
) -> str:
    """[Windows only] List, get, create, update, or delete Word styles in an open document."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_manage_style is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    act = (action or "list").lower()
    if act not in ("list", "get", "create", "update", "delete"):
        return json.dumps({"error": f"Invalid action '{action}'. Use: list, get, create, update, delete"})
    if act != "list" and not style_name:
        return json.dumps({"error": f"style_name is required for action='{act}'"})

    align_map = {"left": 0, "center": 1, "right": 2, "justify": 3}
    align_rev = {v: k for k, v in align_map.items()}
    stype_map = {"paragraph": 1, "character": 2}
    stype_lower = (style_type or "paragraph").lower()
    if stype_lower not in stype_map:
        return json.dumps({"error": f"Invalid style_type '{style_type}'. Use: paragraph, character"})
    if alignment is not None and alignment.lower() not in align_map:
        return json.dumps({"error": f"Invalid alignment '{alignment}'. Use: left, center, right, justify"})

    rule_lower = line_spacing_rule.lower() if line_spacing_rule else None
    if rule_lower is not None and rule_lower not in ("multiple", "exact", "at_least"):
        return json.dumps({"error": f"Invalid line_spacing_rule '{line_spacing_rule}'. Use: multiple, exact, at_least"})

    outline_val = None
    if outline_level is not None:
        if isinstance(outline_level, str):
            ol_s = outline_level.strip().lower()
            if ol_s in ("body_text", "body"):
                outline_val = 10  # wdOutlineLevelBodyText
            else:
                try:
                    outline_val = int(ol_s)
                except ValueError:
                    return json.dumps({"error": f"Invalid outline_level '{outline_level}'. Use 1-9 or 'body_text'"})
        else:
            outline_val = int(outline_level)
        if not (1 <= outline_val <= 10):
            return json.dumps({"error": f"outline_level must be 1-9 or 'body_text' (10), got {outline_level}"})

    trailing_map = {"tab": 0, "space": 1, "none": 2}
    trailing_val = None
    if trailing_character is not None:
        trailing_val = trailing_map.get(trailing_character.lower())
        if trailing_val is None:
            return json.dumps({"error": f"Invalid trailing_character '{trailing_character}'. Use: tab, space, none"})

    color_int = None
    if color_rgb is not None:
        try:
            color_int = _parse_hex_color(color_rgb)
        except ValueError as e:
            return json.dumps({"error": str(e)})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        def _serialize_style(s) -> dict:
            f = s.Font
            info = {
                "name": s.NameLocal,
                "builtin": bool(getattr(s, "BuiltIn", False)),
                "type": "character" if getattr(s, "Type", 1) == 2 else "paragraph",
                "font": {
                    "name": f.Name,
                    "size": f.Size,
                    "bold": bool(f.Bold),
                    "italic": bool(f.Italic),
                    "underline": bool(f.Underline),
                    "color": f.Color,
                },
            }
            if getattr(s, "Type", 1) == 1:
                pf = s.ParagraphFormat
                p_info = {
                    "alignment": align_rev.get(pf.Alignment, pf.Alignment),
                    "line_spacing_rule": pf.LineSpacingRule,
                    "line_spacing": pf.LineSpacing,
                    "space_before": pf.SpaceBefore,
                    "space_after": pf.SpaceAfter,
                    "first_line_indent": pf.FirstLineIndent,
                    "left_indent": pf.LeftIndent,
                    "keep_with_next": bool(pf.KeepWithNext),
                    "keep_together": bool(pf.KeepTogether),
                }
                ol = getattr(pf, "OutlineLevel", None)
                if isinstance(ol, int) and 1 <= ol <= 10:
                    p_info["outline_level"] = "body_text" if ol == 10 else ol
                info["paragraph"] = p_info
            return info

        if act == "list":
            styles = []
            for s in doc.Styles:
                try:
                    styles.append({
                        "name": s.NameLocal,
                        "builtin": bool(getattr(s, "BuiltIn", False)),
                        "type": "character" if getattr(s, "Type", 1) == 2 else "paragraph",
                        "in_use": bool(getattr(s, "InUse", False)),
                    })
                except Exception:
                    continue
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "styles": styles,
                "count": len(styles),
            }, ensure_ascii=False)

        if act == "get":
            try:
                style = doc.Styles(style_name)
            except Exception:
                return json.dumps({"error": f"Style '{style_name}' not found"})
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "style": _serialize_style(style),
            }, ensure_ascii=False)

        def _apply_style_props(style) -> List[str]:
            warnings: List[str] = []
            if base_style is not None:
                style.BaseStyle = base_style
            if next_paragraph_style is not None and getattr(style, "Type", 1) == 1:
                style.NextParagraphStyle = next_paragraph_style

            f = style.Font
            if font_name is not None:
                f.Name = font_name
            if font_size is not None:
                f.Size = float(font_size)
            if bold is not None:
                f.Bold = bool(bold)
            if italic is not None:
                f.Italic = bool(italic)
            if underline is not None:
                f.Underline = 1 if underline else 0
            if color_int is not None:
                f.Color = color_int

            if getattr(style, "Type", 1) == 1:
                pf = style.ParagraphFormat
                if alignment is not None:
                    pf.Alignment = align_map[alignment.lower()]
                if line_spacing is not None:
                    if rule_lower == "exact":
                        pf.LineSpacingRule = 4  # wdLineSpaceExactly
                        pf.LineSpacing = float(line_spacing)
                    elif rule_lower == "at_least":
                        pf.LineSpacingRule = 3  # wdLineSpaceAtLeast
                        pf.LineSpacing = float(line_spacing)
                    else:
                        _set_line_spacing(pf, float(line_spacing))
                if space_before is not None:
                    pf.SpaceBefore = float(space_before)
                if space_after is not None:
                    pf.SpaceAfter = float(space_after)
                if first_line_indent is not None:
                    pf.FirstLineIndent = float(first_line_indent)
                if left_indent is not None:
                    pf.LeftIndent = float(left_indent)
                if keep_with_next is not None:
                    pf.KeepWithNext = bool(keep_with_next)
                if keep_together is not None:
                    pf.KeepTogether = bool(keep_together)
                if outline_val is not None:
                    pf.OutlineLevel = outline_val
                if tab_stops:
                    tab_align_map = {"left": 0, "center": 1, "right": 2, "decimal": 3, "bar": 4}
                    tab_leader_map = {"none": 0, "dots": 1, "dashes": 2, "lines": 3}
                    for ts in tab_stops:
                        pos_pt = float(ts["position_pt"]) if "position_pt" in ts else float(ts["position_cm"]) * _PT_PER_CM
                        t_align = tab_align_map.get(str(ts.get("alignment", "left")).lower(), 0)
                        t_leader = tab_leader_map.get(str(ts.get("leader", "none")).lower(), 0)
                        pf.TabStops.Add(Position=pos_pt, Alignment=t_align, Leader=t_leader)

                has_lv_layout = any(x is not None for x in (trailing_val, number_position_cm, text_position_cm))
                if enable_numbering is False:
                    style.LinkToListTemplate(ListTemplate=None)
                    if has_lv_layout:
                        warnings.append(
                            "List layout parameters (trailing_character, number_position_cm, text_position_cm) "
                            "were ignored because numbering was disabled (enable_numbering=False)."
                        )
                elif enable_numbering is True or number_prefix is not None or has_lv_layout:
                    try:
                        raw_lvl = getattr(style, "ListLevelNumber", None)
                    except Exception:
                        raw_lvl = None
                    if isinstance(raw_lvl, int) and 1 <= raw_lvl <= 9:
                        level = raw_lvl
                    else:
                        m = re.search(r"(\d+)\s*$", style.NameLocal)
                        level = max(1, min(9, int(m.group(1)))) if m else 1

                    lt = None
                    lv = None
                    if enable_numbering is True or number_prefix is not None:
                        if level > 1:
                            try:
                                lt = doc.Styles(-2).ListTemplate  # reuse Heading 1 ListTemplate if linked
                            except Exception:
                                lt = None
                        if lt is None:
                            lt = doc.ListTemplates.Add(OutlineNumbered=True)
                        lv = lt.ListLevels(level)
                        num_tokens = ".".join(f"%{i}" for i in range(1, level + 1))
                        lv.NumberFormat = f"{number_prefix or ''}{num_tokens}"
                        lv.NumberStyle = 0  # wdListNumberStyleArabic
                        lv.StartAt = 1
                    else:
                        try:
                            lt = getattr(style, "ListTemplate", None)
                        except Exception:
                            lt = None
                        if lt is not None:
                            lv = lt.ListLevels(level)
                        else:
                            ignored = [
                                name for name, val in (
                                    ("trailing_character", trailing_character),
                                    ("number_position_cm", number_position_cm),
                                    ("text_position_cm", text_position_cm),
                                )
                                if val is not None
                            ]
                            warnings.append(
                                f"Style '{style.NameLocal}' has no active ListTemplate; "
                                f"ignored {', '.join(ignored)}. Pass enable_numbering=True to enable list numbering."
                            )

                    if lv is not None:
                        raw_tc = getattr(lv, "TrailingCharacter", None)
                        raw_np = getattr(lv, "NumberPosition", None)
                        raw_tp = getattr(lv, "TextPosition", None)
                        cur_trailing = raw_tc if isinstance(raw_tc, int) and not isinstance(raw_tc, bool) else 0
                        cur_num_pt = float(raw_np) if isinstance(raw_np, (int, float)) and not isinstance(raw_np, bool) else 0.0
                        cur_text_pt = float(raw_tp) if isinstance(raw_tp, (int, float)) and not isinstance(raw_tp, bool) else 0.0

                        eff_trailing = trailing_val if trailing_val is not None else cur_trailing
                        eff_num_pt = float(number_position_cm) * _PT_PER_CM if number_position_cm is not None else cur_num_pt
                        eff_text_pt = float(text_position_cm) * _PT_PER_CM if text_position_cm is not None else cur_text_pt
                        eff_tab_pt = 0.0 if eff_trailing in (1, 2) else eff_text_pt

                        if trailing_val is not None:
                            lv.TrailingCharacter = trailing_val
                        if number_position_cm is not None:
                            lv.NumberPosition = eff_num_pt
                        if text_position_cm is not None:
                            lv.TextPosition = eff_text_pt
                        if text_position_cm is not None or trailing_val is not None:
                            lv.TabPosition = eff_tab_pt

                        # Word COM only propagates ListLevel geometry (indents & list tab stop) to a linked
                        # style and its paragraphs once LinkedStyle/LinkToListTemplate are committed, and
                        # ParagraphFormat indents must stay synced so style & JSON readback match.
                        saved_outline = getattr(pf, "OutlineLevel", None)
                        saved_pbb = getattr(pf, "PageBreakBefore", None)
                        lv.LinkedStyle = style.NameLocal
                        style.LinkToListTemplate(ListTemplate=lt, ListLevelNumber=level)
                        if isinstance(saved_outline, int) and not isinstance(saved_outline, bool) and 1 <= saved_outline <= 10:
                            pf.OutlineLevel = saved_outline
                        if isinstance(saved_pbb, (bool, int)):
                            pf.PageBreakBefore = saved_pbb
                        if left_indent is not None:
                            pf.LeftIndent = float(left_indent)
                        elif number_position_cm is not None or text_position_cm is not None:
                            pf.LeftIndent = eff_text_pt
                        if first_line_indent is not None:
                            pf.FirstLineIndent = float(first_line_indent)
                        elif number_position_cm is not None or text_position_cm is not None:
                            pf.FirstLineIndent = eff_num_pt - eff_text_pt
            return warnings

        if act == "create":
            exists = False
            try:
                _ = doc.Styles(style_name)
                exists = True
            except Exception:
                pass
            if exists:
                return json.dumps({"error": f"Style '{style_name}' already exists. Use action='update'."})
            with undo_record(app, f"MCP: Create Style {style_name}", doc):
                style = doc.Styles.Add(Name=style_name, Type=stype_map[stype_lower])
                warnings = _apply_style_props(style)
            res = {
                "success": True,
                "document": doc.Name,
                "action": "create",
                "style": _serialize_style(style),
            }
            if warnings:
                res["warnings"] = warnings
            return json.dumps(res, ensure_ascii=False)

        if act == "update":
            try:
                style = doc.Styles(style_name)
            except Exception:
                return json.dumps({"error": f"Style '{style_name}' not found"})
            with undo_record(app, f"MCP: Update Style {style_name}", doc):
                warnings = _apply_style_props(style)
            res = {
                "success": True,
                "document": doc.Name,
                "action": "update",
                "style": _serialize_style(style),
            }
            if warnings:
                res["warnings"] = warnings
            return json.dumps(res, ensure_ascii=False)

        # act == "delete"
        try:
            style = doc.Styles(style_name)
        except Exception:
            return json.dumps({"error": f"Style '{style_name}' not found"})
        if getattr(style, "BuiltIn", False):
            return json.dumps({
                "error": f"Built-in Word style '{style_name}' cannot be deleted."
            })
        try:
            with undo_record(app, f"MCP: Delete Style {style_name}", doc):
                style.Delete()
        except Exception as e:
            return json.dumps({
                "error": f"Cannot delete style '{style_name}' (built-in Word styles cannot be deleted): {describe_error(e)}"
            })
        return json.dumps({
            "success": True,
            "document": doc.Name,
            "action": "delete",
            "deleted_style": style_name,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


def _resolve_target_range(app, doc, paragraph_index: Optional[int] = None, target_text: Optional[str] = None, collapse_end: bool = True):
    """Resolve an insertion/anchor Range from target_text, paragraph_index, or active Selection."""
    if target_text:
        if paragraph_index is not None:
            if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                raise ValueError(f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})")
            rng = doc.Paragraphs(paragraph_index).Range.Duplicate
        else:
            rng = doc.Content.Duplicate
        rng.Find.ClearFormatting()
        if not rng.Find.Execute(FindText=target_text, Forward=True, Wrap=0):
            raise ValueError(f"target_text '{target_text}' not found")
        if collapse_end:
            rng.Collapse(0)
        return rng
    if paragraph_index is not None:
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            raise ValueError(f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})")
        rng = doc.Paragraphs(paragraph_index).Range.Duplicate
        end_pos = max(rng.Start, rng.End - 1)
        rng.SetRange(end_pos, end_pos)
        return rng
    rng = app.Selection.Range.Duplicate
    if collapse_end:
        rng.Collapse(0)
    return rng


def _is_caption_para(para, label: Optional[str] = None) -> bool:
    """Check if a paragraph looks like a caption (style, SEQ field, or label prefix)."""
    if para is None:
        return False
    try:
        if para.Style.NameLocal.lower() in ("caption", "keterangan"):
            return True
    except Exception:
        pass
    try:
        txt = para.Range.Text.strip().lower()
        prefixes = (label.lower(),) if label else ("gambar", "figure", "tabel", "table")
        if txt.startswith(prefixes):
            return True
        seq_needle = f"seq {label}".lower() if label else "seq "
        for fld in para.Range.Fields:
            if seq_needle in fld.Code.Text.lower():
                return True
    except Exception:
        pass
    return False


async def word_live_manage_images(
    filename: Optional[str] = None,
    action: str = "list",
    image_index: int = 1,
    width_cm: Optional[float] = None,
    height_cm: Optional[float] = None,
    lock_aspect_ratio: bool = True,
    crop_left_cm: Optional[float] = None,
    crop_right_cm: Optional[float] = None,
    crop_top_cm: Optional[float] = None,
    crop_bottom_cm: Optional[float] = None,
    crop_percent: Optional[Dict[str, float]] = None,
    trim_whitespace: bool = False,
    whitespace_tolerance: int = 10,
    wrap_type: Optional[str] = None,
    alignment: Optional[str] = None,
    left_cm: Optional[float] = None,
    top_cm: Optional[float] = None,
    relative_to: Optional[str] = None,
    z_order: Optional[str] = None,
    image_path: Optional[str] = None,
    keep_size: bool = True,
    reset_size: bool = False,
    title: Optional[str] = None,
    alt_text: Optional[str] = None,
    angle_deg: Optional[float] = None,
    rotation_mode: str = "relative",
    flip: Optional[str] = None,
    keep_inline: bool = True,
    brightness: Optional[float] = None,
    contrast: Optional[float] = None,
    color_mode: Optional[str] = None,
    transparent_color: Optional[str] = None,
    border_color: Optional[str] = None,
    border_width_pt: Optional[float] = None,
    border_dash: Optional[str] = None,
    shadow: Optional[bool] = None,
    shadow_blur_pt: Optional[float] = None,
    shadow_transparency: Optional[float] = None,
    glow_radius_pt: Optional[float] = None,
    glow_color: Optional[str] = None,
    soft_edge_pt: Optional[float] = None,
    output_path: Optional[str] = None,
    apply_crop: bool = False,
    max_dpi: int = 150,
    jpeg_quality: int = 85,
    force_jpeg: bool = False,
    bake_crop: bool = True,
    skip_if_smaller: bool = True,
    operations: Optional[List[Dict[str, Any]]] = None,
    apply_to_all: bool = False,
    suppress_screen_update: bool = True,
) -> str:
    """[Windows only] Full lifecycle management for inline and floating images in an open Word document.

    Operates on both inline pictures (``doc.InlineShapes`` of picture/linked-picture type) and
    floating picture shapes (``doc.Shapes`` of picture/linked-picture type) using a unified
    1-based index (all inline images first, then floating images). All mutating operations run
    inside a single Word ``undo_record`` (including batch ``operations`` and ``apply_to_all``).

    Supported actions:
        - ``"list"``: Return per-image metadata (dimensions, original size, crop, rotation,
          wrap type, title/alt text, approximate DPI, ``exceeds_content_width``).
        - ``"resize"``: Resize by ``width_cm`` and/or ``height_cm`` with optional aspect lock.
        - ``"delete"``: Delete the target image.
        - ``"crop"``: Non-destructive cropping via ``PictureFormat.Crop*`` (points relative to the
          uncropped original size) from ``crop_*_cm``, ``crop_percent`` (0-90 per side), or
          Pillow-based ``trim_whitespace=True``.
        - ``"set_layout"``: Configure ``wrap_type``, ``alignment``, floating ``left_cm``/``top_cm``,
          ``relative_to``, and ``z_order`` with automatic inline <-> floating conversion.
        - ``"replace"``: Replace image source from ``image_path`` while preserving dimensions,
          layout, and ``Title``/``AlternativeText``.
        - ``"reset"``: Reset crop to 0, brightness/contrast to 0.5, color type to automatic, and
          optionally reset scale to 100% (``reset_size=True``).
        - ``"set_alt_text"``: Set ``Title`` and/or ``AlternativeText``.
        - ``"rotate"`` / ``"flip"``: Rotate clockwise by ``angle_deg`` (``rotation_mode="relative"``
          or ``"absolute"``) or flip ``"horizontal"`` / ``"vertical"``. Floating shapes use Word COM;
          inline images with ``keep_inline=True`` transform the exact image selected via ``r:embed``
          in Pillow so layout stays inline (or convert via ``ConvertToShape`` when ``keep_inline=False``).
        - ``"adjust"``: Adjust ``brightness`` (0.0-1.0), ``contrast`` (0.0-1.0), ``color_mode``
          (``"automatic"``, ``"grayscale"``, ``"black_and_white"``, ``"washout"``), and
          ``transparent_color`` (``"#RRGGBB"`` or ``"none"``).
        - ``"style"``: Configure border (``border_color``, ``border_width_pt``, ``border_dash``),
          ``shadow`` (with optional ``shadow_blur_pt``, ``shadow_transparency``), glow
          (``glow_radius_pt``, ``glow_color``), and ``soft_edge_pt``. Unsupported COM effects on a
          given object/version emit ``warnings`` without aborting other effects.
        - ``"extract"``: Export the exact target image selected via ``r:embed`` to ``output_path``,
          optionally baking active Word crop (``apply_crop=True``).
        - ``"compress"``: Downscale (never upscale) image pixels to ``max_dpi`` at the displayed
          document size, optionally baking crop (``bake_crop=True``), preserving PNG alpha unless
          ``force_jpeg=True``, and skipping replacement when output is not smaller
          (``skip_if_smaller=True``).

    Batch modes:
        - ``operations``: List of dicts, each specifying ``action`` plus target ``image_index``
          and action parameters, executed in one ``undo_record`` with optional screen-update suppression.
        - ``apply_to_all=True``: Apply the top-level ``action`` and parameters to every image in the
          document (descending order for ``delete`` and inline <-> floating conversions).

    Returns:
        JSON payload with metadata or mutation results (including ``new_image_index`` when layout
        conversion/replacement changes unified indices, and per-item results in batch mode).
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_manage_images is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    valid_actions = (
        "list", "resize", "delete", "crop", "set_layout", "replace", "reset", "set_alt_text",
        "rotate", "flip", "adjust", "style", "extract", "compress",
    )
    wrap_to_wd = {
        "inline": -1, "square": 0, "tight": 1, "through": 2,
        "in_front": 3, "top_bottom": 4, "behind": 5,
    }
    wd_to_wrap = {0: "square", 1: "tight", 2: "through", 3: "in_front", 4: "top_bottom", 5: "behind"}
    rel_to_wd = {"margin": 0, "page": 1, "column": 2, "paragraph": 2}
    z_to_cmd = {"bring_to_front": 0, "send_to_back": 1, "bring_forward": 2, "send_backward": 3}
    align_to_wd = {"left": 0, "center": 1, "right": 2}
    color_mode_to_wd = {"automatic": 1, "grayscale": 2, "black_and_white": 3, "washout": 4}
    wd_to_color_mode = {v: k for k, v in color_mode_to_wd.items()}
    dash_to_wd = {"solid": 1, "dot": 2, "dash": 4, "dash_dot": 5, "long_dash": 7}
    fmt_to_ext = {"PNG": ".png", "JPEG": ".jpg", "GIF": ".gif", "BMP": ".bmp", "TIFF": ".tiff", "WEBP": ".webp"}
    ctype_to_ext = {
        "image/png": ".png", "image/jpeg": ".jpg", "image/jpg": ".jpg",
        "image/gif": ".gif", "image/bmp": ".bmp", "image/tiff": ".tiff", "image/webp": ".webp",
    }

    def _safe_float(val, default: float = 0.0) -> float:
        return float(val) if isinstance(val, (int, float)) and not isinstance(val, bool) else default

    def _safe_str(val) -> str:
        return val if isinstance(val, str) else ""

    def _collect_images(doc_obj):
        items = []
        for ishp in doc_obj.InlineShapes:
            if getattr(ishp, "Type", 3) in (3, 4):  # wdInlineShapePicture / LinkedPicture
                items.append(("inline", ishp))
        for shp in doc_obj.Shapes:
            if getattr(shp, "Type", None) in (11, 13):  # msoLinkedPicture / msoPicture
                items.append(("floating", shp))
        return items

    def _ordinal_in_kind(images_list, image_idx_1based: int, kind: str) -> int:
        return sum(1 for k, _ in images_list[:image_idx_1based] if k == kind)

    def _find_index(doc_obj, target_obj, fallback_idx: int, kind: Optional[str] = None) -> int:
        cur_images = _collect_images(doc_obj)
        # Pass 1: exact Python identity
        for i, (ck, candidate) in enumerate(cur_images, 1):
            if (kind is None or ck == kind) and candidate is target_obj:
                return i

        # Pass 2: COM-proxy-safe matching (pywin32 wraps each enumerated item in a fresh CDispatch)
        if kind == "inline":
            try:
                t_rng = target_obj.Range
                t_start = getattr(t_rng, "Start", None)
                t_end = getattr(t_rng, "End", None)
            except Exception:
                t_start = t_end = None
            if (
                isinstance(t_start, int) and not isinstance(t_start, bool)
                and isinstance(t_end, int) and not isinstance(t_end, bool)
            ):
                for i, (ck, candidate) in enumerate(cur_images, 1):
                    if ck != "inline":
                        continue
                    try:
                        c_rng = candidate.Range
                        if getattr(c_rng, "Start", None) == t_start and getattr(c_rng, "End", None) == t_end:
                            return i
                    except Exception:
                        continue
        elif kind == "floating":
            t_id = getattr(target_obj, "ID", None)
            if isinstance(t_id, int) and not isinstance(t_id, bool):
                for i, (ck, candidate) in enumerate(cur_images, 1):
                    if ck == "floating" and getattr(candidate, "ID", None) == t_id:
                        return i
            target_name = _safe_str(getattr(target_obj, "Name", None))
            if target_name:
                for i, (ck, candidate) in enumerate(cur_images, 1):
                    if ck == "floating" and _safe_str(getattr(candidate, "Name", None)) == target_name:
                        return i
            try:
                t_anc = getattr(getattr(target_obj, "Anchor", None), "Start", None)
                t_left = getattr(target_obj, "Left", None)
                t_top = getattr(target_obj, "Top", None)
            except Exception:
                t_anc = t_left = t_top = None
            if (
                isinstance(t_anc, int) and not isinstance(t_anc, bool)
                and isinstance(t_left, (int, float)) and not isinstance(t_left, bool)
                and isinstance(t_top, (int, float)) and not isinstance(t_top, bool)
            ):
                for i, (ck, candidate) in enumerate(cur_images, 1):
                    if ck != "floating":
                        continue
                    try:
                        c_anc = getattr(getattr(candidate, "Anchor", None), "Start", None)
                        c_left = getattr(candidate, "Left", None)
                        c_top = getattr(candidate, "Top", None)
                        if (
                            c_anc == t_anc
                            and isinstance(c_left, (int, float)) and round(c_left, 1) == round(t_left, 1)
                            and isinstance(c_top, (int, float)) and round(c_top, 1) == round(t_top, 1)
                        ):
                            return i
                    except Exception:
                        continue
        else:
            target_name = _safe_str(getattr(target_obj, "Name", None))
            if target_name:
                for i, (_, candidate) in enumerate(cur_images, 1):
                    if _safe_str(getattr(candidate, "Name", None)) == target_name:
                        return i

        return min(max(1, fallback_idx), max(1, len(cur_images)))

    def _get_crops_pt(obj) -> Dict[str, float]:
        pf = getattr(obj, "PictureFormat", None)
        if pf is None:
            return {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0}
        return {
            "left": round(_safe_float(getattr(pf, "CropLeft", 0.0)), 2),
            "right": round(_safe_float(getattr(pf, "CropRight", 0.0)), 2),
            "top": round(_safe_float(getattr(pf, "CropTop", 0.0)), 2),
            "bottom": round(_safe_float(getattr(pf, "CropBottom", 0.0)), 2),
        }

    def _get_original_size_pt(obj, kind: str) -> tuple[float, float]:
        w_pt = _safe_float(getattr(obj, "Width", 0.0))
        h_pt = _safe_float(getattr(obj, "Height", 0.0))
        crops = _get_crops_pt(obj)
        base_w, base_h = w_pt, h_pt
        if kind == "inline":
            sw = _safe_float(getattr(obj, "ScaleWidth", 0.0))
            sh = _safe_float(getattr(obj, "ScaleHeight", 0.0))
            if sw > 0:
                base_w = w_pt / (sw / 100.0)
            if sh > 0:
                base_h = h_pt / (sh / 100.0)
        return (base_w + crops["left"] + crops["right"], base_h + crops["top"] + crops["bottom"])

    def _get_content_width_pt(doc_obj, obj, kind: str) -> Optional[float]:
        try:
            rng = obj.Range if kind == "inline" else obj.Anchor
            sec = rng.Sections(1)
            ps = sec.PageSetup
        except Exception:
            try:
                ps = doc_obj.Sections(1).PageSetup
            except Exception:
                return None
        pw = _safe_float(getattr(ps, "PageWidth", 0.0))
        ml = _safe_float(getattr(ps, "LeftMargin", 0.0))
        mr = _safe_float(getattr(ps, "RightMargin", 0.0))
        cw = pw - ml - mr
        return cw if cw > 0 else None

    def _extract_image_entry(doc_obj, images_list, obj, kind: str, img_idx_1based: int) -> Optional[Dict[str, Any]]:
        try:
            from word_document_server.core.word_xml import (
                extract_target_image, get_doc_word_open_xml,
            )

            ord_kind = max(1, _ordinal_in_kind(images_list, img_idx_1based, kind))
            shape_name = _safe_str(getattr(obj, "Name", None))
            is_inl = (kind == "inline")
            rng = obj.Range if is_inl else obj.Anchor
            rng_xml = getattr(rng, "WordOpenXML", None)
            if isinstance(rng_xml, str) and "<" in rng_xml:
                hit = extract_target_image(
                    rng_xml, is_inline=is_inl, ordinal_in_kind=ord_kind, shape_name=shape_name,
                )
                if hit is not None:
                    return hit
            doc_xml = get_doc_word_open_xml(doc_obj)
            if doc_xml:
                return extract_target_image(
                    doc_xml, is_inline=is_inl, ordinal_in_kind=ord_kind, shape_name=shape_name,
                )
        except Exception:
            return None
        return None

    def _get_wrap_name(obj, kind: str) -> str:
        if kind == "inline":
            return "inline"
        try:
            wt = getattr(obj.WrapFormat, "Type", None)
            return wd_to_wrap.get(wt, "floating")
        except Exception:
            return "floating"

    def _replace_image_object(
        doc_obj,
        kind: str,
        obj,
        abs_path: str,
        *,
        target_w_pt: Optional[float] = None,
        target_h_pt: Optional[float] = None,
        lock_ar: bool = True,
        reset_crop: bool = False,
    ):
        old_title = _safe_str(getattr(obj, "Title", None))
        old_alt = _safe_str(getattr(obj, "AlternativeText", None))
        old_wrap = getattr(obj.WrapFormat, "Type", None) if kind == "floating" else None
        old_left = _safe_float(getattr(obj, "Left", 0.0)) if kind == "floating" else 0.0
        old_top = _safe_float(getattr(obj, "Top", 0.0)) if kind == "floating" else 0.0
        old_align = None
        if kind == "inline":
            try:
                al = getattr(obj.Range.ParagraphFormat, "Alignment", None)
                if isinstance(al, int) and not isinstance(al, bool):
                    old_align = al
            except Exception:
                pass

        if kind == "inline":
            ins_rng = obj.Range.Duplicate
            obj.Delete()
            new_obj = ins_rng.InlineShapes.AddPicture(
                FileName=abs_path, LinkToFile=False, SaveWithDocument=True,
            )
            new_obj.LockAspectRatio = -1 if lock_ar else 0
            if target_w_pt is not None and target_w_pt > 0:
                new_obj.Width = target_w_pt
            if target_h_pt is not None and target_h_pt > 0 and (not lock_ar or target_w_pt is None):
                new_obj.Height = target_h_pt
            if old_align is not None:
                try:
                    new_obj.Range.ParagraphFormat.Alignment = old_align
                except Exception:
                    pass
        else:
            anchor_rng = obj.Anchor.Duplicate
            obj.Delete()
            tw = target_w_pt if (target_w_pt is not None and target_w_pt > 0) else -1
            th = target_h_pt if (target_h_pt is not None and target_h_pt > 0) else -1
            new_obj = doc_obj.Shapes.AddPicture(
                FileName=abs_path, LinkToFile=False, SaveWithDocument=True,
                Left=old_left, Top=old_top, Width=tw, Height=th, Anchor=anchor_rng,
            )
            if isinstance(old_wrap, int):
                new_obj.WrapFormat.Type = old_wrap
            new_obj.LockAspectRatio = -1 if lock_ar else 0

        if reset_crop:
            try:
                pf = new_obj.PictureFormat
                pf.CropLeft = 0.0
                pf.CropRight = 0.0
                pf.CropTop = 0.0
                pf.CropBottom = 0.0
            except Exception:
                pass
        if old_title:
            new_obj.Title = old_title
        if old_alt:
            new_obj.AlternativeText = old_alt
        return new_obj

    def _compute_crop_bbox_px(px_w: int, px_h: int, crops_pt: Dict[str, float], orig_w_pt: float, orig_h_pt: float):
        if orig_w_pt <= 0 or orig_h_pt <= 0:
            return None
        l_px = max(0, min(px_w - 1, round((crops_pt["left"] / orig_w_pt) * px_w)))
        t_px = max(0, min(px_h - 1, round((crops_pt["top"] / orig_h_pt) * px_h)))
        r_px = max(l_px + 1, min(px_w, px_w - round((crops_pt["right"] / orig_w_pt) * px_w)))
        b_px = max(t_px + 1, min(px_h, px_h - round((crops_pt["bottom"] / orig_h_pt) * px_h)))
        return (l_px, t_px, r_px, b_px)

    def _run_single(doc_obj, p: Dict[str, Any]) -> Dict[str, Any]:
        s_act = str(p.get("action") or "list").lower()
        if s_act not in valid_actions:
            return {"error": f"Invalid action '{p.get('action')}'. Use: {', '.join(valid_actions)}"}

        images = _collect_images(doc_obj)
        s_idx = int(p.get("image_index", 1))
        s_width_cm = p.get("width_cm")
        s_height_cm = p.get("height_cm")
        s_lock_ar = bool(p.get("lock_aspect_ratio", True))

        if s_act == "list":
            items = []
            for idx, (kind, obj) in enumerate(images, 1):
                para = None
                try:
                    para = obj.Range.Paragraphs(1) if kind == "inline" else obj.Anchor.Paragraphs(1)
                except Exception:
                    pass
                surrounding = para.Range.Text.strip()[:120] if para is not None else ""
                has_caption = False
                if para is not None:
                    try:
                        has_caption = _is_caption_para(para.Previous()) or _is_caption_para(para.Next())
                    except Exception:
                        pass
                w_pt = _safe_float(getattr(obj, "Width", 0.0))
                h_pt = _safe_float(getattr(obj, "Height", 0.0))
                crops_pt = _get_crops_pt(obj)
                crops_cm = {k: round(v / _PT_PER_CM, 2) for k, v in crops_pt.items()}
                orig_w_pt, orig_h_pt = _get_original_size_pt(obj, kind)
                cw_pt = _get_content_width_pt(doc_obj, obj, kind)
                dpi_approx = None
                entry = _extract_image_entry(doc_obj, images, obj, kind, idx)
                if entry and entry.get("bytes") and w_pt > 0:
                    try:
                        import io
                        from PIL import Image

                        with Image.open(io.BytesIO(entry["bytes"])) as im:
                            px_w, _px_h = im.size
                        if px_w > 0:
                            dpi_approx = round(px_w / (w_pt / 72.0), 1)
                    except Exception:
                        dpi_approx = None

                items.append({
                    "index": idx,
                    "kind": kind,
                    "is_inline": (kind == "inline"),
                    "width_pt": round(w_pt, 2),
                    "height_pt": round(h_pt, 2),
                    "width_cm": round(w_pt / _PT_PER_CM, 2),
                    "height_cm": round(h_pt / _PT_PER_CM, 2),
                    "original_width_cm": round(orig_w_pt / _PT_PER_CM, 2),
                    "original_height_cm": round(orig_h_pt / _PT_PER_CM, 2),
                    "crop_pt": crops_pt,
                    "crop_cm": crops_cm,
                    "rotation_deg": round(_safe_float(getattr(obj, "Rotation", 0.0)), 2),
                    "wrap_type": _get_wrap_name(obj, kind),
                    "title": _safe_str(getattr(obj, "Title", None)),
                    "alt_text": _safe_str(getattr(obj, "AlternativeText", None)),
                    "dpi_approx": dpi_approx,
                    "exceeds_content_width": bool(cw_pt is not None and w_pt > cw_pt + 1.5),
                    "surrounding_text": surrounding,
                    "has_caption": has_caption,
                })
            return {"success": True, "document": doc_obj.Name, "images": items, "count": len(items)}

        if s_idx < 1 or s_idx > len(images):
            return {"error": f"image_index {s_idx} out of range (1-{len(images)})"}

        kind, obj = images[s_idx - 1]

        if s_act == "resize":
            if s_width_cm is None and s_height_cm is None:
                return {"error": "Provide width_cm and/or height_cm for action='resize'"}
            obj.LockAspectRatio = -1 if s_lock_ar else 0
            if s_width_cm is not None:
                obj.Width = float(s_width_cm) * _PT_PER_CM
            if s_height_cm is not None:
                obj.Height = float(s_height_cm) * _PT_PER_CM
            w_pt = _safe_float(getattr(obj, "Width", 0.0))
            h_pt = _safe_float(getattr(obj, "Height", 0.0))
            return {
                "success": True, "document": doc_obj.Name, "action": "resize",
                "image_index": s_idx, "kind": kind,
                "width_pt": round(w_pt, 2), "height_pt": round(h_pt, 2),
                "width_cm": round(w_pt / _PT_PER_CM, 2), "height_cm": round(h_pt / _PT_PER_CM, 2),
            }

        if s_act == "crop":
            s_trim = bool(p.get("trim_whitespace", False))
            s_tol = int(p.get("whitespace_tolerance", 10))
            s_cpct = p.get("crop_percent")
            s_cl, s_cr = p.get("crop_left_cm"), p.get("crop_right_cm")
            s_ct, s_cb = p.get("crop_top_cm"), p.get("crop_bottom_cm")
            if s_trim and not (0 <= s_tol <= 60):
                return {"error": "whitespace_tolerance must be between 0 and 60"}

            orig_w_pt, orig_h_pt = _get_original_size_pt(obj, kind)
            if orig_w_pt <= 0 or orig_h_pt <= 0:
                return {"error": "Could not determine original image dimensions for cropping."}
            warnings_local: List[str] = []
            crop_l = crop_r = crop_t = crop_b = None

            if s_trim:
                entry = _extract_image_entry(doc_obj, images, obj, kind, s_idx)
                if not entry or not entry.get("bytes"):
                    return {"error": "Could not extract image bytes from WordOpenXML for trim_whitespace."}
                import io
                from PIL import Image, ImageChops

                with Image.open(io.BytesIO(entry["bytes"])) as im:
                    rgb = im.convert("RGB")
                    px_w, px_h = rgb.size
                    bg = Image.new("RGB", (px_w, px_h), (255, 255, 255))
                    diff = ImageChops.difference(rgb, bg)
                    r_ch, g_ch, b_ch = diff.split()
                    max_diff = ImageChops.lighter(ImageChops.lighter(r_ch, g_ch), b_ch)
                    mask = max_diff.point(lambda px: 255 if px > s_tol else 0)
                    bbox = mask.getbbox()
                if bbox is None:
                    warnings_local.append("Image appears uniformly white within tolerance; no whitespace trim applied.")
                    crop_l = crop_r = crop_t = crop_b = 0.0
                else:
                    bx0, by0, bx1, by1 = bbox
                    crop_l = (bx0 / px_w) * orig_w_pt
                    crop_r = ((px_w - bx1) / px_w) * orig_w_pt
                    crop_t = (by0 / px_h) * orig_h_pt
                    crop_b = ((px_h - by1) / px_h) * orig_h_pt
            elif s_cpct is not None:
                if not isinstance(s_cpct, dict):
                    return {"error": "crop_percent must be a dict with keys left, right, top, bottom"}
                for side in ("left", "right", "top", "bottom"):
                    pv = s_cpct.get(side)
                    if pv is not None and (not isinstance(pv, (int, float)) or isinstance(pv, bool) or pv < 0 or pv > 90):
                        return {"error": f"crop_percent['{side}'] must be between 0 and 90"}
                crop_l = (float(s_cpct["left"]) / 100.0) * orig_w_pt if s_cpct.get("left") is not None else None
                crop_r = (float(s_cpct["right"]) / 100.0) * orig_w_pt if s_cpct.get("right") is not None else None
                crop_t = (float(s_cpct["top"]) / 100.0) * orig_h_pt if s_cpct.get("top") is not None else None
                crop_b = (float(s_cpct["bottom"]) / 100.0) * orig_h_pt if s_cpct.get("bottom") is not None else None
            else:
                if all(v is None for v in (s_cl, s_cr, s_ct, s_cb)):
                    return {"error": "Provide crop_*_cm, crop_percent, or trim_whitespace=True for action='crop'"}
                crop_l = float(s_cl) * _PT_PER_CM if s_cl is not None else None
                crop_r = float(s_cr) * _PT_PER_CM if s_cr is not None else None
                crop_t = float(s_ct) * _PT_PER_CM if s_ct is not None else None
                crop_b = float(s_cb) * _PT_PER_CM if s_cb is not None else None

            existing = _get_crops_pt(obj)
            eff_l = existing["left"] if crop_l is None else crop_l
            eff_r = existing["right"] if crop_r is None else crop_r
            eff_t = existing["top"] if crop_t is None else crop_t
            eff_b = existing["bottom"] if crop_b is None else crop_b
            if eff_l < 0 or eff_r < 0 or eff_t < 0 or eff_b < 0:
                return {"error": "Crop values must be non-negative."}
            if (eff_l + eff_r) >= orig_w_pt:
                return {"error": f"Combined horizontal crop ({eff_l + eff_r:.2f} pt) must be less than original width ({orig_w_pt:.2f} pt)."}
            if (eff_t + eff_b) >= orig_h_pt:
                return {"error": f"Combined vertical crop ({eff_t + eff_b:.2f} pt) must be less than original height ({orig_h_pt:.2f} pt)."}

            pf = obj.PictureFormat
            if crop_l is not None:
                pf.CropLeft = round(eff_l, 2)
            if crop_r is not None:
                pf.CropRight = round(eff_r, 2)
            if crop_t is not None:
                pf.CropTop = round(eff_t, 2)
            if crop_b is not None:
                pf.CropBottom = round(eff_b, 2)

            res_crop = {
                "success": True, "document": doc_obj.Name, "action": "crop",
                "image_index": s_idx, "kind": kind,
                "crop_pt": {"left": round(eff_l, 2), "right": round(eff_r, 2), "top": round(eff_t, 2), "bottom": round(eff_b, 2)},
                "crop_cm": {
                    "left": round(eff_l / _PT_PER_CM, 2), "right": round(eff_r / _PT_PER_CM, 2),
                    "top": round(eff_t / _PT_PER_CM, 2), "bottom": round(eff_b / _PT_PER_CM, 2),
                },
                "original_width_cm": round(orig_w_pt / _PT_PER_CM, 2),
                "original_height_cm": round(orig_h_pt / _PT_PER_CM, 2),
            }
            if warnings_local:
                res_crop["warnings"] = warnings_local
            return res_crop

        if s_act == "set_layout":
            s_wt = p.get("wrap_type")
            s_al = p.get("alignment")
            s_rel = p.get("relative_to")
            s_zo = p.get("z_order")
            s_lcm, s_tcm = p.get("left_cm"), p.get("top_cm")
            if s_wt is not None and s_wt.lower() not in wrap_to_wd:
                return {"error": f"Invalid wrap_type '{s_wt}'. Use: {', '.join(wrap_to_wd)}"}
            if s_al is not None and s_al.lower() not in align_to_wd:
                return {"error": f"Invalid alignment '{s_al}'. Use: left, center, right"}
            if s_rel is not None and s_rel.lower() not in rel_to_wd:
                return {"error": f"Invalid relative_to '{s_rel}'. Use: {', '.join(rel_to_wd)}"}
            if s_zo is not None and s_zo.lower() not in z_to_cmd:
                return {"error": f"Invalid z_order '{s_zo}'. Use: {', '.join(z_to_cmd)}"}

            wt_low = s_wt.lower() if s_wt is not None else None
            al_low = s_al.lower() if s_al is not None else None
            rel_low = s_rel.lower() if s_rel is not None else None
            z_low = s_zo.lower() if s_zo is not None else None
            wants_floating = (
                (wt_low is not None and wt_low != "inline")
                or z_low is not None or s_lcm is not None or s_tcm is not None
            )
            converted = False
            if kind == "inline" and wants_floating:
                obj = obj.ConvertToShape()
                kind = "floating"
                converted = True
            elif kind == "floating" and wt_low == "inline":
                obj = obj.ConvertToInlineShape()
                kind = "inline"
                converted = True

            if kind == "inline":
                if al_low is not None:
                    obj.Range.ParagraphFormat.Alignment = align_to_wd[al_low]
            else:
                if wt_low is not None and wt_low != "inline":
                    obj.WrapFormat.Type = wrap_to_wd[wt_low]
                if rel_low is not None:
                    obj.RelativeHorizontalPosition = rel_to_wd[rel_low]
                    obj.RelativeVerticalPosition = rel_to_wd[rel_low]
                if s_lcm is not None:
                    obj.Left = float(s_lcm) * _PT_PER_CM
                if s_tcm is not None:
                    obj.Top = float(s_tcm) * _PT_PER_CM
                if al_low is not None:
                    shape_align_map = {"left": -999998, "center": -999995, "right": -999996}
                    obj.Left = shape_align_map[al_low]
                if z_low is not None:
                    obj.ZOrder(z_to_cmd[z_low])

            new_idx = _find_index(doc_obj, obj, s_idx, kind=kind)
            return {
                "success": True, "document": doc_obj.Name, "action": "set_layout",
                "image_index": s_idx, "new_image_index": new_idx,
                "converted": converted, "is_inline": (kind == "inline"), "kind": kind,
                "wrap_type": _get_wrap_name(obj, kind) if wt_low is None else wt_low,
            }

        if s_act == "replace":
            s_path = p.get("image_path")
            s_keep_size = bool(p.get("keep_size", True))
            if not s_path or not isinstance(s_path, str):
                return {"error": "image_path is required for action='replace'"}
            if not os.path.isfile(s_path):
                return {"error": f"Replacement image file not found: {s_path}"}
            old_w_pt = _safe_float(getattr(obj, "Width", 0.0))
            old_h_pt = _safe_float(getattr(obj, "Height", 0.0))
            tgt_w = float(s_width_cm) * _PT_PER_CM if s_width_cm is not None else (old_w_pt if s_keep_size and old_w_pt > 0 else None)
            tgt_h = None if s_width_cm is not None else (old_h_pt if s_keep_size and not s_lock_ar and old_h_pt > 0 else (old_h_pt if kind == "floating" and s_keep_size and old_h_pt > 0 else None))
            new_obj = _replace_image_object(
                doc_obj, kind, obj, os.path.abspath(s_path),
                target_w_pt=tgt_w, target_h_pt=tgt_h, lock_ar=s_lock_ar,
            )
            new_idx = _find_index(doc_obj, new_obj, s_idx, kind=kind)
            nw_pt = _safe_float(getattr(new_obj, "Width", 0.0))
            nh_pt = _safe_float(getattr(new_obj, "Height", 0.0))
            return {
                "success": True, "document": doc_obj.Name, "action": "replace",
                "image_index": s_idx, "new_image_index": new_idx,
                "is_inline": (kind == "inline"), "kind": kind,
                "width_cm": round(nw_pt / _PT_PER_CM, 2), "height_cm": round(nh_pt / _PT_PER_CM, 2),
            }

        if s_act == "reset":
            s_reset_size = bool(p.get("reset_size", False))
            pf = obj.PictureFormat
            pf.CropLeft = 0.0
            pf.CropRight = 0.0
            pf.CropTop = 0.0
            pf.CropBottom = 0.0
            pf.Brightness = 0.5
            pf.Contrast = 0.5
            pf.ColorType = 1  # msoPictureAutomatic
            if s_reset_size:
                if kind == "floating":
                    obj.ScaleWidth(1.0, True)
                    obj.ScaleHeight(1.0, True)
                else:
                    sw_attr = getattr(obj, "ScaleWidth", None)
                    if callable(sw_attr):
                        obj.ScaleWidth(1.0, True)
                        obj.ScaleHeight(1.0, True)
                    else:
                        obj.ScaleWidth = 100.0
                        obj.ScaleHeight = 100.0
            return {
                "success": True, "document": doc_obj.Name, "action": "reset",
                "image_index": s_idx, "kind": kind, "reset_size": s_reset_size,
            }

        if s_act == "set_alt_text":
            s_title, s_alt = p.get("title"), p.get("alt_text")
            if s_title is None and s_alt is None:
                return {"error": "Provide title and/or alt_text for action='set_alt_text'"}
            if s_title is not None:
                obj.Title = s_title
            if s_alt is not None:
                obj.AlternativeText = s_alt
            return {
                "success": True, "document": doc_obj.Name, "action": "set_alt_text",
                "image_index": s_idx, "kind": kind,
                "title": _safe_str(getattr(obj, "Title", None)),
                "alt_text": _safe_str(getattr(obj, "AlternativeText", None)),
            }

        if s_act in ("rotate", "flip"):
            s_angle = p.get("angle_deg")
            s_rmode = str(p.get("rotation_mode") or "relative").lower()
            s_flip = p.get("flip")
            s_keep_inl = bool(p.get("keep_inline", True))

            if s_rmode not in ("relative", "absolute"):
                return {"error": f"Invalid rotation_mode '{s_rmode}'. Use: relative, absolute"}
            if s_act == "rotate" and s_angle is None:
                return {"error": "angle_deg is required for action='rotate'"}
            if s_act == "flip" and (not s_flip or s_flip.lower() not in ("horizontal", "vertical")):
                return {"error": "flip ('horizontal' or 'vertical') is required for action='flip'"}
            if s_flip is not None and s_flip.lower() not in ("horizontal", "vertical"):
                return {"error": f"Invalid flip '{s_flip}'. Use: horizontal, vertical"}

            norm_angle = (float(s_angle) % 360.0) if s_angle is not None else None
            flip_low = s_flip.lower() if s_flip is not None else None
            converted = False

            if kind == "inline" and not s_keep_inl:
                obj = obj.ConvertToShape()
                kind = "floating"
                converted = True

            if kind == "floating":
                if norm_angle is not None:
                    cur_rot = _safe_float(getattr(obj, "Rotation", 0.0))
                    new_rot = ((cur_rot + norm_angle) % 360.0) if s_rmode == "relative" else norm_angle
                    obj.Rotation = new_rot
                if flip_low is not None:
                    obj.Flip(0 if flip_low == "horizontal" else 1)
                new_idx = _find_index(doc_obj, obj, s_idx, kind=kind)
                return {
                    "success": True, "document": doc_obj.Name, "action": s_act,
                    "image_index": s_idx, "new_image_index": new_idx,
                    "converted": converted, "is_inline": False, "kind": "floating",
                    "rotation_deg": round(_safe_float(getattr(obj, "Rotation", 0.0)), 2),
                    "rotation_mode": s_rmode, "flip": flip_low,
                }

            # Inline with keep_inline=True -> transform exact r:embed image bytes via Pillow
            entry = _extract_image_entry(doc_obj, images, obj, kind, s_idx)
            if not entry or not entry.get("bytes"):
                return {"error": "Could not extract target image bytes via r:embed for inline transform."}

            import io
            import tempfile
            from PIL import Image

            old_w_pt = _safe_float(getattr(obj, "Width", 0.0))
            old_h_pt = _safe_float(getattr(obj, "Height", 0.0))
            tmp_path = None
            try:
                with Image.open(io.BytesIO(entry["bytes"])) as im:
                    orig_fmt = (im.format or "PNG").upper()
                    out_im = im.copy()
                    if norm_angle is not None:
                        deg = norm_angle % 360.0
                        if abs(deg - 90.0) < 0.01:
                            out_im = out_im.transpose(Image.Transpose.ROTATE_270)
                        elif abs(deg - 180.0) < 0.01:
                            out_im = out_im.transpose(Image.Transpose.ROTATE_180)
                        elif abs(deg - 270.0) < 0.01:
                            out_im = out_im.transpose(Image.Transpose.ROTATE_90)
                        elif abs(deg) >= 0.01:
                            out_im = out_im.rotate(-deg, expand=True)
                    if flip_low == "horizontal":
                        out_im = out_im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
                    elif flip_low == "vertical":
                        out_im = out_im.transpose(Image.Transpose.FLIP_TOP_BOTTOM)

                    ext = fmt_to_ext.get(orig_fmt, ".png")
                    save_fmt = orig_fmt if orig_fmt in ("PNG", "JPEG", "GIF", "BMP", "TIFF", "WEBP") else "PNG"
                    if save_fmt == "JPEG" and out_im.mode not in ("RGB", "L"):
                        out_im = out_im.convert("RGB")
                    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tf:
                        tmp_path = tf.name
                    out_im.save(tmp_path, format=save_fmt)
                    new_px = list(out_im.size)

                tgt_w_pt, tgt_h_pt = old_w_pt, old_h_pt
                if norm_angle is not None and (abs((norm_angle % 180.0) - 90.0) < 0.01):
                    tgt_w_pt, tgt_h_pt = old_h_pt, old_w_pt
                cw_pt = _get_content_width_pt(doc_obj, obj, kind)
                if cw_pt is not None and tgt_w_pt > cw_pt and tgt_w_pt > 0:
                    scale = cw_pt / tgt_w_pt
                    tgt_w_pt = cw_pt
                    tgt_h_pt = tgt_h_pt * scale

                new_obj = _replace_image_object(
                    doc_obj, kind, obj, tmp_path,
                    target_w_pt=tgt_w_pt if tgt_w_pt > 0 else None,
                    target_h_pt=tgt_h_pt if tgt_h_pt > 0 else None,
                    lock_ar=True,
                )
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.unlink(tmp_path)
                    except OSError:
                        pass

            new_idx = _find_index(doc_obj, new_obj, s_idx, kind=kind)
            return {
                "success": True, "document": doc_obj.Name, "action": s_act,
                "image_index": s_idx, "new_image_index": new_idx,
                "converted": False, "is_inline": True, "kind": "inline",
                "rotation_deg": norm_angle, "flip": flip_low, "pixel_size": new_px,
            }

        if s_act == "adjust":
            s_br, s_ct = p.get("brightness"), p.get("contrast")
            s_cm, s_tc = p.get("color_mode"), p.get("transparent_color")
            if s_br is not None and (not isinstance(s_br, (int, float)) or isinstance(s_br, bool) or not (0.0 <= float(s_br) <= 1.0)):
                return {"error": "brightness must be between 0.0 and 1.0"}
            if s_ct is not None and (not isinstance(s_ct, (int, float)) or isinstance(s_ct, bool) or not (0.0 <= float(s_ct) <= 1.0)):
                return {"error": "contrast must be between 0.0 and 1.0"}
            if s_cm is not None and s_cm.lower() not in color_mode_to_wd:
                return {"error": f"Invalid color_mode '{s_cm}'. Use: {', '.join(color_mode_to_wd)}"}
            if all(v is None for v in (s_br, s_ct, s_cm, s_tc)):
                return {"error": "Provide at least one of brightness, contrast, color_mode, or transparent_color."}

            pf = obj.PictureFormat
            # Set ColorType BEFORE Brightness/Contrast because Word COM resets both to 0.5 when ColorType changes.
            if s_cm is not None:
                pf.ColorType = color_mode_to_wd[s_cm.lower()]
            if s_br is not None:
                pf.Brightness = float(s_br)
            if s_ct is not None:
                pf.Contrast = float(s_ct)
            if s_tc is not None:
                if s_tc.strip().lower() == "none":
                    pf.TransparentBackground = 0
                else:
                    try:
                        bgr = _parse_hex_color(s_tc)
                    except ValueError as ve:
                        return {"error": str(ve)}
                    pf.TransparentBackground = -1
                    pf.TransparencyColor = bgr

            rb_ct = getattr(pf, "ColorType", None)
            rb_tb = getattr(pf, "TransparentBackground", 0)
            return {
                "success": True, "document": doc_obj.Name, "action": "adjust",
                "image_index": s_idx, "kind": kind,
                "brightness": round(_safe_float(getattr(pf, "Brightness", 0.5), 0.5), 3),
                "contrast": round(_safe_float(getattr(pf, "Contrast", 0.5), 0.5), 3),
                "color_mode": wd_to_color_mode.get(rb_ct, str(rb_ct)),
                "transparent_background": bool(rb_tb in (-1, True)),
            }

        if s_act == "style":
            s_bc, s_bw, s_bd = p.get("border_color"), p.get("border_width_pt"), p.get("border_dash")
            s_sh, s_sh_b, s_sh_t = p.get("shadow"), p.get("shadow_blur_pt"), p.get("shadow_transparency")
            s_gr, s_gc, s_se = p.get("glow_radius_pt"), p.get("glow_color"), p.get("soft_edge_pt")
            if s_bd is not None and s_bd.lower() not in dash_to_wd:
                return {"error": f"Invalid border_dash '{s_bd}'. Use: {', '.join(dash_to_wd)}"}

            warnings_local: List[str] = []
            applied: List[str] = []

            if any(v is not None for v in (s_bc, s_bw, s_bd)):
                try:
                    ln = obj.Line
                    if s_bc is not None and s_bc.strip().lower() == "none":
                        ln.Visible = 0
                    else:
                        ln.Visible = -1
                        if s_bc is not None:
                            ln.ForeColor.RGB = _parse_hex_color(s_bc)
                        ln.Weight = float(s_bw) if s_bw is not None else 0.75
                        if s_bd is not None:
                            ln.DashStyle = dash_to_wd[s_bd.lower()]
                    applied.append("line")
                except Exception as ex:
                    warnings_local.append(f"Border/Line effect not supported on this object: {ex}")

            if any(v is not None for v in (s_sh, s_sh_b, s_sh_t)):
                try:
                    sh = obj.Shadow
                    if s_sh is False:
                        sh.Visible = 0
                    else:
                        sh.Visible = -1
                        sh.Blur = float(s_sh_b) if s_sh_b is not None else 4.0
                        sh.Transparency = float(s_sh_t) if s_sh_t is not None else 0.6
                        sh.OffsetX = 2.0
                        sh.OffsetY = 2.0
                    applied.append("shadow")
                except Exception as ex:
                    warnings_local.append(f"Shadow effect not supported on this object: {ex}")

            if s_gr is not None or s_gc is not None:
                try:
                    gl = obj.Glow
                    if s_gr is not None and float(s_gr) <= 0:
                        gl.Radius = 0.0
                    else:
                        if s_gr is not None:
                            gl.Radius = float(s_gr)
                        if s_gc is not None:
                            gl.Color.RGB = _parse_hex_color(s_gc)
                    applied.append("glow")
                except Exception as ex:
                    warnings_local.append(f"Glow effect not supported on this object: {ex}")

            if s_se is not None:
                try:
                    obj.SoftEdge.Radius = max(0.0, float(s_se))
                    applied.append("soft_edge")
                except Exception as ex:
                    warnings_local.append(f"SoftEdge effect not supported on this object: {ex}")

            res_style = {
                "success": True, "document": doc_obj.Name, "action": "style",
                "image_index": s_idx, "kind": kind, "applied": applied,
            }
            if warnings_local:
                res_style["warnings"] = warnings_local
            return res_style

        if s_act == "extract":
            s_out = p.get("output_path")
            s_apply_crop = bool(p.get("apply_crop", False))
            if not s_out or not isinstance(s_out, str):
                return {"error": "output_path is required for action='extract'"}
            entry = _extract_image_entry(doc_obj, images, obj, kind, s_idx)
            if not entry or not entry.get("bytes"):
                return {"error": "Could not extract image bytes from WordOpenXML."}

            import io
            from PIL import Image

            raw_bytes = entry["bytes"]
            with Image.open(io.BytesIO(raw_bytes)) as im:
                im_fmt = (im.format or "").upper()
                ext = fmt_to_ext.get(im_fmt) or ctype_to_ext.get(entry.get("content_type", ""), ".png")
                out_im = im.copy()
                if s_apply_crop:
                    crops = _get_crops_pt(obj)
                    if any(v > 0.0 for v in crops.values()):
                        ow, oh = _get_original_size_pt(obj, kind)
                        box = _compute_crop_bbox_px(out_im.width, out_im.height, crops, ow, oh)
                        if box is not None:
                            out_im = out_im.crop(box)
                            buf = io.BytesIO()
                            save_fmt = im_fmt if im_fmt in fmt_to_ext else "PNG"
                            out_im.save(buf, format=save_fmt)
                            raw_bytes = buf.getvalue()
                px_size = list(out_im.size)

            final_path = s_out
            if os.path.isdir(final_path):
                final_path = os.path.join(final_path, f"image_{s_idx}{ext}")
            elif os.path.splitext(final_path)[1] == "":
                final_path = final_path + ext
            parent = os.path.dirname(os.path.abspath(final_path))
            if parent:
                os.makedirs(parent, exist_ok=True)
            with open(final_path, "wb") as f:
                f.write(raw_bytes)

            return {
                "success": True, "document": doc_obj.Name, "action": "extract",
                "image_index": s_idx, "kind": kind,
                "output_path": os.path.abspath(final_path),
                "format": im_fmt or ext.lstrip(".").upper(),
                "pixel_size": px_size, "bytes_written": len(raw_bytes),
                "applied_crop": bool(s_apply_crop),
            }

        if s_act == "compress":
            s_dpi = int(p.get("max_dpi", 150))
            s_q = int(p.get("jpeg_quality", 85))
            s_force_jpg = bool(p.get("force_jpeg", False))
            s_bake = bool(p.get("bake_crop", True))
            s_skip = bool(p.get("skip_if_smaller", True))
            if not (36 <= s_dpi <= 600):
                return {"error": "max_dpi must be between 36 and 600"}
            if not (1 <= s_q <= 95):
                return {"error": "jpeg_quality must be between 1 and 95"}

            entry = _extract_image_entry(doc_obj, images, obj, kind, s_idx)
            if not entry or not entry.get("bytes"):
                return {"error": "Could not extract image bytes from WordOpenXML for compress."}

            import io
            import tempfile
            from PIL import Image

            old_bytes = entry["bytes"]
            old_size = len(old_bytes)
            w_pt = _safe_float(getattr(obj, "Width", 0.0))
            h_pt = _safe_float(getattr(obj, "Height", 0.0))
            orig_w_pt, orig_h_pt = _get_original_size_pt(obj, kind)
            crops = _get_crops_pt(obj)
            has_crop = any(v > 0.0 for v in crops.values())

            with Image.open(io.BytesIO(old_bytes)) as im:
                old_px = list(im.size)
                work = im.copy()
                if s_bake and has_crop:
                    box = _compute_crop_bbox_px(work.width, work.height, crops, orig_w_pt, orig_h_pt)
                    if box is not None:
                        work = work.crop(box)

                if w_pt > 0 and h_pt > 0:
                    tgt_w_px = max(1, round((w_pt / 72.0) * s_dpi))
                    tgt_h_px = max(1, round((h_pt / 72.0) * s_dpi))
                    if work.width > tgt_w_px or work.height > tgt_h_px:
                        work.thumbnail((tgt_w_px, tgt_h_px), Image.Resampling.LANCZOS)

                new_px = list(work.size)
                has_alpha = work.mode in ("RGBA", "LA") or (work.mode == "P" and "transparency" in work.info)
                use_png = has_alpha and not s_force_jpg
                buf = io.BytesIO()
                if use_png:
                    work.save(buf, format="PNG", optimize=True, dpi=(s_dpi, s_dpi))
                    ext = ".png"
                else:
                    if has_alpha:
                        rgba = work.convert("RGBA")
                        bg = Image.new("RGB", rgba.size, (255, 255, 255))
                        bg.paste(rgba, mask=rgba.split()[3])
                        work = bg
                    elif work.mode != "RGB":
                        work = work.convert("RGB")
                    work.save(buf, format="JPEG", quality=s_q, optimize=True, dpi=(s_dpi, s_dpi))
                    ext = ".jpg"
                new_bytes = buf.getvalue()

            new_size = len(new_bytes)
            saved_pct = round(((old_size - new_size) / old_size) * 100.0, 2) if old_size > 0 else 0.0
            did_bake = bool(s_bake and has_crop)

            if s_skip and new_size >= old_size and new_px == old_px and not did_bake:
                return {
                    "success": True, "document": doc_obj.Name, "action": "compress",
                    "image_index": s_idx, "kind": kind,
                    "old_bytes": old_size, "new_bytes": new_size, "saved_pct": 0.0,
                    "old_px": old_px, "new_px": new_px,
                    "skipped": True,
                    "skip_reason": "Compressed output is not smaller and pixel dimensions are unchanged.",
                }

            tmp_path = None
            try:
                with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tf:
                    tf.write(new_bytes)
                    tmp_path = tf.name
                _replace_image_object(
                    doc_obj, kind, obj, tmp_path,
                    target_w_pt=w_pt if w_pt > 0 else None,
                    target_h_pt=h_pt if h_pt > 0 else None,
                    lock_ar=False,
                    reset_crop=did_bake,
                )
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.unlink(tmp_path)
                    except OSError:
                        pass

            return {
                "success": True, "document": doc_obj.Name, "action": "compress",
                "image_index": s_idx, "kind": kind,
                "old_bytes": old_size, "new_bytes": new_size, "saved_pct": saved_pct,
                "old_px": old_px, "new_px": new_px,
                "skipped": False, "skip_reason": None,
                "baked_crop": did_bake,
            }

        # delete
        obj.Delete()
        return {"success": True, "document": doc_obj.Name, "action": "delete", "deleted_index": s_idx, "kind": kind}

    base_params: Dict[str, Any] = {
        "action": action, "image_index": image_index, "width_cm": width_cm, "height_cm": height_cm,
        "lock_aspect_ratio": lock_aspect_ratio,
        "crop_left_cm": crop_left_cm, "crop_right_cm": crop_right_cm,
        "crop_top_cm": crop_top_cm, "crop_bottom_cm": crop_bottom_cm,
        "crop_percent": crop_percent, "trim_whitespace": trim_whitespace,
        "whitespace_tolerance": whitespace_tolerance,
        "wrap_type": wrap_type, "alignment": alignment,
        "left_cm": left_cm, "top_cm": top_cm, "relative_to": relative_to, "z_order": z_order,
        "image_path": image_path, "keep_size": keep_size, "reset_size": reset_size,
        "title": title, "alt_text": alt_text,
        "angle_deg": angle_deg, "rotation_mode": rotation_mode, "flip": flip, "keep_inline": keep_inline,
        "brightness": brightness, "contrast": contrast, "color_mode": color_mode,
        "transparent_color": transparent_color,
        "border_color": border_color, "border_width_pt": border_width_pt, "border_dash": border_dash,
        "shadow": shadow, "shadow_blur_pt": shadow_blur_pt, "shadow_transparency": shadow_transparency,
        "glow_radius_pt": glow_radius_pt, "glow_color": glow_color, "soft_edge_pt": soft_edge_pt,
        "output_path": output_path, "apply_crop": apply_crop,
        "max_dpi": max_dpi, "jpeg_quality": jpeg_quality, "force_jpeg": force_jpeg,
        "bake_crop": bake_crop, "skip_if_smaller": skip_if_smaller,
    }

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if operations is not None or apply_to_all:
            if operations is not None:
                if not isinstance(operations, list) or not operations:
                    return json.dumps({"error": "operations must be a non-empty list of dicts"})
                op_list = [dict(op) for op in operations]
            else:
                cur_imgs = _collect_images(doc)
                act_low = (action or "").lower()
                reverse_order = (
                    act_low in ("delete", "set_layout")
                    or (act_low in ("rotate", "flip") and not keep_inline)
                )
                indices = range(len(cur_imgs), 0, -1) if reverse_order else range(1, len(cur_imgs) + 1)
                op_list = [dict(base_params, image_index=i) for i in indices]

            results = []
            warnings_all: List[str] = []
            prev_screen = getattr(app, "ScreenUpdating", None)
            with undo_record(app, "MCP: Batch Manage Images", doc):
                if suppress_screen_update:
                    try:
                        app.ScreenUpdating = False
                    except Exception:
                        pass
                try:
                    for oi, op in enumerate(op_list):
                        if not isinstance(op, dict):
                            res_op = {"error": "operation must be a dict", "operation_index": oi}
                        else:
                            merged_op = dict(base_params)
                            merged_op.update(op)
                            try:
                                res_op = _run_single(doc, merged_op)
                            except Exception as ex:
                                res_op = {"error": describe_error(ex)}
                            res_op["operation_index"] = oi
                            if res_op.get("warnings"):
                                warnings_all.extend(res_op["warnings"])
                        results.append(res_op)
                finally:
                    if suppress_screen_update:
                        try:
                            app.ScreenUpdating = prev_screen if isinstance(prev_screen, bool) else True
                        except Exception:
                            pass

            payload: Dict[str, Any] = {
                "success": all(r.get("success") for r in results),
                "document": doc.Name,
                "operations_executed": len(results),
                "results": results,
            }
            if warnings_all:
                payload["warnings"] = warnings_all
            return json.dumps(payload, ensure_ascii=False)

        act_low = (action or "list").lower()
        if act_low in ("list", "extract"):
            return json.dumps(_run_single(doc, base_params), ensure_ascii=False)

        with undo_record(app, f"MCP: Manage Image ({act_low}) {image_index}", doc):
            res_single = _run_single(doc, base_params)
        return json.dumps(res_single, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_manage_footnotes(
    filename: Optional[str] = None,
    action: str = "list",
    footnote_index: Optional[int] = None,
    text: Optional[str] = None,
    paragraph_index: Optional[int] = None,
    target_text: Optional[str] = None,
) -> str:
    """[Windows only] List, add, update, or delete footnotes in an open Word document."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_manage_footnotes is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    act = (action or "list").lower()
    if act not in ("list", "add", "update", "delete"):
        return json.dumps({"error": f"Invalid action '{action}'. Use: list, add, update, delete"})
    if act in ("add", "update") and not text:
        return json.dumps({"error": f"text is required for action='{act}'"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if act == "list":
            items = []
            for i in range(1, doc.Footnotes.Count + 1):
                fn = doc.Footnotes(i)
                ref_para = ""
                try:
                    ref_para = fn.Reference.Paragraphs(1).Range.Text.strip()[:120]
                except Exception:
                    pass
                items.append({
                    "index": i,
                    "text": fn.Range.Text.strip(),
                    "reference_paragraph": ref_para,
                })
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "footnotes": items,
                "count": len(items),
            }, ensure_ascii=False)

        if act == "add":
            try:
                rng = _resolve_target_range(app, doc, paragraph_index=paragraph_index, target_text=target_text, collapse_end=True)
            except ValueError as e:
                return json.dumps({"error": str(e)})
            with undo_record(app, "MCP: Add Footnote", doc):
                fn = doc.Footnotes.Add(Range=rng)
                _set_range_text_chunked(fn.Range, text)
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "add",
                "footnote_count": doc.Footnotes.Count,
            }, ensure_ascii=False)

        if footnote_index is None or footnote_index < 1 or footnote_index > doc.Footnotes.Count:
            return json.dumps({"error": f"footnote_index {footnote_index} out of range (1-{doc.Footnotes.Count})"})

        fn = doc.Footnotes(footnote_index)
        if act == "update":
            with undo_record(app, f"MCP: Update Footnote {footnote_index}", doc):
                _set_range_text_chunked(fn.Range, text)
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "update",
                "footnote_index": footnote_index,
                "text": text,
            }, ensure_ascii=False)

        with undo_record(app, f"MCP: Delete Footnote {footnote_index}", doc):
            fn.Delete()
        return json.dumps({
            "success": True,
            "document": doc.Name,
            "action": "delete",
            "deleted_index": footnote_index,
            "footnote_count": doc.Footnotes.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_manage_hyperlinks(
    filename: Optional[str] = None,
    action: str = "list",
    hyperlink_index: Optional[int] = None,
    address: Optional[str] = None,
    sub_address: Optional[str] = None,
    text_to_display: Optional[str] = None,
    screen_tip: Optional[str] = None,
    paragraph_index: Optional[int] = None,
    target_text: Optional[str] = None,
) -> str:
    """[Windows only] List, add, update, or delete hyperlinks in an open Word document."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_manage_hyperlinks is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    act = (action or "list").lower()
    if act not in ("list", "add", "update", "delete"):
        return json.dumps({"error": f"Invalid action '{action}'. Use: list, add, update, delete"})
    if act == "add" and not address and not sub_address:
        return json.dumps({"error": "Provide address and/or sub_address for action='add'"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if act == "list":
            items = []
            for i in range(1, doc.Hyperlinks.Count + 1):
                hl = doc.Hyperlinks(i)
                items.append({
                    "index": i,
                    "text": getattr(hl, "TextToDisplay", ""),
                    "address": getattr(hl, "Address", ""),
                    "sub_address": getattr(hl, "SubAddress", ""),
                    "screen_tip": getattr(hl, "ScreenTip", ""),
                })
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "hyperlinks": items,
                "count": len(items),
            }, ensure_ascii=False)

        if act == "add":
            try:
                rng = _resolve_target_range(
                    app, doc,
                    paragraph_index=paragraph_index,
                    target_text=target_text,
                    collapse_end=(target_text is None),
                )
            except ValueError as e:
                return json.dumps({"error": str(e)})
            display = text_to_display or target_text or address or sub_address
            with undo_record(app, "MCP: Add Hyperlink", doc):
                doc.Hyperlinks.Add(
                    Anchor=rng,
                    Address=address or "",
                    SubAddress=sub_address or "",
                    ScreenTip=screen_tip or "",
                    TextToDisplay=display,
                )
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "add",
                "hyperlink_count": doc.Hyperlinks.Count,
            }, ensure_ascii=False)

        if hyperlink_index is None or hyperlink_index < 1 or hyperlink_index > doc.Hyperlinks.Count:
            return json.dumps({"error": f"hyperlink_index {hyperlink_index} out of range (1-{doc.Hyperlinks.Count})"})

        hl = doc.Hyperlinks(hyperlink_index)
        if act == "update":
            with undo_record(app, f"MCP: Update Hyperlink {hyperlink_index}", doc):
                if address is not None:
                    hl.Address = address
                if sub_address is not None:
                    hl.SubAddress = sub_address
                if text_to_display is not None:
                    hl.TextToDisplay = text_to_display
                if screen_tip is not None:
                    hl.ScreenTip = screen_tip
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "update",
                "hyperlink_index": hyperlink_index,
            }, ensure_ascii=False)

        with undo_record(app, f"MCP: Delete Hyperlink {hyperlink_index}", doc):
            hl.Delete()
        return json.dumps({
            "success": True,
            "document": doc.Name,
            "action": "delete",
            "deleted_index": hyperlink_index,
            "hyperlink_count": doc.Hyperlinks.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_manage_shapes(
    filename: Optional[str] = None,
    action: str = "list",
    shape_index: Optional[int] = None,
    shape_indices: Optional[List[int]] = None,
) -> str:
    """[Windows only] List, extract text from, or delete floating shapes/textboxes in an open Word document."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_manage_shapes is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live editing is only available on Windows"})

    act = (action or "list").lower()
    if act not in ("list", "extract_text", "delete"):
        return json.dumps({"error": f"Invalid action '{action}'. Use: list, extract_text, delete"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)
        total_shapes = doc.Shapes.Count

        def _shape_text(shp) -> str:
            try:
                if shp.TextFrame.HasText:
                    return shp.TextFrame.TextRange.Text.strip()
            except Exception:
                pass
            return ""

        if act == "list":
            items = []
            for i in range(1, total_shapes + 1):
                shp = doc.Shapes(i)
                txt = _shape_text(shp)
                items.append({
                    "index": i,
                    "name": getattr(shp, "Name", ""),
                    "type": getattr(shp, "Type", None),
                    "has_text": bool(txt),
                    "text_preview": txt[:100],
                    "left_pt": round(float(getattr(shp, "Left", 0.0)), 2),
                    "top_pt": round(float(getattr(shp, "Top", 0.0)), 2),
                    "width_pt": round(float(getattr(shp, "Width", 0.0)), 2),
                    "height_pt": round(float(getattr(shp, "Height", 0.0)), 2),
                })
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "shapes": items,
                "count": len(items),
            }, ensure_ascii=False)

        if act == "extract_text":
            if shape_index is not None:
                if shape_index < 1 or shape_index > total_shapes:
                    return json.dumps({"error": f"shape_index {shape_index} out of range (1-{total_shapes})"})
                indices = [shape_index]
            else:
                indices = list(range(1, total_shapes + 1))
            extracted = []
            for i in indices:
                shp = doc.Shapes(i)
                txt = _shape_text(shp)
                if txt or shape_index is not None:
                    extracted.append({"index": i, "name": getattr(shp, "Name", ""), "text": txt})
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "texts": extracted,
                "count": len(extracted),
            }, ensure_ascii=False)

        # act == "delete"
        if shape_indices is not None:
            if not isinstance(shape_indices, list) or not shape_indices:
                return json.dumps({"error": "shape_indices must be a non-empty list of 1-based integers"})
            targets = sorted(set(int(x) for x in shape_indices), reverse=True)
        elif shape_index is not None:
            targets = [int(shape_index)]
        else:
            return json.dumps({"error": "Provide shape_index or shape_indices for action='delete'"})

        if targets[-1] < 1 or targets[0] > total_shapes:
            return json.dumps({"error": f"Shape index out of range (1-{total_shapes})"})

        with undo_record(app, "MCP: Delete Shapes", doc):
            for idx in targets:
                doc.Shapes(idx).Delete()

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "action": "delete",
            "deleted_indices": targets,
            "deleted_count": len(targets),
            "remaining_shapes": doc.Shapes.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_manage_shapes")
