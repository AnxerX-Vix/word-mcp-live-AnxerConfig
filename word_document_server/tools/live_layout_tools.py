"""COM-based layout tools for Microsoft Word.

These tools operate on documents currently open in Word via COM automation.
They provide layout, header/footer, spacing, bookmark, watermark, and section
management for files that are open (and locked) in Word.
"""

import json
import os
import sys
from typing import Any, Dict, List, Optional

from word_document_server.core.word_com import describe_error, format_error_json

# macOS JXA dispatch
_MAC_AVAILABLE = sys.platform == 'darwin'

# 1 inch = 72 points (avoid app.InchesToPoints which can fail on some COM setups)
_PTS_PER_INCH = 72.0
_PT_PER_CM = 72.0 / 2.54


async def word_live_set_page_layout(
    filename: str = None,
    section_index: int = 1,
    orientation: str = None,
    page_width_inches: float = None,
    page_height_inches: float = None,
    margin_top_inches: float = None,
    margin_bottom_inches: float = None,
    margin_left_inches: float = None,
    margin_right_inches: float = None,
    columns: Optional[int] = None,
    column_spacing_inches: Optional[float] = None,
    line_between_columns: Optional[bool] = None,
) -> str:
    """Set page layout for a section in an open Word document.

    Args:
        filename: Document name or path (None = active document).
        section_index: Section number (1-indexed, COM style). Default 1.
        orientation: "portrait" or "landscape".
        page_width_inches: Page width in inches.
        page_height_inches: Page height in inches.
        margin_top_inches: Top margin in inches.
        margin_bottom_inches: Bottom margin in inches.
        margin_left_inches: Left margin in inches.
        margin_right_inches: Right margin in inches.
        columns: Number of text columns for the section (minimum 1, e.g., 2 for IEEE).
        column_spacing_inches: Space between columns in inches (defaults to 0.25in when columns=2).
        line_between_columns: Show vertical divider line between columns (True/False).

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_set_page_layout
        # Mac JXA page setup values are in points; the tool contract is inches.
        def _pts(inches):
            return None if inches is None else inches * _PTS_PER_INCH

        return mac_set_page_layout(
            filename=filename, section_index=section_index, orientation=orientation,
            page_width=_pts(page_width_inches), page_height=_pts(page_height_inches),
            top_margin=_pts(margin_top_inches), bottom_margin=_pts(margin_bottom_inches),
            left_margin=_pts(margin_left_inches), right_margin=_pts(margin_right_inches),
        )

    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    if columns is not None and columns < 1:
        return json.dumps({"error": "columns must be at least 1"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if section_index < 1 or section_index > doc.Sections.Count:
            return json.dumps({
                "error": f"Section {section_index} out of range (1-{doc.Sections.Count})"
            })

        with undo_record(app, "MCP: Set Page Layout", doc):
            ps = doc.Sections(section_index).PageSetup
            changes = []

            if orientation is not None:
                # wdOrientPortrait=0, wdOrientLandscape=1
                if orientation.lower() == "landscape":
                    ps.Orientation = 1
                    changes.append("orientation=landscape")
                elif orientation.lower() == "portrait":
                    ps.Orientation = 0
                    changes.append("orientation=portrait")

            if page_width_inches is not None:
                ps.PageWidth = page_width_inches * _PTS_PER_INCH
                changes.append(f"width={page_width_inches}in")
            if page_height_inches is not None:
                ps.PageHeight = page_height_inches * _PTS_PER_INCH
                changes.append(f"height={page_height_inches}in")
            if margin_top_inches is not None:
                ps.TopMargin = margin_top_inches * _PTS_PER_INCH
                changes.append(f"margin_top={margin_top_inches}in")
            if margin_bottom_inches is not None:
                ps.BottomMargin = margin_bottom_inches * _PTS_PER_INCH
                changes.append(f"margin_bottom={margin_bottom_inches}in")
            if margin_left_inches is not None:
                ps.LeftMargin = margin_left_inches * _PTS_PER_INCH
                changes.append(f"margin_left={margin_left_inches}in")
            if margin_right_inches is not None:
                ps.RightMargin = margin_right_inches * _PTS_PER_INCH
                changes.append(f"margin_right={margin_right_inches}in")

            if columns is not None:
                ps.TextColumns.SetCount(columns)
                changes.append(f"columns={columns}")
            if column_spacing_inches is not None:
                ps.TextColumns.Spacing = column_spacing_inches * _PTS_PER_INCH
                changes.append(f"column_spacing={column_spacing_inches}in")
            elif columns == 2:
                ps.TextColumns.Spacing = 0.25 * _PTS_PER_INCH
                changes.append("column_spacing=0.25in")
            if line_between_columns is not None:
                ps.TextColumns.LineBetween = bool(line_between_columns)
                changes.append(f"line_between_columns={bool(line_between_columns)}")

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "section": section_index,
            "changes": changes,
        })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_add_header_footer(
    filename: str = None,
    section_index: int = 1,
    header_text: str = None,
    footer_text: str = None,
    header_alignment: str = "center",
    footer_alignment: str = "center",
    link_to_previous: Optional[bool] = None,
    different_first_page: Optional[bool] = None,
    header_image_path: Optional[str] = None,
    header_image_width_cm: Optional[float] = None,
    clear_existing: bool = False,
) -> str:
    """Add header and/or footer text or logo image to a section in an open Word document.

    Args:
        filename: Document name or path (None = active document).
        section_index: Section number (1-indexed).
        header_text: Text for the header. None = don't change.
        footer_text: Text for the footer. None = don't change.
        header_alignment: "left", "center", "right".
        footer_alignment: "left", "center", "right".
        link_to_previous: Link header/footer to previous section (True/False).
        different_first_page: Use a distinct first-page header/footer for this section.
        header_image_path: Optional image path to insert into the primary header (e.g., letterhead logo).
        header_image_width_cm: Optional width in centimeters for the inserted header image.
        clear_existing: Clear existing header/footer content before applying changes.

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_add_header_footer
        return mac_add_header_footer(filename=filename, section_index=section_index, header_text=header_text, footer_text=footer_text)

    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    abs_img_path = None
    if header_image_path:
        abs_img_path = os.path.abspath(header_image_path)
        if not os.path.isfile(abs_img_path):
            return json.dumps({"error": f"Header image file not found: {abs_img_path}"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if section_index < 1 or section_index > doc.Sections.Count:
            return json.dumps({
                "error": f"Section {section_index} out of range (1-{doc.Sections.Count})"
            })

        with undo_record(app, "MCP: Add Header/Footer", doc):
            align_map = {"left": 0, "center": 1, "right": 2}
            added = []

            section = doc.Sections(section_index)
            hdr = section.Headers(1)  # wdHeaderFooterPrimary = 1
            ftr = section.Footers(1)

            if different_first_page is not None:
                section.PageSetup.DifferentFirstPageHeaderFooter = -1 if different_first_page else 0
                added.append(f"different_first_page={bool(different_first_page)}")

            if link_to_previous is not None:
                hdr.LinkToPrevious = bool(link_to_previous)
                ftr.LinkToPrevious = bool(link_to_previous)
                added.append(f"link_to_previous={bool(link_to_previous)}")

            if clear_existing:
                if header_text is not None or abs_img_path is not None or footer_text is None:
                    hdr.Range.Text = ""
                if footer_text is not None or (header_text is None and abs_img_path is None):
                    ftr.Range.Text = ""

            if abs_img_path is not None:
                img_rng = hdr.Range
                img_rng.Collapse(1)
                ishp = img_rng.InlineShapes.AddPicture(
                    FileName=abs_img_path, LinkToFile=False, SaveWithDocument=True,
                )
                if header_image_width_cm is not None:
                    ishp.LockAspectRatio = -1
                    ishp.Width = float(header_image_width_cm) * _PT_PER_CM
                added.append("header_image")

            if header_text is not None:
                if abs_img_path is not None:
                    if header_text:
                        hdr.Range.InsertAfter(f"\t{header_text}")
                else:
                    hdr.Range.Text = header_text
                hdr.Range.ParagraphFormat.Alignment = align_map.get(
                    header_alignment.lower(), 1
                )
                added.append("header")

            if footer_text is not None:
                ftr.Range.Text = footer_text
                ftr.Range.ParagraphFormat.Alignment = align_map.get(
                    footer_alignment.lower(), 1
                )
                added.append("footer")

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "section": section_index,
            "added": added,
        }, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_add_header_footer")


async def word_live_add_page_numbers(
    filename: str = None,
    section_index: int = 1,
    position: str = "footer",
    alignment: str = "center",
    prefix: str = "",
    suffix: str = "",
    include_total: bool = False,
    number_style: Optional[str] = None,
    restart_numbering: Optional[bool] = None,
    starting_number: Optional[int] = None,
    remove: bool = False,
) -> str:
    """Add, configure, or remove page numbers in header or footer in an open Word document.

    Args:
        filename: Document name or path (None = active document).
        section_index: Section number (1-indexed).
        position: "header" or "footer".
        alignment: "left", "center", "right".
        prefix: Text before page number.
        suffix: Text after page number.
        include_total: If True, adds " / N" after page number.
        number_style: Optional style: "arabic", "lower_roman", "upper_roman",
            "lower_letter", or "upper_letter".
        restart_numbering: Restart page numbering at this section (True/False).
        starting_number: Explicit starting page number for this section.
        remove: If True, remove page numbers and PAGE/NUMPAGES fields from the target header/footer.

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_add_page_numbers
        return mac_add_page_numbers(filename=filename, section_index=section_index, position=position, alignment=alignment, prefix=prefix, suffix=suffix, include_total=include_total)

    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    num_style_map = {
        "arabic": 0,        # wdPageNumberStyleArabic
        "upper_roman": 1,   # wdPageNumberStyleUppercaseRoman
        "lower_roman": 2,   # wdPageNumberStyleLowercaseRoman
        "upper_letter": 3,  # wdPageNumberStyleUppercaseLetter
        "lower_letter": 4,  # wdPageNumberStyleLowercaseLetter
    }
    if number_style is not None and number_style.lower() not in num_style_map:
        return json.dumps({"error": f"Invalid number_style '{number_style}'. Use: {list(num_style_map.keys())}"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if section_index < 1 or section_index > doc.Sections.Count:
            return json.dumps({
                "error": f"Section {section_index} out of range (1-{doc.Sections.Count})"
            })

        with undo_record(app, "MCP: Add Page Numbers", doc):
            align_map = {"left": 0, "center": 1, "right": 2}
            pn_alignment = align_map.get(alignment.lower(), 1)

            section = doc.Sections(section_index)
            target = section.Headers(1) if position == "header" else section.Footers(1)
            pns = target.PageNumbers

            if remove:
                for idx in range(pns.Count, 0, -1):
                    pns(idx).Delete()
                for idx in range(target.Range.Fields.Count, 0, -1):
                    fld = target.Range.Fields(idx)
                    if getattr(fld, "Type", None) in (33, 26):  # wdFieldPage, wdFieldNumPages
                        fld.Delete()
                return json.dumps({
                    "success": True,
                    "document": doc.Name,
                    "section": section_index,
                    "position": position,
                    "removed": True,
                })

            if number_style is not None:
                pns.NumberStyle = num_style_map[number_style.lower()]
            if restart_numbering is not None:
                pns.RestartNumberingAtSection = bool(restart_numbering)
            if starting_number is not None:
                if restart_numbering is None:
                    pns.RestartNumberingAtSection = True
                pns.StartingNumber = int(starting_number)

            pns.Add(PageNumberAlignment=pn_alignment)

            if prefix or suffix or include_total:
                rng = target.Range
                rng.Delete()

                if prefix:
                    rng.InsertAfter(prefix)

                rng.Collapse(0)
                app.Selection.GoTo(What=1, Name=str(section_index))
                field_range = target.Range
                field_range.Collapse(0)
                doc.Fields.Add(Range=field_range, Type=33)  # wdFieldPage

                if include_total:
                    end_range = target.Range
                    end_range.Collapse(0)
                    end_range.InsertAfter(" / ")
                    end_range = target.Range
                    end_range.Collapse(0)
                    doc.Fields.Add(Range=end_range, Type=26)  # wdFieldNumPages

                if suffix:
                    end_range = target.Range
                    end_range.Collapse(0)
                    end_range.InsertAfter(suffix)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "section": section_index,
            "position": position,
            "alignment": alignment,
            "include_total": include_total,
            "number_style": number_style,
            "starting_number": starting_number,
        })

    except Exception as e:
        return format_error_json(e, context="word_live_add_page_numbers")


async def word_live_add_section_break(
    filename: str = None,
    break_type: str = "new_page",
) -> str:
    """Add a section break to an open Word document.

    Args:
        filename: Document name or path (None = active document).
        break_type: "new_page", "continuous", "even_page", "odd_page".

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_add_section_break
        return mac_add_section_break(filename=filename, break_type=break_type)

    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        # wdSectionBreakNextPage=2, Continuous=3, EvenPage=4, OddPage=5
        type_map = {
            "new_page": 2,
            "continuous": 3,
            "even_page": 4,
            "odd_page": 5,
        }

        if break_type not in type_map:
            return json.dumps({
                "error": f"Invalid break_type: {break_type}. Use: {list(type_map.keys())}"
            })

        with undo_record(app, "MCP: Add Section Break", doc):
            # Insert at end of document
            end_pos = doc.Content.End - 1
            rng = doc.Range(end_pos, end_pos)
            rng.InsertBreak(Type=type_map[break_type])

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "break_type": break_type,
            "total_sections": doc.Sections.Count,
        })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_set_paragraph_spacing(
    filename: str = None,
    paragraph_index: int = None,
    start_paragraph: int = None,
    end_paragraph: int = None,
    space_before_pt: float = None,
    space_after_pt: float = None,
    line_spacing: float = None,
    line_spacing_rule: str = None,
    keep_with_next: bool = None,
    keep_together: bool = None,
    alignment: str = None,
    left_indent_cm: Optional[float] = None,
    right_indent_cm: Optional[float] = None,
    first_line_indent_cm: Optional[float] = None,
    tab_stops: Optional[List[Dict[str, Any]]] = None,
    clear_existing_tabs: bool = False,
    operations: Optional[List[Dict[str, Any]]] = None,
    suppress_screen_update: bool = True,
) -> str:
    """Set paragraph spacing, indentation, tab stops, and layout properties in an open Word document.

    Supports single-range mode and batch mode (`operations` list executed in a single
    undo record with optional `app.ScreenUpdating = False`).
    If `line_spacing_rule` is `"single"`, `"1.5"`/`"1.5_lines"`, or `"double"`, only
    `LineSpacingRule` is set and numeric `line_spacing` is ignored so Word does not
    collapse lines to `1.0 pt`. Otherwise, if `0 < line_spacing <= 5.0` and
    `line_spacing_rule` is None or `"multiple"`, `line_spacing` is treated as a line
    multiplier (`line_spacing * 12.0` pt, e.g., `1.5` -> `18.0` pt); values `> 5.0`
    are applied as points directly.

    Args:
        filename: Document name or path (None = active document).
        paragraph_index: Single paragraph (1-indexed). Ignored if start/end given.
        start_paragraph: Start of range (1-indexed, inclusive).
        end_paragraph: End of range (1-indexed, inclusive).
        space_before_pt: Space before paragraph in points.
        space_after_pt: Space after paragraph in points.
        line_spacing: Line multiplier (<=5.0 for multiple/auto) or value in points (>5.0 / exact / at_least).
        line_spacing_rule: "single", "1.5" / "1.5_lines", "double", "at_least", "exactly", or "multiple".
        keep_with_next: Keep paragraph with next paragraph on same page (True/False).
        keep_together: Keep all lines of paragraph on same page (True/False).
        alignment: Paragraph alignment - "left", "center", "right", "justify".
        left_indent_cm: Left indentation in centimeters.
        right_indent_cm: Right indentation in centimeters.
        first_line_indent_cm: First-line indentation in centimeters (negative for hanging indent).
        tab_stops: Optional list of tab stop dicts: `{"position_cm": float, "alignment": ..., "leader": ...}`.
        clear_existing_tabs: Clear existing custom tab stops on target paragraphs before adding new ones.
        operations: Optional list of spacing/indent/tab operation dicts for batch execution (Windows).
        suppress_screen_update: Temporarily disable `app.ScreenUpdating` during batch execution (default True).

    Returns:
        JSON with count of affected paragraphs.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_set_paragraph_spacing
        return mac_set_paragraph_spacing(filename=filename, paragraph_index=paragraph_index, start_paragraph=start_paragraph, end_paragraph=end_paragraph, space_before=space_before_pt, space_after=space_after_pt, line_spacing=line_spacing, keep_with_next=keep_with_next, keep_together=keep_together, alignment=alignment)

    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        total = doc.Paragraphs.Count

        rule_map = {
            "single": 0,
            "1.5": 1,
            "1.5_lines": 1,
            "double": 2,
            "at_least": 3,
            "exactly": 4,
            "exact": 4,
            "multiple": 5,
        }
        preset_rules = {"single", "1.5", "1.5_lines", "double"}
        align_map = {"left": 0, "center": 1, "right": 2, "justify": 3}
        tab_align_map = {"left": 0, "center": 1, "right": 2, "decimal": 3}
        tab_leader_map = {"none": 0, "dots": 1, "dashes": 2}

        def _apply_spacing(pf, op: Dict[str, Any]) -> None:
            if op.get("space_before_pt") is not None:
                pf.SpaceBefore = op["space_before_pt"]
            if op.get("space_after_pt") is not None:
                pf.SpaceAfter = op["space_after_pt"]
            op_rule_raw = op.get("line_spacing_rule")
            op_rule = op_rule_raw.strip().lower() if isinstance(op_rule_raw, str) else None
            op_ls = op.get("line_spacing")
            if op_rule in preset_rules:
                # Preset rules ignore numeric line_spacing to prevent Word from flipping to 1.0 pt Exactly.
                pf.LineSpacingRule = rule_map[op_rule]
            elif op_ls is not None and 0 < float(op_ls) <= 5.0 and op_rule in (None, "multiple"):
                pf.LineSpacingRule = 5  # wdLineSpaceMultiple
                pf.LineSpacing = float(op_ls) * 12.0
            else:
                if op_rule is not None and op_rule in rule_map:
                    pf.LineSpacingRule = rule_map[op_rule]
                if op_ls is not None:
                    pf.LineSpacing = float(op_ls)
            if op.get("keep_with_next") is not None:
                pf.KeepWithNext = op["keep_with_next"]
            if op.get("keep_together") is not None:
                pf.KeepTogether = op["keep_together"]
            op_align = op.get("alignment")
            if op_align is not None and op_align in align_map:
                pf.Alignment = align_map[op_align]
            if op.get("left_indent_cm") is not None:
                pf.LeftIndent = float(op["left_indent_cm"]) * _PT_PER_CM
            if op.get("right_indent_cm") is not None:
                pf.RightIndent = float(op["right_indent_cm"]) * _PT_PER_CM
            if op.get("first_line_indent_cm") is not None:
                pf.FirstLineIndent = float(op["first_line_indent_cm"]) * _PT_PER_CM
            if op.get("clear_existing_tabs"):
                pf.TabStops.ClearAll()
            op_tabs = op.get("tab_stops")
            if op_tabs:
                for ts in op_tabs:
                    pos_pt = float(ts["position_cm"]) * _PT_PER_CM
                    t_align = tab_align_map.get(str(ts.get("alignment", "left")).lower(), 0)
                    t_leader = tab_leader_map.get(str(ts.get("leader", "none")).lower(), 0)
                    pf.TabStops.Add(Position=pos_pt, Alignment=t_align, Leader=t_leader)

        if operations is not None:
            if not isinstance(operations, list) or not operations:
                return json.dumps({"error": "operations must be a non-empty list of dicts"})
            count = 0
            with undo_record(app, "MCP: Batch Set Paragraph Spacing", doc):
                if suppress_screen_update:
                    app.ScreenUpdating = False
                try:
                    for idx, op in enumerate(operations):
                        sp = op.get("start_paragraph", op.get("paragraph_index"))
                        ep = op.get("end_paragraph", sp)
                        if sp is None:
                            return json.dumps({"error": f"operations[{idx}] requires start_paragraph"})
                        if sp < 1 or ep > total or ep < sp:
                            return json.dumps({"error": f"operations[{idx}] range {sp}-{ep} out of bounds (1-{total})"})
                        for i in range(sp, ep + 1):
                            _apply_spacing(doc.Paragraphs(i).Format, op)
                            count += 1
                finally:
                    if suppress_screen_update:
                        app.ScreenUpdating = True
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "operations_executed": len(operations),
                "paragraphs_affected": count,
            })

        # Determine range of paragraphs (1-indexed)
        if start_paragraph is not None and end_paragraph is not None:
            indices = range(max(1, start_paragraph), min(end_paragraph + 1, total + 1))
        elif paragraph_index is not None:
            if paragraph_index < 1 or paragraph_index > total:
                return json.dumps({
                    "error": f"paragraph_index {paragraph_index} out of range (1-{total})"
                })
            indices = [paragraph_index]
        else:
            indices = range(1, total + 1)

        single_op = {
            "space_before_pt": space_before_pt,
            "space_after_pt": space_after_pt,
            "line_spacing": line_spacing,
            "line_spacing_rule": line_spacing_rule,
            "keep_with_next": keep_with_next,
            "keep_together": keep_together,
            "alignment": alignment,
            "left_indent_cm": left_indent_cm,
            "right_indent_cm": right_indent_cm,
            "first_line_indent_cm": first_line_indent_cm,
            "tab_stops": tab_stops,
            "clear_existing_tabs": clear_existing_tabs,
        }

        with undo_record(app, "MCP: Set Paragraph Spacing", doc):
            count = 0
            for i in indices:
                _apply_spacing(doc.Paragraphs(i).Format, single_op)
                count += 1

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "paragraphs_affected": count,
        })

    except Exception as e:
        return format_error_json(e, context="word_live_set_paragraph_spacing")


async def word_live_manage_sections(
    filename: Optional[str] = None,
    action: str = "list",
    section_index: Optional[int] = None,
    keep_indices: Optional[List[int]] = None,
    paragraph_index: Optional[int] = None,
    break_type: str = "next_page",
) -> str:
    """[Windows only] List, insert, or delete section breaks in an open Word document."""
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_manage_sections is not yet implemented on macOS"})
    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    act = (action or "list").lower()
    if act not in ("list", "insert_break", "delete_break", "keep_only"):
        return json.dumps({"error": f"Invalid action '{action}'. Use: list, insert_break, delete_break, keep_only"})

    type_map = {
        "next_page": 2,
        "new_page": 2,
        "continuous": 3,
        "even_page": 4,
        "odd_page": 5,
    }
    if act == "insert_break" and break_type.lower() not in type_map:
        return json.dumps({"error": f"Invalid break_type '{break_type}'. Use: next_page, continuous, even_page, odd_page"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)
        total_sections = doc.Sections.Count

        if act == "list":
            items = []
            for idx in range(1, total_sections + 1):
                sec = doc.Sections(idx)
                ps = sec.PageSetup
                items.append({
                    "index": idx,
                    "char_start": sec.Range.Start,
                    "char_end": sec.Range.End,
                    "orientation": "landscape" if getattr(ps, "Orientation", 0) == 1 else "portrait",
                    "link_to_previous_header": bool(getattr(sec.Headers(1), "LinkToPrevious", True)),
                    "link_to_previous_footer": bool(getattr(sec.Footers(1), "LinkToPrevious", True)),
                })
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "sections": items,
                "count": len(items),
            }, ensure_ascii=False)

        if act == "insert_break":
            if paragraph_index is not None:
                if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                    return json.dumps({"error": f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})"})
                rng = doc.Paragraphs(paragraph_index).Range.Duplicate
                rng.Collapse(1)
            else:
                rng = app.Selection.Range.Duplicate
                rng.Collapse(1)
            with undo_record(app, "MCP: Insert Section Break", doc):
                rng.InsertBreak(Type=type_map[break_type.lower()])
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "insert_break",
                "break_type": break_type,
                "total_sections": doc.Sections.Count,
            }, ensure_ascii=False)

        if total_sections <= 1:
            return json.dumps({"error": "Document has only 1 section; no section breaks to delete"})

        if act == "delete_break":
            if section_index is None or section_index < 1 or section_index >= total_sections:
                return json.dumps({"error": f"section_index {section_index} out of range (1-{total_sections - 1})"})
            with undo_record(app, "MCP: Delete Section Break", doc):
                pos = doc.Sections(section_index).Range.End - 1
                doc.Range(pos, pos + 1).Delete()
            return json.dumps({
                "success": True,
                "document": doc.Name,
                "action": "delete_break",
                "deleted_break_index": section_index,
                "total_sections": doc.Sections.Count,
            }, ensure_ascii=False)

        # act == "keep_only"
        keep_set = set(int(x) for x in (keep_indices or []))
        deleted = []
        with undo_record(app, "MCP: Keep Only Section Breaks", doc):
            for idx in range(total_sections - 1, 0, -1):
                if idx not in keep_set:
                    pos = doc.Sections(idx).Range.End - 1
                    doc.Range(pos, pos + 1).Delete()
                    deleted.append(idx)
        return json.dumps({
            "success": True,
            "document": doc.Name,
            "action": "keep_only",
            "kept_breaks": sorted(keep_set),
            "deleted_breaks": deleted,
            "total_sections": doc.Sections.Count,
        }, ensure_ascii=False)

    except Exception as e:
        return format_error_json(e, context="word_live_manage_sections")


async def word_live_add_bookmark(
    filename: str = None,
    paragraph_index: int = 1,
    bookmark_name: str = "",
) -> str:
    """Add a named bookmark at a paragraph in an open Word document.

    Args:
        filename: Document name or path (None = active document).
        paragraph_index: Paragraph to bookmark (1-indexed).
        bookmark_name: Bookmark name (alphanumeric + underscore, no spaces).

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_add_bookmark
        return mac_add_bookmark(filename=filename, paragraph_index=paragraph_index, bookmark_name=bookmark_name)

    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    if not bookmark_name:
        return json.dumps({"error": "bookmark_name is required"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return json.dumps({
                "error": f"paragraph_index {paragraph_index} out of range (1-{doc.Paragraphs.Count})"
            })

        with undo_record(app, "MCP: Add Bookmark", doc):
            rng = doc.Paragraphs(paragraph_index).Range
            doc.Bookmarks.Add(bookmark_name, rng)

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "bookmark_name": bookmark_name,
            "paragraph_index": paragraph_index,
        })

    except Exception as e:
        return json.dumps({"error": describe_error(e)})


async def word_live_add_watermark(
    filename: str = None,
    text: str = "TASLAK",
    font_size: int = 72,
    font_color: str = "C0C0C0",
    rotation: int = -45,
    section_index: int = 1,
) -> str:
    """[Windows only] Add a diagonal text watermark to an open Word document.

    Args:
        filename: Document name or path (None = active document).
        text: Watermark text (e.g. "TASLAK", "DRAFT", "GİZLİ").
        font_size: Font size in points.
        font_color: Hex color without # (e.g. "C0C0C0").
        rotation: Rotation angle in degrees (e.g. -45).
        section_index: Section number (1-indexed).

    Returns:
        JSON with result info.
    """
    if _MAC_AVAILABLE:
        return json.dumps({"error": "word_live_add_watermark is not yet implemented on macOS"})

    if sys.platform != "win32":
        return json.dumps({"error": "Live layout tools are only available on Windows"})

    try:
        from word_document_server.core.word_com import get_word_app, find_document, undo_record

        app = get_word_app()
        doc = find_document(app, filename)

        if section_index < 1 or section_index > doc.Sections.Count:
            return json.dumps({
                "error": f"Section {section_index} out of range (1-{doc.Sections.Count})"
            })

        with undo_record(app, "MCP: Add Watermark", doc):
            section = doc.Sections(section_index)
            header = section.Headers(1)  # wdHeaderFooterPrimary

            # Parse color
            c = font_color.lstrip("#")
            r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
            rgb_color = r + (g << 8) + (b << 16)

            # AddTextEffect(PresetTextEffect, Text, FontName, FontSize,
            #               FontBold, FontItalic, Left, Top)
            # COM requires positional args
            shape = header.Shapes.AddTextEffect(
                0, text, "Calibri", font_size, False, False, 0, 0
            )

            # Configure shape
            shape.Fill.ForeColor.RGB = rgb_color
            shape.Fill.Transparency = 0.5
            shape.Line.Visible = False  # msoFalse
            shape.Rotation = rotation
            shape.LockAspectRatio = False

            # Position relative to page center
            # msoRelativeHorizontalPositionMargin = 0
            # msoRelativeVerticalPositionMargin = 0
            shape.RelativeHorizontalPosition = 0
            shape.RelativeVerticalPosition = 0
            shape.Left = -999995  # wdShapeCenter (magic value for centering)
            shape.Top = -999995  # wdShapeCenter

            # Send behind text
            shape.WrapFormat.Type = 3  # wdWrapBehind
            shape.WrapFormat.AllowOverlap = True

        return json.dumps({
            "success": True,
            "document": doc.Name,
            "text": text,
            "font_size": font_size,
            "color": font_color,
            "rotation": rotation,
            "section": section_index,
        }, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})
