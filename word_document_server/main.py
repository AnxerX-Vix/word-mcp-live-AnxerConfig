"""
Main entry point for the Word Document MCP Server.
Acts as the central controller for the MCP server that handles Word document operations.
Supports multiple transports: stdio, sse, and streamable-http using standalone FastMCP.
"""

import os
import sys
from typing import Any, Dict, List, Optional, Union
from dotenv import load_dotenv

# Load environment variables from .env file. This must run before anything
# imports word_document_server.defaults, which reads MCP_AUTHOR at import time.
print("Loading configuration from .env file...", file=sys.stderr)
load_dotenv()
from word_document_server.defaults import DEFAULT_AUTHOR, DEFAULT_INITIALS
from word_document_server import __version__
# Set required environment variable for FastMCP 2.8.1+
os.environ.setdefault('FASTMCP_LOG_LEVEL', 'INFO')
from fastmcp import FastMCP
from mcp.types import ToolAnnotations
from word_document_server.tools import (
    document_tools,
    content_tools,
    format_tools,
    protection_tools,
    footnote_tools,
    extended_document_tools,
    comment_tools,
    comment_write_tools,
    hyperlink_tools,
    tracked_changes_tools,
    live_tools,
    live_read_tools,
    live_layout_tools,
    screen_capture_tools,
    layout_tools,
)
from word_document_server.tools.content_tools import replace_paragraph_block_below_header_tool
from word_document_server.tools.content_tools import replace_block_between_manual_anchors_tool


# ---------------------------------------------------------------------------
# Live (COM / JXA) tools: run off the event loop on one dedicated thread.
# The tool bodies are synchronous COM calls inside `async def`, so awaiting
# them on the loop blocks every other request (pings, cancellations, other
# tools). One worker keeps COM single-apartment and serialises Word access.
# ---------------------------------------------------------------------------
import asyncio
import functools
import json as _json
import threading
from concurrent.futures import ThreadPoolExecutor
from fastmcp.exceptions import ToolError


def _com_thread_init():
    if sys.platform == "win32":
        import pythoncom
        pythoncom.CoInitialize()


_LIVE_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="word-live",
                                    initializer=_com_thread_init)
_on_live_thread = threading.local()


def _raise_if_error(result):
    """Turn the tools' {"error": ...} JSON into an MCP isError result (same text)."""
    if isinstance(result, str) and result.startswith('{"error"'):
        try:
            payload = _json.loads(result)
        except ValueError:
            return result
        if isinstance(payload, dict) and "error" in payload and not payload.get("success"):
            raise ToolError(result)
    return result


def _offload(fn):
    @functools.wraps(fn)
    async def wrapper(*args, **kwargs):
        if getattr(_on_live_thread, "active", False):  # nested call from another live tool
            return await fn(*args, **kwargs)

        def run():
            _on_live_thread.active = True
            try:
                return asyncio.run(fn(*args, **kwargs))
            finally:
                _on_live_thread.active = False

        result = await asyncio.get_running_loop().run_in_executor(_LIVE_EXECUTOR, run)
        return _raise_if_error(result)
    return wrapper


for _mod in (live_tools, live_read_tools, live_layout_tools, screen_capture_tools):
    for _name in dir(_mod):
        _obj = getattr(_mod, _name)
        if _name.startswith("word_") and asyncio.iscoroutinefunction(_obj):
            setattr(_mod, _name, _offload(_obj))

def get_transport_config():
    """
    Get transport configuration from environment variables.
    
    Returns:
        dict: Transport configuration with type, host, port, and other settings
    """
    # Default configuration
    config = {
        'transport': 'stdio',  # Default to stdio for backward compatibility
        'host': '0.0.0.0',
        'port': 8000,
        'path': '/mcp',
        'sse_path': '/sse'
    }
    
    # Override with environment variables if provided
    transport = os.getenv('MCP_TRANSPORT', 'stdio').lower()
    print(f"Transport: {transport}", file=sys.stderr)
    # Validate transport type
    valid_transports = ['stdio', 'streamable-http', 'sse']
    if transport not in valid_transports:
        print(f"Warning: Invalid transport '{transport}'. Falling back to 'stdio'.", file=sys.stderr)
        transport = 'stdio'
    
    config['transport'] = transport
    config['host'] = os.getenv('MCP_HOST', config['host'])
    # Use PORT from Render if available, otherwise fall back to MCP_PORT or default
    config['port'] = int(os.getenv('PORT', os.getenv('MCP_PORT', config['port'])))
    config['path'] = os.getenv('MCP_PATH', config['path'])
    config['sse_path'] = os.getenv('MCP_SSE_PATH', config['sse_path'])
    
    return config


def setup_logging(debug_mode):
    """
    Setup logging based on debug mode.
    
    Args:
        debug_mode (bool): Whether to enable debug logging
    """
    import logging
    
    if debug_mode:
        logging.basicConfig(
            level=logging.DEBUG,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
        print("Debug logging enabled", file=sys.stderr)
    else:
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )


# Initialize FastMCP server
mcp = FastMCP("Word Document Server", version=__version__)


def register_tools():
    """Register all tools with the MCP server using FastMCP decorators."""
    live_only = os.getenv("MCP_LIVE_ONLY", "").strip().lower() in ("1", "true", "yes")
    _orig_tool = mcp.tool

    if live_only:
        def _live_only_tool(*t_args, **t_kwargs):
            base_dec = _orig_tool(*t_args, **t_kwargs)

            def _wrap(fn):
                if fn.__name__.startswith("word_live_") or fn.__name__ == "word_screen_capture":
                    return base_dec(fn)
                return fn

            return _wrap

        mcp.tool = _live_only_tool

    try:
        _register_all_tools()
    finally:
        mcp.tool = _orig_tool


def _register_all_tools():
    """Inner registration body wrapped by register_tools()."""
    
    # Document tools (create, copy, info, etc.)
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Create Word Document",
            destructiveHint=True,
        ),
    )
    def create_document(filename: str, title: str = None, author: str = None):
        """Create a new Word document with optional metadata."""
        return document_tools.create_document(filename, title, author)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Copy Word Document",
            destructiveHint=True,
        ),
    )
    def copy_document(source_filename: str, destination_filename: str = None):
        """Create a copy of a Word document."""
        return document_tools.copy_document(source_filename, destination_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document Info",
            readOnlyHint=True,
        ),
    )
    def get_document_info(filename: str):
        """Get information about a Word document."""
        return document_tools.get_document_info(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document Text",
            readOnlyHint=True,
        ),
    )
    def get_document_text(filename: str, show_revisions: bool = False):
        """Extract all text from a Word document.

        By default returns the effective final text (insertions applied,
        deletions removed).  Set show_revisions=True to get inline redline
        markup where deletions appear as [-deleted-] and insertions as
        {+inserted+}."""
        return document_tools.get_document_text(filename, show_revisions=show_revisions)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document Outline",
            readOnlyHint=True,
        ),
    )
    def get_document_outline(filename: str):
        """Get the structure of a Word document."""
        return document_tools.get_document_outline(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="List Available Documents",
            readOnlyHint=True,
        ),
    )
    def list_available_documents(directory: str = "."):
        """List all .docx files in the specified directory."""
        return document_tools.list_available_documents(directory)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Document XML",
            readOnlyHint=True,
        ),
    )
    def get_document_xml(filename: str):
        """Get the raw XML structure of a Word document."""
        return document_tools.get_document_xml_tool(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Insert Header Near Text",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def insert_header_near_text(filename: str, target_text: str = None, header_title: str = None, position: str = 'after', header_style: str = 'Heading 1', target_paragraph_index: int = None):
        """Insert a header (with specified style) before or after the target paragraph. Specify by text or paragraph index. Args: filename (str), target_text (str, optional), header_title (str), position ('before' or 'after'), header_style (str, default 'Heading 1'), target_paragraph_index (int, optional)."""
        return content_tools.insert_header_near_text_tool(filename, target_text, header_title, position, header_style, target_paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Insert Line Near Text",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def insert_line_or_paragraph_near_text(filename: str, target_text: str = None, line_text: str = None, position: str = 'after', line_style: str = None, target_paragraph_index: int = None):
        """
        Insert a new line or paragraph (with specified or matched style) before or after the target paragraph. Specify by text or paragraph index. Args: filename (str), target_text (str, optional), line_text (str), position ('before' or 'after'), line_style (str, optional), target_paragraph_index (int, optional).
        """
        return content_tools.insert_line_or_paragraph_near_text_tool(filename, target_text, line_text, position, line_style, target_paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Insert List Near Text",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def insert_numbered_list_near_text(filename: str, target_text: str = None, list_items: list[str] = None, position: str = 'after', target_paragraph_index: int = None, bullet_type: str = 'bullet'):
        """Insert a bulleted or numbered list before or after the target paragraph. Specify by text or paragraph index. Args: filename (str), target_text (str, optional), list_items (list of str), position ('before' or 'after'), target_paragraph_index (int, optional), bullet_type ('bullet' for bullets or 'number' for numbered lists, default: 'bullet')."""
        return content_tools.insert_numbered_list_near_text_tool(filename, target_text, list_items, position, target_paragraph_index, bullet_type)
    # Content tools (paragraphs, headings, tables, etc.)
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Paragraph",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_paragraph(filename: str, text: str, style: str = None,
                      font_name: str = None, font_size: int = None,
                      bold: bool = None, italic: bool = None, color: str = None):
        """Add a paragraph to a Word document with optional formatting.

        Args:
            filename: Path to Word document
            text: Paragraph text content
            style: Optional paragraph style name
            font_name: Font family (e.g., 'Helvetica', 'Times New Roman')
            font_size: Font size in points (e.g., 14, 36)
            bold: Make text bold
            italic: Make text italic
            color: Text color as hex RGB (e.g., '000000')
        """
        return content_tools.add_paragraph(filename, text, style, font_name, font_size, bold, italic, color)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Heading",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_heading(filename: str, text: str, level: int = 1,
                    font_name: str = None, font_size: int = None,
                    bold: bool = None, italic: bool = None, border_bottom: bool = False):
        """Add a heading to a Word document with optional formatting.

        Args:
            filename: Path to Word document
            text: Heading text
            level: Heading level (1-9)
            font_name: Font family (e.g., 'Helvetica')
            font_size: Font size in points (e.g., 14)
            bold: Make heading bold
            italic: Make heading italic
            border_bottom: Add bottom border (for section headers)
        """
        return content_tools.add_heading(filename, text, level, font_name, font_size, bold, italic, border_bottom)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Picture",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_picture(filename: str, image_path: str, width: float = None):
        """Add an image to a Word document."""
        return content_tools.add_picture(filename, image_path, width)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Table",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_table(filename: str, rows: int, cols: int, data: list[list[str]] = None):
        """Add a table to a Word document."""
        return content_tools.add_table(filename, rows, cols, data)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Page Break",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_page_break(filename: str):
        """Add a page break to the document."""
        return content_tools.add_page_break(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Delete Paragraph",
            destructiveHint=True,
        ),
    )
    def delete_paragraph(filename: str, paragraph_index: int):
        """Delete a paragraph from a document."""
        return content_tools.delete_paragraph(filename, paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Search and Replace",
            destructiveHint=True,
        ),
    )
    def search_and_replace(filename: str, find_text: str, replace_text: str):
        """Search for text and replace all occurrences."""
        return content_tools.search_and_replace(filename, find_text, replace_text)
    
    # Format tools (styling, text formatting, etc.)
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Create Custom Style",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def create_custom_style(filename: str, style_name: str, bold: bool = None,
                          italic: bool = None, font_size: int = None,
                          font_name: str = None, color: str = None,
                          base_style: str = None):
        """Create a custom style in the document."""
        return format_tools.create_custom_style(
            filename, style_name, bold, italic, font_size, font_name, color, base_style
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Format Text",
            readOnlyHint=False,
            destructiveHint=False,
        ),
        description=format_tools.format_text.__doc__,
    )
    def format_text(filename: str, paragraph_index: int, start_pos: int, end_pos: int,
                   bold: bool = None, italic: bool = None, underline: bool = None,
                   color: str = None, font_size: int = None, font_name: str = None):
        return format_tools.format_text(
            filename, paragraph_index, start_pos, end_pos, bold, italic,
            underline, color, font_size, font_name
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Format Table",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def format_table(filename: str, table_index: int, has_header_row: bool = None,
                    border_style: str = None, shading: list[str] = None):
        """Format a table with borders, shading, and structure."""
        return format_tools.format_table(filename, table_index, has_header_row, border_style, shading)
    
    # New table cell shading tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Table Cell Shading",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def set_table_cell_shading(filename: str, table_index: int, row_index: int,
                              col_index: int, fill_color: str, pattern: str = "clear"):
        """Apply shading/filling to a specific table cell."""
        return format_tools.set_table_cell_shading(filename, table_index, row_index, col_index, fill_color, pattern)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Apply Alternating Row Colors",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def apply_table_alternating_rows(filename: str, table_index: int,
                                   color1: str = "FFFFFF", color2: str = "F2F2F2"):
        """Apply alternating row colors to a table for better readability."""
        return format_tools.apply_table_alternating_rows(filename, table_index, color1, color2)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Highlight Table Header",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def highlight_table_header(filename: str, table_index: int,
                             header_color: str = "4472C4", text_color: str = "FFFFFF"):
        """Apply special highlighting to table header row."""
        return format_tools.highlight_table_header(filename, table_index, header_color, text_color)
    
    # Cell merging tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Merge Table Cells",
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def merge_table_cells(filename: str, table_index: int, start_row: int, start_col: int,
                        end_row: int, end_col: int):
        """Merge cells in a rectangular area of a table."""
        return format_tools.merge_table_cells(filename, table_index, start_row, start_col, end_row, end_col)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Merge Cells Horizontally",
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def merge_table_cells_horizontal(filename: str, table_index: int, row_index: int,
                                   start_col: int, end_col: int):
        """Merge cells horizontally in a single row."""
        return format_tools.merge_table_cells_horizontal(filename, table_index, row_index, start_col, end_col)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Merge Cells Vertically",
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def merge_table_cells_vertical(filename: str, table_index: int, col_index: int,
                                 start_row: int, end_row: int):
        """Merge cells vertically in a single column."""
        return format_tools.merge_table_cells_vertical(filename, table_index, col_index, start_row, end_row)
    
    # Cell alignment tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Cell Alignment",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def set_table_cell_alignment(filename: str, table_index: int, row_index: int, col_index: int,
                               horizontal: str = "left", vertical: str = "top"):
        """Set text alignment for a specific table cell."""
        return format_tools.set_table_cell_alignment(filename, table_index, row_index, col_index, horizontal, vertical)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Table Alignment",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def set_table_alignment_all(filename: str, table_index: int,
                              horizontal: str = "left", vertical: str = "top"):
        """Set text alignment for all cells in a table."""
        return format_tools.set_table_alignment_all(filename, table_index, horizontal, vertical)
    
    # Protection tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Protect Document",
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def protect_document(filename: str, password: str):
        """Add password protection to a Word document."""
        return protection_tools.protect_document(filename, password)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Unprotect Document",
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def unprotect_document(filename: str, password: str):
        """Remove password protection from a Word document."""
        return protection_tools.unprotect_document(filename, password)
    
    # Footnote tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_footnote_to_document(filename: str, paragraph_index: int, footnote_text: str):
        """Add a footnote to a specific paragraph in a Word document."""
        return footnote_tools.add_footnote_to_document(filename, paragraph_index, footnote_text)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote After Text",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_footnote_after_text(filename: str, search_text: str, footnote_text: str,
                               output_filename: str = None):
        """Add a footnote after specific text with proper superscript formatting.
        This enhanced function ensures footnotes display correctly as superscript."""
        return footnote_tools.add_footnote_after_text(filename, search_text, footnote_text, output_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote Before Text",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_footnote_before_text(filename: str, search_text: str, footnote_text: str,
                                output_filename: str = None):
        """Add a footnote before specific text with proper superscript formatting.
        This enhanced function ensures footnotes display correctly as superscript."""
        return footnote_tools.add_footnote_before_text(filename, search_text, footnote_text, output_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote Enhanced",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_footnote_enhanced(filename: str, paragraph_index: int, footnote_text: str,
                             output_filename: str = None):
        """Enhanced footnote addition with guaranteed superscript formatting.
        Adds footnote at the end of a specific paragraph with proper style handling."""
        return footnote_tools.add_footnote_enhanced(filename, paragraph_index, footnote_text, output_filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Endnote",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_endnote_to_document(filename: str, paragraph_index: int, endnote_text: str):
        """Add an endnote to a specific paragraph in a Word document."""
        return footnote_tools.add_endnote_to_document(filename, paragraph_index, endnote_text)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Customize Footnote Style",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def customize_footnote_style(filename: str, numbering_format: str = "1, 2, 3",
                                start_number: int = 1, font_name: str = None,
                                font_size: int = None):
        """Customize footnote numbering and formatting in a Word document."""
        return footnote_tools.customize_footnote_style(
            filename, numbering_format, start_number, font_name, font_size
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Delete Footnote",
            destructiveHint=True,
        ),
    )
    def delete_footnote_from_document(filename: str, footnote_id: int = None,
                                     search_text: str = None, output_filename: str = None):
        """Delete a footnote from a Word document.
        Identify the footnote either by ID (1, 2, 3, etc.) or by searching for text near it."""
        return footnote_tools.delete_footnote_from_document(
            filename, footnote_id, search_text, output_filename
        )
    
    # Robust footnote tools - Production-ready with comprehensive validation
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Footnote Robust",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_footnote_robust(filename: str, search_text: str = None,
                           paragraph_index: int = None, footnote_text: str = "",
                           validate_location: bool = True, auto_repair: bool = False):
        """Add footnote with robust validation and Word compliance.
        This is the production-ready version with comprehensive error handling."""
        return footnote_tools.add_footnote_robust_tool(
            filename, search_text, paragraph_index, footnote_text,
            validate_location, auto_repair
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Validate Footnotes",
            readOnlyHint=True,
        ),
    )
    def validate_document_footnotes(filename: str):
        """Validate all footnotes in document for coherence and compliance.
        Returns detailed report on ID conflicts, orphaned content, missing styles, etc."""
        return footnote_tools.validate_footnotes_tool(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Delete Footnote Robust",
            destructiveHint=True,
        ),
    )
    def delete_footnote_robust(filename: str, footnote_id: int = None,
                              search_text: str = None, clean_orphans: bool = True):
        """Delete footnote with comprehensive cleanup and orphan removal.
        Ensures complete removal from document.xml, footnotes.xml, and relationships."""
        return footnote_tools.delete_footnote_robust_tool(
            filename, footnote_id, search_text, clean_orphans
        )
    
    # Extended document tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Paragraph Text",
            readOnlyHint=True,
        ),
    )
    def get_paragraph_text_from_document(filename: str, paragraph_index: int):
        """Get text from a specific paragraph in a Word document."""
        return extended_document_tools.get_paragraph_text_from_document(filename, paragraph_index)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Find Text",
            readOnlyHint=True,
        ),
    )
    def find_text_in_document(filename: str, text_to_find: str, match_case: bool = True,
                             whole_word: bool = False):
        """Find occurrences of specific text in a Word document."""
        return extended_document_tools.find_text_in_document(
            filename, text_to_find, match_case, whole_word
        )
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Highlighted Text",
            readOnlyHint=True,
        ),
    )
    def get_highlighted_text(filename: str, color: str = None):
        """Extract all highlighted/colored text from a Word document, including text inside tables."""
        return extended_document_tools.get_highlighted_text_from_document(filename, color)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Convert to PDF",
            destructiveHint=True,
        ),
    )
    def convert_to_pdf(filename: str, output_filename: str = None):
        """Convert a Word document to PDF format."""
        return extended_document_tools.convert_to_pdf(filename, output_filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Replace Block Below Header",
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def replace_paragraph_block_below_header(filename: str, header_text: str, new_paragraphs: list[str], detect_block_end_fn: str = None):
        """Reemplaza el bloque de párrafos debajo de un encabezado, evitando modificar TOC."""
        return replace_paragraph_block_below_header_tool(filename, header_text, new_paragraphs, detect_block_end_fn)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Replace Block Between Anchors",
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def replace_block_between_manual_anchors(filename: str, start_anchor_text: str, new_paragraphs: list[str], end_anchor_text: str = None, match_fn: str = None, new_paragraph_style: str = None):
        """Replace all content between start_anchor_text and end_anchor_text (or next logical header if not provided)."""
        return replace_block_between_manual_anchors_tool(filename, start_anchor_text, new_paragraphs, end_anchor_text, match_fn, new_paragraph_style)

    # Comment tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get All Comments",
            readOnlyHint=True,
        ),
    )
    def get_all_comments(filename: str):
        """Extract all comments from a Word document."""
        return comment_tools.get_all_comments(filename)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Comments by Author",
            readOnlyHint=True,
        ),
    )
    def get_comments_by_author(filename: str, author: str):
        """Extract comments from a specific author in a Word document."""
        return comment_tools.get_comments_by_author(filename, author)
    
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Get Comments for Paragraph",
            readOnlyHint=True,
        ),
    )
    def get_comments_for_paragraph(filename: str, paragraph_index: int):
        """Extract comments for a specific paragraph in a Word document."""
        return comment_tools.get_comments_for_paragraph(filename, paragraph_index)
    # Comment write tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Comment",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def add_comment(filename: str, target_text: str, comment_text: str,
                    author: str = DEFAULT_AUTHOR, initials: str = DEFAULT_INITIALS):
        """Add a comment to a Word document anchored to specific text.
        The comment will appear in Word's Review panel attached to the target text.

        Args:
            filename: Path to Word document
            target_text: Text in the document to attach the comment to
            comment_text: The comment content
            author: Comment author name (env: MCP_AUTHOR)
            initials: Author initials (env: MCP_AUTHOR_INITIALS)
        """
        return comment_write_tools.add_comment(filename, target_text, comment_text, author, initials)

    # Hyperlink tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Manage Hyperlinks",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def manage_hyperlinks(filename: str, action: str = "add", text: str = "",
                          url: str = "", paragraph_index: int = None):
        """Add or manage hyperlinks in a Word document.
        Finds the specified text and converts it to a clickable hyperlink with blue underline.

        Args:
            filename: Path to Word document
            action: Action to perform ("add" to add a hyperlink)
            text: Text to convert to a hyperlink
            url: URL the hyperlink should point to
            paragraph_index: If specified, only search in this paragraph (0-based)
        """
        return hyperlink_tools.manage_hyperlinks(filename, action, text, url, paragraph_index)

    # New table column width tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Column Width",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def set_table_column_width(filename: str, table_index: int, col_index: int,
                              width: float, width_type: str = "points"):
        """Set the width of a specific table column."""
        return format_tools.set_table_column_width(filename, table_index, col_index, width, width_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Column Widths",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def set_table_column_widths(filename: str, table_index: int, widths: list[float],
                               width_type: str = "points"):
        """Set the widths of multiple table columns."""
        return format_tools.set_table_column_widths(filename, table_index, widths, width_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Table Width",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def set_table_width(filename: str, table_index: int, width: float,
                       width_type: str = "points"):
        """Set the overall width of a table."""
        return format_tools.set_table_width(filename, table_index, width, width_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Auto-Fit Table Columns",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def auto_fit_table_columns(filename: str, table_index: int):
        """Set table columns to auto-fit based on content."""
        return format_tools.auto_fit_table_columns(filename, table_index)

    # New table cell text formatting and padding tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Format Cell Text",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def format_table_cell_text(filename: str, table_index: int, row_index: int, col_index: int,
                               text_content: str = None, bold: bool = None, italic: bool = None,
                               underline: bool = None, color: str = None, font_size: int = None,
                               font_name: str = None):
        """Format text within a specific table cell."""
        return format_tools.format_table_cell_text(filename, table_index, row_index, col_index,
                                                   text_content, bold, italic, underline, color, font_size, font_name)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Cell Padding",
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def set_table_cell_padding(filename: str, table_index: int, row_index: int, col_index: int,
                               top: float = None, bottom: float = None, left: float = None,
                               right: float = None, unit: str = "points"):
        """Set padding/margins for a specific table cell."""
        return format_tools.set_table_cell_padding(filename, table_index, row_index, col_index,
                                                   top, bottom, left, right, unit)



    # Tracked changes tools
    @mcp.tool(
        annotations=ToolAnnotations(
            title="Track Replace",
            destructiveHint=True,
        ),
        description=tracked_changes_tools.track_replace.__doc__,
    )
    def track_replace(filename: str, old_text: str, new_text: str, author: str = DEFAULT_AUTHOR):
        return tracked_changes_tools.track_replace(filename, old_text, new_text, author)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Track Insert",
            destructiveHint=True,
        ),
        description=tracked_changes_tools.track_insert.__doc__,
    )
    def track_insert(filename: str, after_text: str, insert_text: str, author: str = DEFAULT_AUTHOR):
        return tracked_changes_tools.track_insert(filename, after_text, insert_text, author)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Track Delete",
            destructiveHint=True,
        ),
        description=tracked_changes_tools.track_delete.__doc__,
    )
    def track_delete(filename: str, text: str, author: str = DEFAULT_AUTHOR):
        return tracked_changes_tools.track_delete(filename, text, author)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="List Tracked Changes",
            readOnlyHint=True,
        ),
    )
    def list_tracked_changes(filename: str):
        """List all tracked changes (insertions and deletions) in a Word document.
        Returns author, date, text, and paragraph context for each change."""
        return tracked_changes_tools.list_tracked_changes(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Accept Tracked Changes",
            destructiveHint=True,
        ),
    )
    def accept_tracked_changes(filename: str, author: str = None, change_ids: list[int] = None):
        """Accept tracked changes: apply insertions (keep text) and remove deletions.
        Optionally filter by author or specific change IDs."""
        return tracked_changes_tools.accept_tracked_changes(filename, author, change_ids)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Reject Tracked Changes",
            destructiveHint=True,
        ),
    )
    def reject_tracked_changes(filename: str, author: str = None, change_ids: list[int] = None):
        """Reject tracked changes: remove insertions and restore deleted text.
        Optionally filter by author or specific change IDs."""
        return tracked_changes_tools.reject_tracked_changes(filename, author, change_ids)

    # --- Live editing tools (Windows or macOS, requires Word running) ---

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Screen Capture",
            # Writes a PNG; overwrites output_path if that file exists.
            readOnlyHint=False,
            destructiveHint=True,
        ),
    )
    def word_screen_capture(
        filename: Optional[str] = None,
        output_path: Optional[str] = None,
        page: Optional[int] = None,
        pages: Optional[List[int]] = None,
    ):
        """[Requires Word open — Windows or macOS] Capture one or more screenshots of an open Word document window.

        On Windows, captures are serialized with a module-level lock so concurrent calls do not
        collide on `Selection.GoTo` navigation, and a short repaint delay runs after jumping to
        each requested page. Use `page` for a single page or `pages` to capture multiple pages
        sequentially in one tool call (saving per-page PNG files with `_p{n}` suffixes).

        Args:
            filename: Document name or path (None = active document).
            output_path: Destination PNG path (or directory when `pages` is used). If omitted,
                files are saved in the system temporary `word_mcp_captures` folder.
            page: Optional 1-based page number to navigate to before capturing (Windows only).
            pages: Optional list of 1-based page numbers to capture sequentially (Windows only).

        Returns:
            JSON string with saved image path, dimensions, and document name (or a `captures`
            list of per-page results when `pages` is specified).
        """
        return screen_capture_tools.word_screen_capture(filename, output_path, page, pages)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Insert Text",
            destructiveHint=True,
        ),
    )
    def word_live_insert_text(
        filename: str = None,
        text: str = "",
        position: str = "end",
        bookmark: str = None,
        track_changes: bool = False,
    ):
        """[Requires Word open — Windows or macOS] Insert text into a Word document that is open in Word.
        Position: 'start', 'end', 'cursor', or character offset. Supports '^l' for Word soft line breaks. Requires Word running."""
        return live_tools.word_live_insert_text(
            filename, text, position, bookmark, track_changes
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Format Text",
            destructiveHint=True,
        ),
        description=live_tools.word_live_format_text.__doc__,
    )
    def word_live_format_text(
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
    ):
        return live_tools.word_live_format_text(
            filename, start, end, start_paragraph, end_paragraph,
            bold, italic, underline, strikethrough,
            font_name, font_size, font_color, highlight_color,
            style_name, paragraph_alignment, page_break_before,
            preserve_direct_formatting, track_changes,
            operations, suppress_screen_update, whole_word,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Replace Text",
            destructiveHint=True,
        ),
        description=live_tools.word_live_replace_text.__doc__,
    )
    def word_live_replace_text(
        filename: str = None,
        find_text: str = "",
        replace_text: str = "",
        match_case: bool = False,
        match_whole_word: bool = False,
        use_wildcards: bool = False,
        replace_all: bool = True,
        track_changes: bool = False,
        delete_empty_paragraph: bool = False,
    ):
        return live_tools.word_live_replace_text(
            filename, find_text, replace_text, match_case,
            match_whole_word, use_wildcards, replace_all, track_changes,
            delete_empty_paragraph,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Insert Paragraphs",
            destructiveHint=True,
        ),
        description=live_tools.word_live_insert_paragraphs.__doc__,
    )
    def word_live_insert_paragraphs(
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
    ):
        return live_tools.word_live_insert_paragraphs(
            filename, paragraphs, target_text, target_paragraph_index,
            position, style, track_changes, index_base,
            operations, suppress_screen_update,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Add Table",
            destructiveHint=True,
        ),
    )
    def word_live_add_table(
        filename: str = None,
        rows: int = 2,
        cols: int = 2,
        position: str = "end",
        data: list = None,
        style: Optional[str] = "Table Grid",
        autofit: str = "window",
        track_changes: bool = False,
    ):
        """[Requires Word open — Windows or macOS] Add a table to a Word document open in Word.
        Optionally provide data as 2D list. Default style is 'Table Grid' with
        autofit to window width. Set style=None for no style, autofit=None for
        legacy fixed behavior. Requires Word running."""
        return live_tools.word_live_add_table(
            filename, rows, cols, position, data, style, autofit, track_changes
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Format Table",
            destructiveHint=True,
        ),
        description=live_tools.word_live_format_table.__doc__,
    )
    def word_live_format_table(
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
    ):
        return live_tools.word_live_format_table(
            filename, table_index, border_style, cell_bold, cell_alignment,
            column_widths, table_alignment, cell_shading, autofit,
            repeat_header_rows, allow_row_break_across_pages,
            cell_vertical_alignment, cell_padding_pt, borders,
            operations, suppress_screen_update,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Modify Table",
            destructiveHint=True,
        ),
        description=live_tools.word_live_modify_table.__doc__,
    )
    def word_live_modify_table(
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
        image_path: Optional[str] = None,
        width_cm: Optional[float] = None,
        height_cm: Optional[float] = None,
        alignment: Optional[str] = None,
        nested_rows: Optional[int] = None,
        nested_cols: Optional[int] = None,
        data: Optional[list] = None,
        operations: Optional[List[Dict[str, Any]]] = None,
        suppress_screen_update: bool = True,
    ):
        return live_tools.word_live_modify_table(
            filename=filename, table_index=table_index, operation=operation,
            row=row, col=col, text=text, before_row=before_row, before_col=before_col,
            header=header, cells=cells, start_row=start_row, start_col=start_col,
            end_row=end_row, end_col=end_col, autofit_mode=autofit_mode,
            accept_revisions=accept_revisions, track_changes=track_changes,
            image_path=image_path, width_cm=width_cm, height_cm=height_cm,
            alignment=alignment, nested_rows=nested_rows, nested_cols=nested_cols,
            data=data, operations=operations, suppress_screen_update=suppress_screen_update,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Delete Text",
            destructiveHint=True,
        ),
        description=live_tools.word_live_delete_text.__doc__,
    )
    def word_live_delete_text(
        filename: str = None,
        start: int = None,
        end: int = None,
        track_changes: bool = False,
        operations: Optional[List[Dict[str, Any]]] = None,
        paragraph_indices: Optional[List[int]] = None,
        suppress_screen_update: bool = True,
    ):
        return live_tools.word_live_delete_text(
            filename, start, end, track_changes,
            operations, paragraph_indices, suppress_screen_update,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Apply List",
            destructiveHint=True,
        ),
        description=live_tools.word_live_apply_list.__doc__,
    )
    def word_live_apply_list(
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
    ):
        return live_tools.word_live_apply_list(
            filename, start_paragraph, end_paragraph, list_type,
            level, remove, continue_previous, number_format,
            number_style, start_at, level_map, track_changes,
            font_color, outline_numbered,
            number_position_cm, text_position_cm, trailing_character,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Setup Heading Numbering",
            destructiveHint=True,
        ),
        description=live_tools.word_live_setup_heading_numbering.__doc__,
    )
    def word_live_setup_heading_numbering(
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
    ):
        return live_tools.word_live_setup_heading_numbering(
            filename, h1_paragraphs, h2_paragraphs, heading_map,
            strip_manual_numbers,
            h1_number_format, h2_number_format,
            font_name, h1_size, h2_size, bold, alignment, font_color,
            h1_space_before, h1_space_after, h2_space_before, h2_space_after,
            line_spacing,
            h3_paragraphs, h3_number_format, h3_font_size, h3_bold,
            h3_space_before, h3_space_after, trailing_character,
            h1_number_style, h2_number_style, h3_number_style,
            h1_number_position_cm, h1_text_position_cm,
            h2_number_position_cm, h2_text_position_cm,
            h3_number_position_cm, h3_text_position_cm,
            strip_letter_prefixes,
        )

    # --- Live read tools (Windows or macOS, requires Word running) ---

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Get Text",
            readOnlyHint=True,
        ),
    )
    def word_live_get_text(filename: str = None):
        """[Requires Word open — Windows or macOS] Get all text from a Word document open in Word, paragraph by paragraph. For large documents (200+ paragraphs), automatically returns only the first 3 pages — use word_live_get_page_text to read specific pages."""
        return live_read_tools.word_live_get_text(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Take Snapshot",
            # Document untouched, but replaces the server's stored snapshot.
            readOnlyHint=False,
            destructiveHint=False,
            idempotentHint=True,
        ),
    )
    def word_live_take_snapshot(filename: str = None):
        """[Requires Word open — Windows or macOS] Store a snapshot of the current document text for later diffing without returning the full text. Use word_live_get_diff afterwards to see what changed."""
        return live_read_tools.word_live_take_snapshot(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Get Diff",
            # Document untouched, but replaces the stored snapshot after diffing.
            readOnlyHint=False,
            destructiveHint=False,
        ),
    )
    def word_live_get_diff(filename: str = None):
        """[Windows only] Return only paragraphs that changed since the last snapshot. Compares current document against snapshot from word_live_take_snapshot. Returns added, modified, deleted paragraphs. Automatically updates snapshot after diffing."""
        return live_read_tools.word_live_get_diff(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Snapshot Status",
            readOnlyHint=True,
        ),
    )
    def word_live_snapshot_status(filename: str = None):
        """[Windows only] Check whether a snapshot exists for the document and how old it is. Returns has_snapshot, age_seconds, and paragraph_count."""
        return live_read_tools.word_live_snapshot_status(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Get Paragraph Format",
            readOnlyHint=True,
        ),
        description=live_read_tools.word_live_get_paragraph_format.__doc__,
    )
    def word_live_get_paragraph_format(
        filename: Optional[str] = None,
        start_paragraph: int = None,
        end_paragraph: int = None,
        include_runs: bool = False,
        fields: Optional[list[str]] = None,
        omit_defaults: bool = False,
        text_preview_chars: Optional[int] = None,
        include_table_info: bool = False,
        exclude_tables: bool = False,
        styles: Optional[List[str]] = None,
        compact: bool = False,
        use_xml_fast_path: bool = True,
    ):
        return live_read_tools.word_live_get_paragraph_format(
            filename, start_paragraph, end_paragraph, include_runs,
            fields, omit_defaults, text_preview_chars, include_table_info,
            exclude_tables, styles, compact, use_xml_fast_path,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Get Info",
            readOnlyHint=True,
        ),
    )
    def word_live_get_info(filename: str = None):
        """[Requires Word open — Windows or macOS] Get document info (pages, words, sections, etc.) from a Word document open in Word. Requires Word running."""
        return live_read_tools.word_live_get_info(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Set Core Properties",
            destructiveHint=True,
        ),
        description=live_read_tools.word_live_set_core_properties.__doc__,
    )
    def word_live_set_core_properties(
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
    ):
        return live_read_tools.word_live_set_core_properties(
            filename=filename,
            title=title,
            subject=subject,
            author=author,
            keywords=keywords,
            comments=comments,
            category=category,
            manager=manager,
            company=company,
            last_author=last_author,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live List Open",
            readOnlyHint=True,
        ),
    )
    def word_live_list_open():
        """[Requires Word open — Windows or macOS] List all documents currently open in Word with name, path, pages, and saved status."""
        return live_read_tools.word_live_list_open()

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Find Text",
            readOnlyHint=True,
        ),
    )
    def word_live_find_text(
        filename: Optional[str] = None,
        search_text: Optional[str] = None,
        match_case: bool = False,
        whole_word: bool = False,
        use_wildcards: bool = False,
        context_chars: int = 60,
        max_results: int = 50,
        find_text: Optional[str] = None,
    ):
        """[Requires Word open — Windows or macOS] Find occurrences of text in an open Word document.

        Advances strictly forward across the document and returns character start/end offsets
        together with surrounding context. With `use_wildcards=True`, supports Word special
        tokens (`^m` page break, `^t` tab, `^p` paragraph mark, `^s` non-breaking space)
        and Word wildcard syntax.

        Args:
            filename: Document name or path (None = active document).
            search_text: Text pattern to search for.
            match_case: Perform a case-sensitive search (default False).
            whole_word: Match whole words only (ignored when `use_wildcards=True`).
            use_wildcards: Enable Word wildcards and special tokens (default False).
            context_chars: Number of surrounding context characters per match (default 60).
            max_results: Maximum number of matches to return (default 50).
            find_text: Optional alias for `search_text`.

        Returns:
            JSON string containing match count, positions, and context snippets.
        """
        return live_read_tools.word_live_find_text(
            filename, search_text, match_case, whole_word,
            use_wildcards, context_chars, max_results, find_text,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Get Comments",
            readOnlyHint=True,
        ),
    )
    def word_live_get_comments(filename: str = None):
        """[Requires Word open — Windows or macOS] Get all comments from a Word document open in Word. Requires Word running."""
        return live_read_tools.word_live_get_comments(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Add Comment",
            destructiveHint=True,
        ),
    )
    def word_live_add_comment(
        filename: str = None,
        start: int = None,
        end: int = None,
        paragraph_index: int = None,
        text: str = "",
        author: str = DEFAULT_AUTHOR,
    ):
        """[Requires Word open — Windows or macOS] Add a comment to a Word document open in Word.
        Specify start/end character positions or paragraph_index (1-indexed). Requires Word running."""
        return live_read_tools.word_live_add_comment(
            filename, start, end, paragraph_index, text, author
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Reply to Comment",
            destructiveHint=True,
        ),
    )
    def word_live_reply_to_comment(
        filename: str = None,
        comment_index: int = None,
        text: str = "",
        author: str = DEFAULT_AUTHOR,
    ):
        """[Windows only] Reply to an existing comment in a Word document open in Word.
        Adds a threaded reply. Use word_live_get_comments to find the comment_index.
        Requires Word 2016+ running."""
        return live_read_tools.word_live_reply_to_comment(
            filename, comment_index, text, author
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Resolve Comment",
            destructiveHint=True,
        ),
    )
    def word_live_resolve_comment(
        filename: str = None,
        comment_index: int = None,
        resolve: bool = True,
    ):
        """[Windows only] Resolve or unresolve a comment in a Word document open in Word.
        Sets the comment's Done property. Use word_live_get_comments to find comment_index.
        Requires Word 2016+ running."""
        return live_read_tools.word_live_resolve_comment(
            filename, comment_index, resolve
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Delete Comment",
            destructiveHint=True,
        ),
    )
    def word_live_delete_comment(
        filename: str = None,
        comment_index: int = None,
        delete_all: bool = False,
        comment_indices: Optional[List[int]] = None,
    ):
        """[Requires Word open — Windows or macOS] Delete one, multiple, or all comments from an open Word document.

        Permanently removes comments inside a single undoable Word record. Use word_live_get_comments
        to inspect available 1-based comment indices. On Windows, supports deleting a single comment
        (`comment_index`), a batch of indices (`comment_indices`, automatically deleted in descending
        order to avoid index shifting), or every comment in the document (`delete_all=True`).

        Args:
            filename: Document name or path (None = active document).
            comment_index: 1-based index of a single comment to delete.
            delete_all: If True, delete all comments in the document in one undoable step (Windows).
            comment_indices: Optional list of 1-based comment indices to delete in descending order (Windows).

        Returns:
            JSON string with deleted comment details or deleted count and remaining count.
        """
        return live_read_tools.word_live_delete_comment(
            filename, comment_index, delete_all, comment_indices,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live List Revisions",
            readOnlyHint=True,
        ),
    )
    def word_live_list_revisions(filename: str = None):
        """[Requires Word open — Windows or macOS] List all tracked changes (revisions) in a Word document open in Word. Requires Word running."""
        return live_read_tools.word_live_list_revisions(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Accept Revisions",
            destructiveHint=True,
        ),
    )
    def word_live_accept_revisions(
        filename: str = None,
        author: str = None,
        revision_ids: list[int] = None,
    ):
        """[Requires Word open — Windows or macOS] Accept tracked changes in a Word document open in Word.
        Filter by author or specific revision IDs. Requires Word running."""
        return live_read_tools.word_live_accept_revisions(
            filename, author, revision_ids
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Reject Revisions",
            destructiveHint=True,
        ),
    )
    def word_live_reject_revisions(
        filename: str = None,
        author: str = None,
        revision_ids: list[int] = None,
    ):
        """[Requires Word open — Windows or macOS] Reject tracked changes in a Word document open in Word.
        Filter by author or specific revision IDs. Requires Word running."""
        return live_read_tools.word_live_reject_revisions(
            filename, author, revision_ids
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Get Page Text",
            readOnlyHint=True,
        ),
        description=live_read_tools.word_live_get_page_text.__doc__,
    )
    def word_live_get_page_text(
        filename: str = None,
        page: int = 1,
        end_page: int = None,
        fields: Optional[list[str]] = None,
        omit_defaults: bool = False,
    ):
        return live_read_tools.word_live_get_page_text(
            filename, page, end_page, fields, omit_defaults,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Get Undo History",
            readOnlyHint=True,
        ),
    )
    def word_live_get_undo_history(filename: str = None):
        """[Windows only] Get the undo stack from a Word document open in Word.
        Shows MCP tool operations as named entries. Requires Word running."""
        return live_read_tools.word_live_get_undo_history(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Undo",
            destructiveHint=True,
        ),
    )
    def word_live_undo(
        filename: str = None,
        times: int = 1,
    ):
        """[Requires Word open — Windows or macOS] Undo the last N operations in a Word document open in Word.
        Each MCP tool call is one undo entry. Requires Word running."""
        return live_tools.word_live_undo(filename, times)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Save",
            destructiveHint=True,
        ),
    )
    def word_live_save(
        filename: str = None,
        save_as: str = None,
    ):
        """[Requires Word open — Windows or macOS] Save a Word document open in Word.
        Optionally save to a new path with save_as. Requires Word running."""
        return live_tools.word_live_save(filename, save_as)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Toggle Track Changes",
            destructiveHint=True,
        ),
    )
    def word_live_toggle_track_changes(
        filename: str = None,
        enable: bool = None,
    ):
        """[Requires Word open — Windows or macOS] Toggle or set Track Changes mode on a Word document.
        If enable is omitted, toggles current state. Requires Word running."""
        return live_tools.word_live_toggle_track_changes(filename, enable)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Insert Image",
            destructiveHint=True,
        ),
        description=live_tools.word_live_insert_image.__doc__,
    )
    def word_live_insert_image(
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
    ):
        return live_tools.word_live_insert_image(
            filename, image_path, paragraph_index, position,
            width_inches, height_inches, width_pt, height_pt,
            alignment, wrapping, border_style, border_width_pt,
            border_color, link_to_file, own_paragraph,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Insert Cross Reference",
            destructiveHint=True,
        ),
    )
    def word_live_insert_cross_reference(
        filename: str = None,
        ref_type: str = "heading",
        ref_item: int = 1,
        ref_kind: str = "text",
        insert_position: str = "end",
        paragraph_index: int = None,
        insert_as_hyperlink: bool = True,
    ):
        """[Windows only] Insert a cross-reference to a heading, bookmark, figure, table, etc.
        First use word_live_list_cross_reference_items to discover available targets.
        ref_type: heading, bookmark, figure, table, equation, footnote, endnote.
        ref_kind: text, number, number_no_context, page, above_below.
        Requires Word running."""
        return live_tools.word_live_insert_cross_reference(
            filename, ref_type, ref_item, ref_kind,
            insert_position, paragraph_index, insert_as_hyperlink
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live List Cross Reference Items",
            readOnlyHint=True,
        ),
    )
    def word_live_list_cross_reference_items(
        filename: str = None,
        ref_type: str = "heading",
    ):
        """[Windows only] List available cross-reference targets in an open Word document.

        Returns 1-based indexed items that can be referenced with word_live_insert_cross_reference.
        Recognizes standard types ("heading", "bookmark", "figure", "table", "equation",
        "footnote", "endnote"), Indonesian caption labels ("Gambar", "Tabel"), and any custom
        label registered in Word's CaptionLabels collection.

        Args:
            filename: Document name or path (None = active document).
            ref_type: Target type or caption label name to list.

        Returns:
            JSON string containing the list of referenceable items and their count.
        """
        return live_tools.word_live_list_cross_reference_items(filename, ref_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Insert Caption",
            destructiveHint=True,
        ),
    )
    def word_live_insert_caption(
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
    ):
        """[Windows only] Insert a dynamic caption with Word STYLEREF and SEQ fields into an open Word document.

        Automatically registers custom labels via app.CaptionLabels.Add if not yet present.
        Numbering behavior:
        - When chapter_number is provided (e.g., chapter_number=1), inserts literal '<chapter_number>.'
          followed by 'SEQ <label> \\* ARABIC' (adding '\\r <start_number>' when start_number is set).
          This allows dynamic numbering like '1.1', '1.2' and resetting to '2.1' for manual chapter headings.
        - When chapter_number is None and by_chapter=True, inserts 'STYLEREF 1 \\s' + '.' +
          'SEQ <label> \\* ARABIC \\s 1' (e.g., 'Gambar 2.1', resetting on each Heading 1).
        - When chapter_number is None and by_chapter=False, inserts 'SEQ <label> \\* ARABIC'
          (adding '\\r <start_number>' when start_number is set).

        Default layout rules (all overridable):
        - Tables (label contains 'Tabel'/'Table'): placed outside above the table, left-aligned,
          SpaceBefore=0, SpaceAfter=0, KeepWithNext=True, caption line spacing=1.0, and the
          preceding paragraph's line spacing set to 1.5.
        - Figures (label contains 'Gambar'/'Figure'): placed below the figure, centered,
          SpaceBefore=0, SpaceAfter=0, caption line spacing=1.0, and the following paragraph's
          line spacing set to 1.5.

        Args:
            filename: Document name or path (None = active document).
            label: Caption label (e.g., "Gambar", "Tabel", "Figure", "Table", or custom).
            title: Optional caption title text appended after the dynamic number.
            by_chapter: Include chapter prefix from Heading 1 via STYLEREF 1 (default True, ignored when chapter_number is set).
            chapter_number: Optional manual chapter number prefix (e.g., 1 -> "1.1", "1.2").
            start_number: Optional explicit sequence reset value via SEQ '\\r <start_number>'.
            target_mode: "index" (target table/figure by target_index) or "cursor" (active cursor).
            target_index: 1-based index or negative index (default -1 = last object).
            apply_to_all: If True, caption all uncaptioned tables or figures in the document.
            target_type: Optional override ("figure" or "table") for custom labels.
            position: Optional override ("above" or "below").
            alignment: Optional override ("left", "center", "right", "justify").
            space_before: Paragraph space before in points (default 0.0).
            space_after: Paragraph space after in points (default 0.0).
            line_spacing: Caption paragraph line spacing multiplier (default 1.0).
            adjacent_line_spacing: Line spacing multiplier for adjacent paragraph (default 1.5).
            keep_with_next: Optional override for KeepWithNext (defaults to True for tables).
            font_name: Optional font family override (defaults to built-in Caption style).
            font_size: Optional font size override in points.
            bold: Optional bold override.
            italic: Optional italic override.

        Returns:
            JSON string with inserted caption count, text list, and skipped count.
        """
        return live_tools.word_live_insert_caption(
            filename, label, title, by_chapter, chapter_number, start_number,
            target_mode, target_index, apply_to_all, target_type, position,
            alignment, space_before, space_after, line_spacing,
            adjacent_line_spacing, keep_with_next, font_name, font_size,
            bold, italic,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Update Fields",
            destructiveHint=True,
        ),
    )
    def word_live_update_fields(filename: str = None):
        """[Windows only] Update all fields, story ranges, shapes, and tables of contents/figures in an open Word document.

        Refreshes doc.Fields, all doc.StoryRanges (including headers, footers, and textboxes/shapes),
        doc.Shapes text frames, all TablesOfContents, and all TablesOfFigures in a single undoable step.

        Args:
            filename: Document name or path (None = active document).

        Returns:
            JSON string with counts of fields, story ranges, TOCs, and TOFs updated.
        """
        return live_tools.word_live_update_fields(filename)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Insert Table of Contents or Figures",
            destructiveHint=True,
        ),
    )
    def word_live_insert_toc(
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
    ):
        """[Windows only] Insert, list, delete, or replace a Table of Contents, Table of Figures, or Table of Tables in an open Word document.

        Operates directly on `doc.TablesOfContents` (`toc_type="toc"`) and `doc.TablesOfFigures`
        (`toc_type="figures"` or `"tables"`). Using `action="delete"` or `action="replace"` removes
        or replaces the target TOC/TOF object cleanly via COM without editing locked field ranges.

        Args:
            filename: Document name or path (None = active document).
            toc_type: "toc" (Table of Contents), "figures" (List of Figures), or "tables" (List of Tables).
            caption_label: Caption label for figures/tables (defaults to "Gambar" for figures, "Tabel" for tables).
            upper_heading_level: Highest heading level to include in TOC (default 1).
            lower_heading_level: Lowest heading level to include in TOC (default 3).
            position: Insertion position for insert: "cursor" (default), "start", or "end".
            paragraph_index: Optional 1-based paragraph index to insert before (overrides position).
            use_hyperlinks: Make entries clickable hyperlinks (default True).
            include_page_numbers: Include page numbers (default True).
            right_align_page_numbers: Right-align page numbers (default True).
            action: Operation to perform: "insert" (default), "list", "delete", or "replace".
            toc_index: 1-based index in `TablesOfContents` or `TablesOfFigures` for "delete"/"replace" (default 1).

        Returns:
            JSON string with action result and current TOC/TOF counts.
        """
        return live_tools.word_live_insert_toc(
            filename, toc_type, caption_label, upper_heading_level,
            lower_heading_level, position, paragraph_index,
            use_hyperlinks, include_page_numbers, right_align_page_numbers,
            action, toc_index,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Manage Style",
            destructiveHint=True,
        ),
    )
    def word_live_manage_style(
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
    ):
        """[Windows only] Create, read, update, list, or delete Word styles in an open document.

        Supports both built-in Word styles (e.g., "Heading 1", "Heading 2", "Normal", "Caption")
        and custom paragraph or character styles, including font, paragraph formatting, outline
        level, tab stops, and optional automatic heading numbering linked via LinkToListTemplate.

        Built-in Word styles cannot be deleted; action="delete" checks style.BuiltIn and safely
        catches COM errors to return an informative message. All mutating actions ("create",
        "update", "delete") are wrapped in a single undoable Word record.

        Args:
            filename: Document name or path (None = active document).
            action: Operation to perform: "list", "get", "create", "update", or "delete".
            style_name: Target style name (required for "get", "create", "update", "delete").
            style_type: Style kind when creating: "paragraph" (default) or "character".
            base_style: Optional parent style name to inherit from.
            next_paragraph_style: Optional style name applied to the following paragraph.
            font_name: Font family name (e.g., "Times New Roman").
            font_size: Font size in points.
            bold: Bold flag (True/False).
            italic: Italic flag (True/False).
            underline: Underline flag (True/False).
            color_rgb: Hex RGB color string (e.g., "#000000" or "1F4E79").
            alignment: Paragraph alignment: "left", "center", "right", or "justify".
            line_spacing: Line spacing multiplier (e.g., 1.0, 1.15, 1.5, 2.0) or exact/at-least points.
            line_spacing_rule: Optional rule: "multiple" (default), "exact", or "at_least".
            space_before: Paragraph space before in points.
            space_after: Paragraph space after in points.
            first_line_indent: First-line indentation in points.
            left_indent: Left indentation in points.
            keep_with_next: Keep paragraph on the same page as the next paragraph.
            keep_together: Keep all lines of the paragraph on the same page.
            enable_numbering: If True (or if number_prefix is set), links an outline ListTemplate
                to the style via LinkToListTemplate so STYLEREF 1 \\s extracts the chapter number;
                if False, unlinks list numbering.
            number_prefix: Optional numbering prefix (e.g., "BAB " on "Heading 1").
            outline_level: Paragraph outline level: 1-9 (Heading levels) or "body_text" (10).
            trailing_character: List level trailing character: "tab", "space", or "none". Updates
                existing linked list templates even when `enable_numbering` is omitted; returns a
                `warnings` list if the style is not linked to any list template.
            number_position_cm: List number position in centimeters.
            text_position_cm: List text indent position in centimeters.
            tab_stops: Optional list of tab stop dicts (`{"position_cm"|"position_pt": float, "alignment": str, "leader": str}`).

        Returns:
            JSON string with style list, style details, operation result, and optional `warnings`.
        """
        return live_tools.word_live_manage_style(
            filename, action, style_name, style_type, base_style,
            next_paragraph_style, font_name, font_size, bold, italic,
            underline, color_rgb, alignment, line_spacing, line_spacing_rule,
            space_before, space_after, first_line_indent, left_indent,
            keep_with_next, keep_together, enable_numbering, number_prefix,
            outline_level, trailing_character, number_position_cm,
            text_position_cm, tab_stops,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Manage Images",
            destructiveHint=True,
        ),
        description=live_tools.word_live_manage_images.__doc__,
    )
    def word_live_manage_images(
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
    ):
        return live_tools.word_live_manage_images(
            filename=filename, action=action, image_index=image_index,
            width_cm=width_cm, height_cm=height_cm, lock_aspect_ratio=lock_aspect_ratio,
            crop_left_cm=crop_left_cm, crop_right_cm=crop_right_cm,
            crop_top_cm=crop_top_cm, crop_bottom_cm=crop_bottom_cm,
            crop_percent=crop_percent, trim_whitespace=trim_whitespace,
            whitespace_tolerance=whitespace_tolerance,
            wrap_type=wrap_type, alignment=alignment,
            left_cm=left_cm, top_cm=top_cm, relative_to=relative_to, z_order=z_order,
            image_path=image_path, keep_size=keep_size, reset_size=reset_size,
            title=title, alt_text=alt_text,
            angle_deg=angle_deg, rotation_mode=rotation_mode, flip=flip, keep_inline=keep_inline,
            brightness=brightness, contrast=contrast, color_mode=color_mode,
            transparent_color=transparent_color,
            border_color=border_color, border_width_pt=border_width_pt, border_dash=border_dash,
            shadow=shadow, shadow_blur_pt=shadow_blur_pt, shadow_transparency=shadow_transparency,
            glow_radius_pt=glow_radius_pt, glow_color=glow_color, soft_edge_pt=soft_edge_pt,
            output_path=output_path, apply_crop=apply_crop,
            max_dpi=max_dpi, jpeg_quality=jpeg_quality, force_jpeg=force_jpeg,
            bake_crop=bake_crop, skip_if_smaller=skip_if_smaller,
            operations=operations, apply_to_all=apply_to_all,
            suppress_screen_update=suppress_screen_update,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Manage Footnotes",
            destructiveHint=True,
        ),
    )
    def word_live_manage_footnotes(
        filename: Optional[str] = None,
        action: str = "list",
        footnote_index: Optional[int] = None,
        text: Optional[str] = None,
        paragraph_index: Optional[int] = None,
        target_text: Optional[str] = None,
    ):
        """[Windows only] List, add, update, or delete footnotes in an open Word document.

        Operates on doc.Footnotes in real time. For action="add", attaches the footnote
        after target_text (if provided), at the end of paragraph_index (if provided), or at
        the active cursor selection. Mutating actions ("add", "update", "delete") are
        wrapped in a single undoable Word record.

        Args:
            filename: Document name or path (None = active document).
            action: Operation to perform: "list", "add", "update", or "delete".
            footnote_index: 1-based footnote index in doc.Footnotes (required for "update" and "delete").
            text: Footnote text content (required for "add" and "update").
            paragraph_index: Optional 1-based paragraph index to anchor a new footnote (or scope target_text).
            target_text: Optional text in the document to locate and attach the new footnote after.

        Returns:
            JSON string with footnote list or add/update/delete status.
        """
        return live_tools.word_live_manage_footnotes(
            filename, action, footnote_index, text, paragraph_index, target_text,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Manage Hyperlinks",
            destructiveHint=True,
        ),
    )
    def word_live_manage_hyperlinks(
        filename: Optional[str] = None,
        action: str = "list",
        hyperlink_index: Optional[int] = None,
        address: Optional[str] = None,
        sub_address: Optional[str] = None,
        text_to_display: Optional[str] = None,
        screen_tip: Optional[str] = None,
        paragraph_index: Optional[int] = None,
        target_text: Optional[str] = None,
    ):
        """[Windows only] List, add, update, or delete hyperlinks in an open Word document.

        Operates on doc.Hyperlinks in real time for both external URLs/files (address)
        and internal bookmarks or headings (sub_address). Mutating actions ("add",
        "update", "delete") are wrapped in a single undoable Word record.

        Args:
            filename: Document name or path (None = active document).
            action: Operation to perform: "list", "add", "update", or "delete".
            hyperlink_index: 1-based hyperlink index in doc.Hyperlinks (required for "update" and "delete").
            address: External URL or file path (e.g., "https://example.com").
            sub_address: Internal bookmark or heading target name.
            text_to_display: Visible hyperlink text (defaults to target_text or address/sub_address on "add").
            screen_tip: Optional hover tooltip text.
            paragraph_index: Optional 1-based paragraph index to insert the hyperlink (or scope target_text).
            target_text: Optional existing document text to convert into a hyperlink on "add".

        Returns:
            JSON string with hyperlink list or add/update/delete status.
        """
        return live_tools.word_live_manage_hyperlinks(
            filename, action, hyperlink_index, address, sub_address,
            text_to_display, screen_tip, paragraph_index, target_text,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Manage Shapes",
            destructiveHint=True,
        ),
    )
    def word_live_manage_shapes(
        filename: Optional[str] = None,
        action: str = "list",
        shape_index: Optional[int] = None,
        shape_indices: Optional[List[int]] = None,
    ):
        """[Windows only] List, extract text from, or delete floating shapes and textboxes in an open Word document.

        Inspects doc.Shapes in real time and lets you clean up floating textboxes that distort
        document flow. When deleting multiple shapes via shape_indices, indices are sorted in
        descending order inside a single undoable Word record so remaining indices do not shift.

        Args:
            filename: Document name or path (None = active document).
            action: Operation to perform: "list", "extract_text", or "delete".
            shape_index: 1-based shape index for "extract_text" (optional) or "delete".
            shape_indices: List of 1-based shape indices for batch deletion in descending order.

        Returns:
            JSON string with shape metadata, extracted text entries, or deletion summary.
        """
        return live_tools.word_live_manage_shapes(
            filename, action, shape_index, shape_indices,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Insert Equation",
            destructiveHint=True,
        ),
    )
    def word_live_insert_equation(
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
    ):
        """[Windows only] Insert or convert mathematical equations into native Word OMML equations.

        Supports standalone display/inline equations, in-place conversion of existing math text
        within a paragraph (`find_text` + optional `paragraph_index`), IEEE-style right-aligned
        `equation_number` formatting (`"(1)"` with center + right tab stops), automatic Unicode
        math normalization (`normalize_unicode=True`), and batch `operations` in a single undoable
        Word record.

        Args:
            filename: Document name or path (None = active document).
            equation: Equation text in UnicodeMath or LaTeX-like syntax (e.g., "(a+b)/(c+d)", "\\int_0^\\infty e^(-x^2) dx").
            paragraph_index: 1-based paragraph index to insert after, or scope `find_text` matching.
            position: "start" or "end" of document when `paragraph_index` and `find_text` are omitted.
            display_mode: Optional legacy flag (True = display/0, False = inline/1); overrides `display_type` when set.
            find_text: Existing text substring to convert in-place into an OMath equation.
            display_type: "display" (WdOMathType=0, default) or "inline" (WdOMathType=1).
            equation_number: Optional IEEE equation label (e.g., "(1)") aligned to the right margin.
            normalize_unicode: Convert Unicode superscripts, subscripts, fractions, and math symbols before BuildUp (default True).
            operations: Optional list of equation operation dicts for batch execution in one undo record.
            suppress_screen_update: Temporarily disable `app.ScreenUpdating` during batch execution (default True).

        Returns:
            JSON string with inserted/converted equation summary and total `omath_count`.
        """
        return live_tools.word_live_insert_equation(
            filename, equation, paragraph_index, position, display_mode,
            find_text, display_type, equation_number, normalize_unicode,
            operations, suppress_screen_update,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Manage Equations",
            destructiveHint=True,
        ),
    )
    def word_live_manage_equations(
        filename: Optional[str] = None,
        action: str = "list",
        equation_index: Optional[int] = None,
        equation_text: Optional[str] = None,
        display_type: Optional[str] = None,
        normalize_unicode: bool = True,
        plain_text: Optional[str] = None,
    ):
        """[Windows only] List, update, delete, or convert OMML equations in an open Word document.

        Operates on `doc.OMaths` using 1-based indices. Mutating actions (`update`, `delete`,
        `convert_to_text`) are wrapped in a single undoable Word record.

        Args:
            filename: Document name or path (None = active document).
            action: Operation to perform: "list", "update", "delete", or "convert_to_text".
            equation_index: 1-based OMath index (required for "update", "delete", and "convert_to_text").
            equation_text: Replacement equation text for `action="update"`.
            display_type: Display mode for `action="update"`: "display" (0) or "inline" (1).
            normalize_unicode: Normalize Unicode math notation before BuildUp on `action="update"` (default True).
            plain_text: Replacement plain text for `action="convert_to_text"` (defaults to existing equation linear text).

        Returns:
            JSON string with equation list or mutation result.
        """
        return live_tools.word_live_manage_equations(
            filename, action, equation_index, equation_text,
            display_type, normalize_unicode, plain_text,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Audit Document",
            readOnlyHint=True,
        ),
        description=live_read_tools.word_live_audit_document.__doc__,
    )
    def word_live_audit_document(
        filename: Optional[str] = None,
        include_details: Optional[List[str]] = None,
        max_fonts: int = 15,
        max_colors: int = 20,
    ):
        return live_read_tools.word_live_audit_document(
            filename, include_details, max_fonts, max_colors,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Diagnose Layout",
            readOnlyHint=True,
        ),
        description=live_read_tools.word_live_diagnose_layout.__doc__,
    )
    def word_live_diagnose_layout(filename: str = None):
        return live_read_tools.word_live_diagnose_layout(filename)

    # --- Live layout tools (Windows or macOS, requires Word running) ---

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Set Page Layout",
            destructiveHint=True,
        ),
    )
    def word_live_set_page_layout(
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
    ):
        """[Requires Word open — Windows or macOS] Set page layout for a section in an open Word document.

        Configures page orientation, size, margins, and (on Windows) multi-column layout such as
        two-column IEEE paper formatting per section inside a single undoable Word record.

        Args:
            filename: Document name or path (None = active document).
            section_index: 1-based section index to configure (default 1).
            orientation: Page orientation: "portrait" or "landscape".
            page_width_inches: Page width in inches.
            page_height_inches: Page height in inches.
            margin_top_inches: Top margin in inches.
            margin_bottom_inches: Bottom margin in inches.
            margin_left_inches: Left margin in inches.
            margin_right_inches: Right margin in inches.
            columns: Number of text columns for the section (Windows only, minimum 1; e.g., 2 for two-column layout).
            column_spacing_inches: Gap between columns in inches (Windows only; defaults to 0.25 inches when columns=2).
            line_between_columns: Draw a vertical divider line between columns (Windows only, True/False).

        Returns:
            JSON string with the updated section index and applied layout changes.
        """
        return live_layout_tools.word_live_set_page_layout(
            filename, section_index, orientation,
            page_width_inches, page_height_inches,
            margin_top_inches, margin_bottom_inches,
            margin_left_inches, margin_right_inches,
            columns, column_spacing_inches, line_between_columns,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Add Header/Footer",
            destructiveHint=True,
        ),
    )
    def word_live_add_header_footer(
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
    ):
        """[Requires Word open — Windows or macOS] Add or configure header and footer content in an open Word document.

        On Windows, also supports unlinking headers/footers from the previous section
        (`link_to_previous`), enabling a distinct first-page header/footer (`different_first_page`),
        clearing prior header/footer text (`clear_existing`), and inserting an inline letterhead logo
        into the primary header (`header_image_path` + `header_image_width_cm`).

        Args:
            filename: Document name or path (None = active document).
            section_index: 1-based section index (default 1).
            header_text: Primary header text (None leaves unchanged).
            footer_text: Primary footer text (None leaves unchanged).
            header_alignment: Header alignment: "left", "center", or "right".
            footer_alignment: Footer alignment: "left", "center", or "right".
            link_to_previous: Link header/footer to the previous section (Windows, True/False).
            different_first_page: Enable a separate first-page header/footer (Windows, True/False).
            header_image_path: Image path to insert into the primary header (Windows).
            header_image_width_cm: Target width in centimeters for the inserted header image (Windows).
            clear_existing: Clear existing header/footer text before writing (Windows, default False).

        Returns:
            JSON string with section index and applied header/footer changes.
        """
        return live_layout_tools.word_live_add_header_footer(
            filename, section_index, header_text, footer_text,
            header_alignment, footer_alignment,
            link_to_previous, different_first_page,
            header_image_path, header_image_width_cm, clear_existing,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Add Page Numbers",
            destructiveHint=True,
        ),
    )
    def word_live_add_page_numbers(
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
    ):
        """[Requires Word open — Windows or macOS] Add, configure, or remove page numbers in an open Word document.

        On Windows, supports selecting number format (`number_style`), restarting numbering per
        section (`restart_numbering`, `starting_number`), or removing page numbers (`remove=True`)
        from the specified section's header or footer inside a single undoable Word record.

        Args:
            filename: Document name or path (None = active document).
            section_index: 1-based section index (default 1).
            position: Placement: "header" or "footer" (default "footer").
            alignment: Alignment: "left", "center", or "right" (default "center").
            prefix: Optional text before the page number.
            suffix: Optional text after the page number.
            include_total: Append " / N" total page count field (default False).
            number_style: Optional style (Windows): "arabic", "lower_roman", "upper_roman",
                "lower_letter", or "upper_letter".
            restart_numbering: Restart page numbering at this section (Windows, True/False).
            starting_number: Explicit starting page number for this section (Windows).
            remove: Remove existing page numbers and PAGE/NUMPAGES fields from this section (Windows).

        Returns:
            JSON string with page numbering configuration or removal confirmation.
        """
        return live_layout_tools.word_live_add_page_numbers(
            filename, section_index, position, alignment,
            prefix, suffix, include_total,
            number_style, restart_numbering, starting_number, remove,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Add Section Break",
            destructiveHint=True,
        ),
    )
    def word_live_add_section_break(
        filename: str = None,
        break_type: str = "new_page",
    ):
        """[Requires Word open — Windows or macOS] Add a section break (new_page, continuous, even_page, odd_page) to a Word document open in Word. Requires Word running."""
        return live_layout_tools.word_live_add_section_break(
            filename, break_type,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Manage Sections",
            destructiveHint=True,
        ),
    )
    def word_live_manage_sections(
        filename: Optional[str] = None,
        action: str = "list",
        section_index: Optional[int] = None,
        keep_indices: Optional[List[int]] = None,
        paragraph_index: Optional[int] = None,
        break_type: str = "next_page",
    ):
        """[Windows only] List sections, insert section breaks, or delete redundant section breaks in an open Word document.

        Supports inspecting section boundaries and header/footer link states (`action="list"`),
        inserting a section break before a 1-based `paragraph_index` or at the active cursor
        (`action="insert_break"`), deleting a specific section break (`action="delete_break"`),
        or removing all section breaks except those listed in `keep_indices` (`action="keep_only"`).

        Args:
            filename: Document name or path (None = active document).
            action: Operation to perform: "list", "insert_break", "delete_break", or "keep_only".
            section_index: 1-based section break index to delete for action="delete_break" (1 .. Sections.Count - 1).
            keep_indices: List of 1-based section break indices to preserve for action="keep_only".
            paragraph_index: Optional 1-based paragraph index to insert the break before (defaults to cursor).
            break_type: Break kind for action="insert_break": "next_page", "continuous", "even_page", or "odd_page".

        Returns:
            JSON string with section list or break operation summary.
        """
        return live_layout_tools.word_live_manage_sections(
            filename, action, section_index, keep_indices, paragraph_index, break_type,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Set Paragraph Spacing",
            destructiveHint=True,
        ),
    )
    def word_live_set_paragraph_spacing(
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
    ):
        """[Requires Word open — Windows or macOS] Set paragraph spacing, indentation, tab stops, and layout properties in an open Word document.

        Paragraphs are 1-indexed. Supports single-range mode and Windows batch mode via `operations`,
        executing multiple updates in one undoable Word record while disabling `app.ScreenUpdating`.
        When `line_spacing_rule` is `"single"`, `"1.5"`/`"1.5_lines"`, or `"double"`, only
        `LineSpacingRule` is applied and numeric `line_spacing` is ignored so Word never collapses
        lines to `1.0 pt`. Otherwise, when `0 < line_spacing <= 5.0` and `line_spacing_rule` is
        omitted or `"multiple"`, the value is automatically converted to points as a line multiplier
        (`line_spacing * 12.0`, e.g., `1.5` -> `18.0` pt); values `> 5.0` or explicit `"exactly"` /
        `"at_least"` rules are applied directly in points.

        Args:
            filename: Document name or path (None = active document).
            paragraph_index: Single 1-based paragraph index (ignored when start/end or operations are given).
            start_paragraph: Start of 1-based paragraph range (inclusive).
            end_paragraph: End of 1-based paragraph range (inclusive).
            space_before_pt: Space before paragraph in points.
            space_after_pt: Space after paragraph in points.
            line_spacing: Line multiplier (<= 5.0 for multiple/auto) or value in points (> 5.0 / exact / at_least).
            line_spacing_rule: "single", "1.5" / "1.5_lines", "double", "at_least", "exactly", or "multiple".
            keep_with_next: Keep paragraph on the same page as the following paragraph.
            keep_together: Keep all lines of the paragraph on the same page.
            alignment: Paragraph alignment: "left", "center", "right", or "justify".
            left_indent_cm: Left indentation in centimeters (Windows).
            right_indent_cm: Right indentation in centimeters (Windows).
            first_line_indent_cm: First-line indentation in centimeters; negative values create a hanging indent (Windows).
            tab_stops: Optional list of tab stop dicts (`{"position_cm": float, "alignment": "left"|"center"|"right"|"decimal", "leader": "none"|"dots"|"dashes"}`) (Windows).
            clear_existing_tabs: Clear existing custom tab stops on target paragraphs before adding new ones (Windows).
            operations: Optional list of operation dicts for batch execution (Windows).
            suppress_screen_update: Temporarily disable `app.ScreenUpdating` during batch execution (default True).

        Returns:
            JSON string with counts of executed operations and affected paragraphs.
        """
        return live_layout_tools.word_live_set_paragraph_spacing(
            filename, paragraph_index, start_paragraph, end_paragraph,
            space_before_pt, space_after_pt, line_spacing, line_spacing_rule,
            keep_with_next, keep_together, alignment,
            left_indent_cm, right_indent_cm, first_line_indent_cm,
            tab_stops, clear_existing_tabs, operations, suppress_screen_update,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Add Bookmark",
            destructiveHint=True,
        ),
    )
    def word_live_add_bookmark(
        filename: str = None,
        paragraph_index: int = 1,
        bookmark_name: str = "",
    ):
        """[Requires Word open — Windows or macOS] Add a named bookmark at a paragraph in a Word document open in Word.
        Paragraph is 1-indexed. Requires Word running."""
        return live_layout_tools.word_live_add_bookmark(
            filename, paragraph_index, bookmark_name,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Word Live Add Watermark",
            destructiveHint=True,
        ),
    )
    def word_live_add_watermark(
        filename: str = None,
        text: str = "TASLAK",
        font_size: int = 72,
        font_color: str = "C0C0C0",
        rotation: int = -45,
        section_index: int = 1,
    ):
        """[Windows only] Add a diagonal text watermark to a Word document open in Word. Requires Word running."""
        return live_layout_tools.word_live_add_watermark(
            filename, text, font_size, font_color, rotation, section_index,
        )

    # --- Layout, header/footer, spacing, bookmark, watermark tools ---

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Page Layout",
            destructiveHint=True,
        ),
    )
    def set_page_layout(
        filename: str,
        section_index: int = 0,
        orientation: str = None,
        page_width_inches: float = None,
        page_height_inches: float = None,
        margin_top_inches: float = None,
        margin_bottom_inches: float = None,
        margin_left_inches: float = None,
        margin_right_inches: float = None,
    ):
        """Set page layout (orientation, size, margins) for a document section."""
        return layout_tools.set_page_layout(
            filename, section_index, orientation,
            page_width_inches, page_height_inches,
            margin_top_inches, margin_bottom_inches,
            margin_left_inches, margin_right_inches,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Header/Footer",
            destructiveHint=True,
        ),
    )
    def add_header_footer(
        filename: str,
        section_index: int = 0,
        header_text: str = None,
        footer_text: str = None,
        header_alignment: str = "center",
        footer_alignment: str = "center",
    ):
        """Add header and/or footer text to a document section."""
        return layout_tools.add_header_footer(
            filename, section_index, header_text, footer_text,
            header_alignment, footer_alignment,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Page Numbers",
            destructiveHint=True,
        ),
    )
    def add_page_numbers(
        filename: str,
        section_index: int = 0,
        position: str = "footer",
        alignment: str = "center",
        prefix: str = "",
        suffix: str = "",
        include_total: bool = False,
    ):
        """Add page numbers to header or footer using PAGE/NUMPAGES fields."""
        return layout_tools.add_page_numbers(
            filename, section_index, position, alignment,
            prefix, suffix, include_total,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Section Break",
            destructiveHint=True,
        ),
    )
    def add_section_break(filename: str, break_type: str = "new_page"):
        """Add a section break (new_page, continuous, even_page, odd_page)."""
        return layout_tools.add_section_break(filename, break_type)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Set Paragraph Spacing",
            destructiveHint=True,
        ),
    )
    def set_paragraph_spacing(
        filename: str,
        paragraph_index: int = None,
        start_paragraph: int = None,
        end_paragraph: int = None,
        space_before_pt: float = None,
        space_after_pt: float = None,
        line_spacing: float = None,
        line_spacing_rule: str = None,
    ):
        """Set paragraph spacing (before/after/line) for one or a range of paragraphs.
        line_spacing_rule: single, 1.5_lines, double, exactly, at_least, multiple."""
        return layout_tools.set_paragraph_spacing(
            filename, paragraph_index, start_paragraph, end_paragraph,
            space_before_pt, space_after_pt, line_spacing, line_spacing_rule,
        )

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Bookmark",
            destructiveHint=True,
        ),
    )
    def add_bookmark(filename: str, paragraph_index: int, bookmark_name: str):
        """Add a named bookmark at a paragraph for cross-referencing."""
        return layout_tools.add_bookmark(filename, paragraph_index, bookmark_name)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Watermark",
            destructiveHint=True,
        ),
    )
    def add_watermark(
        filename: str,
        text: str = "TASLAK",
        font_size: int = 72,
        font_color: str = "C0C0C0",
        rotation: int = -45,
        section_index: int = 0,
    ):
        """Add a diagonal text watermark (e.g. TASLAK, GİZLİ, DRAFT) to a document."""
        return layout_tools.add_watermark(
            filename, text, font_size, font_color, rotation, section_index,
        )

    # --- Previously unregistered existing tools ---

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Table of Contents",
            destructiveHint=True,
        ),
    )
    def add_table_of_contents(filename: str, title: str = "Table of Contents", max_level: int = 3):
        """Add a table of contents based on heading styles."""
        return content_tools.add_table_of_contents(filename, title, max_level)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Merge Documents",
            destructiveHint=True,
        ),
    )
    def merge_documents(target_filename: str, source_filenames: list[str], add_page_breaks: bool = True):
        """Merge multiple Word documents into a single target document."""
        return document_tools.merge_documents(target_filename, source_filenames, add_page_breaks)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Restricted Editing",
            destructiveHint=True,
        ),
    )
    def add_restricted_editing(filename: str, password: str, editable_sections: list[str]):
        """Add restricted editing to a document, allowing editing only in specified sections."""
        return protection_tools.add_restricted_editing(filename, password, editable_sections)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Add Digital Signature",
            destructiveHint=True,
        ),
    )
    def add_digital_signature(filename: str, signer_name: str, reason: str = None):
        """Add a digital signature to a Word document."""
        return protection_tools.add_digital_signature(filename, signer_name, reason)

    @mcp.tool(
        annotations=ToolAnnotations(
            title="Verify Document",
            readOnlyHint=True,
        ),
    )
    def verify_document(filename: str, password: str = None):
        """Verify document protection and/or digital signature."""
        return protection_tools.verify_document(filename, password)


def run_server():
    """Run the Word Document MCP Server with configurable transport."""
    # Get transport configuration
    config = get_transport_config()
    
    # Setup logging
    # setup_logging(config['debug'])
    
    # Monkey-patch Document.save() to preserve comments.xml and other custom parts
    from word_document_server.utils.save_utils import install_save_hook
    install_save_hook()

    # Monkey-patch PhysPkgReader to detect Word-locked files
    from word_document_server.utils.path_utils import install_path_hook
    install_path_hook()

    # Register all tools
    register_tools()
    
    # Print startup information
    transport_type = config['transport']
    print(f"Starting Word Document MCP Server with {transport_type} transport...", file=sys.stderr)
    
    # if config['debug']:
    #     print(f"Configuration: {config}")
    
    try:
        if transport_type == 'stdio':
            # Run with stdio transport (default, backward compatible)
            print("Server running on stdio transport", file=sys.stderr)
            mcp.run(transport='stdio')
            
        elif transport_type == 'streamable-http':
            # Run with streamable HTTP transport
            print(f"Server running on streamable-http transport at http://{config['host']}:{config['port']}{config['path']}", file=sys.stderr)
            mcp.run(
                transport='streamable-http',
                host=config['host'],
                port=config['port'],
                path=config['path']
            )
            
        elif transport_type == 'sse':
            # Run with SSE transport
            print(f"Server running on SSE transport at http://{config['host']}:{config['port']}{config['sse_path']}", file=sys.stderr)
            mcp.run(
                transport='sse',
                host=config['host'],
                port=config['port'],
                path=config['sse_path']
            )
            
    except KeyboardInterrupt:
        print("\nShutting down server...", file=sys.stderr)
    except Exception as e:
        print(f"Error starting server: {e}", file=sys.stderr)
        if config['debug']:
            import traceback
            traceback.print_exc()
        sys.exit(1)
    
    return mcp


def main():
    """Main entry point for the server."""
    run_server()


if __name__ == "__main__":
    main()
