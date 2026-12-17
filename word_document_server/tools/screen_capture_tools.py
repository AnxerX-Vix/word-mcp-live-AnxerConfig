"""Screen capture tool for Microsoft Word documents via COM + Win32 API."""

import json
import os
import sys
import threading
import time
from typing import List, Optional

from word_document_server.core.word_com import describe_error

_MAC_AVAILABLE = sys.platform == 'darwin'
_CAPTURE_LOCK = threading.Lock()
_REPAINT_DELAY_SEC = 0.15


def _capture_window_to_png(hwnd: int) -> bytes:
    """Capture a window using PrintWindow and return PNG bytes.

    Args:
        hwnd: Window handle (HWND).

    Returns:
        PNG image bytes.
    """
    import win32gui
    import win32ui
    from ctypes import windll
    from PIL import Image
    import io

    rect = win32gui.GetWindowRect(hwnd)
    width = rect[2] - rect[0]
    height = rect[3] - rect[1]

    if width <= 0 or height <= 0:
        raise RuntimeError(f"Window has invalid dimensions: {width}x{height}")

    wDC = win32gui.GetWindowDC(hwnd)
    dcObj = win32ui.CreateDCFromHandle(wDC)
    cDC = dcObj.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(dcObj, width, height)
    cDC.SelectObject(bmp)

    # PW_RENDERFULLCONTENT = 2 — best quality on modern Windows
    result = windll.user32.PrintWindow(hwnd, cDC.GetSafeHdc(), 2)
    if not result:
        # Fallback to basic PrintWindow
        windll.user32.PrintWindow(hwnd, cDC.GetSafeHdc(), 0)

    bmpinfo = bmp.GetInfo()
    bmpstr = bmp.GetBitmapBits(True)
    img = Image.frombuffer(
        "RGB",
        (bmpinfo["bmWidth"], bmpinfo["bmHeight"]),
        bmpstr,
        "raw",
        "BGRX",
        0,
        1,
    )

    dcObj.DeleteDC()
    cDC.DeleteDC()
    win32gui.ReleaseDC(hwnd, wDC)
    win32gui.DeleteObject(bmp.GetHandle())

    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def _navigate_and_capture(app, doc, hwnd: int, page_num: Optional[int]) -> bytes:
    """Optionally jump to a 1-based page, allow Word UI to repaint, and capture PNG bytes."""
    if page_num is not None:
        app.Selection.GoTo(What=1, Which=1, Count=int(page_num))  # wdGoToPage, wdGoToAbsolute
        try:
            doc.ActiveWindow.ScrollIntoView(app.Selection.Range, True)
        except Exception:
            pass
        try:
            app.ScreenRefresh()
        except Exception:
            pass
        time.sleep(_REPAINT_DELAY_SEC)
    return _capture_window_to_png(hwnd)


def _page_output_path(base_output_path: Optional[str], safe_name: str, page_num: int) -> str:
    """Build a per-page PNG path without clobbering sibling pages."""
    if not base_output_path:
        temp_dir = os.path.join(os.environ.get("TEMP", "/tmp"), "word_mcp_captures")
        os.makedirs(temp_dir, exist_ok=True)
        return os.path.join(temp_dir, f"word_capture_{safe_name}_p{page_num}.png")
    if os.path.isdir(base_output_path):
        return os.path.join(base_output_path, f"word_capture_{safe_name}_p{page_num}.png")
    root, ext = os.path.splitext(base_output_path)
    return f"{root}_p{page_num}{ext or '.png'}"


async def word_screen_capture(
    filename: Optional[str] = None,
    output_path: Optional[str] = None,
    page: Optional[int] = None,
    pages: Optional[List[int]] = None,
) -> str:
    """Capture one or more screenshots of an open Word document window.

    Uses a module-level lock so concurrent calls do not overwrite `Selection.GoTo`
    navigation on the active Word window, and waits briefly for UI repaint before
    capturing.

    Args:
        filename: Document name to capture (None = active document).
        output_path: Where to save PNG. When `pages` is provided, `_p{n}` is appended
            before the file extension (or inside the directory if a folder path is given).
        page: Optional 1-based page number to navigate to before capturing (Windows).
        pages: Optional list of 1-based page numbers to capture sequentially in one call (Windows).

    Returns:
        JSON with path, dimensions, and document name (or `captures` list when `pages` is given).
    """
    if _MAC_AVAILABLE:
        from word_document_server.core.word_mac import mac_screen_capture
        return mac_screen_capture(filename=filename, output_path=output_path)

    if sys.platform != "win32":
        return json.dumps({"error": "Screen capture is only available on Windows"})

    if page is not None and int(page) < 1:
        return json.dumps({"error": f"page must be >= 1, got {page}"})

    if pages is not None:
        if not isinstance(pages, list) or not pages:
            return json.dumps({"error": "pages must be a non-empty list of 1-based integers"})
        try:
            page_list = [int(p) for p in pages]
        except (TypeError, ValueError):
            return json.dumps({"error": "pages must contain valid 1-based integers"})
        if any(p < 1 for p in page_list):
            return json.dumps({"error": f"all page numbers in pages must be >= 1, got {page_list}"})
    else:
        page_list = None

    try:
        from word_document_server.core.word_com import get_word_app, find_document
        from PIL import Image
        import io

        with _CAPTURE_LOCK:
            app = get_word_app()
            doc = find_document(app, filename)

            doc.ActiveWindow.Activate()
            hwnd = int(doc.ActiveWindow.Hwnd)
            if not hwnd:
                return json.dumps({"error": "Could not get Word window handle"})

            safe_name = doc.Name.replace(".docx", "").replace(".doc", "")

            if page_list is not None:
                captures = []
                for p_num in page_list:
                    try:
                        png_bytes = _navigate_and_capture(app, doc, hwnd, p_num)
                        p_path = _page_output_path(output_path, safe_name, p_num)
                        parent_dir = os.path.dirname(os.path.abspath(p_path))
                        if parent_dir:
                            os.makedirs(parent_dir, exist_ok=True)
                        with open(p_path, "wb") as f:
                            f.write(png_bytes)
                        img = Image.open(io.BytesIO(png_bytes))
                        captures.append({
                            "page": p_num,
                            "success": True,
                            "path": p_path,
                            "width": img.width,
                            "height": img.height,
                        })
                    except Exception as page_err:
                        captures.append({
                            "page": p_num,
                            "success": False,
                            "error": describe_error(page_err),
                        })
                return json.dumps({
                    "success": all(c["success"] for c in captures),
                    "document": doc.Name,
                    "count": len(captures),
                    "captures": captures,
                })

            png_bytes = _navigate_and_capture(app, doc, hwnd, page)

            if not output_path:
                temp_dir = os.path.join(
                    os.environ.get("TEMP", "/tmp"), "word_mcp_captures"
                )
                os.makedirs(temp_dir, exist_ok=True)
                output_path = os.path.join(temp_dir, f"word_capture_{safe_name}.png")

            with open(output_path, "wb") as f:
                f.write(png_bytes)

            img = Image.open(io.BytesIO(png_bytes))

            payload = {
                "success": True,
                "path": output_path,
                "width": img.width,
                "height": img.height,
                "document": doc.Name,
            }
            if page is not None:
                payload["page"] = int(page)
            return json.dumps(payload)

    except Exception as e:
        return json.dumps({"error": describe_error(e)})
