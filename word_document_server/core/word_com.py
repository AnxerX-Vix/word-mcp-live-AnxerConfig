"""COM connection manager for Microsoft Word on Windows.

Provides functions to connect to a running Word instance and find open documents.
Only works on Windows with pywin32 installed.
"""

import json
import os
import sys
import unicodedata
from contextlib import contextmanager


def get_word_app():
    """Get a reference to the running Word application via COM.

    Returns the Word.Application COM object that has open documents.
    When multiple Word instances are running, iterates through all
    Running Object Table (ROT) entries to find one with documents.
    Raises RuntimeError if Word is not running or not on Windows.
    """
    if sys.platform != "win32":
        raise RuntimeError("Word COM automation is only available on Windows")

    import win32com.client

    try:
        app = win32com.client.GetActiveObject("Word.Application")
        if app.Documents.Count > 0:
            return app
        # GetActiveObject found an empty instance — scan ROT for others
        app_with_docs = _find_word_with_docs()
        if app_with_docs is not None:
            return app_with_docs
        # No instance has documents; return the empty one (caller may open a file)
        return app
    except Exception:
        # GetActiveObject failed entirely — try ROT scan
        app_with_docs = _find_word_with_docs()
        if app_with_docs is not None:
            return app_with_docs
        raise RuntimeError(
            "Microsoft Word is not running. Please open Word first."
        )


def _find_word_with_docs():
    """Scan the Running Object Table for a Word.Application with open docs.

    Handles Office 365 / OneDrive scenarios where GetActiveObject returns an
    empty Application proxy.  In these cases, documents are registered in the
    ROT as file monikers (.docx paths or https://d.docs.live.net/... URLs).
    We grab the Document COM object from such a moniker and reach the real
    Application via ``doc.Application``.

    Returns the Word.Application COM object if found, or None.
    """
    try:
        import pythoncom
        import win32com.client

        rot = pythoncom.GetRunningObjectTable(0)
        enum = rot.EnumRunning()

        # Pass 1: look for a Word.Application ROT entry with documents
        monikers_to_retry = []
        while True:
            batch = enum.Next(1)
            if not batch:
                break
            moniker = batch[0]
            try:
                ctx = pythoncom.CreateBindCtx(0)
                name = moniker.GetDisplayName(ctx, None)
                obj = rot.GetObject(moniker)
                dispatch = obj.QueryInterface(pythoncom.IID_IDispatch)
                com_obj = win32com.client.Dispatch(dispatch)
                # Direct Application entry
                if hasattr(com_obj, "Documents") and hasattr(com_obj, "ActiveDocument"):
                    if com_obj.Documents.Count > 0:
                        return com_obj
                # Remember file monikers for pass 2
                if name and (name.lower().endswith(".docx") or name.lower().endswith(".doc")):
                    monikers_to_retry.append((name, moniker))
            except Exception:
                # Also collect file monikers we couldn't QI yet
                try:
                    ctx = pythoncom.CreateBindCtx(0)
                    name = moniker.GetDisplayName(ctx, None)
                    if name and (name.lower().endswith(".docx") or name.lower().endswith(".doc")):
                        monikers_to_retry.append((name, moniker))
                except Exception:
                    pass
                continue

        # Pass 2: try file monikers → Document → Application
        for name, moniker in monikers_to_retry:
            try:
                obj = rot.GetObject(moniker)
                dispatch = obj.QueryInterface(pythoncom.IID_IDispatch)
                doc = win32com.client.Dispatch(dispatch)
                app = doc.Application
                if app.Documents.Count > 0:
                    return app
            except Exception:
                continue
    except Exception:
        pass
    return None


def collect_open_documents(app):
    """Collect open Document COM objects defensively across broken COM proxies.

    In multi-process Word (/Automation -Embedding) or Compatibility Mode,
    ``app.Documents(i)`` can raise a COM exception even while ``app.ActiveDocument``
    or direct collection iteration works. Returns ``(docs, count, count_err,
    index_errors, active_doc)``.
    """
    active_doc = None
    try:
        active_doc = app.ActiveDocument
    except Exception:
        active_doc = None

    count = 0
    count_err = None
    try:
        count = int(app.Documents.Count)
    except Exception as e:
        count_err = e

    docs = []
    seen_keys = set()

    def _add_doc(doc_obj):
        if doc_obj is None:
            return
        key = None
        try:
            full = getattr(doc_obj, "FullName", None)
            if isinstance(full, str) and full:
                key = ("full", unicodedata.normalize("NFC", full).lower())
        except Exception:
            pass
        if key is None:
            try:
                name = getattr(doc_obj, "Name", None)
                if isinstance(name, str) and name:
                    key = ("name", unicodedata.normalize("NFC", name).lower())
            except Exception:
                pass
        if key is None:
            key = ("id", id(doc_obj))
        if key not in seen_keys:
            seen_keys.add(key)
            docs.append(doc_obj)

    index_errors = []
    for i in range(1, count + 1):
        try:
            _add_doc(app.Documents(i))
        except Exception as e:
            index_errors.append((i, e))

    if index_errors or count_err is not None or len(docs) < count:
        try:
            for d in app.Documents:
                _add_doc(d)
        except Exception:
            pass

    if active_doc is not None:
        _add_doc(active_doc)

    return docs, count, count_err, index_errors, active_doc


def find_document(app, filename: str = None):
    """Find an open document by filename.

    Args:
        app: Word.Application COM object.
        filename: Document name (basename) or full path.
                  If None or empty, returns the active document.
                  A basename shared by two open documents is refused;
                  a full path picks the exact one.

    Returns:
        Document COM object.

    Raises:
        ValueError: If the document is not found or no documents are open.
    """
    docs, count, count_err, _, active_doc = collect_open_documents(app)
    if count == 0 and not docs:
        if count_err is not None:
            raise count_err
        raise ValueError("No documents are open in Word")

    if not filename:
        if active_doc is not None:
            return active_doc
        if docs:
            return docs[0]
        return app.ActiveDocument

    target_basename = unicodedata.normalize('NFC', os.path.basename(filename)).lower()
    target_fullpath = (
        unicodedata.normalize('NFC', os.path.normpath(filename)).lower()
        if os.path.isabs(filename) else None
    )

    if target_fullpath:
        for doc in docs:
            try:
                if unicodedata.normalize('NFC', os.path.normpath(doc.FullName)).lower() == target_fullpath:
                    return doc
            except Exception:
                continue

    same_name = []
    for doc in docs:
        try:
            if unicodedata.normalize('NFC', doc.Name).lower() == target_basename:
                same_name.append(doc)
        except Exception:
            continue
    if len(same_name) == 1:
        return same_name[0]
    if len(same_name) > 1:
        raise ValueError(
            f"Two or more open documents are named '{same_name[0].Name}': "
            f"{[d.FullName for d in same_name]}. "
            "Pass the full path as filename to choose one."
        )

    open_docs = []
    for doc in docs:
        try:
            open_docs.append(doc.Name)
        except Exception:
            open_docs.append("<unavailable>")
    raise ValueError(
        f"Document '{filename}' is not open in Word. "
        f"Open documents: {open_docs}"
    )


@contextmanager
def undo_record(app, name: str, doc=None):
    """Wrap a block of COM mutations in a single Word UndoRecord.

    Groups all changes into one Ctrl+Z entry in Word's undo stack.
    The undo record name appears in Edit > Undo and in the undo history.
    Degrades gracefully on Word 2007 or earlier (no UndoRecord support).

    Args:
        app: Word.Application COM object.
        name: Label for the undo entry (truncated to 64 chars by Word).

    Usage::

        with undo_record(app, "MCP: Insert Text"):
            doc.Range(0, 0).InsertBefore("Hello")
    """
    # UndoRecord groups edits only on the ActiveDocument's undo stack; when the
    # target doc is not active, each COM edit lands as its own undo entry.
    prev = None
    if doc is not None:
        try:
            active = app.ActiveDocument
            if active.FullName != doc.FullName:
                prev = active
                doc.Activate()
        except Exception:
            prev = None
    rec = None
    try:
        rec = app.UndoRecord
        # Clean up stale undo record from a previous crash/interrupted session
        if rec.IsRecordingCustomRecord:
            try:
                rec.EndCustomRecord()
            except Exception:
                pass
        rec.StartCustomRecord(name[:64])
    except Exception:
        rec = None  # Word 2007 or earlier — proceed without
    try:
        yield
    finally:
        if rec is not None:
            try:
                rec.EndCustomRecord()
            except Exception:
                pass
        if prev is not None:
            try:
                prev.Activate()
            except Exception:
                pass


def set_author(app, name: str, initials: str = None):
    """Make Word attribute new revisions and comments to *name*.

    Word ignores Application.UserName when the user is signed in to Office,
    unless Options.UseLocalUserInfo ("Always use these values regardless of
    sign in to Office") is on. Turn it on for the duration of the edit.
    Returns the previous state for restore_author().
    """
    state = {"name": app.UserName, "initials": None, "local": None}
    try:
        state["local"] = app.Options.UseLocalUserInfo
        if not state["local"]:
            app.Options.UseLocalUserInfo = True
    except Exception:
        state["local"] = None  # Word 2013 or earlier: no such option
    app.UserName = name
    if initials:
        state["initials"] = app.UserInitials
        app.UserInitials = initials
    return state


def restore_author(app, state) -> None:
    """Undo set_author()."""
    app.UserName = state["name"]
    if state["initials"] is not None:
        app.UserInitials = state["initials"]
    if state["local"] is False:
        try:
            app.Options.UseLocalUserInfo = False
        except Exception:
            pass


# HRESULTs for "Word cannot take an automation call right now" (a dialog box
# or another modal state is open) and "the Word process went away".
_BUSY_HRESULTS = {-2147418111, -2147417846}  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
_GONE_HRESULTS = {-2147023174, -2147417848, -2147023170}  # RPC_S_SERVER_UNAVAILABLE, RPC_E_DISCONNECTED, RPC_S_CALL_FAILED
_LOCKED_SCODE = -2146823683  # "...not available because the document is locked for editing"
_BUSY_MSG = ("Word is not accepting commands right now, usually because a dialog box "
             "is open in Word. Close the dialog in Word and try again.")


def describe_error(e: Exception) -> str:
    """Turn a COM / pywin32 exception into a message a user can act on.

    Falls back to str(e) for anything not recognised.
    """
    raw = str(e)
    if isinstance(e, AttributeError) and raw.startswith("<unknown>."):
        # pywin32 raises this when Word refuses the member lookup; the HRESULT
        # is discarded, but in practice it means Word is in a modal state.
        return f"{_BUSY_MSG} (Word did not answer: {raw})"
    args = getattr(e, "args", ())
    if type(e).__name__ != "com_error" or not args:
        return raw
    hr = args[0]
    excepinfo = args[2] if len(args) > 2 and isinstance(args[2], tuple) else None
    scode = excepinfo[5] if excepinfo and len(excepinfo) > 5 else None
    desc = (excepinfo[2] or "").strip() if excepinfo and len(excepinfo) > 2 else ""
    if hr in _BUSY_HRESULTS or scode in _BUSY_HRESULTS:
        return _BUSY_MSG
    if hr in _GONE_HRESULTS or scode in _GONE_HRESULTS:
        return "Word closed or restarted during the call. Open the document in Word and try again."
    if scode == _LOCKED_SCODE or "locked for editing" in desc:
        return ("The document is protected (Restrict Editing) and Word refused this change. "
                f"Unprotect it in Word first. Word said: {desc}")
    if desc:
        return f"Word error: {desc}"
    return raw


def describe_error_structured(e: Exception, context: str = None) -> dict:
    """Return a structured error dict with error, hresult (hex), context, and suggestion."""
    args = getattr(e, "args", ())
    is_com = type(e).__name__ == "com_error" and bool(args)
    hr = args[0] if is_com and isinstance(args[0], int) else None
    excepinfo = args[2] if is_com and len(args) > 2 and isinstance(args[2], tuple) else None
    scode = excepinfo[5] if excepinfo and len(excepinfo) > 5 and isinstance(excepinfo[5], int) else None
    effective_hr = scode if (hr == -2147352567 and scode is not None) else hr
    hresult_hex = f"0x{effective_hr & 0xFFFFFFFF:08x}" if effective_hr is not None else None

    raw = str(e)
    desc = (excepinfo[2] or "").strip() if excepinfo and len(excepinfo) > 2 else ""

    if (isinstance(e, AttributeError) and raw.startswith("<unknown>.")) or hr in _BUSY_HRESULTS or scode in _BUSY_HRESULTS:
        suggestion = "Close any open dialog box or modal prompt in Microsoft Word and retry."
    elif hr in _GONE_HRESULTS or scode in _GONE_HRESULTS:
        suggestion = "Verify Microsoft Word is running and call word_live_list_open to confirm the document is open."
    elif scode == _LOCKED_SCODE or "locked for editing" in desc:
        suggestion = "Disable Restrict Editing or unlock the document in Word before making edits."
    elif hresult_hex == "0x800a1200":
        suggestion = "Check that list levels (1-9), 1-based indices, or numeric arguments are within Word's valid range."
    elif hresult_hex in ("0x800a1735", "0x800a173d"):
        suggestion = "Re-query document indices with word_live_get_info or word_live_list_open because targets may have shifted."
    elif is_com:
        suggestion = "Inspect the document state with word_live_list_open or word_live_get_info and retry with adjusted parameters."
    else:
        suggestion = "Verify tool parameters against the open document state and retry."

    return {
        "error": describe_error(e),
        "hresult": hresult_hex,
        "context": context,
        "suggestion": suggestion,
    }


def format_error_json(e: Exception, context: str = None) -> str:
    """Serialize describe_error_structured(e, context) as JSON."""
    return json.dumps(describe_error_structured(e, context=context), ensure_ascii=False)
