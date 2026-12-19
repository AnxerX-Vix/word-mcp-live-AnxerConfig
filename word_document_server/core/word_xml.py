"""Shared Flat-OPC (WordOpenXML) parser using lxml for fast in-memory Word audits.

Reads Word's in-memory ``WordOpenXML`` payload without touching files on disk or
mutating the open document. Designed as a single-IPC acceleration layer for
``word_live_audit_document``, ``word_live_diagnose_layout``,
``word_live_get_paragraph_format``, and ``word_live_manage_images``.
"""

import base64
import re
from collections import Counter
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

PKG_NS = "http://schemas.microsoft.com/office/2006/xmlPackage"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

NS = {
    "pkg": PKG_NS,
    "w": W_NS,
    "wp": WP_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "r": R_NS,
    "v": V_NS,
    "mc": MC_NS,
}

TWIPS_PER_PT = 20.0
TWIPS_PER_CM = 1440.0 / 2.54
EMU_PER_CM = 360000.0
PT_PER_CM = 72.0 / 2.54

_R_EMBED = f"{{{R_NS}}}embed"
_R_ID = f"{{{R_NS}}}id"

_W_VAL = f"{{{W_NS}}}val"
_W_W = f"{{{W_NS}}}w"
_W_H = f"{{{W_NS}}}h"
_W_TYPE = f"{{{W_NS}}}type"
_W_ORIENT = f"{{{W_NS}}}orient"
_W_NUM = f"{{{W_NS}}}num"
_W_POS = f"{{{W_NS}}}pos"
_W_LEADER = f"{{{W_NS}}}leader"
_W_BEFORE = f"{{{W_NS}}}before"
_W_AFTER = f"{{{W_NS}}}after"
_W_LINE = f"{{{W_NS}}}line"
_W_LINE_RULE = f"{{{W_NS}}}lineRule"
_W_LEFT = f"{{{W_NS}}}left"
_W_START = f"{{{W_NS}}}start"
_W_RIGHT = f"{{{W_NS}}}right"
_W_TOP = f"{{{W_NS}}}top"
_W_BOTTOM = f"{{{W_NS}}}bottom"
_W_HEADER = f"{{{W_NS}}}header"
_W_FOOTER = f"{{{W_NS}}}footer"
_W_HANGING = f"{{{W_NS}}}hanging"
_W_FIRST_LINE = f"{{{W_NS}}}firstLine"
_W_ASCII = f"{{{W_NS}}}ascii"
_W_HANSI = f"{{{W_NS}}}hAnsi"
_W_CS = f"{{{W_NS}}}cs"
_W_FILL = f"{{{W_NS}}}fill"
_W_STYLE_ID = f"{{{W_NS}}}styleId"
_W_DEFAULT = f"{{{W_NS}}}default"
_W_NUM_ID = f"{{{W_NS}}}numId"
_W_ABSTRACT_NUM_ID = f"{{{W_NS}}}abstractNumId"
_W_ILVL = f"{{{W_NS}}}ilvl"

_NUM_FMT_TO_LIST_TYPE = {
    "decimal": "arabic",
    "upperRoman": "upper_roman",
    "lowerRoman": "lower_roman",
    "upperLetter": "upper_letter",
    "lowerLetter": "lower_letter",
    "bullet": "bullet",
    "none": "none",
}
_JC_MAP = {
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
    "end": "right",
    "both": "justify",
    "justify": "justify",
    "distribute": "distribute",
}
_TAB_ALIGN_MAP = {
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
    "end": "right",
    "decimal": "decimal",
    "bar": "bar",
    "list": "list",
}
_TAB_LEADER_MAP = {
    "none": "none",
    "dot": "dots",
    "hyphen": "dashes",
    "underscore": "lines",
    "heavy": "heavy",
    "middleDot": "middle_dot",
}


def _w_on(el: Optional[etree._Element]) -> Optional[bool]:
    """Interpret a WordprocessingML toggle element (w:b, w:i, w:keepNext, etc.)."""
    if el is None:
        return None
    val = el.get(_W_VAL)
    if val is None:
        return True
    return val.lower() not in ("0", "false", "off", "none")


def _to_int(val: Optional[str]) -> Optional[int]:
    if val is None:
        return None
    try:
        return int(val)
    except (TypeError, ValueError):
        return None


def _to_float(val: Optional[str]) -> Optional[float]:
    if val is None:
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def _normalize_style_name(name: str) -> str:
    m = re.fullmatch(r"heading\s+(\d+)", name.strip(), re.IGNORECASE)
    if m:
        return f"Heading {m.group(1)}"
    if name.strip().lower() == "normal":
        return "Normal"
    if name.strip().lower() == "toc heading":
        return "TOC Heading"
    return name


def get_doc_word_open_xml(doc) -> Optional[str]:
    """Fetch Flat-OPC XML string from an open Word COM document, or None if unavailable."""
    for getter in (lambda: doc.WordOpenXML, lambda: doc.Content.WordOpenXML):
        try:
            val = getter()
            if isinstance(val, str) and "<" in val:
                return val
        except Exception:
            continue
    return None


def parse_flat_opc(xml_str: str) -> Dict[str, etree._Element]:
    """Parse a Flat-OPC ``<pkg:package>`` (or raw ``<w:document>``) into part roots."""
    if not isinstance(xml_str, str) or not xml_str.strip():
        return {}
    raw = xml_str.encode("utf-8") if xml_str.lstrip().startswith("<?xml") else xml_str.encode("utf-8")
    parser = etree.XMLParser(resolve_entities=False, huge_tree=True)
    root = etree.fromstring(raw, parser=parser)

    parts: Dict[str, etree._Element] = {}
    if root.tag == f"{{{PKG_NS}}}package":
        for part in root.findall(f"{{{PKG_NS}}}part"):
            name = part.get(f"{{{PKG_NS}}}name") or ""
            xml_data = part.find(f"{{{PKG_NS}}}xmlData")
            if name and xml_data is not None and len(xml_data) > 0:
                parts[name] = xml_data[0]
    elif root.tag == f"{{{W_NS}}}document":
        parts["/word/document.xml"] = root
    return parts


def extract_binary_images(xml_str: str) -> List[bytes]:
    """Extract and base64-decode image ``<pkg:binaryData>`` blobs from Flat-OPC XML."""
    return [entry["bytes"] for entry in extract_image_entries(xml_str)]


def _normalize_media_path(target: str) -> str:
    norm = target.replace("\\", "/").strip()
    if norm.startswith("/"):
        return norm.lower()
    if norm.startswith("../"):
        norm = norm.lstrip("./")
    if norm.startswith("word/"):
        return "/" + norm.lower()
    return "/word/" + norm.lstrip("./").lower()


def extract_image_entries(xml_str: str) -> List[Dict[str, Any]]:
    """Extract images in document order with ``r:embed`` / ``r:id`` relationship resolution.

    Returns a list of dicts: ``{"r_id", "is_inline", "name", "target", "content_type", "bytes"}``.
    Falls back to returning ``<pkg:binaryData>`` media parts in package order when
    ``/word/document.xml`` or its ``.rels`` part is absent (e.g. minimal single-image snippets).
    """
    if not isinstance(xml_str, str) or "<" not in xml_str:
        return []
    parser = etree.XMLParser(resolve_entities=False, huge_tree=True)
    root = etree.fromstring(xml_str.encode("utf-8"), parser=parser)
    if root.tag != f"{{{PKG_NS}}}package":
        return []

    media_by_path: Dict[str, Tuple[str, str, bytes]] = {}
    media_ordered: List[Dict[str, Any]] = []
    rels: Dict[str, str] = {}
    doc_el: Optional[etree._Element] = None

    for part in root.findall(f"{{{PKG_NS}}}part"):
        pname = part.get(f"{{{PKG_NS}}}name") or ""
        pname_low = pname.lower()
        ctype = (part.get(f"{{{PKG_NS}}}contentType") or "").lower()

        if pname_low.endswith("document.xml.rels"):
            xml_data = part.find(f"{{{PKG_NS}}}xmlData")
            if xml_data is not None and len(xml_data) > 0:
                rels_root = xml_data[0]
                for rel in rels_root.iter(f"{{{RELS_NS}}}Relationship"):
                    rid = rel.get("Id")
                    tgt = rel.get("Target")
                    if rid and tgt:
                        rels[rid] = tgt
            continue

        if pname_low == "/word/document.xml":
            xml_data = part.find(f"{{{PKG_NS}}}xmlData")
            if xml_data is not None and len(xml_data) > 0:
                doc_el = xml_data[0]
            continue

        if ctype.startswith("image/") or "/word/media/" in pname_low or pname_low.startswith("word/media/"):
            bdata = part.find(f"{{{PKG_NS}}}binaryData")
            if bdata is not None and bdata.text:
                try:
                    raw = base64.b64decode("".join(bdata.text.split()))
                except Exception:
                    continue
                norm = _normalize_media_path(pname)
                media_by_path[norm] = (pname, ctype, raw)
                media_ordered.append({
                    "r_id": None,
                    "is_inline": None,
                    "name": "",
                    "target": pname,
                    "content_type": ctype,
                    "bytes": raw,
                })

    if doc_el is not None and rels and media_by_path:
        entries: List[Dict[str, Any]] = []
        for node in doc_el.iter():
            tag = node.tag
            if tag == f"{{{WP_NS}}}inline":
                is_inline = True
            elif tag == f"{{{WP_NS}}}anchor":
                is_inline = False
            elif tag == f"{{{W_NS}}}pict":
                imdata = node.find(f".//{{{V_NS}}}imagedata")
                if imdata is None:
                    continue
                rid = imdata.get(_R_ID) or imdata.get(_R_EMBED)
                if not rid or rid not in rels:
                    continue
                tgt = rels[rid]
                hit = media_by_path.get(_normalize_media_path(tgt))
                if hit is None:
                    continue
                orig_name, ctype, raw = hit
                entries.append({
                    "r_id": rid,
                    "is_inline": False,
                    "name": "",
                    "target": orig_name,
                    "content_type": ctype,
                    "bytes": raw,
                })
                continue
            else:
                continue

            blip = node.find(f".//{{{A_NS}}}blip")
            if blip is None:
                continue
            rid = blip.get(_R_EMBED) or blip.get(_R_ID)
            if not rid or rid not in rels:
                continue
            tgt = rels[rid]
            hit = media_by_path.get(_normalize_media_path(tgt))
            if hit is None:
                continue
            orig_name, ctype, raw = hit
            docpr = node.find(f"{{{WP_NS}}}docPr")
            dname = (docpr.get("name") or "") if docpr is not None else ""
            entries.append({
                "r_id": rid,
                "is_inline": is_inline,
                "name": dname,
                "target": orig_name,
                "content_type": ctype,
                "bytes": raw,
            })
        if entries:
            return entries

    return media_ordered


def extract_target_image(
    xml_str: str,
    *,
    is_inline: Optional[bool] = None,
    ordinal_in_kind: int = 1,
    shape_name: Optional[str] = None,
) -> Optional[Dict[str, Any]]:
    """Resolve the exact image entry matching ``shape_name`` or ``(is_inline, ordinal_in_kind)``."""
    entries = extract_image_entries(xml_str)
    if not entries:
        return None
    if shape_name:
        for entry in entries:
            if entry.get("name") and entry["name"] == shape_name:
                return entry
    if is_inline is not None:
        filtered = [e for e in entries if e.get("is_inline") is is_inline]
        if filtered:
            idx = min(max(1, ordinal_in_kind), len(filtered)) - 1
            return filtered[idx]
    idx = min(max(1, ordinal_in_kind), len(entries)) - 1
    return entries[idx]


def _extract_rpr_props(rpr: Optional[etree._Element]) -> Dict[str, Any]:
    props: Dict[str, Any] = {}
    if rpr is None:
        return props
    rfonts = rpr.find(f"{{{W_NS}}}rFonts")
    if rfonts is not None:
        fname = rfonts.get(_W_ASCII) or rfonts.get(_W_HANSI) or rfonts.get(_W_CS)
        if fname:
            props["font_name"] = fname
    sz = rpr.find(f"{{{W_NS}}}sz")
    if sz is not None:
        half_pt = _to_float(sz.get(_W_VAL))
        if half_pt is not None and half_pt > 0:
            props["font_size"] = round(half_pt / 2.0, 2)
    b = _w_on(rpr.find(f"{{{W_NS}}}b"))
    if b is not None:
        props["bold"] = b
    it = _w_on(rpr.find(f"{{{W_NS}}}i"))
    if it is not None:
        props["italic"] = it
    color = rpr.find(f"{{{W_NS}}}color")
    if color is not None:
        cv = (color.get(_W_VAL) or "").strip().upper()
        if cv == "AUTO" or cv == "000000":
            props["font_color"] = None
        elif re.fullmatch(r"[0-9A-F]{6}", cv):
            props["font_color"] = f"#{cv}"
    hl = rpr.find(f"{{{W_NS}}}highlight")
    if hl is not None:
        hv = (hl.get(_W_VAL) or "").strip().lower()
        if hv and hv != "none":
            props["highlight_color"] = hv
    return props


def _dedup_tab_stops(tabs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    seen = set()
    out: List[Dict[str, Any]] = []
    for ts in tabs:
        key = (round(float(ts["position_pt"]), 2), ts["alignment"], ts["leader"])
        if key in seen:
            continue
        seen.add(key)
        out.append(ts)
    return out


def _extract_ppr_props(ppr: Optional[etree._Element]) -> Dict[str, Any]:
    props: Dict[str, Any] = {}
    if ppr is None:
        return props
    jc = ppr.find(f"{{{W_NS}}}jc")
    if jc is not None:
        jv = (jc.get(_W_VAL) or "").lower()
        if jv in _JC_MAP:
            props["alignment"] = _JC_MAP[jv]
    spacing = ppr.find(f"{{{W_NS}}}spacing")
    if spacing is not None:
        bef = _to_float(spacing.get(_W_BEFORE))
        if bef is not None:
            props["space_before_pt"] = round(bef / TWIPS_PER_PT, 2)
        aft = _to_float(spacing.get(_W_AFTER))
        if aft is not None:
            props["space_after_pt"] = round(aft / TWIPS_PER_PT, 2)
        line = _to_float(spacing.get(_W_LINE))
        lrule = (spacing.get(_W_LINE_RULE) or "auto").lower()
        if line is not None:
            if lrule == "exact":
                props["line_spacing_rule"] = "exactly"
                props["line_spacing"] = round(line / TWIPS_PER_PT, 2)
            elif lrule == "atleast":
                props["line_spacing_rule"] = "at_least"
                props["line_spacing"] = round(line / TWIPS_PER_PT, 2)
            else:
                if abs(line - 240.0) < 1.0:
                    props["line_spacing_rule"] = "single"
                elif abs(line - 360.0) < 1.0:
                    props["line_spacing_rule"] = "1.5_lines"
                elif abs(line - 480.0) < 1.0:
                    props["line_spacing_rule"] = "double"
                else:
                    props["line_spacing_rule"] = "multiple"
                props["line_spacing"] = round((line / 240.0) * 12.0, 2)
    ind = ppr.find(f"{{{W_NS}}}ind")
    if ind is not None:
        left_tw = _to_float(ind.get(_W_LEFT) or ind.get(_W_START))
        if left_tw is not None:
            props["left_indent_pt"] = round(left_tw / TWIPS_PER_PT, 2)
        hang_tw = _to_float(ind.get(_W_HANGING))
        first_tw = _to_float(ind.get(_W_FIRST_LINE))
        if hang_tw is not None:
            props["first_line_indent_pt"] = round(-hang_tw / TWIPS_PER_PT, 2)
        elif first_tw is not None:
            props["first_line_indent_pt"] = round(first_tw / TWIPS_PER_PT, 2)
    pbb = _w_on(ppr.find(f"{{{W_NS}}}pageBreakBefore"))
    if pbb is not None:
        props["page_break_before"] = pbb
    kn = _w_on(ppr.find(f"{{{W_NS}}}keepNext"))
    if kn is not None:
        props["keep_with_next"] = kn
    kl = _w_on(ppr.find(f"{{{W_NS}}}keepLines"))
    if kl is not None:
        props["keep_together"] = kl
    ol = ppr.find(f"{{{W_NS}}}outlineLvl")
    if ol is not None:
        olv = _to_int(ol.get(_W_VAL))
        if olv is not None and 0 <= olv <= 9:
            props["outline_level"] = olv + 1
    num_pr = ppr.find(f"{{{W_NS}}}numPr")
    if num_pr is not None:
        nid = num_pr.find(f"{{{W_NS}}}numId")
        ilvl = num_pr.find(f"{{{W_NS}}}ilvl")
        if nid is not None:
            props["num_id"] = _to_int(nid.get(_W_VAL))
        if ilvl is not None:
            props["ilvl"] = _to_int(ilvl.get(_W_VAL))
    tabs_el = ppr.find(f"{{{W_NS}}}tabs")
    if tabs_el is not None:
        parsed_tabs: List[Dict[str, Any]] = []
        for tab in tabs_el.findall(f"{{{W_NS}}}tab"):
            tv = (tab.get(_W_VAL) or "left").lower()
            if tv == "clear":
                continue
            pos_tw = _to_float(tab.get(_W_POS))
            if pos_tw is None:
                continue
            parsed_tabs.append({
                "position_pt": round(pos_tw / TWIPS_PER_PT, 2),
                "alignment": _TAB_ALIGN_MAP.get(tv, tv),
                "leader": _TAB_LEADER_MAP.get((tab.get(_W_LEADER) or "none").lower(), "none"),
            })
        if parsed_tabs:
            props["tab_stops"] = _dedup_tab_stops(parsed_tabs)
    return props


def _int_to_alpha(n: int, upper: bool = True) -> str:
    if n < 1:
        return str(n)
    chars: List[str] = []
    cur = n
    while cur > 0:
        cur, rem = divmod(cur - 1, 26)
        chars.append(chr((ord("A") if upper else ord("a")) + rem))
    return "".join(reversed(chars))


def _int_to_roman(n: int, upper: bool = True) -> str:
    if n < 1:
        return str(n)
    pairs = (
        (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
        (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
        (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
    )
    parts: List[str] = []
    cur = n
    for val, sym in pairs:
        cnt, cur = divmod(cur, val)
        if cnt:
            parts.append(sym * cnt)
    out = "".join(parts)
    return out if upper else out.lower()


def _format_num(val: int, num_fmt: str) -> Optional[str]:
    if num_fmt == "decimal":
        return str(val)
    if num_fmt == "upperLetter":
        return _int_to_alpha(val, upper=True)
    if num_fmt == "lowerLetter":
        return _int_to_alpha(val, upper=False)
    if num_fmt == "upperRoman":
        return _int_to_roman(val, upper=True)
    if num_fmt == "lowerRoman":
        return _int_to_roman(val, upper=False)
    if num_fmt == "none":
        return ""
    return None


def _extract_tbl_borders(borders_el: Optional[etree._Element]) -> Dict[str, str]:
    out: Dict[str, str] = {}
    if borders_el is None:
        return out
    for child in borders_el:
        if not isinstance(child.tag, str):
            continue
        side = child.tag.split("}")[-1]
        bv = (child.get(_W_VAL) or "").strip().lower()
        if bv:
            out[side] = bv
    return out


def _parse_lvl_el(lvl_el: etree._Element) -> Dict[str, Any]:
    nf_el = lvl_el.find(f"{{{W_NS}}}numFmt")
    fv = (nf_el.get(_W_VAL) or "").strip() if nf_el is not None else ""
    lt_el = lvl_el.find(f"{{{W_NS}}}lvlText")
    start_el = lvl_el.find(f"{{{W_NS}}}start")
    restart_el = lvl_el.find(f"{{{W_NS}}}lvlRestart")
    start_val = _to_int(start_el.get(_W_VAL)) if start_el is not None else 1
    restart_val = _to_int(restart_el.get(_W_VAL)) if restart_el is not None else None
    return {
        "num_fmt": fv,
        "list_type": _NUM_FMT_TO_LIST_TYPE.get(fv, fv or "arabic"),
        "lvl_text": lt_el.get(_W_VAL) if lt_el is not None else None,
        "start": start_val if start_val is not None else 1,
        "start_override": None,
        "lvl_restart": restart_val,
        "is_lgl": bool(_w_on(lvl_el.find(f"{{{W_NS}}}isLgl"))),
        "ppr": _extract_ppr_props(lvl_el.find(f"{{{W_NS}}}pPr")),
    }


def _normalize_table_style_name(sid: str, disp: Optional[str]) -> str:
    if disp:
        return disp
    if sid.lower() == "tablegrid":
        return "Table Grid"
    return sid


def parse_styles_and_numbering(
    parts: Dict[str, etree._Element],
) -> Tuple[Dict[str, Dict[str, Any]], str, Dict[Tuple[int, int], Dict[str, Any]], Dict[str, Dict[str, Any]]]:
    """Parse ``styles.xml`` (paragraph + table styles with ``basedOn``) and ``numbering.xml``."""
    styles_el = parts.get("/word/styles.xml")
    defaults: Dict[str, Any] = {
        "name": "Normal",
        "font_name": "",
        "font_size": None,
        "bold": False,
        "italic": False,
        "font_color": None,
        "alignment": "left",
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "line_spacing": 12.0,
        "line_spacing_rule": "single",
        "left_indent_pt": 0.0,
        "first_line_indent_pt": 0.0,
        "page_break_before": False,
        "keep_with_next": False,
        "keep_together": False,
        "outline_level": 10,
        "num_id": None,
        "ilvl": 0,
        "tab_stops": [],
    }
    raw_styles: Dict[str, Dict[str, Any]] = {}
    based_on: Dict[str, str] = {}
    raw_table_styles: Dict[str, Dict[str, Any]] = {}
    table_based_on: Dict[str, str] = {}
    default_style_id = "Normal"

    if styles_el is not None:
        doc_defs = styles_el.find(f"{{{W_NS}}}docDefaults")
        if doc_defs is not None:
            rpr_def = doc_defs.find(f"{{{W_NS}}}rPrDefault/{{{W_NS}}}rPr")
            ppr_def = doc_defs.find(f"{{{W_NS}}}pPrDefault/{{{W_NS}}}pPr")
            defaults.update(_extract_rpr_props(rpr_def))
            defaults.update(_extract_ppr_props(ppr_def))

        for st in styles_el.findall(f"{{{W_NS}}}style"):
            stype = (st.get(_W_TYPE) or "").lower()
            sid = st.get(_W_STYLE_ID)
            if not sid:
                continue
            name_el = st.find(f"{{{W_NS}}}name")
            raw_name = name_el.get(_W_VAL) if name_el is not None and name_el.get(_W_VAL) else None
            bo = st.find(f"{{{W_NS}}}basedOn")
            bo_val = bo.get(_W_VAL) if bo is not None and bo.get(_W_VAL) else None

            if stype == "paragraph":
                disp = _normalize_style_name(raw_name) if raw_name else _normalize_style_name(sid)
                if st.get(_W_DEFAULT) in ("1", "true"):
                    default_style_id = sid
                props: Dict[str, Any] = {"name": disp}
                props.update(_extract_ppr_props(st.find(f"{{{W_NS}}}pPr")))
                props.update(_extract_rpr_props(st.find(f"{{{W_NS}}}rPr")))
                raw_styles[sid] = props
                if bo_val:
                    based_on[sid] = bo_val
            elif stype == "table":
                raw_table_styles[sid] = {
                    "name": _normalize_table_style_name(sid, raw_name),
                    "borders": _extract_tbl_borders(st.find(f"{{{W_NS}}}tblPr/{{{W_NS}}}tblBorders")),
                    "ppr": _extract_ppr_props(st.find(f"{{{W_NS}}}pPr")),
                }
                if bo_val:
                    table_based_on[sid] = bo_val

    resolved_styles: Dict[str, Dict[str, Any]] = {}

    def _resolve(sid: str, visiting: set) -> Dict[str, Any]:
        if sid in resolved_styles:
            return resolved_styles[sid]
        if sid in visiting or sid not in raw_styles:
            return dict(defaults)
        visiting.add(sid)
        parent_id = based_on.get(sid)
        base = dict(_resolve(parent_id, visiting)) if parent_id else dict(defaults)
        own = raw_styles[sid]
        merged = dict(base)
        merged.update(own)
        if "tab_stops" in own and base.get("tab_stops"):
            merged["tab_stops"] = _dedup_tab_stops(list(base["tab_stops"]) + list(own["tab_stops"]))
        resolved_styles[sid] = merged
        visiting.discard(sid)
        return merged

    for sid in raw_styles:
        _resolve(sid, set())

    if default_style_id not in resolved_styles:
        resolved_styles[default_style_id] = dict(defaults)

    table_styles: Dict[str, Dict[str, Any]] = {}

    def _resolve_table(sid: str, visiting: set) -> Dict[str, Any]:
        if sid in table_styles:
            return table_styles[sid]
        if sid in visiting or sid not in raw_table_styles:
            return {"name": _normalize_table_style_name(sid, None), "borders": {}, "ppr": {}}
        visiting.add(sid)
        parent_id = table_based_on.get(sid)
        base = _resolve_table(parent_id, visiting) if parent_id else {"name": sid, "borders": {}, "ppr": {}}
        own = raw_table_styles[sid]
        merged_borders = dict(base.get("borders") or {})
        merged_borders.update(own.get("borders") or {})
        merged_ppr = dict(base.get("ppr") or {})
        merged_ppr.update(own.get("ppr") or {})
        entry = {"name": own["name"], "borders": merged_borders, "ppr": merged_ppr}
        table_styles[sid] = entry
        visiting.discard(sid)
        return entry

    for sid in raw_table_styles:
        _resolve_table(sid, set())

    # Parse numbering.xml: (numId, ilvl) -> full level definition dict
    num_defs: Dict[Tuple[int, int], Dict[str, Any]] = {}
    num_el = parts.get("/word/numbering.xml")
    if num_el is not None:
        abs_levels: Dict[int, Dict[int, Dict[str, Any]]] = {}
        for abs_num in num_el.findall(f"{{{W_NS}}}abstractNum"):
            aid = _to_int(abs_num.get(_W_ABSTRACT_NUM_ID))
            if aid is None:
                continue
            lvl_dict: Dict[int, Dict[str, Any]] = {}
            for lvl in abs_num.findall(f"{{{W_NS}}}lvl"):
                il = _to_int(lvl.get(_W_ILVL))
                if il is not None:
                    lvl_dict[il] = _parse_lvl_el(lvl)
            abs_levels[aid] = lvl_dict

        for num in num_el.findall(f"{{{W_NS}}}num"):
            nid = _to_int(num.get(_W_NUM_ID))
            aid_el = num.find(f"{{{W_NS}}}abstractNumId")
            aid = _to_int(aid_el.get(_W_VAL)) if aid_el is not None else None
            if nid is None or aid is None or aid not in abs_levels:
                continue
            # Start with copies of abstractNum levels
            per_lvl: Dict[int, Dict[str, Any]] = {
                il: dict(ldef, ppr=dict(ldef.get("ppr") or {}))
                for il, ldef in abs_levels[aid].items()
            }
            for ovr in num.findall(f"{{{W_NS}}}lvlOverride"):
                il = _to_int(ovr.get(_W_ILVL))
                if il is None:
                    continue
                nested_lvl = ovr.find(f"{{{W_NS}}}lvl")
                if nested_lvl is not None:
                    per_lvl[il] = _parse_lvl_el(nested_lvl)
                so_el = ovr.find(f"{{{W_NS}}}startOverride")
                if so_el is not None:
                    so_val = _to_int(so_el.get(_W_VAL))
                    if so_val is not None:
                        entry = per_lvl.setdefault(il, {
                            "num_fmt": "decimal",
                            "list_type": "arabic",
                            "lvl_text": f"%{il + 1}.",
                            "start": 1,
                            "start_override": None,
                            "lvl_restart": None,
                            "is_lgl": False,
                            "ppr": {},
                        })
                        entry["start_override"] = so_val
            for il, ldef in per_lvl.items():
                num_defs[(nid, il)] = ldef

    return resolved_styles, default_style_id, num_defs, table_styles


def _parse_single_sect_pr(sect_pr: etree._Element, index: int) -> Dict[str, Any]:
    pg_sz = sect_pr.find(f"{{{W_NS}}}pgSz")
    pg_mar = sect_pr.find(f"{{{W_NS}}}pgMar")
    cols_el = sect_pr.find(f"{{{W_NS}}}cols")
    w_tw = _to_float(pg_sz.get(_W_W)) if pg_sz is not None else 11906.0
    h_tw = _to_float(pg_sz.get(_W_H)) if pg_sz is not None else 16838.0
    w_tw = 11906.0 if w_tw is None else w_tw
    h_tw = 16838.0 if h_tw is None else h_tw
    orient = (pg_sz.get(_W_ORIENT) if pg_sz is not None else None) or ("landscape" if w_tw > h_tw else "portrait")

    def _mar_cm(attr: str, default_tw: float) -> float:
        tw = _to_float(pg_mar.get(attr)) if pg_mar is not None else default_tw
        return round((default_tw if tw is None else tw) / TWIPS_PER_CM, 2)

    margins = {
        "top": _mar_cm(_W_TOP, 1440.0),
        "bottom": _mar_cm(_W_BOTTOM, 1440.0),
        "left": _mar_cm(_W_LEFT, 1440.0),
        "right": _mar_cm(_W_RIGHT, 1440.0),
        "header": _mar_cm(_W_HEADER, 720.0),
        "footer": _mar_cm(_W_FOOTER, 720.0),
    }
    page_w_cm = round(w_tw / TWIPS_PER_CM, 2)
    page_h_cm = round(h_tw / TWIPS_PER_CM, 2)
    content_w_cm = round(max(0.0, page_w_cm - margins["left"] - margins["right"]), 2)
    title_pg = sect_pr.find(f"{{{W_NS}}}titlePg")
    diff_first = bool(_w_on(title_pg)) if title_pg is not None else False
    cols = _to_int(cols_el.get(_W_NUM)) if cols_el is not None else 1
    return {
        "index": index,
        "page_width_cm": page_w_cm,
        "page_height_cm": page_h_cm,
        "orientation": orient,
        "margins_cm": margins,
        "content_width_cm": content_w_cm,
        "different_first_page": diff_first,
        "columns": cols if cols and cols > 0 else 1,
    }


def parse_sections(body_el: Optional[etree._Element]) -> List[Dict[str, Any]]:
    """Extract 1-based section page geometry from ``<w:body>``."""
    if body_el is None:
        return []
    sect_prs: List[etree._Element] = []
    for p in body_el.findall(f"{{{W_NS}}}p"):
        sp = p.find(f"{{{W_NS}}}pPr/{{{W_NS}}}sectPr")
        if sp is not None:
            sect_prs.append(sp)
    trailing = body_el.find(f"{{{W_NS}}}sectPr")
    if trailing is not None:
        sect_prs.append(trailing)
    return [_parse_single_sect_pr(sp, idx) for idx, sp in enumerate(sect_prs, 1)]


def _extract_para_text_and_breaks(p_el: etree._Element) -> Tuple[str, int]:
    """Read visible text and manual page-break count for a ``<w:p>``, skipping textboxes/Fallback."""
    chunks: List[str] = []
    manual_breaks = 0

    def _walk(node: etree._Element) -> None:
        nonlocal manual_breaks
        tag = node.tag
        if tag in (f"{{{W_NS}}}txbxContent", f"{{{MC_NS}}}Fallback", f"{{{W_NS}}}del", f"{{{W_NS}}}delText"):
            return
        if tag == f"{{{W_NS}}}t" and node.text:
            chunks.append(node.text)
            return
        if tag == f"{{{W_NS}}}tab":
            chunks.append("\t")
            return
        if tag == f"{{{W_NS}}}cr":
            chunks.append("\r")
            return
        if tag == f"{{{W_NS}}}br":
            if (node.get(_W_TYPE) or "").lower() == "page":
                manual_breaks += 1
            else:
                chunks.append("\x0b")
            return
        for child in node:
            _walk(child)

    _walk(p_el)
    return "".join(chunks), manual_breaks


def _first_run_rpr(p_el: etree._Element) -> Optional[etree._Element]:
    """Return direct rPr from the first visible run in ``<w:p>`` (skipping textboxes/Fallback)."""
    for r in p_el.iter():
        if r.tag in (f"{{{W_NS}}}txbxContent", f"{{{MC_NS}}}Fallback"):
            continue
        if r.tag == f"{{{W_NS}}}r":
            rpr = r.find(f"{{{W_NS}}}rPr")
            if rpr is not None:
                return rpr
    ppr_rpr = p_el.find(f"{{{W_NS}}}pPr/{{{W_NS}}}rPr")
    return ppr_rpr


def _advance_and_format_list(
    num_id: int,
    ilvl: int,
    num_defs: Dict[Tuple[int, int], Dict[str, Any]],
    counters: Dict[int, Dict[int, int]],
) -> Tuple[str, Optional[str], bool]:
    """Advance sequential numbering counters and return (list_type, list_string, unresolved)."""
    ldef = num_defs.get((num_id, ilvl))
    if ldef is None:
        return "arabic", None, True

    cur_map = counters.setdefault(num_id, {})
    start_val = ldef["start_override"] if ldef.get("start_override") is not None else ldef.get("start", 1)
    if ilvl not in cur_map:
        cur_map[ilvl] = start_val
    else:
        cur_map[ilvl] += 1

    # Reset deeper levels honoring lvlRestart
    for k in [lv for lv in cur_map if lv > ilvl]:
        k_def = num_defs.get((num_id, k))
        k_restart = k_def.get("lvl_restart") if k_def else None
        if k_restart == 0:
            continue
        if k_restart is None or ilvl <= k_restart - 1:
            del cur_map[k]

    list_type = ldef.get("list_type") or "arabic"
    num_fmt = ldef.get("num_fmt") or ""
    lvl_text = ldef.get("lvl_text")

    if num_fmt == "bullet":
        return "bullet", (lvl_text if lvl_text is not None else "•"), False
    if num_fmt == "none":
        return "none", "", False
    if lvl_text is None:
        return list_type, None, True

    unresolved = False
    is_lgl = bool(ldef.get("is_lgl"))

    def _repl(match: re.Match) -> str:
        nonlocal unresolved
        ref_ilvl = int(match.group(1)) - 1
        ref_def = num_defs.get((num_id, ref_ilvl))
        if ref_def is None:
            unresolved = True
            return match.group(0)
        ref_fmt = "decimal" if is_lgl else (ref_def.get("num_fmt") or "decimal")
        if ref_ilvl in cur_map:
            ref_val = cur_map[ref_ilvl]
        else:
            ref_val = ref_def["start_override"] if ref_def.get("start_override") is not None else ref_def.get("start", 1)
        rendered = _format_num(ref_val, ref_fmt)
        if rendered is None:
            unresolved = True
            return match.group(0)
        return rendered

    list_str = re.sub(r"%([1-9])", _repl, lvl_text)
    if unresolved:
        return list_type, None, True
    return list_type, list_str, False


def _build_para_dict(
    p_el: etree._Element,
    index: int,
    resolved_styles: Dict[str, Dict[str, Any]],
    default_style_id: str,
    num_defs: Dict[Tuple[int, int], Dict[str, Any]],
    counters: Dict[int, Dict[int, int]],
    in_table: bool,
    table_index: Optional[int],
    row_idx: Optional[int],
    col_idx: Optional[int],
    tbl_style_name: Optional[str],
) -> Dict[str, Any]:
    ppr = p_el.find(f"{{{W_NS}}}pPr")
    has_explicit_pstyle = False
    style_id = default_style_id
    if ppr is not None:
        ps = ppr.find(f"{{{W_NS}}}pStyle")
        if ps is not None and ps.get(_W_VAL):
            style_id = ps.get(_W_VAL) or default_style_id
            has_explicit_pstyle = True

    base = dict(resolved_styles.get(style_id) or resolved_styles.get(default_style_id) or {})
    style_name = base.get("name") or _normalize_style_name(style_id)
    if in_table and tbl_style_name and (not has_explicit_pstyle or style_id == default_style_id):
        style_name = tbl_style_name

    direct_ppr = _extract_ppr_props(ppr)
    base_tabs = list(base.get("tab_stops") or [])

    # Resolve effective num_id / ilvl (direct overrides style)
    eff_num_id = direct_ppr["num_id"] if "num_id" in direct_ppr else base.get("num_id")
    eff_ilvl = direct_ppr["ilvl"] if "ilvl" in direct_ppr else (base.get("ilvl") or 0)

    # Apply numbering.xml level indentation/tabs beneath direct pPr
    if isinstance(eff_num_id, int) and eff_num_id > 0:
        ldef = num_defs.get((eff_num_id, eff_ilvl))
        if ldef:
            lvl_ppr = ldef.get("ppr") or {}
            for k in ("left_indent_pt", "first_line_indent_pt"):
                if k in lvl_ppr:
                    base[k] = lvl_ppr[k]
            if "tab_stops" in lvl_ppr and lvl_ppr["tab_stops"]:
                base_tabs = _dedup_tab_stops(base_tabs + list(lvl_ppr["tab_stops"]))
                base["tab_stops"] = base_tabs

    base.update(direct_ppr)
    if "tab_stops" in direct_ppr and base_tabs:
        base["tab_stops"] = _dedup_tab_stops(base_tabs + list(direct_ppr["tab_stops"]))

    rpr = _first_run_rpr(p_el)
    if rpr is not None:
        base.update(_extract_rpr_props(rpr))

    text, manual_breaks = _extract_para_text_and_breaks(p_el)
    list_type = None
    list_level = None
    list_string = None
    list_string_unresolved = False
    if isinstance(eff_num_id, int) and eff_num_id > 0:
        list_type, list_string, list_string_unresolved = _advance_and_format_list(
            eff_num_id, eff_ilvl, num_defs, counters,
        )
        list_level = eff_ilvl + 1

    return {
        "index": index,
        "text": text,
        "style": style_name,
        "font_name": base.get("font_name") or "",
        "font_size": base.get("font_size"),
        "bold": bool(base.get("bold", False)),
        "italic": bool(base.get("italic", False)),
        "font_color": base.get("font_color"),
        "alignment": base.get("alignment") or "left",
        "space_before_pt": float(base.get("space_before_pt") or 0.0),
        "space_after_pt": float(base.get("space_after_pt") or 0.0),
        "line_spacing": float(base.get("line_spacing") or 12.0),
        "line_spacing_rule": base.get("line_spacing_rule") or "single",
        "page_break_before": bool(base.get("page_break_before", False)),
        "keep_with_next": bool(base.get("keep_with_next", False)),
        "keep_together": bool(base.get("keep_together", False)),
        "left_indent_pt": float(base.get("left_indent_pt") or 0.0),
        "first_line_indent_pt": float(base.get("first_line_indent_pt") or 0.0),
        "tab_stops": list(base.get("tab_stops") or []),
        "list_type": list_type,
        "list_level": list_level,
        "list_string": list_string,
        "list_string_unresolved": list_string_unresolved,
        "highlight_color": base.get("highlight_color"),
        "manual_page_breaks": manual_breaks,
        "in_table": in_table,
        "table_index": table_index,
        "row": row_idx,
        "col": col_idx,
        "is_row_end_mark": False,
    }


def extract_body_paragraphs(
    parts: Dict[str, etree._Element],
    include_row_end_marks: bool = True,
) -> List[Dict[str, Any]]:
    """Walk ``<w:body>`` in document order and return resolved paragraph dicts."""
    doc_el = parts.get("/word/document.xml")
    if doc_el is None:
        return []
    body_el = doc_el.find(f"{{{W_NS}}}body")
    if body_el is None:
        return []
    resolved_styles, default_style_id, num_defs, table_styles = parse_styles_and_numbering(parts)
    counters: Dict[int, Dict[int, int]] = {}
    out: List[Dict[str, Any]] = []
    tbl_counter = 0

    def _walk_container(
        container: etree._Element,
        in_table: bool,
        t_idx: Optional[int],
        r_idx: Optional[int],
        c_idx: Optional[int],
        tbl_style_name: Optional[str],
    ) -> None:
        nonlocal tbl_counter
        for child in container:
            if child.tag == f"{{{W_NS}}}p":
                out.append(_build_para_dict(
                    child, len(out) + 1, resolved_styles, default_style_id, num_defs, counters,
                    in_table, t_idx, r_idx, c_idx, tbl_style_name,
                ))
            elif child.tag == f"{{{W_NS}}}tbl":
                tbl_counter += 1
                cur_t = tbl_counter
                ts_el = child.find(f"{{{W_NS}}}tblPr/{{{W_NS}}}tblStyle")
                ts_name = None
                ts_ppr: Dict[str, Any] = {}
                if ts_el is not None and ts_el.get(_W_VAL):
                    ts_id = ts_el.get(_W_VAL) or ""
                    ts_info = table_styles.get(ts_id)
                    ts_name = ts_info["name"] if ts_info else _normalize_table_style_name(ts_id, None)
                    if ts_info and ts_info.get("ppr"):
                        ts_ppr = ts_info["ppr"]
                for row_num, tr in enumerate(child.findall(f"{{{W_NS}}}tr"), 1):
                    for col_num, tc in enumerate(tr.findall(f"{{{W_NS}}}tc"), 1):
                        _walk_container(tc, True, cur_t, row_num, col_num, ts_name)
                    if include_row_end_marks:
                        rem_base = dict(resolved_styles.get(default_style_id) or {})
                        rem_base.update(ts_ppr)
                        out.append({
                            "index": len(out) + 1,
                            "text": "",
                            "style": ts_name or "Normal",
                            "font_name": "",
                            "font_size": None,
                            "bold": False,
                            "italic": False,
                            "font_color": None,
                            "alignment": "left",
                            "space_before_pt": float(rem_base.get("space_before_pt") or 0.0),
                            "space_after_pt": float(rem_base.get("space_after_pt") or 0.0),
                            "line_spacing": float(rem_base.get("line_spacing") or 12.0),
                            "line_spacing_rule": rem_base.get("line_spacing_rule") or "single",
                            "page_break_before": False,
                            "keep_with_next": False,
                            "keep_together": False,
                            "left_indent_pt": 0.0,
                            "first_line_indent_pt": 0.0,
                            "tab_stops": [],
                            "list_type": None,
                            "list_level": None,
                            "list_string": None,
                            "list_string_unresolved": False,
                            "highlight_color": None,
                            "manual_page_breaks": 0,
                            "in_table": True,
                            "table_index": cur_t,
                            "row": None,
                            "col": None,
                            "is_row_end_mark": True,
                        })

    _walk_container(body_el, False, None, None, None, None)
    return out


def _table_width_cm(tbl_el: etree._Element) -> float:
    tbl_w = tbl_el.find(f"{{{W_NS}}}tblPr/{{{W_NS}}}tblW")
    if tbl_w is not None and (tbl_w.get(_W_TYPE) or "").lower() == "dxa":
        tw = _to_float(tbl_w.get(_W_W))
        if tw is not None and tw > 0:
            return round(tw / TWIPS_PER_CM, 2)
    grid = tbl_el.find(f"{{{W_NS}}}tblGrid")
    if grid is not None:
        total = 0.0
        for col in grid.findall(f"{{{W_NS}}}gridCol"):
            tw = _to_float(col.get(_W_W))
            if tw is not None and tw > 0:
                total += tw
        if total > 0:
            return round(total / TWIPS_PER_CM, 2)
    return 0.0


def _table_has_borders(tbl_el: etree._Element, table_styles: Dict[str, Dict[str, Any]]) -> bool:
    merged: Dict[str, str] = {}
    ts_el = tbl_el.find(f"{{{W_NS}}}tblPr/{{{W_NS}}}tblStyle")
    if ts_el is not None and ts_el.get(_W_VAL):
        ts_info = table_styles.get(ts_el.get(_W_VAL) or "")
        if ts_info and ts_info.get("borders"):
            merged.update(ts_info["borders"])

    direct_borders = _extract_tbl_borders(tbl_el.find(f"{{{W_NS}}}tblPr/{{{W_NS}}}tblBorders"))
    merged.update(direct_borders)
    if any(bv not in ("", "none", "nil") for bv in merged.values()):
        return True

    # If direct tblBorders explicitly cleared every side to none/nil, respect that unless cells define borders.
    for tc in tbl_el.findall(f".//{{{W_NS}}}tcPr/{{{W_NS}}}tcBorders"):
        for bv in _extract_tbl_borders(tc).values():
            if bv not in ("", "none", "nil"):
                return True
    return False


def _has_non_zero_crop(container_el: etree._Element) -> bool:
    for sr in container_el.iter(f"{{{A_NS}}}srcRect"):
        for side in ("l", "r", "t", "b"):
            val = _to_int(sr.get(side))
            if val is not None and val != 0:
                return True
    return False


def audit_flat_opc(
    xml_str: str,
    include_details: Optional[List[str]] = None,
    max_fonts: int = 15,
    max_colors: int = 20,
) -> Dict[str, Any]:
    """Compute a compact structural audit from a document's Flat-OPC XML string."""
    parts = parse_flat_opc(xml_str)
    doc_el = parts.get("/word/document.xml")
    if doc_el is None:
        raise ValueError("WordOpenXML payload does not contain /word/document.xml")
    body_el = doc_el.find(f"{{{W_NS}}}body")
    if body_el is None:
        raise ValueError("WordOpenXML /word/document.xml is missing <w:body>")

    wanted = (
        {s.lower() for s in include_details}
        if include_details is not None
        else {"sections", "fonts", "colors", "tables", "images"}
    )
    sections = parse_sections(body_el)
    default_content_w = sections[0]["content_width_cm"] if sections else 15.92

    def _sec_content_w(sec_idx: int) -> float:
        if 1 <= sec_idx <= len(sections):
            return sections[sec_idx - 1]["content_width_cm"]
        return default_content_w

    resolved_styles, default_style_id, _, table_styles = parse_styles_and_numbering(parts)
    font_counts: Counter = Counter()
    font_sizes: set = set()
    text_colors: Counter = Counter()
    shading_colors: Counter = Counter()
    highlight_colors: Counter = Counter()
    table_summaries: List[Dict[str, Any]] = []
    image_summaries: List[Dict[str, Any]] = []
    warnings: List[str] = []
    xml_para_count = 0
    cur_sec = 1

    def _scan_drawing_images(p_el: etree._Element, sec_idx: int) -> None:
        cw = _sec_content_w(sec_idx)
        for node in p_el.iter():
            if node.tag == f"{{{WP_NS}}}inline":
                is_inline = True
            elif node.tag == f"{{{WP_NS}}}anchor":
                is_inline = False
            else:
                continue
            ext = node.find(f"{{{WP_NS}}}extent")
            cx = _to_float(ext.get("cx")) if ext is not None else 0.0
            cy = _to_float(ext.get("cy")) if ext is not None else 0.0
            w_cm = round((cx or 0.0) / EMU_PER_CM, 2)
            h_cm = round((cy or 0.0) / EMU_PER_CM, 2)
            has_crop = _has_non_zero_crop(node)
            exceeds = bool(cw > 0 and w_cm > cw + 0.05)
            idx = len(image_summaries) + 1
            image_summaries.append({
                "index": idx,
                "is_inline": is_inline,
                "width_cm": w_cm,
                "height_cm": h_cm,
                "has_crop": has_crop,
                "exceeds_content_width": exceeds,
            })
            if exceeds:
                warnings.append(
                    f"Image {idx} width ({w_cm} cm) exceeds section {sec_idx} content width ({cw} cm)."
                )

    def _scan_para(p_el: etree._Element, sec_idx: int) -> None:
        nonlocal xml_para_count
        xml_para_count += 1
        ppr = p_el.find(f"{{{W_NS}}}pPr")
        sid = default_style_id
        if ppr is not None:
            ps = ppr.find(f"{{{W_NS}}}pStyle")
            if ps is not None and ps.get(_W_VAL):
                sid = ps.get(_W_VAL) or default_style_id
            shd = ppr.find(f"{{{W_NS}}}shd")
            if shd is not None:
                fv = (shd.get(_W_FILL) or "").strip().upper()
                if re.fullmatch(r"[0-9A-F]{6}", fv) and fv != "FFFFFF":
                    shading_colors[f"#{fv}"] += 1

        st_props = resolved_styles.get(sid) or resolved_styles.get(default_style_id) or {}
        st_font = st_props.get("font_name") or ""
        st_size = st_props.get("font_size")

        for r in p_el.findall(f".//{{{W_NS}}}r"):
            rpr = r.find(f"{{{W_NS}}}rPr")
            r_font = st_font
            r_size = st_size
            if rpr is not None:
                rf = rpr.find(f"{{{W_NS}}}rFonts")
                if rf is not None:
                    r_font = rf.get(_W_ASCII) or rf.get(_W_HANSI) or rf.get(_W_CS) or st_font
                sz = rpr.find(f"{{{W_NS}}}sz")
                if sz is not None:
                    hp = _to_float(sz.get(_W_VAL))
                    if hp is not None and hp > 0:
                        r_size = round(hp / 2.0, 2)
                col = rpr.find(f"{{{W_NS}}}color")
                if col is not None:
                    cv = (col.get(_W_VAL) or "").strip().upper()
                    if re.fullmatch(r"[0-9A-F]{6}", cv) and cv != "000000":
                        text_colors[f"#{cv}"] += 1
                hl = rpr.find(f"{{{W_NS}}}highlight")
                if hl is not None:
                    hv = (hl.get(_W_VAL) or "").strip().lower()
                    if hv and hv != "none":
                        highlight_colors[hv] += 1
                shd = rpr.find(f"{{{W_NS}}}shd")
                if shd is not None:
                    fv = (shd.get(_W_FILL) or "").strip().upper()
                    if re.fullmatch(r"[0-9A-F]{6}", fv) and fv != "FFFFFF":
                        shading_colors[f"#{fv}"] += 1
            if r_font:
                font_counts[r_font] += 1
            if r_size is not None:
                font_sizes.add(r_size)

        _scan_drawing_images(p_el, sec_idx)

    def _scan_table(tbl_el: etree._Element, sec_idx: int) -> None:
        cw = _sec_content_w(sec_idx)
        trs = tbl_el.findall(f"{{{W_NS}}}tr")
        rows = len(trs)
        cols = max((len(tr.findall(f"{{{W_NS}}}tc")) for tr in trs), default=0)
        tot_w = _table_width_cm(tbl_el)
        exceeds = bool(cw > 0 and tot_w > cw + 0.05)
        repeat_hdr = any(
            _w_on(tr.find(f"{{{W_NS}}}trPr/{{{W_NS}}}tblHeader")) is True
            for tr in trs[:1]
        )
        has_borders = _table_has_borders(tbl_el, table_styles)
        t_idx = len(table_summaries) + 1
        table_summaries.append({
            "index": t_idx,
            "rows": rows,
            "cols": cols,
            "total_width_cm": tot_w,
            "exceeds_content_width": exceeds,
            "repeat_header_row": repeat_hdr,
            "has_borders": has_borders,
        })
        if exceeds:
            warnings.append(
                f"Table {t_idx} width ({tot_w} cm) exceeds section {sec_idx} content width ({cw} cm)."
            )
        if rows > 1 and not repeat_hdr:
            warnings.append(
                f"Table {t_idx} has {rows} rows without repeat header row (tblHeader)."
            )
        for tr in trs:
            for tc in tr.findall(f"{{{W_NS}}}tc"):
                tc_shd = tc.find(f"{{{W_NS}}}tcPr/{{{W_NS}}}shd")
                if tc_shd is not None:
                    fv = (tc_shd.get(_W_FILL) or "").strip().upper()
                    if re.fullmatch(r"[0-9A-F]{6}", fv) and fv != "FFFFFF":
                        shading_colors[f"#{fv}"] += 1
                for child in tc:
                    if child.tag == f"{{{W_NS}}}p":
                        _scan_para(child, sec_idx)
                    elif child.tag == f"{{{W_NS}}}tbl":
                        _scan_table(child, sec_idx)

    for child in body_el:
        if child.tag == f"{{{W_NS}}}p":
            _scan_para(child, cur_sec)
            if child.find(f"{{{W_NS}}}pPr/{{{W_NS}}}sectPr") is not None:
                cur_sec += 1
        elif child.tag == f"{{{W_NS}}}tbl":
            _scan_table(child, cur_sec)

    if text_colors:
        sample = ", ".join(c for c, _ in text_colors.most_common(5))
        warnings.append(f"Non-black text color(s) detected: {sample}.")

    result: Dict[str, Any] = {
        "xml_paragraphs": xml_para_count,
        "tables": len(table_summaries),
        "images": len(image_summaries),
        "sections_count": len(sections),
        "warnings": warnings,
    }
    if "sections" in wanted:
        result["sections"] = sections
    if "fonts" in wanted:
        result["fonts"] = [
            {"name": name, "count": cnt}
            for name, cnt in font_counts.most_common(max(1, int(max_fonts)))
        ]
        result["font_sizes_pt"] = sorted(font_sizes)
    if "colors" in wanted:
        cap = max(1, int(max_colors))
        result["colors"] = {
            "text_colors": [{"color": c, "count": cnt} for c, cnt in text_colors.most_common(cap)],
            "shading_colors": [{"color": c, "count": cnt} for c, cnt in shading_colors.most_common(cap)],
            "highlight_colors": [{"color": c, "count": cnt} for c, cnt in highlight_colors.most_common(cap)],
        }
    if "tables" in wanted:
        result["table_summaries"] = table_summaries
    if "images" in wanted:
        result["image_summaries"] = image_summaries
    return result
