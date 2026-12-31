from __future__ import annotations

import difflib
import hashlib
import html
import io
import os
import posixpath
import re
import threading
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from urllib.parse import unquote

from lxml import etree
from PIL import Image

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
A = f"{{{A_NS}}}"
V = f"{{{V_NS}}}"
O = f"{{{O_NS}}}"
MC = f"{{{MC_NS}}}"

TOKEN_RE = re.compile(r"\s+|[^\s\w]+|\w+", re.UNICODE)
WS_RE = re.compile(r"\s+")

HIGHLIGHT_MAP = {
    "yellow": "#fef08a",
    "green": "#bbf7d0",
    "cyan": "#a5f3fc",
    "magenta": "#f5d0fe",
    "blue": "#bfdbfe",
    "red": "#fecaca",
    "darkBlue": "#93c5fd",
    "darkCyan": "#67e8f9",
    "darkGreen": "#86efac",
    "darkMagenta": "#e9d5ff",
    "darkRed": "#fca5a5",
    "darkYellow": "#fde047",
    "darkGray": "#d1d5db",
    "lightGray": "#e5e7eb",
    "black": "#111827",
}

MIME_MAP = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".bmp": "image/bmp",
    ".webp": "image/webp",
    ".svg": "image/svg+xml",
    ".tif": "image/tiff",
    ".tiff": "image/tiff",
    ".emf": "application/octet-stream",
    ".wmf": "application/octet-stream",
}


@dataclass
class DocBlock:
    index: int
    kind: str  # "heading" | "paragraph" | "list" | "table" | "image"
    text: str
    html: str
    level: int = 0
    align: str = "left"
    list_marker: str = ""
    table_rows: list[list[dict[str, str]]] = field(default_factory=list)
    images: list[dict[str, str]] = field(default_factory=list)
    style_name: str = ""


@dataclass
class ParsedDoc:
    doc_id: str
    path: str
    name: str
    size: int
    mtime: float
    blocks: list[DocBlock]
    media: dict[str, tuple[bytes, str]]  # media_name -> (raw_bytes, mime)
    stats: dict[str, Any]
    headings: list[dict[str, Any]]
    error: str | None = None


def normalize_text(text: str, ignore_ws: bool = True, ignore_case: bool = False) -> str:
    s = unicodedata.normalize("NFC", text or "")
    s = s.replace("\u00a0", " ").replace("\u200b", "")
    if ignore_ws:
        s = WS_RE.sub(" ", s).strip()
    if ignore_case:
        s = s.lower()
    return s


def _localname(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def _parse_relationships(
    zf: zipfile.ZipFile,
    rel_path: str = "word/_rels/document.xml.rels",
) -> dict[str, dict[str, Any]]:
    rels: dict[str, dict[str, Any]] = {}
    try:
        raw = zf.read(rel_path)
    except KeyError:
        # Case-insensitive fallback for rels path
        low = {n.lower(): n for n in zf.namelist()}
        actual = low.get(rel_path.lower())
        if not actual:
            return rels
        raw = zf.read(actual)
    root = etree.fromstring(raw)
    for rel in root:
        if _localname(rel.tag) != "Relationship":
            continue
        rid = rel.get("Id")
        target = (rel.get("Target") or "").strip()
        rel_type = (rel.get("Type") or "").strip()
        target_mode = (rel.get("TargetMode") or "").strip().lower()
        if rid and target:
            norm_t = target.replace("\\", "/").lower()
            ext = Path(unquote(norm_t)).suffix.lower()
            is_img = (
                target_mode != "external"
                and (
                    "/image" in rel_type.lower()
                    or "media/" in norm_t
                    or ext in MIME_MAP
                )
            )
            rels[rid] = {"target": target, "type": rel_type, "is_image": is_img}
    return rels


def _parse_styles(zf: zipfile.ZipFile) -> dict[str, dict[str, Any]]:
    styles: dict[str, dict[str, Any]] = {}
    try:
        raw = zf.read("word/styles.xml")
    except KeyError:
        return styles
    root = etree.fromstring(raw)
    for st in root.findall(f"{W}style"):
        sid = st.get(f"{W}styleId")
        if not sid:
            continue
        name_el = st.find(f"{W}name")
        name = name_el.get(f"{W}val", sid) if name_el is not None else sid
        outline_lvl = None
        ppr = st.find(f"{W}pPr")
        if ppr is not None:
            ol = ppr.find(f"{W}outlineLvl")
            if ol is not None and ol.get(f"{W}val") is not None:
                try:
                    outline_lvl = int(ol.get(f"{W}val")) + 1
                except ValueError:
                    pass
        styles[sid] = {"name": name, "outline_lvl": outline_lvl}
    return styles


def _parse_numbering(zf: zipfile.ZipFile) -> dict[str, dict[int, str]]:
    """Map numId -> {ilvl: numFmt} to distinguish bullets vs numbered lists."""
    result: dict[str, dict[int, str]] = {}
    try:
        raw = zf.read("word/numbering.xml")
    except KeyError:
        return result
    root = etree.fromstring(raw)
    abstract_map: dict[str, dict[int, str]] = {}
    for ab in root.findall(f"{W}abstractNum"):
        ab_id = ab.get(f"{W}abstractNumId")
        if not ab_id:
            continue
        lvls: dict[int, str] = {}
        for lvl in ab.findall(f"{W}lvl"):
            try:
                ilvl = int(lvl.get(f"{W}ilvl", "0"))
            except ValueError:
                ilvl = 0
            fmt_el = lvl.find(f"{W}numFmt")
            fmt = fmt_el.get(f"{W}val", "bullet") if fmt_el is not None else "bullet"
            lvls[ilvl] = fmt
        abstract_map[ab_id] = lvls
    for num in root.findall(f"{W}num"):
        num_id = num.get(f"{W}numId")
        ab_ref = num.find(f"{W}abstractNumId")
        if num_id and ab_ref is not None:
            ab_id = ab_ref.get(f"{W}val")
            if ab_id in abstract_map:
                result[num_id] = abstract_map[ab_id]
    return result


def _detect_heading_level(style_id: str, styles: dict[str, dict[str, Any]], ppr: etree._Element | None) -> int:
    if ppr is not None:
        ol = ppr.find(f"{W}outlineLvl")
        if ol is not None and ol.get(f"{W}val") is not None:
            try:
                lvl = int(ol.get(f"{W}val")) + 1
                if 1 <= lvl <= 6:
                    return lvl
            except ValueError:
                pass
    info = styles.get(style_id, {})
    if info.get("outline_lvl") and 1 <= info["outline_lvl"] <= 6:
        return int(info["outline_lvl"])
    sname = (info.get("name") or style_id or "").strip().lower()
    if sname == "title":
        return 1
    if sname == "subtitle":
        return 2
    m = re.match(r"heading\s*([1-6])", sname)
    if m:
        return int(m.group(1))
    m2 = re.match(r"heading([1-6])", (style_id or "").lower())
    if m2:
        return int(m2.group(1))
    return 0


def _extract_run_style(rpr: etree._Element | None) -> tuple[bool, bool, bool, bool, str, str, str]:
    bold = italic = underline = strike = False
    color = ""
    bg = ""
    size_px = ""
    if rpr is None:
        return bold, italic, underline, strike, color, bg, size_px
    b_el = rpr.find(f"{W}b")
    if b_el is not None and b_el.get(f"{W}val", "1") not in ("0", "false"):
        bold = True
    i_el = rpr.find(f"{W}i")
    if i_el is not None and i_el.get(f"{W}val", "1") not in ("0", "false"):
        italic = True
    u_el = rpr.find(f"{W}u")
    if u_el is not None and u_el.get(f"{W}val", "single") != "none":
        underline = True
    s_el = rpr.find(f"{W}strike")
    if s_el is not None and s_el.get(f"{W}val", "1") not in ("0", "false"):
        strike = True
    c_el = rpr.find(f"{W}color")
    if c_el is not None:
        val = (c_el.get(f"{W}val") or "").strip()
        if re.fullmatch(r"[0-9A-Fa-f]{6}", val) and val.lower() not in ("000000", "auto"):
            color = f"#{val}"
    hl_el = rpr.find(f"{W}highlight")
    if hl_el is not None:
        hv = hl_el.get(f"{W}val", "")
        if hv in HIGHLIGHT_MAP:
            bg = HIGHLIGHT_MAP[hv]
    sz_el = rpr.find(f"{W}sz")
    if sz_el is not None:
        try:
            half_pts = int(sz_el.get(f"{W}val", "0"))
            pts = half_pts / 2.0
            if 7 <= pts <= 36 and abs(pts - 11.0) >= 2.0 and abs(pts - 12.0) >= 2.0:
                size_px = f"{min(max(pts * 1.25, 11), 30):.0f}px"
        except ValueError:
            pass
    return bold, italic, underline, strike, color, bg, size_px


def _hex_luminance(hex_color: str) -> float:
    h = hex_color.lstrip("#").strip()
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", h):
        return 0.0
    r = int(h[0:2], 16) / 255.0
    g = int(h[2:4], 16) / 255.0
    b = int(h[4:6], 16) / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _extract_shd_fill(pr_el: etree._Element | None) -> str:
    if pr_el is None:
        return ""
    shd = pr_el.find(f"{W}shd")
    if shd is None:
        return ""
    fill = (shd.get(f"{W}fill") or "").strip()
    if re.fullmatch(r"[0-9A-Fa-f]{6}", fill) and fill.lower() not in ("ffffff", "auto"):
        return f"#{fill}"
    return ""


def _extract_paragraph_content(
    p_el: etree._Element,
    doc_id: str,
    rels: dict[str, dict[str, Any]],
    media_store: dict[str, tuple[bytes, str]],
    zf: zipfile.ZipFile,
    zip_index: dict[str, str],
    styles: dict[str, dict[str, Any]],
    numbering: dict[str, dict[int, str]],
    list_counters: dict[tuple[str, int], int],
    has_dark_bg: bool = False,
) -> tuple[str, str, int, str, str, list[dict[str, str]], str]:
    ppr = p_el.find(f"{W}pPr")
    style_id = ""
    align = "left"
    list_marker = ""
    if ppr is not None:
        ps = ppr.find(f"{W}pStyle")
        if ps is not None:
            style_id = ps.get(f"{W}val", "")
        jc = ppr.find(f"{W}jc")
        if jc is not None:
            jv = jc.get(f"{W}val", "")
            if jv in ("center", "right", "both", "distribute"):
                align = "justify" if jv in ("both", "distribute") else jv
        numpr = ppr.find(f"{W}numPr")
        if numpr is not None:
            ilvl_el = numpr.find(f"{W}ilvl")
            numid_el = numpr.find(f"{W}numId")
            ilvl = int(ilvl_el.get(f"{W}val", "0")) if ilvl_el is not None else 0
            num_id = numid_el.get(f"{W}val", "") if numid_el is not None else ""
            if num_id and num_id != "0":
                fmt = numbering.get(num_id, {}).get(ilvl, "bullet")
                indent = "  " * min(ilvl, 4)
                if fmt == "bullet":
                    bullet = "•" if ilvl == 0 else ("◦" if ilvl == 1 else "▪")
                    list_marker = f"{indent}{bullet}"
                else:
                    key = (num_id, ilvl)
                    list_counters[key] = list_counters.get(key, 0) + 1
                    # reset deeper levels
                    for k in list(list_counters.keys()):
                        if k[0] == num_id and k[1] > ilvl:
                            del list_counters[k]
                    list_marker = f"{indent}{list_counters[key]}."

    level = _detect_heading_level(style_id, styles, ppr)
    style_name = styles.get(style_id, {}).get("name", style_id)

    text_parts: list[str] = []
    html_parts: list[str] = []
    images: list[dict[str, str]] = []

    seen_para_rids: set[str] = set()

    def _collect_images_from_node(node: etree._Element, seen_rids: set[str]) -> int:
        """Namespace-agnostic recursive image collector covering OOXML, Strict OOXML, VML, Compatibility Mode."""
        found = 0
        lname = _localname(node.tag)
        if lname == "AlternateContent":
            choice = None
            fallback = None
            for ch in node:
                cl = _localname(ch.tag)
                if cl == "Choice":
                    choice = ch
                elif cl == "Fallback":
                    fallback = ch
            if choice is not None:
                found += _collect_images_from_node(choice, seen_rids)
            if found == 0 and fallback is not None:
                found += _collect_images_from_node(fallback, seen_rids)
            return found

        # Skip deleted tracked-change subtrees
        if lname == "del":
            return 0

        # Check all attributes on this element for image relationship IDs (prefer embed over link)
        attrs = list(node.attrib.items())
        # Put 'embed' / 'id' / 'relid' ahead of 'link'
        attrs.sort(key=lambda kv: 0 if _localname(kv[0]) in ("embed", "id", "relid") else 1)
        for attr_k, attr_v in attrs:
            if attr_v in rels and attr_v not in seen_rids and rels[attr_v]["is_image"]:
                # Avoid matching hyperlink r:id on <w:hyperlink>
                if lname == "hyperlink":
                    continue
                seen_rids.add(attr_v)
                img_info = _register_media(doc_id, rels[attr_v]["target"], zf, zip_index, media_store)
                if img_info:
                    images.append(img_info)
                    found += 1

        for ch in node:
            found += _collect_images_from_node(ch, seen_rids)
        return found

    def process_run(r_el: etree._Element) -> None:
        rpr = r_el.find(f"{W}rPr")
        bold, italic, underline, strike, color, bg, size_px = _extract_run_style(rpr)
        r_text_chunks: list[str] = []
        for child in r_el:
            lname = _localname(child.tag)
            if lname == "t":
                if child.text:
                    r_text_chunks.append(child.text)
            elif lname == "tab":
                r_text_chunks.append("\t")
            elif lname in ("br", "cr"):
                if child.get(f"{W}type") != "page":
                    r_text_chunks.append("\n")
            elif lname in ("drawing", "pict", "object", "AlternateContent"):
                _collect_images_from_node(child, seen_para_rids)
        if not r_text_chunks:
            return
        chunk = unicodedata.normalize("NFC", "".join(r_text_chunks))
        text_parts.append(chunk)
        esc = html.escape(chunk).replace("\n", "<br>").replace("\t", "&emsp;")
        css_parts: list[str] = []
        if color:
            # Prevent invisible white/near-white Word text on light backgrounds when shading isn't dark
            if has_dark_bg or _hex_luminance(color) <= 0.72:
                css_parts.append(f"color:{color}")
        if bg:
            css_parts.append(f"background:{bg};padding:0 2px;border-radius:2px")
        if size_px and level == 0:
            css_parts.append(f"font-size:{size_px}")
        frag = esc
        if bold:
            frag = f"<strong>{frag}</strong>"
        if italic:
            frag = f"<em>{frag}</em>"
        if underline:
            frag = f"<u>{frag}</u>"
        if strike:
            frag = f"<s>{frag}</s>"
        if css_parts:
            frag = f'<span style="{";".join(css_parts)}">{frag}</span>'
        html_parts.append(frag)

    def walk_p_children(container: etree._Element) -> None:
        for child in container:
            lname = _localname(child.tag)
            if lname == "r":
                process_run(child)
            elif lname in ("drawing", "pict", "object"):
                _collect_images_from_node(child, seen_para_rids)
            elif lname == "AlternateContent":
                choice = None
                fallback = None
                for ch in child:
                    cl = _localname(ch.tag)
                    if cl == "Choice":
                        choice = ch
                    elif cl == "Fallback":
                        fallback = ch
                before_img = len(images)
                before_txt = len(text_parts)
                if choice is not None:
                    walk_p_children(choice)
                if len(images) == before_img and len(text_parts) == before_txt and fallback is not None:
                    walk_p_children(fallback)
            elif lname in ("hyperlink", "ins", "smartTag", "fldSimple", "customXml", "moveTo", "sdtContent"):
                walk_p_children(child)
            elif lname == "sdt":
                for sub in child:
                    if _localname(sub.tag) == "sdtContent":
                        walk_p_children(sub)

    walk_p_children(p_el)

    raw_text = "".join(text_parts)
    if list_marker and raw_text.strip():
        full_text = f"{list_marker} {raw_text}"
        full_html = f'<span class="list-marker">{html.escape(list_marker)}</span> ' + "".join(html_parts)
    else:
        full_text = raw_text
        full_html = "".join(html_parts)

    return full_text, full_html, level, align, list_marker, images, style_name


def _register_media(
    doc_id: str,
    target: str,
    zf: zipfile.ZipFile,
    zip_index: dict[str, str],
    media_store: dict[str, tuple[bytes, str]],
) -> dict[str, str] | None:
    t = unquote(target.strip().replace("\\", "/"))
    if not t or t.startswith("http://") or t.startswith("https://") or t.startswith("file:"):
        return None
    candidates = [
        posixpath.normpath(posixpath.join("word", t)).lstrip("/"),
        t.lstrip("/"),
        f"word/media/{Path(t).name}",
    ]
    data: bytes | None = None
    matched_path = candidates[0]
    for cand in candidates:
        actual = zip_index.get(cand.lower())
        if actual is not None:
            try:
                data = zf.read(actual)
                matched_path = actual
                break
            except KeyError:
                pass
    if data is None:
        return None

    orig_name = Path(matched_path).name
    ext = Path(matched_path).suffix.lower() or ".bin"
    sha = hashlib.sha1(data).hexdigest()[:12]

    # Convert legacy/non-web formats (TIFF, BMP, WMF, EMF) to PNG via Pillow so Chromium renders them!
    out_bytes = data
    out_ext = ext
    if ext in (".tif", ".tiff", ".bmp", ".wmf", ".emf"):
        try:
            with Image.open(io.BytesIO(data)) as pil_im:
                buf = io.BytesIO()
                pil_im.convert("RGBA").save(buf, format="PNG")
                out_bytes = buf.getvalue()
                out_ext = ".png"
        except Exception:
            pass

    safe_name = f"{sha}{out_ext}"
    mime = MIME_MAP.get(out_ext, "application/octet-stream")
    media_store[safe_name] = (out_bytes, mime)
    renderable = mime.startswith("image/") and out_ext not in (".emf", ".wmf", ".tif", ".tiff")
    return {
        "name": safe_name,
        "orig": orig_name,
        "sha1": sha,
        "mime": mime,
        "url": f"/api/media/{doc_id}/{safe_name}",
        "renderable": "1" if renderable else "0",
    }


def _extract_table_block(
    tbl_el: etree._Element,
    doc_id: str,
    rels: dict[str, dict[str, Any]],
    media_store: dict[str, tuple[bytes, str]],
    zf: zipfile.ZipFile,
    zip_index: dict[str, str],
    styles: dict[str, dict[str, Any]],
    numbering: dict[str, dict[int, str]],
    block_index: int,
) -> DocBlock:
    rows_data: list[list[dict[str, str]]] = []
    plain_lines: list[str] = []
    html_rows: list[str] = []
    table_images: list[dict[str, str]] = []

    for tr in tbl_el.findall(f"{W}tr"):
        row_cells: list[dict[str, str]] = []
        cell_texts: list[str] = []
        cell_htmls: list[str] = []
        for tc in tr.findall(f"{W}tc"):
            tcpr = tc.find(f"{W}tcPr")
            colspan = 1
            cell_bg = ""
            if tcpr is not None:
                gs = tcpr.find(f"{W}gridSpan")
                if gs is not None:
                    try:
                        colspan = max(1, int(gs.get(f"{W}val", "1")))
                    except ValueError:
                        colspan = 1
                cell_bg = _extract_shd_fill(tcpr)
                vm = tcpr.find(f"{W}vMerge")
                if vm is not None and vm.get(f"{W}val") != "restart":
                    # Continuation of vertical merge
                    pass

            dark_cell = bool(cell_bg) and _hex_luminance(cell_bg) < 0.45
            p_texts: list[str] = []
            p_htmls: list[str] = []
            local_counters: dict[tuple[str, int], int] = {}
            for p in tc.iter(f"{W}p"):
                pt, ph, _, _, _, imgs, _ = _extract_paragraph_content(
                    p, doc_id, rels, media_store, zf, zip_index, styles, numbering, local_counters, has_dark_bg=dark_cell
                )
                if pt.strip():
                    p_texts.append(pt.strip())
                    p_htmls.append(ph)
                for im in imgs:
                    table_images.append(im)
                    if im["renderable"] == "1":
                        p_htmls.append(f'<img class="inline-img thumb" src="{im["url"]}" alt="{html.escape(im["orig"])}" loading="lazy">')
                    else:
                        p_htmls.append(f'<span class="img-chip">[Ảnh: {html.escape(im["orig"])}]</span>')

            ctext = "\n".join(p_texts)
            chtml = "<br>".join(p_htmls) if p_htmls else "&nbsp;"
            td_style = ""
            if cell_bg:
                td_style = f"background:{cell_bg};" + ("color:#ffffff;" if dark_cell else "")
            row_cells.append({"text": ctext, "html": chtml, "colspan": str(colspan), "style": td_style})
            cell_texts.append(ctext.replace("\n", " "))
            span_attr = f' colspan="{colspan}"' if colspan > 1 else ""
            style_attr = f' style="{td_style}"' if td_style else ""
            cell_htmls.append(f"<td{span_attr}{style_attr}>{chtml}</td>")

        if row_cells:
            rows_data.append(row_cells)
            plain_lines.append(" | ".join(cell_texts))
            html_rows.append("<tr>" + "".join(cell_htmls) + "</tr>")

    table_text = "\n".join(plain_lines)
    table_html = f'<div class="doc-table-wrap"><table class="doc-table">{"".join(html_rows)}</table></div>'
    return DocBlock(
        index=block_index,
        kind="table",
        text=table_text,
        html=table_html,
        table_rows=rows_data,
        images=table_images,
        style_name="Table",
    )


def parse_docx(path: str, doc_id: str) -> ParsedDoc:
    p = Path(path)
    try:
        st = p.stat()
        size = st.st_size
        mtime = st.st_mtime
    except OSError as exc:
        return ParsedDoc(
            doc_id=doc_id,
            path=str(p),
            name=p.name,
            size=0,
            mtime=0.0,
            blocks=[],
            media={},
            stats={"paragraphs": 0, "tables": 0, "images": 0, "words": 0, "blocks": 0},
            headings=[],
            error=f"Không đọc được file: {exc}",
        )

    blocks: list[DocBlock] = []
    media_store: dict[str, tuple[bytes, str]] = {}
    headings: list[dict[str, Any]] = []
    para_count = 0
    table_count = 0
    image_count = 0
    word_count = 0

    try:
        with zipfile.ZipFile(p, "r") as zf:
            try:
                doc_xml = zf.read("word/document.xml")
            except KeyError:
                return ParsedDoc(
                    doc_id=doc_id,
                    path=str(p),
                    name=p.name,
                    size=size,
                    mtime=mtime,
                    blocks=[],
                    media={},
                    stats={"paragraphs": 0, "tables": 0, "images": 0, "words": 0, "blocks": 0},
                    headings=[],
                    error="File không chứa word/document.xml (không phải .docx hợp lệ).",
                )
            zip_index = {n.lower(): n for n in zf.namelist()}
            zip_media_count = sum(1 for n in zf.namelist() if n.lower().startswith("word/media/"))
            rels = _parse_relationships(zf)
            styles = _parse_styles(zf)
            numbering = _parse_numbering(zf)
            root = etree.fromstring(doc_xml)
            body = root.find(f"{W}body")
            if body is None:
                raise ValueError("Thiếu thẻ <w:body> trong document.xml")

            list_counters: dict[tuple[str, int], int] = {}
            idx = 0

            def _emit_paragraph(p_el: etree._Element) -> None:
                nonlocal idx, para_count, image_count, word_count
                pt, ph, level, align, marker, imgs, sname = _extract_paragraph_content(
                    p_el, doc_id, rels, media_store, zf, zip_index, styles, numbering, list_counters
                )
                has_text = bool(pt.strip())
                if not has_text and not imgs:
                    return  # skip pure empty spacer lines to prevent false drift!

                if has_text:
                    kind = "heading" if level > 0 else ("list" if marker else "paragraph")
                    idx += 1
                    para_count += 1
                    word_count += len(pt.split())
                    blocks.append(
                        DocBlock(
                            index=idx,
                            kind=kind,
                            text=pt,
                            html=ph,
                            level=level,
                            align=align,
                            list_marker=marker,
                            images=[],
                            style_name=sname,
                        )
                    )
                    if kind == "heading":
                        headings.append({"index": idx, "level": level, "text": pt.strip()[:120]})

                if imgs:
                    # Emit images as dedicated block(s) so anchored pictures align face-to-face with standalone pictures!
                    img_tags = []
                    for im in imgs:
                        image_count += 1
                        if im["renderable"] == "1":
                            img_tags.append(
                                f'<div class="doc-img-box"><img class="inline-img" src="{im["url"]}" '
                                f'alt="{html.escape(im["orig"])}" loading="lazy"></div>'
                            )
                        else:
                            img_tags.append(
                                f'<div class="img-chip">[Ảnh nhúng: {html.escape(im["orig"])} ({im["sha1"]})]</div>'
                            )
                    img_sig = " ".join(f"[IMG:{im['sha1']}]" for im in imgs)
                    idx += 1
                    blocks.append(
                        DocBlock(
                            index=idx,
                            kind="image",
                            text=img_sig,
                            html="".join(img_tags),
                            level=0,
                            align="center",
                            list_marker="",
                            images=imgs,
                            style_name="Image",
                        )
                    )

            def _walk_body(container: etree._Element) -> None:
                nonlocal idx, table_count, word_count, image_count
                for child in container:
                    lname = _localname(child.tag)
                    if lname == "p":
                        _emit_paragraph(child)
                    elif lname == "tbl":
                        idx += 1
                        table_count += 1
                        tbl_blk = _extract_table_block(
                            child, doc_id, rels, media_store, zf, zip_index, styles, numbering, idx
                        )
                        word_count += len(tbl_blk.text.split())
                        image_count += len(tbl_blk.images)
                        blocks.append(tbl_blk)
                    elif lname == "sdt":
                        for sub in child:
                            if _localname(sub.tag) == "sdtContent":
                                _walk_body(sub)
                    elif lname in ("customXml", "smartTag", "ins", "sdtContent"):
                        _walk_body(child)
                    elif lname == "AlternateContent":
                        choice = None
                        fallback = None
                        for ch in child:
                            cl = _localname(ch.tag)
                            if cl == "Choice":
                                choice = ch
                            elif cl == "Fallback":
                                fallback = ch
                        before = len(blocks)
                        if choice is not None:
                            _walk_body(choice)
                        if len(blocks) == before and fallback is not None:
                            _walk_body(fallback)

            _walk_body(body)
    except zipfile.BadZipFile:
        return ParsedDoc(
            doc_id=doc_id,
            path=str(p),
            name=p.name,
            size=size,
            mtime=mtime,
            blocks=[],
            media={},
            stats={"paragraphs": 0, "tables": 0, "images": 0, "words": 0, "blocks": 0},
            headings=[],
            error="File bị lỗi hoặc là định dạng .doc cũ (không phải .docx chuẩn ZIP).",
        )
    except Exception as exc:
        return ParsedDoc(
            doc_id=doc_id,
            path=str(p),
            name=p.name,
            size=size,
            mtime=mtime,
            blocks=[],
            media={},
            stats={"paragraphs": 0, "tables": 0, "images": 0, "words": 0, "blocks": 0},
            headings=[],
            error=f"Lỗi đọc tài liệu: {exc}",
        )

    return ParsedDoc(
        doc_id=doc_id,
        path=str(p),
        name=p.name,
        size=size,
        mtime=mtime,
        blocks=blocks,
        media=media_store,
        stats={
            "paragraphs": para_count,
            "tables": table_count,
            "images": image_count,
            "zip_media": zip_media_count,
            "words": word_count,
            "blocks": len(blocks),
        },
        headings=headings,
        error=None,
    )


def _block_key(blk: DocBlock, ignore_ws: bool, ignore_case: bool) -> str:
    txt = normalize_text(blk.text, ignore_ws=ignore_ws, ignore_case=ignore_case)
    img_sig = "|".join(im["sha1"] for im in blk.images)
    prefix = "TBL:" if blk.kind == "table" else ("IMG:" if blk.kind == "image" else "P:")
    return f"{prefix}{txt}#{img_sig}" if img_sig else f"{prefix}{txt}"


def _similarity_score(a: str, b: str) -> float:
    if a == b:
        return 1.0
    if not a or not b:
        return 0.0
    # Strip internal prefix ("P:", "TBL:", "IMG:") before token comparison
    body_a = a.split(":", 1)[1] if ":" in a else a
    body_b = b.split(":", 1)[1] if ":" in b else b
    toks_a = re.findall(r"\w+", body_a, re.UNICODE)
    toks_b = re.findall(r"\w+", body_b, re.UNICODE)
    if len(toks_a) >= 3 and len(toks_b) >= 3:
        sm_tok = difflib.SequenceMatcher(None, toks_a, toks_b, autojunk=False)
        if sm_tok.real_quick_ratio() < 0.25:
            return 0.0
        return sm_tok.ratio()
    sm = difflib.SequenceMatcher(None, body_a, body_b, autojunk=False)
    if sm.real_quick_ratio() < 0.25:
        return 0.0
    return sm.ratio()


def inline_word_diff(
    text_a: str,
    text_b: str,
    ignore_ws: bool = True,
    ignore_case: bool = False,
) -> tuple[str, str, str, float]:
    """Return (left_html, right_html, unified_html, similarity_ratio)."""
    toks_a = TOKEN_RE.findall(unicodedata.normalize("NFC", text_a or ""))
    toks_b = TOKEN_RE.findall(unicodedata.normalize("NFC", text_b or ""))

    def norm_tok(t: str) -> str:
        if ignore_ws and t.isspace():
            return " "
        return t.lower() if ignore_case else t

    keys_a = [norm_tok(t) for t in toks_a]
    keys_b = [norm_tok(t) for t in toks_b]

    sm = difflib.SequenceMatcher(None, keys_a, keys_b, autojunk=False)
    left_out: list[str] = []
    right_out: list[str] = []
    unified_out: list[str] = []

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        seg_a = html.escape("".join(toks_a[i1:i2])).replace("\n", "<br>")
        seg_b = html.escape("".join(toks_b[j1:j2])).replace("\n", "<br>")
        if tag == "equal":
            left_out.append(seg_a)
            right_out.append(seg_b)
            unified_out.append(seg_b)
        elif tag == "delete":
            left_out.append(f'<mark class="diff-del">{seg_a}</mark>')
            unified_out.append(f'<del class="diff-del">{seg_a}</del>')
        elif tag == "insert":
            right_out.append(f'<mark class="diff-ins">{seg_b}</mark>')
            unified_out.append(f'<ins class="diff-ins">{seg_b}</ins>')
        elif tag == "replace":
            left_out.append(f'<mark class="diff-del">{seg_a}</mark>')
            right_out.append(f'<mark class="diff-ins">{seg_b}</mark>')
            unified_out.append(f'<del class="diff-del">{seg_a}</del><ins class="diff-ins">{seg_b}</ins>')

    return "".join(left_out), "".join(right_out), "".join(unified_out), sm.ratio()


def _needleman_pair(
    keys_a: list[str],
    keys_b: list[str],
    kinds_a: list[str],
    kinds_b: list[str],
    threshold: float = 0.36,
) -> list[tuple[str, int | None, int | None, float]]:
    """Order-preserving fuzzy alignment for a replace hunk so modified blocks stay locked horizontally."""
    m, n = len(keys_a), len(keys_b)
    if m == 0:
        return [("insert", None, j, 0.0) for j in range(n)]
    if n == 0:
        return [("delete", i, None, 0.0) for i in range(m)]

    # Cap DP for gigantic unrelated hunks to guarantee <50ms latency (no zig-zag!)
    if m * n > 2500:
        pairs: list[tuple[str, int | None, int | None, float]] = []
        used_b: set[int] = set()
        b_cursor = 0
        for i in range(m):
            best_j = None
            best_sim = threshold
            # Search local window in B to pair obvious edits cleanly
            win_end = min(n, b_cursor + 24)
            for j in range(b_cursor, win_end):
                if j in used_b:
                    continue
                if (kinds_a[i] == "table") != (kinds_b[j] == "table"):
                    continue
                sim = _similarity_score(keys_a[i], keys_b[j])
                if sim > best_sim:
                    best_sim = sim
                    best_j = j
            if best_j is not None:
                for jj in range(b_cursor, best_j):
                    if jj not in used_b:
                        pairs.append(("insert", None, jj, 0.0))
                        used_b.add(jj)
                pairs.append(("modified", i, best_j, best_sim))
                used_b.add(best_j)
                b_cursor = best_j + 1
            else:
                pairs.append(("delete", i, None, 0.0))
        for jj in range(b_cursor, n):
            if jj not in used_b:
                pairs.append(("insert", None, jj, 0.0))
        return pairs

    # Compute similarity matrix
    sim_mat = [[0.0] * n for _ in range(m)]
    for i in range(m):
        for j in range(n):
            if (kinds_a[i] == "table") != (kinds_b[j] == "table"):
                sim_mat[i][j] = -1.0
            elif kinds_a[i] == "image" and kinds_b[j] == "image":
                sim_mat[i][j] = 0.75
            elif (kinds_a[i] == "image") != (kinds_b[j] == "image"):
                sim_mat[i][j] = -1.0
            else:
                sim_mat[i][j] = _similarity_score(keys_a[i], keys_b[j])

    # DP maximizing total matched similarity above threshold
    dp = [[0.0] * (n + 1) for _ in range(m + 1)]
    bt = [[0] * (n + 1) for _ in range(m + 1)]  # 1=diag(pair), 2=up(del), 3=left(ins)

    for i in range(1, m + 1):
        bt[i][0] = 2
    for j in range(1, n + 1):
        bt[0][j] = 3

    for i in range(1, m + 1):
        for j in range(1, n + 1):
            best = dp[i - 1][j]
            choice = 2
            if dp[i][j - 1] > best:
                best = dp[i][j - 1]
                choice = 3
            s = sim_mat[i - 1][j - 1]
            if s >= threshold:
                cand = dp[i - 1][j - 1] + s + 0.05  # tiny bonus for pairing similar blocks
                if cand > best:
                    best = cand
                    choice = 1
            dp[i][j] = best
            bt[i][j] = choice

    out: list[tuple[str, int | None, int | None, float]] = []
    i, j = m, n
    while i > 0 or j > 0:
        c = bt[i][j]
        if c == 1:
            s = sim_mat[i - 1][j - 1]
            out.append(("modified", i - 1, j - 1, s))
            i -= 1
            j -= 1
        elif c == 2:
            out.append(("delete", i - 1, None, 0.0))
            i -= 1
        else:
            out.append(("insert", None, j - 1, 0.0))
            j -= 1
    out.reverse()
    return out


def _diff_tables(
    blk_a: DocBlock,
    blk_b: DocBlock,
    ignore_ws: bool,
    ignore_case: bool,
) -> tuple[str, str, str, float]:
    """Row-aligned, cell-by-cell table diff so added/deleted table rows never drift."""
    rows_a = blk_a.table_rows
    rows_b = blk_b.table_rows

    keys_a = [" | ".join(normalize_text(c["text"], ignore_ws, ignore_case) for c in r) for r in rows_a]
    keys_b = [" | ".join(normalize_text(c["text"], ignore_ws, ignore_case) for c in r) for r in rows_b]

    sm = difflib.SequenceMatcher(None, keys_a, keys_b, autojunk=False)
    aligned_rows: list[tuple[str, int | None, int | None]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                aligned_rows.append(("equal", i1 + k, j1 + k))
        elif tag == "delete":
            for i in range(i1, i2):
                aligned_rows.append(("delete", i, None))
        elif tag == "insert":
            for j in range(j1, j2):
                aligned_rows.append(("insert", None, j))
        elif tag == "replace":
            sub = _needleman_pair(
                keys_a[i1:i2],
                keys_b[j1:j2],
                ["row"] * (i2 - i1),
                ["row"] * (j2 - j1),
                threshold=0.32,
            )
            for st, si, sj, _ in sub:
                aligned_rows.append((st, (i1 + si) if si is not None else None, (j1 + sj) if sj is not None else None))

    max_cols = max(
        [len(r) for r in rows_a] + [len(r) for r in rows_b] + [1]
    )
    left_trs: list[str] = []
    right_trs: list[str] = []
    uni_trs: list[str] = []
    total_sim = 0.0

    def _td_open(cell: dict[str, str], extra_cls: str = "") -> str:
        st_attr = f' style="{cell["style"]}"' if cell.get("style") else ""
        cls_attr = f' class="{extra_cls}"' if extra_cls else ""
        return f"<td{cls_attr}{st_attr}>"

    for st, ia, ib in aligned_rows:
        if st == "equal" and ia is not None and ib is not None:
            total_sim += 1.0
            la = "".join(f'{_td_open(c)}{c["html"]}</td>' for c in rows_a[ia])
            rb = "".join(f'{_td_open(c)}{c["html"]}</td>' for c in rows_b[ib])
            left_trs.append(f"<tr>{la}</tr>")
            right_trs.append(f"<tr>{rb}</tr>")
            uni_trs.append(f"<tr>{rb}</tr>")
        elif st == "delete" and ia is not None:
            la = "".join(f'{_td_open(c, "cell-del")}{c["html"]}</td>' for c in rows_a[ia])
            gap = f'<td class="cell-gap" colspan="{max_cols}">&nbsp;</td>'
            left_trs.append(f'<tr class="tr-del">{la}</tr>')
            right_trs.append(f'<tr class="tr-gap">{gap}</tr>')
            uni_trs.append(f'<tr class="tr-del">{la}</tr>')
        elif st == "insert" and ib is not None:
            gap = f'<td class="cell-gap" colspan="{max_cols}">&nbsp;</td>'
            rb = "".join(f'{_td_open(c, "cell-ins")}{c["html"]}</td>' for c in rows_b[ib])
            left_trs.append(f'<tr class="tr-gap">{gap}</tr>')
            right_trs.append(f'<tr class="tr-ins">{rb}</tr>')
            uni_trs.append(f'<tr class="tr-ins">{rb}</tr>')
        elif st == "modified" and ia is not None and ib is not None:
            ra = rows_a[ia]
            rb = rows_b[ib]
            ncols = max(len(ra), len(rb))
            l_cells: list[str] = []
            r_cells: list[str] = []
            u_cells: list[str] = []
            row_sim_sum = 0.0
            for c_idx in range(ncols):
                ta = ra[c_idx]["text"] if c_idx < len(ra) else ""
                tb = rb[c_idx]["text"] if c_idx < len(rb) else ""
                na = normalize_text(ta, ignore_ws, ignore_case)
                nb = normalize_text(tb, ignore_ws, ignore_case)
                if na == nb:
                    row_sim_sum += 1.0
                    ha = ra[c_idx]["html"] if c_idx < len(ra) else "&nbsp;"
                    hb = rb[c_idx]["html"] if c_idx < len(rb) else "&nbsp;"
                    sa = _td_open(ra[c_idx]) if c_idx < len(ra) else "<td>"
                    sb = _td_open(rb[c_idx]) if c_idx < len(rb) else "<td>"
                    l_cells.append(f"{sa}{ha}</td>")
                    r_cells.append(f"{sb}{hb}</td>")
                    u_cells.append(f"{sb}{hb}</td>")
                else:
                    lh, rh, uh, csim = inline_word_diff(ta, tb, ignore_ws, ignore_case)
                    row_sim_sum += csim
                    l_cells.append(f'<td class="cell-mod">{lh or "&nbsp;"}</td>')
                    r_cells.append(f'<td class="cell-mod">{rh or "&nbsp;"}</td>')
                    u_cells.append(f'<td class="cell-mod">{uh or "&nbsp;"}</td>')
            total_sim += row_sim_sum / max(ncols, 1)
            left_trs.append(f'<tr class="tr-mod">{"".join(l_cells)}</tr>')
            right_trs.append(f'<tr class="tr-mod">{"".join(r_cells)}</tr>')
            uni_trs.append(f'<tr class="tr-mod">{"".join(u_cells)}</tr>')

    avg_sim = total_sim / max(len(aligned_rows), 1)
    l_html = f'<div class="doc-table-wrap"><table class="doc-table">{"".join(left_trs)}</table></div>'
    r_html = f'<div class="doc-table-wrap"><table class="doc-table">{"".join(right_trs)}</table></div>'
    u_html = f'<div class="doc-table-wrap"><table class="doc-table">{"".join(uni_trs)}</table></div>'
    return l_html, r_html, u_html, avg_sim


def _render_block_images_html(imgs: list[dict[str, str]]) -> str:
    if not imgs:
        return ""
    out = []
    for im in imgs:
        if im["renderable"] == "1":
            out.append(
                f'<div class="doc-img-box"><img class="inline-img" src="{im["url"]}" '
                f'alt="{html.escape(im["orig"])}" loading="lazy"></div>'
            )
        else:
            out.append(f'<div class="img-chip">[Ảnh: {html.escape(im["orig"])}]</div>')
    return "".join(out)


def _pack_unmatched_hunks(
    aligned: list[tuple[str, int | None, int | None, float]],
    blocks_a: list[DocBlock],
    blocks_b: list[DocBlock],
) -> list[tuple[str, int | None, int | None, float]]:
    """Collapse zig-zag delete/insert runs into clean side-by-side rows only when block types are compatible."""
    def _compat(ia: int, ib: int) -> bool:
        ka = blocks_a[ia].kind
        kb = blocks_b[ib].kind
        if ka == "table" or kb == "table":
            return ka == kb
        if ka == "image" or kb == "image":
            return ka == kb
        return True

    packed: list[tuple[str, int | None, int | None, float]] = []
    i = 0
    n = len(aligned)
    while i < n:
        st = aligned[i][0]
        if st in ("delete", "insert"):
            dels: list[int] = []
            inss: list[int] = []
            while i < n and aligned[i][0] in ("delete", "insert"):
                if aligned[i][0] == "delete" and aligned[i][1] is not None:
                    dels.append(aligned[i][1])
                elif aligned[i][0] == "insert" and aligned[i][2] is not None:
                    inss.append(aligned[i][2])
                i += 1
            di = 0
            ii = 0
            while di < len(dels) and ii < len(inss):
                if _compat(dels[di], inss[ii]):
                    packed.append(("paired_diff", dels[di], inss[ii], 0.0))
                    di += 1
                    ii += 1
                elif blocks_a[dels[di]].kind in ("table", "image"):
                    packed.append(("delete", dels[di], None, 0.0))
                    di += 1
                else:
                    packed.append(("insert", None, inss[ii], 0.0))
                    ii += 1
            while di < len(dels):
                packed.append(("delete", dels[di], None, 0.0))
                di += 1
            while ii < len(inss):
                packed.append(("insert", None, inss[ii], 0.0))
                ii += 1
        else:
            packed.append(aligned[i])
            i += 1
    return packed


_SECTION_LVL1_RE = re.compile(
    r"^(CHƯƠNG\s+\d+|CHUONG\s+\d+|PHẦN\s+\d+|LỜI\s+CẢM\s+ƠN|MỞ\s+ĐẦU|LỜI\s+MỞ\s+ĐẦU|"
    r"MỤC\s+LỤC|DANH\s+MỤC\s+HÌNH|DANH\s+MỤC\s+BẢNG|KẾT\s+LUẬN|TÀI\s+LIỆU\s+THAM\s+KHẢO|PHỤ\s+LỤC)\b",
    re.I,
)
_SECTION_LVL2_RE = re.compile(r"^(\d+\.\d+\.?\s+\S|Bước\s+\d+\s*:)", re.I)
_SECTION_LVL3_RE = re.compile(r"^(\d+\.\d+\.\d+\.?\s+\S)")


def _infer_heading_level(text: str, explicit_level: int, kind: str) -> int:
    if kind in ("table", "image"):
        return 0
    t = (text or "").strip()
    if not t or len(t) > 140 or "..." in t or "\t" in t:
        return 0
    if explicit_level > 0:
        return min(explicit_level, 3)
    if _SECTION_LVL1_RE.match(t):
        return 1
    if _SECTION_LVL3_RE.match(t):
        return 3
    if _SECTION_LVL2_RE.match(t):
        return 2
    return 0


def _build_section_tree(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Group aligned comparison rows by logical chapter/section and compute per-section diff metrics."""
    sections: list[dict[str, Any]] = []
    current: dict[str, Any] = {
        "id": "sec-0",
        "row": 0,
        "level": 1,
        "title": "Phần mở đầu / Trang bìa",
        "side": "AB",
        "total": 0,
        "equal": 0,
        "modified": 0,
        "inserted": 0,
        "deleted": 0,
        "diff_count": 0,
        "sim_sum": 0.0,
    }
    has_started_default = False

    for r in rows:
        txt_a = (r.get("text_a") or "").strip()
        txt_b = (r.get("text_b") or "").strip()
        lvl_a = _infer_heading_level(txt_a, r.get("level_a", r.get("level", 0)), r.get("kind_a", r.get("kind", "")))
        lvl_b = _infer_heading_level(txt_b, r.get("level_b", r.get("level", 0)), r.get("kind_b", r.get("kind", "")))

        new_lvl = 0
        new_title = ""
        new_side = "AB"
        if lvl_a > 0 and lvl_b > 0:
            new_lvl = min(lvl_a, lvl_b)
            new_title = txt_b or txt_a
            new_side = "AB"
        elif lvl_b > 0:
            new_lvl = lvl_b
            new_title = txt_b
            new_side = "B"
        elif lvl_a > 0:
            new_lvl = lvl_a
            new_title = txt_a
            new_side = "A"

        if new_lvl > 0:
            if has_started_default and current["total"] > 0 and not sections:
                sections.append(current)
            current = {
                "id": f"sec-{len(sections) + 1}",
                "row": r["row"],
                "level": new_lvl,
                "title": new_title[:95],
                "side": new_side,
                "total": 0,
                "equal": 0,
                "modified": 0,
                "inserted": 0,
                "deleted": 0,
                "diff_count": 0,
                "sim_sum": 0.0,
            }
            sections.append(current)
        else:
            has_started_default = True

        r["section_id"] = current["id"]
        r["section_title"] = current["title"]
        st = r["status"]
        current["total"] += 1
        if st == "equal":
            current["equal"] += 1
            current["sim_sum"] += 100.0
        elif st == "modified":
            current["modified"] += 1
            current["diff_count"] += 1
            current["sim_sum"] += float(r.get("sim", 0.0))
        elif st == "paired_diff":
            current["deleted"] += 1
            current["inserted"] += 1
            current["diff_count"] += 1
        elif st == "delete":
            current["deleted"] += 1
            current["diff_count"] += 1
        elif st == "insert":
            current["inserted"] += 1
            current["diff_count"] += 1

    if not sections and current["total"] > 0:
        sections.append(current)

    out: list[dict[str, Any]] = []
    for s in sections:
        tot = max(s["total"], 1)
        out.append({
            "id": s["id"],
            "row": s["row"],
            "level": s["level"],
            "title": s["title"],
            "side": s["side"],
            "total": s["total"],
            "equal": s["equal"],
            "modified": s["modified"],
            "inserted": s["inserted"],
            "deleted": s["deleted"],
            "diff_count": s["diff_count"],
            "similarity": round(s["sim_sum"] / tot, 1),
        })
    return out


def _annotate_moved_blocks(
    rows: list[dict[str, Any]],
    ignore_ws: bool,
    ignore_case: bool,
) -> int:
    """Detect blocks that were deleted in A and re-inserted elsewhere in B (moved sections)."""
    del_entries: list[tuple[int, str, int]] = []  # (row_idx, norm_text, idx_a)
    ins_entries: list[tuple[int, str, int]] = []  # (row_idx, norm_text, idx_b)

    for r in rows:
        st = r["status"]
        if st in ("delete", "paired_diff") and r["idx_a"] is not None:
            nt = normalize_text(r["text_a"], ignore_ws, ignore_case)
            if len(nt) >= 16:
                del_entries.append((r["row"], nt, r["idx_a"]))
        if st in ("insert", "paired_diff") and r["idx_b"] is not None:
            nt = normalize_text(r["text_b"], ignore_ws, ignore_case)
            if len(nt) >= 16:
                ins_entries.append((r["row"], nt, r["idx_b"]))

    if not del_entries or not ins_entries:
        return 0

    # Exact match lookup first (O(N))
    ins_by_text: dict[str, list[tuple[int, int]]] = {}
    for r_b, nt, idx_b in ins_entries:
        ins_by_text.setdefault(nt, []).append((r_b, idx_b))

    matched_ins_rows: set[int] = set()
    moved_count = 0
    unmatched_dels: list[tuple[int, str, int]] = []

    for r_a, nt, idx_a in del_entries:
        cands = ins_by_text.get(nt)
        if cands:
            r_b, idx_b = cands.pop(0)
            if r_b != r_a:
                rows[r_a]["moved_a_to"] = {"row": r_b, "idx": idx_b}
                rows[r_b]["moved_b_from"] = {"row": r_a, "idx": idx_a}
                matched_ins_rows.add(r_b)
                moved_count += 1
                continue
        unmatched_dels.append((r_a, nt, idx_a))

    # Fuzzy match remaining short/medium candidate pool (capped for speed)
    rem_ins = [(r_b, nt, idx_b) for r_b, nt, idx_b in ins_entries if r_b not in matched_ins_rows]
    if len(unmatched_dels) * len(rem_ins) <= 4000:
        used_ins: set[int] = set()
        for r_a, nt_a, idx_a in unmatched_dels:
            best_k = -1
            best_sim = 0.86
            for k, (r_b, nt_b, idx_b) in enumerate(rem_ins):
                if k in used_ins or r_b == r_a:
                    continue
                sim = _similarity_score(nt_a, nt_b)
                if sim >= best_sim:
                    best_sim = sim
                    best_k = k
            if best_k >= 0:
                r_b, _, idx_b = rem_ins[best_k]
                used_ins.add(best_k)
                rows[r_a]["moved_a_to"] = {"row": r_b, "idx": idx_b}
                rows[r_b]["moved_b_from"] = {"row": r_a, "idx": idx_a}
                moved_count += 1

    return moved_count


def _image_visual_similarity(doc_a: ParsedDoc, ba: DocBlock, doc_b: ParsedDoc, bb: DocBlock) -> float:
    """Compute fast 32x32 perceptual RGB similarity between two image blocks."""
    if not ba.images or not bb.images:
        return 0.0
    sig_a = [im["sha1"] for im in ba.images]
    sig_b = [im["sha1"] for im in bb.images]
    if sig_a == sig_b:
        return 1.0
    try:
        raw_a = doc_a.media.get(ba.images[0]["name"], (None, ""))[0]
        raw_b = doc_b.media.get(bb.images[0]["name"], (None, ""))[0]
        if not raw_a or not raw_b:
            return 0.0
        with Image.open(io.BytesIO(raw_a)) as ia, Image.open(io.BytesIO(raw_b)) as ib:
            pa = list(ia.convert("RGB").resize((32, 32)).getdata())
            pb = list(ib.convert("RGB").resize((32, 32)).getdata())
            diff = sum(abs(c1 - c2) for p1, p2 in zip(pa, pb) for c1, c2 in zip(p1, p2))
            max_diff = 32 * 32 * 3 * 255
            return max(0.0, 1.0 - (diff / max_diff))
    except Exception:
        return 0.0


def compare_docs(
    doc_a: ParsedDoc,
    doc_b: ParsedDoc,
    ignore_ws: bool = True,
    ignore_case: bool = False,
) -> dict[str, Any]:
    blocks_a = doc_a.blocks
    blocks_b = doc_b.blocks

    keys_a = [_block_key(b, ignore_ws, ignore_case) for b in blocks_a]
    keys_b = [_block_key(b, ignore_ws, ignore_case) for b in blocks_b]
    kinds_a = [b.kind for b in blocks_a]
    kinds_b = [b.kind for b in blocks_b]

    sm = difflib.SequenceMatcher(None, keys_a, keys_b, autojunk=False)
    aligned: list[tuple[str, int | None, int | None, float]] = []

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                aligned.append(("equal", i1 + k, j1 + k, 1.0))
        elif tag == "delete":
            for i in range(i1, i2):
                aligned.append(("delete", i, None, 0.0))
        elif tag == "insert":
            for j in range(j1, j2):
                aligned.append(("insert", None, j, 0.0))
        elif tag == "replace":
            sub = _needleman_pair(
                keys_a[i1:i2],
                keys_b[j1:j2],
                kinds_a[i1:i2],
                kinds_b[j1:j2],
                threshold=0.35,
            )
            for st, si, sj, sc in sub:
                aligned.append((
                    st,
                    (i1 + si) if si is not None else None,
                    (j1 + sj) if sj is not None else None,
                    sc,
                ))

    aligned = _pack_unmatched_hunks(aligned, blocks_a, blocks_b)

    rows: list[dict[str, Any]] = []
    diff_indices: list[int] = []
    headings_nav: list[dict[str, Any]] = []
    cnt_equal = cnt_mod = cnt_ins = cnt_del = 0
    weighted_sim_num = 0.0
    weighted_sim_den = 0.0

    for row_idx, (status, ia, ib, _) in enumerate(aligned):
        ba = blocks_a[ia] if ia is not None else None
        bb = blocks_b[ib] if ib is not None else None

        if status == "equal" and ba is not None and bb is not None:
            cnt_equal += 1
            w = max(len(ba.text), 8)
            weighted_sim_num += w
            weighted_sim_den += w
            rows.append({
                "row": row_idx,
                "status": "equal",
                "sim": 100.0,
                "kind": ba.kind,
                "level": ba.level,
                "align_a": ba.align,
                "align_b": bb.align,
                "idx_a": ba.index,
                "idx_b": bb.index,
                "html_a": ba.html,
                "html_b": bb.html,
                "html_unified": bb.html,
                "text_a": ba.text,
                "text_b": bb.text,
            })
        elif status == "paired_diff" and ba is not None and bb is not None:
            cnt_del += 1
            cnt_ins += 1
            diff_indices.append(row_idx)
            w = max(len(ba.text), 8) + max(len(bb.text), 8)
            weighted_sim_den += w
            rows.append({
                "row": row_idx,
                "status": "paired_diff",
                "sim": 0.0,
                "kind": "paragraph",
                "kind_a": ba.kind,
                "kind_b": bb.kind,
                "level_a": ba.level,
                "level_b": bb.level,
                "level": 0,
                "align_a": ba.align,
                "align_b": bb.align,
                "idx_a": ba.index,
                "idx_b": bb.index,
                "html_a": ba.html,
                "html_b": bb.html,
                "html_unified": f'<div class="uni-del-block">{ba.html}</div><div class="uni-ins-block">{bb.html}</div>',
                "text_a": ba.text,
                "text_b": bb.text,
            })
        elif status == "delete" and ba is not None:
            cnt_del += 1
            diff_indices.append(row_idx)
            w = max(len(ba.text), 8)
            weighted_sim_den += w
            rows.append({
                "row": row_idx,
                "status": "delete",
                "sim": 0.0,
                "kind": ba.kind,
                "level": ba.level,
                "align_a": ba.align,
                "align_b": "left",
                "idx_a": ba.index,
                "idx_b": None,
                "html_a": ba.html,
                "html_b": "",
                "html_unified": f'<div class="uni-del-block">{ba.html}</div>',
                "text_a": ba.text,
                "text_b": "",
            })
        elif status == "insert" and bb is not None:
            cnt_ins += 1
            diff_indices.append(row_idx)
            w = max(len(bb.text), 8)
            weighted_sim_den += w
            rows.append({
                "row": row_idx,
                "status": "insert",
                "sim": 0.0,
                "kind": bb.kind,
                "level": bb.level,
                "align_a": "left",
                "align_b": bb.align,
                "idx_a": None,
                "idx_b": bb.index,
                "html_a": "",
                "html_b": bb.html,
                "html_unified": f'<div class="uni-ins-block">{bb.html}</div>',
                "text_a": "",
                "text_b": bb.text,
            })
        elif status == "modified" and ba is not None and bb is not None:
            cnt_mod += 1
            diff_indices.append(row_idx)
            if ba.kind == "table" and bb.kind == "table":
                lh, rh, uh, sim = _diff_tables(ba, bb, ignore_ws, ignore_case)
            elif ba.kind == "image" and bb.kind == "image":
                img_a_html = _render_block_images_html(ba.images)
                img_b_html = _render_block_images_html(bb.images)
                sim = _image_visual_similarity(doc_a, ba, doc_b, bb)
                if sim >= 0.96:
                    pct = round(sim * 100.0, 1)
                    badge_a = f'<div class="img-diff-badge same">Ảnh gần giống hệt ({pct}% · khác nén/kích thước)</div>'
                    badge_b = f'<div class="img-diff-badge same">Ảnh gần giống hệt ({pct}% · khác nén/kích thước)</div>'
                else:
                    pct = round(sim * 100.0, 1)
                    badge_a = f'<div class="img-diff-badge del">Ảnh bản A khác ({pct}%)</div>'
                    badge_b = f'<div class="img-diff-badge ins">Ảnh bản B khác ({pct}%)</div>'
                lh = badge_a + img_a_html
                rh = badge_b + img_b_html
                uh = badge_a + img_a_html + badge_b + img_b_html
            else:
                lh, rh, uh, sim = inline_word_diff(ba.text, bb.text, ignore_ws, ignore_case)
                if ba.images or bb.images:
                    img_a_html = _render_block_images_html(ba.images)
                    img_b_html = _render_block_images_html(bb.images)
                    sig_a = [im["sha1"] for im in ba.images]
                    sig_b = [im["sha1"] for im in bb.images]
                    if sig_a != sig_b:
                        badge_a = '<div class="img-diff-badge del">Ảnh bản A khác</div>'
                        badge_b = '<div class="img-diff-badge ins">Ảnh bản B khác</div>'
                        lh += badge_a + img_a_html
                        rh += badge_b + img_b_html
                        uh += badge_a + img_a_html + badge_b + img_b_html
                    else:
                        lh += img_a_html
                        rh += img_b_html
                        uh += img_b_html

            w = max(len(ba.text), len(bb.text), 8)
            weighted_sim_num += w * sim
            weighted_sim_den += w
            rows.append({
                "row": row_idx,
                "status": "modified",
                "sim": round(sim * 100.0, 1),
                "kind": bb.kind if bb.kind != "paragraph" else ba.kind,
                "level": max(ba.level, bb.level),
                "align_a": ba.align,
                "align_b": bb.align,
                "idx_a": ba.index,
                "idx_b": bb.index,
                "html_a": lh,
                "html_b": rh,
                "html_unified": uh,
                "text_a": ba.text,
                "text_b": bb.text,
            })

        # Track headings for quick section navigation
        if ba is not None and ba.kind == "heading":
            headings_nav.append({
                "row": row_idx,
                "side": "AB" if (bb is not None and bb.kind == "heading") else "A",
                "level": ba.level,
                "text": ba.text.strip()[:90],
                "status": status,
            })
        elif bb is not None and bb.kind == "heading":
            headings_nav.append({
                "row": row_idx,
                "side": "B",
                "level": bb.level,
                "text": bb.text.strip()[:90],
                "status": status,
            })

    moved_count = _annotate_moved_blocks(rows, ignore_ws, ignore_case)
    sections = _build_section_tree(rows)

    overall_sim = round((weighted_sim_num / weighted_sim_den) * 100.0, 1) if weighted_sim_den > 0 else 100.0
    if doc_a.error or doc_b.error:
        overall_sim = 0.0

    return {
        "doc_a": {
            "id": doc_a.doc_id,
            "name": doc_a.name,
            "path": doc_a.path,
            "stats": doc_a.stats,
            "error": doc_a.error,
        },
        "doc_b": {
            "id": doc_b.doc_id,
            "name": doc_b.name,
            "path": doc_b.path,
            "stats": doc_b.stats,
            "error": doc_b.error,
        },
        "summary": {
            "similarity": overall_sim,
            "total_rows": len(rows),
            "equal": cnt_equal,
            "modified": cnt_mod,
            "inserted": cnt_ins,
            "deleted": cnt_del,
            "moved": moved_count,
            "diff_count": len(diff_indices),
        },
        "headings": headings_nav,
        "sections": sections,
        "diff_indices": diff_indices,
        "rows": rows,
    }


def quick_similarity_summary(
    doc_a: ParsedDoc,
    doc_b: ParsedDoc,
    ignore_ws: bool = True,
    ignore_case: bool = False,
) -> dict[str, Any]:
    """Fast summary score for sidebar badge list."""
    if doc_a.error or doc_b.error:
        return {"similarity": None, "diff_count": None, "error": doc_a.error or doc_b.error}
    if doc_a.doc_id == doc_b.doc_id:
        return {"similarity": 100.0, "diff_count": 0, "equal": len(doc_a.blocks), "is_base": True}
    res = compare_docs(doc_a, doc_b, ignore_ws=ignore_ws, ignore_case=ignore_case)
    s = res["summary"]
    return {
        "similarity": s["similarity"],
        "diff_count": s["diff_count"],
        "modified": s["modified"],
        "inserted": s["inserted"],
        "deleted": s["deleted"],
        "is_base": False,
    }


def export_diff_to_standalone_html(diff_data: dict[str, Any]) -> str:
    """Generate a self-contained single-file HTML diff report."""
    da = diff_data["doc_a"]
    db = diff_data["doc_b"]
    s = diff_data["summary"]
    row_htmls: list[str] = []
    for r in diff_data["rows"]:
        st = r["status"]
        ia = str(r["idx_a"]) if r["idx_a"] is not None else ""
        ib = str(r["idx_b"]) if r["idx_b"] is not None else ""
        badge = ""
        if st == "modified":
            badge = f'<span class="b mod">~{r["sim"]:.0f}%</span>'
        elif st == "paired_diff":
            badge = '<span class="b pair">A ≠ B</span>'
        elif st == "delete":
            badge = '<span class="b del">-Chỉ ở A</span>'
        elif st == "insert":
            badge = '<span class="b ins">+Chỉ ở B</span>'
        cls_a = "gap" if st == "insert" else ("delete" if st == "paired_diff" else st)
        cls_b = "gap" if st == "delete" else ("insert" if st == "paired_diff" else st)
        row_htmls.append(
            f'<div class="row {st}">'
            f'<div class="idx">{ia}</div>'
            f'<div class="cell {cls_a}">{r["html_a"] or "&nbsp;"}</div>'
            f'<div class="mid">{badge}</div>'
            f'<div class="idx">{ib}</div>'
            f'<div class="cell {cls_b}">{r["html_b"] or "&nbsp;"}</div>'
            f'</div>'
        )
    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<title>So sánh Word: {html.escape(da["name"])} vs {html.escape(db["name"])}</title>
<style>
  body {{ font-family: 'Segoe UI', system-ui, sans-serif; margin: 0; background: #f8fafc; color: #0f172a; }}
  .hdr {{ position: sticky; top: 0; background: #0f172a; color: #fff; padding: 14px 20px; display: flex; justify-content: space-between; align-items: center; z-index: 10; }}
  .stats span {{ margin-left: 12px; padding: 3px 8px; border-radius: 6px; font-size: 13px; font-weight: 600; }}
  .s-sim {{ background: #1e293b; color: #38bdf8; }}
  .s-mod {{ background: #78350f; color: #fde68a; }}
  .s-ins {{ background: #14532d; color: #bbf7d0; }}
  .s-del {{ background: #7f1d1d; color: #fecaca; }}
  .col-hdr, .row {{ display: grid; grid-template-columns: 44px minmax(0,1fr) 54px 44px minmax(0,1fr); border-bottom: 1px solid #e2e8f0; }}
  .col-hdr {{ background: #e2e8f0; font-weight: 700; padding: 8px 0; position: sticky; top: 54px; z-index: 9; font-size: 13px; }}
  .col-hdr > div {{ padding: 0 10px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  .idx {{ color: #94a3b8; font-size: 11px; text-align: right; padding: 8px 6px; background: #f1f5f9; user-select: none; font-family: Consolas, monospace; }}
  .mid {{ display: flex; align-items: flex-start; justify-content: center; padding-top: 8px; background: #f8fafc; }}
  .cell {{ padding: 8px 12px; line-height: 1.55; font-size: 14px; overflow-wrap: anywhere; background: #fff; }}
  .cell.delete {{ background: #fef2f2; }}
  .cell.insert {{ background: #f0fdf4; }}
  .cell.modified {{ background: #fffbeb; }}
  .cell.gap {{ background: repeating-linear-gradient(-45deg,#f1f5f9,#f1f5f9 6px,#e2e8f0 6px,#e2e8f0 12px); }}
  mark.diff-del {{ background: #fecaca; color: #991b1b; text-decoration: line-through; padding: 0 2px; border-radius: 3px; }}
  mark.diff-ins {{ background: #bbf7d0; color: #166534; font-weight: 600; padding: 0 2px; border-radius: 3px; }}
  .b {{ font-size: 10px; padding: 2px 5px; border-radius: 99px; font-weight: 700; }}
  .b.mod {{ background: #fef3c7; color: #92400e; }}
  .b.del {{ background: #fee2e2; color: #991b1b; }}
  .b.ins {{ background: #dcfce7; color: #166534; }}
  table.doc-table {{ border-collapse: collapse; width: 100%; font-size: 12.5px; }}
  table.doc-table td {{ border: 1px solid #cbd5e1; padding: 4px 6px; vertical-align: top; }}
  .cell-del {{ background: #fee2e2; }} .cell-ins {{ background: #dcfce7; }} .cell-mod {{ background: #fef9c3; }}
  .cell-gap {{ background: #f1f5f9; }}
</style>
</head>
<body>
<div class="hdr">
  <div><strong>Báo cáo So sánh Word (Khóa dòng - Zero Drift)</strong></div>
  <div class="stats">
    <span class="s-sim">Giống nhau: {s["similarity"]}%</span>
    <span class="s-mod">Sửa: {s["modified"]}</span>
    <span class="s-ins">Thêm: {s["inserted"]}</span>
    <span class="s-del">Xóa: {s["deleted"]}</span>
  </div>
</div>
<div class="col-hdr">
  <div>#A</div><div>Bản gốc A: {html.escape(da["name"])}</div><div></div><div>#B</div><div>Bản so B: {html.escape(db["name"])}</div>
</div>
<div class="grid">{"".join(row_htmls)}</div>
</body>
</html>"""


class DocumentRegistry:
    """Thread-safe registry of loaded Word documents with mtime-based parse caching."""

    def __init__(self) -> None:
        self._lock = threading.RLock()
        self._order: list[str] = []
        self._paths: dict[str, str] = {}  # doc_id -> abs path
        self._cache: dict[str, ParsedDoc] = {}

    @staticmethod
    def _make_id(path_str: str) -> str:
        norm = os.path.normcase(os.path.abspath(path_str))
        return hashlib.sha1(norm.encode("utf-8")).hexdigest()[:12]

    def add_paths(self, raw_paths: list[str]) -> list[dict[str, Any]]:
        discovered: list[str] = []
        for rp in raw_paths:
            if not rp:
                continue
            p = Path(rp)
            if p.is_dir():
                for child in sorted(p.rglob("*.docx")):
                    if not child.name.startswith("~$"):
                        discovered.append(str(child.resolve()))
            elif p.is_file():
                if p.suffix.lower() in (".docx", ".docm") and not p.name.startswith("~$"):
                    discovered.append(str(p.resolve()))

        added: list[dict[str, Any]] = []
        with self._lock:
            for fp in discovered:
                doc_id = self._make_id(fp)
                if doc_id not in self._paths:
                    self._paths[doc_id] = fp
                    self._order.append(doc_id)
                doc = self.get_doc(doc_id)
                if doc is not None:
                    added.append(self._meta(doc))
        return added

    def remove(self, doc_id: str) -> None:
        with self._lock:
            self._paths.pop(doc_id, None)
            self._cache.pop(doc_id, None)
            self._order = [x for x in self._order if x != doc_id]

    def clear(self) -> None:
        with self._lock:
            self._order.clear()
            self._paths.clear()
            self._cache.clear()

    def invalidate_all(self) -> None:
        with self._lock:
            self._cache.clear()

    def get_doc(self, doc_id: str) -> ParsedDoc | None:
        with self._lock:
            fp = self._paths.get(doc_id)
            if not fp:
                return None
            cached = self._cache.get(doc_id)
            try:
                cur_mtime = os.path.getmtime(fp)
            except OSError:
                cur_mtime = -1.0
            if cached is not None and cached.mtime == cur_mtime and cur_mtime >= 0:
                return cached
            parsed = parse_docx(fp, doc_id)
            self._cache[doc_id] = parsed
            return parsed

    def list_files(self) -> list[dict[str, Any]]:
        with self._lock:
            out: list[dict[str, Any]] = []
            for doc_id in list(self._order):
                doc = self.get_doc(doc_id)
                if doc is not None:
                    out.append(self._meta(doc))
            return out

    @staticmethod
    def _meta(doc: ParsedDoc) -> dict[str, Any]:
        return {
            "id": doc.doc_id,
            "name": doc.name,
            "path": doc.path,
            "folder": str(Path(doc.path).parent),
            "size": doc.size,
            "mtime": doc.mtime,
            "stats": doc.stats,
            "error": doc.error,
        }
