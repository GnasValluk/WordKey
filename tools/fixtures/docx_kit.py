"""Small OOXML toolkit used by the fixture generator.

Only what the fixtures need: font-styled runs, raw WordprocessingML fragments,
comments, footnotes/endnotes, theme-font replacement and zip-level part edits.
"""

from __future__ import annotations

import copy
import io
import re
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
V_NS = "urn:schemas-microsoft-com:vml"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

NSMAP_W = {"w": W_NS}
TNR = "Times New Roman"
CAMBRIA_MATH = "Cambria Math"
SYMBOL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "marlett", "mt extra"}
THEME_ATTRS = ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme")

FONT_STYLE_NAMES = (
    "FootnoteText",
    "FootnoteReference",
    "EndnoteText",
    "EndnoteReference",
    "CommentText",
    "CommentReference",
    "Hyperlink",
)


def x(text: str) -> str:
    return escape(text)


def attr(value: str) -> str:
    return quoteattr(value)


def w_nsdecls() -> str:
    return (
        f'xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:m="{M_NS}" xmlns:wp="{WP_NS}" '
        f'xmlns:a="{A_NS}" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
        f'xmlns:v="{V_NS}"'
    )


def parse_w(xml: str):
    return parse_xml(xml)


def parse_fragment(xml: str):
    """Parse a WordprocessingML fragment without namespace declarations."""
    wrapper = parse_w(f"<w:wrap {w_nsdecls()}>{xml}</w:wrap>")
    return wrapper[0]


def rpr_xml(
    font: str | None = None,
    *,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    color: str | None = None,
    highlight: str | None = None,
    size_half_pt: int | None = None,
    rstyle: str | None = None,
    vert_align: str | None = None,
) -> str:
    parts: list[str] = []
    if rstyle:
        parts.append(f'<w:rStyle w:val="{rstyle}"/>')
    if font:
        parts.append(
            f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}" w:cs="{font}"/>'
        )
    if bold:
        parts.append("<w:b/><w:bCs/>")
    if italic:
        parts.append("<w:i/><w:iCs/>")
    if underline:
        parts.append('<w:u w:val="single"/>')
    if color:
        parts.append(f'<w:color w:val="{color}"/>')
    if size_half_pt:
        parts.append(f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>')
    if highlight:
        parts.append(f'<w:highlight w:val="{highlight}"/>')
    if vert_align:
        parts.append(f'<w:vertAlign w:val="{vert_align}"/>')
    return f"<w:rPr>{''.join(parts)}</w:rPr>" if parts else ""


def rpr_theme_xml(theme: str = "major", *, bold: bool = False, color: str | None = None) -> str:
    prefix = "major" if theme == "major" else "minor"
    parts = [
        f'<w:rFonts w:asciiTheme="{prefix}HAnsi" w:eastAsiaTheme="{prefix}EastAsia" '
        f'w:hAnsiTheme="{prefix}HAnsi" w:cstheme="{prefix}Bidi"/>'
    ]
    if bold:
        parts.append("<w:b/><w:bCs/>")
    if color:
        parts.append(f'<w:color w:val="{color}"/>')
    return f"<w:rPr>{''.join(parts)}</w:rPr>"


def run_xml(text: str, rpr: str = "", *, preserve: bool = True) -> str:
    space = ' xml:space="preserve"' if preserve else ""
    return f"<w:r>{rpr}<w:t{space}>{x(text)}</w:t></w:r>"


def del_run_xml(text: str, rpr: str = "") -> str:
    return f'<w:r>{rpr}<w:delText xml:space="preserve">{x(text)}</w:delText></w:r>'


def apply_run_style(
    run,
    font: str | None = None,
    *,
    bold: bool = False,
    italic: bool = False,
    color: str | None = None,
    highlight: str | None = None,
    size: int | None = None,
    underline: bool = False,
):
    """Apply explicit font + character formatting to a python-docx Run."""
    if bold:
        run.bold = True
    if italic:
        run.italic = True
    if underline:
        run.underline = True
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if size:
        run.font.size = Pt(size)
    if highlight:
        run.font.highlight_color = None  # replaced below by raw element
    rpr = run._element.get_or_add_rPr()
    if font:
        set_rfonts(rpr, font)
    if highlight:
        from docx.enum.text import WD_COLOR_INDEX

        mapping = {
            "yellow": WD_COLOR_INDEX.YELLOW,
            "green": WD_COLOR_INDEX.BRIGHT_GREEN,
            "cyan": WD_COLOR_INDEX.TURQUOISE,
            "lightGray": WD_COLOR_INDEX.GRAY_25,
        }
        run.font.highlight_color = mapping.get(highlight, WD_COLOR_INDEX.YELLOW)
    return run


def set_rfonts(rpr, font: str):
    """Set all four explicit font slots on a w:rPr and drop theme overrides."""
    for existing in rpr.findall(qn("w:rFonts")):
        rpr.remove(existing)
    rf = parse_w(
        f'<w:rFonts {nsdecls("w")} w:ascii="{font}" w:hAnsi="{font}" '
        f'w:eastAsia="{font}" w:cs="{font}"/>'
    )
    insert_at = 1 if len(rpr) and rpr[0].tag == qn("w:rStyle") else 0
    rpr.insert(insert_at, rf)


def get_or_add_rpr(parent):
    rpr = parent.find(qn("w:rPr"))
    if rpr is None:
        rpr = parse_w(f'<w:rPr {nsdecls("w")}/>')
        # rPr ordering: pPr/rPr must be placed after pPr, before runs; callers
        # use this only for w:pPr and style elements where rPr is last.
        parent.append(rpr)
    return rpr


def set_style_font(style, font: str):
    rpr = get_or_add_rpr(style.element)
    set_rfonts(rpr, font)


def set_default_font(doc, font: str):
    styles = doc.styles.element
    rpr = styles.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
    set_rfonts(rpr, font)


def add_run(p, text: str, font: str, **style):
    run = p.add_run(text)
    return apply_run_style(run, font, **style)


def add_para(doc_or_cell, text: str | None = None, *, font: str | None = None, paragraph_style: str | None = None, **text_style):
    p = doc_or_cell.add_paragraph(style=paragraph_style) if paragraph_style else doc_or_cell.add_paragraph()
    if text is not None:
        add_run(p, text, font or TNR, **text_style)
    return p


def append_raw(doc, raw_xml: str):
    """Append a block-level fragment (w:p, w:tbl, w:sdt) before w:sectPr."""
    el = parse_w(raw_xml)
    body = doc.element.body
    sect = body.find(qn("w:sectPr"))
    if sect is not None:
        sect.addprevious(el)
    else:
        body.append(el)
    return el


def append_inline(p, raw_xml: str):
    """Append an inline fragment (w:r, w:hyperlink, ...) to a paragraph.

    The fragment may omit namespace declarations; it is parsed inside a
    temporary wrapper that declares the usual WordprocessingML prefixes.
    """
    wrapper = parse_w(f"<w:wrap {w_nsdecls()}>{raw_xml}</w:wrap>")
    appended = []
    for child in list(wrapper):
        p._p.append(child)
        appended.append(child)
    return appended[0] if len(appended) == 1 else appended


def p_with_ppr(inner: str, *, ppr: str = "") -> str:
    ppr_block = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    return f"<w:p>{ppr_block}{inner}</w:p>"


def add_hyperlink(p, url: str, text: str, font: str, *, color: str = "0563C1", underline: bool = True):
    part = p.part
    rid = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    rpr = rpr_xml(font, color=color, underline=underline, rstyle="Hyperlink")
    raw = (
        f'<w:hyperlink {nsdecls("w", "r")} r:id="{rid}" w:history="1">'
        f"{run_xml(text, rpr)}</w:hyperlink>"
    )
    p._p.append(parse_w(raw))


def add_complex_field(p, instr: str, result: str, font: str):
    raw = (
        f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> {x(instr)} </w:instrText></w:r>'
        f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"{run_xml(result, rpr_xml(font))}"
        f'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )
    for child in parse_w(f'<w:wrap {nsdecls("w")}>{raw}</w:wrap>'):
        p._p.append(child)


def add_simple_field(p, instr: str, result: str, font: str):
    raw = (
        f'<w:fldSimple {nsdecls("w")} w:instr={attr(instr)}>'
        f"{run_xml(result, rpr_xml(font))}</w:fldSimple>"
    )
    p._p.append(parse_w(raw))


def ensure_aux_styles(doc):
    """Add footnote/endnote/comment/hyperlink style definitions if missing."""
    styles = doc.styles.element
    existing = {s.get(qn("w:styleId")) for s in styles.findall(qn("w:style"))}
    defs = {
        "FootnoteText": (
            '<w:style w:type="paragraph" w:styleId="FootnoteText">'
            '<w:name w:val="footnote text"/><w:basedOn w:val="Normal"/>'
            '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/>'
            '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
        ),
        "FootnoteReference": (
            '<w:style w:type="character" w:styleId="FootnoteReference">'
            '<w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
        ),
        "EndnoteText": (
            '<w:style w:type="paragraph" w:styleId="EndnoteText">'
            '<w:name w:val="endnote text"/><w:basedOn w:val="Normal"/>'
            '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/>'
            '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
        ),
        "EndnoteReference": (
            '<w:style w:type="character" w:styleId="EndnoteReference">'
            '<w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
        ),
        "CommentText": (
            '<w:style w:type="paragraph" w:styleId="CommentText">'
            '<w:name w:val="annotation text"/><w:basedOn w:val="Normal"/>'
            '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/>'
            '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
        ),
        "CommentReference": (
            '<w:style w:type="character" w:styleId="CommentReference">'
            '<w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>'
        ),
        "Hyperlink": (
            '<w:style w:type="character" w:styleId="Hyperlink">'
            '<w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'
        ),
    }
    for style_id, raw in defs.items():
        if style_id not in existing:
            styles.append(parse_w(raw.replace("<w:style ", f'<w:style {nsdecls("w")} ', 1)))


def set_paragraph_mark_font(p, font: str):
    ppr = p._p.get_or_add_pPr()
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = parse_w(f'<w:rPr {nsdecls("w")}/>')
        ppr.append(rpr)
    set_rfonts(rpr, font)


def add_theme_run(p, text: str, theme: str = "major", *, bold: bool = False):
    run = p.add_run(text)
    rpr = parse_fragment(rpr_theme_xml(theme, bold=bold))
    existing = run._r.find(qn("w:rPr"))
    if existing is not None:
        run._r.remove(existing)
    run._r.insert(0, rpr)
    return run


def ensure_wingdings_numbering(doc, num_id: int = 99) -> None:
    """Add a Wingdings check-mark bullet definition to numbering.xml."""
    numbering = doc.part.numbering_part.element
    existing = {n.get(qn("w:numId")) for n in numbering.findall(qn("w:num"))}
    if str(num_id) in existing:
        return
    abstract_id = num_id
    abstract = parse_fragment(
        f'<w:abstractNum w:abstractNumId="{abstract_id}">'
        '<w:nsid w:val="0A1B2C3D"/><w:multiLevelType w:val="singleLevel"/>'
        '<w:tmpl w:val="0A1B2C3E"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        '<w:lvlText w:val="\uf0fc"/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:tabs><w:tab w:val="num" w:pos="360"/></w:tabs>'
        '<w:ind w:left="360" w:hanging="360"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" w:hint="default"/></w:rPr>'
        "</w:lvl></w:abstractNum>"
    )
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract)
    else:
        numbering.append(abstract)
    num = parse_fragment(
        f'<w:num w:numId="{num_id}"><w:abstractNumId w:val="{abstract_id}"/></w:num>'
    )
    cleanup = numbering.find(qn("w:numIdMacAtCleanup"))
    if cleanup is not None:
        cleanup.addprevious(num)
    else:
        numbering.append(num)


def apply_num_id(p, num_id: int = 99, ilvl: int = 0):
    ppr = p._p.get_or_add_pPr()
    numpr = parse_fragment(
        f'<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>'
    )
    first = ppr.find(qn("w:pStyle"))
    if first is not None:
        first.addnext(numpr)
    else:
        ppr.insert(0, numpr)


# --------------------------------------------------------------------------- #
# Zip-level editing and extra parts
# --------------------------------------------------------------------------- #


def _rels_name(owner_part: str) -> str:
    p = Path(owner_part)
    return str(p.parent / "_rels" / (p.name + ".rels")).replace("\\", "/").lstrip("/")


class ZipEditor:
    """Read a .docx zip, edit selected parts, write it back deterministically."""

    def __init__(self, path: Path):
        self.path = Path(path)
        self.parts: dict[str, bytes] = {}
        with zipfile.ZipFile(self.path, "r") as zf:
            for info in zf.infolist():
                self.parts[info.filename] = zf.read(info.filename)

    def has(self, name: str) -> bool:
        return name in self.parts

    def get_xml(self, name: str):
        return etree.fromstring(self.parts[name])

    def set_xml(self, name: str, root):
        self.parts[name] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    def set_bytes(self, name: str, data: bytes):
        self.parts[name] = data

    def ensure_override(self, partname: str, content_type: str):
        name = "[Content_Types].xml"
        root = self.get_xml(name)
        pn = "/" + partname.lstrip("/")
        for ov in root.findall(f"{{{CT_NS}}}Override"):
            if ov.get("PartName") == pn:
                ov.set("ContentType", content_type)
                break
        else:
            ov = etree.SubElement(root, f"{{{CT_NS}}}Override")
            ov.set("PartName", pn)
            ov.set("ContentType", content_type)
        self.set_xml(name, root)

    def add_rel(self, owner_part: str, reltype: str, target: str, *, target_mode: str | None = None) -> str:
        rels_name = _rels_name(owner_part)
        if rels_name in self.parts:
            root = self.get_xml(rels_name)
        else:
            root = etree.Element(f"{{{PKG_REL_NS}}}Relationships", nsmap={None: PKG_REL_NS})
        used = {r.get("Id") for r in root.findall(f"{{{PKG_REL_NS}}}Relationship")}
        n = 1
        while f"rId{n}" in used:
            n += 1
        rid = f"rId{n}"
        rel = etree.SubElement(root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", reltype)
        rel.set("Target", target)
        if target_mode:
            rel.set("TargetMode", target_mode)
        self.parts[rels_name] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        return rid

    def save(self, path: Path | None = None):
        target = Path(path or self.path)
        target.parent.mkdir(parents=True, exist_ok=True)
        tmp = target.with_suffix(target.suffix + ".tmp")
        with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for name, data in self.parts.items():
                info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_DEFLATED
                info.external_attr = 0o600 << 16
                zf.writestr(info, data)
        tmp.replace(target)


def set_theme_fonts(path: Path, major: str, minor: str, *, all_scripts: bool = False):
    """Replace theme major/minor Latin (optionally ea/cs) fonts in theme1.xml."""
    ze = ZipEditor(path)
    name = "word/theme/theme1.xml"
    root = ze.get_xml(name)
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for tag, face in (("majorFont", major), ("minorFont", minor)):
        node = root.find(f".//a:fontScheme/a:{tag}", ns)
        if node is None:
            continue
        targets = ["latin", "ea", "cs"] if all_scripts else ["latin"]
        for script in targets:
            child = node.find(f"a:{script}", ns)
            if child is not None:
                child.set("typeface", face)
    ze.set_xml(name, root)
    ze.save()


FOOTNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
ENDNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"
NOTES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _notes_xml(kind: str, entries: list[tuple[int, str, str]]) -> bytes:
    """kind is 'footnote' or 'endnote'; entries = [(id, text, font)]."""
    is_foot = kind == "footnote"
    root_tag = "footnotes" if is_foot else "endnotes"
    item_tag = "footnote" if is_foot else "endnote"
    ref_tag = "footnoteRef" if is_foot else "endnoteRef"
    style_text = "FootnoteText" if is_foot else "EndnoteText"
    style_ref = "FootnoteReference" if is_foot else "EndnoteReference"
    sep = "separator" if is_foot else "separator"
    cont = "continuationSeparator" if is_foot else "continuationSeparator"
    chunks = [
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:{root_tag} xmlns:w="{W_NS}" xmlns:r="{R_NS}">',
        f'<w:{item_tag} w:type="{sep}" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        f"<w:r><w:{sep}/></w:r></w:p></w:{item_tag}>",
        f'<w:{item_tag} w:type="{cont}" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        f"<w:r><w:{cont}/></w:r></w:p></w:{item_tag}>",
    ]
    for note_id, text, font in entries:
        chunks.append(
            f'<w:{item_tag} w:id="{note_id}"><w:p><w:pPr><w:pStyle w:val="{style_text}"/></w:pPr>'
            f'<w:r><w:rPr><w:rStyle w:val="{style_ref}"/></w:rPr><w:{ref_tag}/></w:r>'
            f"{run_xml(' ' + text, rpr_xml(font))}</w:p></w:{item_tag}>"
        )
    chunks.append(f"</w:{root_tag}>")
    return "".join(chunks).encode("utf-8")


def inject_notes(path: Path, kind: str, entries: list[tuple[int, str, str]]):
    """Inject word/footnotes.xml or word/endnotes.xml plus relationships."""
    ze = ZipEditor(path)
    part = "word/footnotes.xml" if kind == "footnote" else "word/endnotes.xml"
    ze.set_bytes(part, _notes_xml(kind, entries))
    ze.ensure_override(part, FOOTNOTES_CT if kind == "footnote" else ENDNOTES_CT)
    ze.add_rel("word/document.xml", f"{NOTES_REL}/{'footnotes' if kind == 'footnote' else 'endnotes'}", part.split("/")[-1])
    ze.save()


def note_ref_run(kind: str, note_id: int) -> str:
    style_ref = "FootnoteReference" if kind == "footnote" else "EndnoteReference"
    tag = "footnoteReference" if kind == "footnote" else "endnoteReference"
    return (
        f'<w:r><w:rPr><w:rStyle w:val="{style_ref}"/></w:rPr>'
        f'<w:{tag} w:id="{note_id}"/></w:r>'
    )


# --------------------------------------------------------------------------- #
# Expected-output font normalizer (reference implementation for fixtures)
# --------------------------------------------------------------------------- #


def _is_symbol_fonts_el(rfonts) -> bool:
    for key in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        val = rfonts.get(qn(key))
        if val and val.strip().lower() in SYMBOL_FONTS:
            return True
    return False


def _normalize_rfonts(rfonts, font: str = TNR, *, preserve_symbol: bool = False):
    if preserve_symbol and _is_symbol_fonts_el(rfonts):
        return
    for key in THEME_ATTRS:
        if qn(key) in rfonts.attrib:
            del rfonts.attrib[qn(key)]
    for key in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(key), font)


def _inside_math(el) -> bool:
    p = el.getparent()
    while p is not None:
        if p.tag in (f"{{{M_NS}}}oMath", f"{{{M_NS}}}oMathPara"):
            return True
        p = p.getparent()
    return False


def normalize_word_xml_fonts(root, *, preserve_symbol: bool = True):
    """Set every non-math/non-symbol w:rFonts to TNR; preserve exceptions."""
    for rf in root.iter(f"{{{W_NS}}}rFonts"):
        if _inside_math(rf):
            _normalize_rfonts(rf, CAMBRIA_MATH, preserve_symbol=False)
        else:
            _normalize_rfonts(rf, TNR, preserve_symbol=preserve_symbol)


def normalize_numbering_fonts(root):
    for lvl in root.iter(f"{{{W_NS}}}lvl"):
        rpr = lvl.find(qn("w:rPr"))
        if rpr is None:
            continue
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            _normalize_rfonts(rf, TNR, preserve_symbol=True)


def normalize_drawing_fonts(root, font: str = TNR):
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for local in ("latin", "ea", "cs", "sym"):
        for el in root.findall(f".//a:{local}", ns):
            # Theme font scheme lives in theme1.xml and is handled separately.
            el.set("typeface", font)


def normalize_docx_for_expected(path: Path, *, theme_major: str = TNR, theme_minor: str = TNR):
    """Normalize all fonts in a generated source docx to produce the golden output."""
    ze = ZipEditor(path)
    w_ns = {"w": W_NS}
    word_parts = re.compile(
        r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments|glossary/document)\.xml$"
    )
    for name in list(ze.parts):
        if word_parts.match(name):
            root = ze.get_xml(name)
            normalize_word_xml_fonts(root, preserve_symbol=True)
            normalize_drawing_fonts(root, TNR)
            ze.set_xml(name, root)
        elif name in ("word/styles.xml", "word/stylesWithEffects.xml"):
            root = ze.get_xml(name)
            # Style-level rFonts never need symbol preservation.
            normalize_word_xml_fonts(root, preserve_symbol=False)
            ze.set_xml(name, root)
        elif name == "word/numbering.xml":
            root = ze.get_xml(name)
            normalize_numbering_fonts(root)
            ze.set_xml(name, root)
    # Any chart parts.
    for name in list(ze.parts):
        if re.match(r"^word/charts/chart\d*\.xml$", name):
            root = ze.get_xml(name)
            normalize_drawing_fonts(root, TNR)
            ze.set_xml(name, root)
    # Theme fonts all scripts.
    root = ze.get_xml("word/theme/theme1.xml")
    a_ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for tag, face in (("majorFont", theme_major), ("minorFont", theme_minor)):
        node = root.find(f".//a:fontScheme/a:{tag}", a_ns)
        if node is not None:
            for script in ("latin", "ea", "cs"):
                child = node.find(f"a:{script}", a_ns)
                if child is not None:
                    child.set("typeface", face)
    ze.set_xml("word/theme/theme1.xml", root)
    ze.save()


# --------------------------------------------------------------------------- #
# Raw blocks: tracked changes, symbols, equations, textboxes
# --------------------------------------------------------------------------- #


def raw_tracked_changes_paragraph(font_before: str, font_inserted: str, font_deleted: str) -> str:
    """A paragraph with normal text, a tracked insertion and a tracked deletion."""
    return (
        f'<w:p {w_nsdecls()}>'
        f"{run_xml('Đoạn văn gốc được giữ nguyên. ', rpr_xml(font_before))}"
        f'<w:ins w:id="101" w:author="WordKey QA" w:date="2026-12-26T00:00:00Z">'
        f"{run_xml('Nội dung bổ sung cần chuẩn hóa font. ', rpr_xml(font_inserted))}</w:ins>"
        f'<w:del w:id="102" w:author="WordKey QA" w:date="2026-12-26T00:00:00Z">'
        f"{del_run_xml('Nội dung đã xóa nhưng vẫn lưu trong file. ', rpr_xml(font_deleted))}</w:del>"
        f"{run_xml('Hết đoạn.', rpr_xml(font_before))}"
        f"</w:p>"
    )


def raw_sdt_block(text: str, font: str) -> str:
    return (
        f'<w:sdt {nsdecls("w")}><w:sdtPr><w:alias w:val="GhiChu"/><w:id w:val="424242"/></w:sdtPr>'
        f"<w:sdtContent>{p_with_ppr(run_xml(text, rpr_xml(font)))}</w:sdtContent></w:sdt>"
    )


def raw_symbol_run(symbol_font: str, hex_code: str) -> str:
    """Inline w:sym glyph (e.g. Wingdings F0FC)."""
    return (
        f'<w:r {nsdecls("w")}><w:rPr><w:rFonts w:ascii="{symbol_font}" w:hAnsi="{symbol_font}" '
        f'w:hint="default"/></w:rPr><w:sym w:font="{symbol_font}" w:char="{hex_code}"/></w:r>'
    )


def raw_textbox_paragraph(caption: str, box_text: str, caption_font: str, box_font: str) -> str:
    """Paragraph containing a legacy VML text box with w:txbxContent runs."""
    return (
        f"<w:p {w_nsdecls()}>"
        f"{run_xml(caption, rpr_xml(caption_font))}"
        f'<w:r><w:pict><v:shape id="WordKeyTextBox1" type="#_x0000_t202" '
        f'style="width:260pt;height:46pt" fillcolor="#EAF2FB" strokecolor="#185ABD" strokeweight="1pt">'
        f"<v:textbox><w:txbxContent>"
        f"{p_with_ppr(run_xml(box_text, rpr_xml(box_font)))}"
        f"</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
        f"</w:p>"
    )


def _math_run(token: str, font: str = CAMBRIA_MATH) -> str:
    return (
        f'<m:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}"/></w:rPr>'
        f"<m:t>{x(token)}</m:t></m:r>"
    )


def raw_quadratic_equation() -> str:
    """Display equation: x = (-b ± sqrt(b^2 - 4ac)) / 2a, inline in its own paragraph."""
    r = _math_run
    num = (
        f"{r('−b±')}<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/>"
        f"<m:e><m:sSup><m:e>{r('b')}</m:e><m:sup>{r('2')}</m:sup></m:sSup>{r('−4ac')}</m:e></m:rad>"
    )
    den = f"{r('2a')}"
    return (
        f'<w:p {w_nsdecls()}><w:pPr><w:jc w:val="center"/></w:pPr>'
        f"<m:oMath>"
        f"{r('x=')}<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"
        f"{r(',  ')}<m:sSup><m:e>{r('E')}</m:e><m:sup>{r('2')}</m:sup></m:sSup>"
        f"{r('=')}<m:sSup><m:e>{r('mc')}</m:e><m:sup>{r('2')}</m:sup></m:sSup>"
        f"</m:oMath>"
        f"</w:p>"
    )


def add_image(doc, width_in: float = 1.8):
    """Embed a small deterministic PNG so golden tests cover media preservation."""
    from PIL import Image, ImageDraw

    img = Image.new("RGB", (320, 160), "#EAF2FB")
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((16, 16, 304, 144), radius=18, fill="#185ABD")
    d.rectangle((92, 44, 132, 116), fill="white")
    d.rectangle((144, 62, 184, 116), fill="white")
    d.rectangle((196, 82, 236, 116), fill="white")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(buf, width=Inches(width_in))
    return p
