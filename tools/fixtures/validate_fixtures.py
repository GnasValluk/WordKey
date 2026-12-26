"""Validate the generated fixture corpus against fixtures/manifest.json.

Run from the repository root:
    python tools/fixtures/validate_fixtures.py

Checks (no Word installation required):
  * zip integrity, well-formed XML parts, internal relationship targets
  * expected text is present, broken surface text is gone, expected text is NFC
  * golden files normalize every non-exception font to Times New Roman
  * goldens keep theme fonts, docDefaults and DrawingML text fonts at TNR
  * embedded media/customXml parts are byte-identical between source and golden
  * special fixtures exercise footnotes/comments/equations/fields/tracked changes

Open-in-Word smoke testing lives in tools/fixtures/verify-with-word.ps1.
"""

from __future__ import annotations

import hashlib
import json
import posixpath
import re
import sys
import unicodedata
import zipfile
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path

from lxml import etree

ROOT = Path(__file__).resolve().parents[2]
FIXTURES_DIR = ROOT / "fixtures"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"

W = f"{{{W_NS}}}"
A = f"{{{A_NS}}}"
M = f"{{{M_NS}}}"
TNR = "Times New Roman"
CAMBRIA_MATH = "Cambria Math"
SYMBOL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "marlett", "mt extra"}
THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")
FONT_SLOTS = ("ascii", "hAnsi", "eastAsia", "cs")

WORD_PART_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments|glossary/document)\.xml$"
)
CHART_PART_RE = re.compile(r"^word/charts/chart\d*\.xml$")
PROTECTED_PREFIXES = ("word/media/", "word/embeddings/", "customXml/")


def _read_parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path, "r") as zf:
        bad = zf.testzip()
        if bad:
            raise AssertionError(f"corrupt zip entry: {bad}")
        return {info.filename: zf.read(info.filename) for info in zf.infolist()}


def _parse(parts: dict[str, bytes], name: str):
    return etree.fromstring(parts[name])


def _xml_parts(parts: dict[str, bytes]) -> list[str]:
    return [n for n in parts if n.endswith(".xml") or n.endswith(".rels")]


def _check_xml_and_rels(parts: dict[str, bytes]) -> list[str]:
    errors: list[str] = []
    for name in _xml_parts(parts):
        try:
            etree.fromstring(parts[name])
        except Exception as exc:  # noqa: BLE001
            errors.append(f"XML parse failed {name}: {exc}")
    for name, data in parts.items():
        if not name.endswith(".rels"):
            continue
        try:
            root = etree.fromstring(data)
        except Exception:
            continue
        # word/_rels/document.xml.rels -> owner dir word; _rels/.rels -> root
        base = posixpath.dirname(posixpath.dirname(name))
        for rel in root.findall(f"{{{PKG_REL_NS}}}Relationship"):
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            resolved = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
            if resolved not in parts:
                errors.append(f"dangling relationship in {name}: {target} -> {resolved}")
    return errors


def _word_part_names(parts: dict[str, bytes]) -> list[str]:
    return sorted(n for n in parts if WORD_PART_RE.match(n))


def _extracted_texts(parts: dict[str, bytes]) -> dict[str, str]:
    texts: dict[str, str] = {}
    for name in _word_part_names(parts) + sorted(n for n in parts if CHART_PART_RE.match(n)):
        root = etree.fromstring(parts[name])
        chunks = [t.text or "" for t in root.iter(f"{W}t", f"{W}delText", f"{A}t")]
        texts[name] = "".join(chunks)
    return texts


def _scan_fonts(root) -> list[tuple[etree._Element, str, bool]]:
    """Return (rFonts, context, has_theme_attrs) for every w:rFonts in root."""
    out = []
    for rf in root.iter(f"{W}rFonts"):
        theme_attrs = [a for a in THEME_ATTRS if f"{W}{a}" in rf.attrib]
        ctx = "normal"
        p = rf.getparent()
        while p is not None:
            if p.tag in (f"{M}oMath", f"{M}oMathPara"):
                ctx = "math"
                break
            if p.tag == f"{W}lvl" and root.tag == f"{W}numbering":
                ctx = "numbering"
                break
            p = p.getparent()
        if ctx == "normal" and root.tag not in (f"{W}numbering", f"{W}styles"):
            slots = {rf.get(f"{W}{k}", "") for k in FONT_SLOTS}
            if any(s.strip().lower() in SYMBOL_FONTS for s in slots):
                ctx = "symbol"
        if root.tag == f"{W}numbering":
            slots = {rf.get(f"{W}{k}", "") for k in FONT_SLOTS}
            if any(s.strip().lower() in SYMBOL_FONTS for s in slots):
                ctx = "symbol"
        out.append((rf, ctx, bool(theme_attrs)))
    return out


def _font_audit(parts: dict[str, bytes]) -> dict:
    """Audit effective font declarations. For goldens, non_exception lists are empty."""
    non_tnr: Counter[str] = Counter()
    exception_fonts: Counter[str] = Counter()
    theme_attrs: list[str] = []
    invalid: list[str] = []
    per_context: Counter[str] = Counter()
    part_names = _word_part_names(parts) + [
        "word/styles.xml",
        "word/stylesWithEffects.xml",
        "word/numbering.xml",
    ]
    for name in sorted(set(part_names)):
        if name not in parts:
            continue
        root = etree.fromstring(parts[name])
        for rf, ctx, has_theme in _scan_fonts(root):
            if has_theme:
                theme_attrs.append(f"{name}:{','.join(a for a in THEME_ATTRS if f'{W}{a}' in rf.attrib)}")
            present = {k: (rf.get(f"{W}{k}") or "").strip() for k in FONT_SLOTS}
            values = {v for v in present.values() if v}
            per_context[ctx] += 1
            if ctx == "math":
                allowed = {CAMBRIA_MATH}
            elif ctx == "symbol":
                allowed = None  # any declared symbol font
            else:
                allowed = {TNR}
            for slot, val in present.items():
                if not val:
                    if ctx in ("symbol", "math"):
                        continue
                    invalid.append(f"{name}: missing slot {slot}")
                    continue
                if ctx == "symbol":
                    if val.lower() not in SYMBOL_FONTS:
                        invalid.append(f"{name}: non-symbol font '{val}' in symbol context")
                    elif name != "word/numbering.xml":
                        exception_fonts[val] += 1
                elif ctx == "math":
                    if val not in allowed:
                        invalid.append(f"{name}: math slot {slot} uses '{val}'")
                    else:
                        exception_fonts[val] += 1
                elif val not in allowed:
                    non_tnr[val] += 1
                    invalid.append(f"{name}: {ctx} slot {slot} uses '{val}'")
    # Theme fonts
    theme = {"major": {}, "minor": {}}
    if "word/theme/theme1.xml" in parts:
        troot = etree.fromstring(parts["word/theme/theme1.xml"])
        ns = {"a": A_NS}
        for tag, key in (("majorFont", "major"), ("minorFont", "minor")):
            node = troot.find(f".//a:fontScheme/a:{tag}", ns)
            if node is None:
                continue
            for script in ("latin", "ea", "cs"):
                child = node.find(f"a:{script}", ns)
                face = child.get("typeface") if child is not None else None
                theme[key][script] = face
                if face != TNR:
                    non_tnr[f"theme:{key}:{script}={face}"] += 1
                    invalid.append(f"theme {key}/{script} is '{face}'")
    # DrawingML font typefaces (document drawings + charts)
    for name in sorted(n for n in parts if WORD_PART_RE.match(n) or CHART_PART_RE.match(n)):
        root = etree.fromstring(parts[name])
        for local in ("latin", "ea", "cs", "sym"):
            for el in root.iter(f"{A}{local}"):
                fact = el.get("typeface", "")
                if fact != TNR:
                    non_tnr[f"a:{local}={fact}"] += 1
                    invalid.append(f"{name}: a:{local} is '{fact}'")
    return {
        "non_tnr": dict(non_tnr),
        "exception_fonts": dict(exception_fonts),
        "theme_attrs": theme_attrs,
        "invalid": invalid,
        "contexts": dict(per_context),
        "theme": theme,
    }


def _protected_hashes(parts: dict[str, bytes]) -> dict[str, str]:
    out = {}
    for name, data in parts.items():
        if name.startswith(PROTECTED_PREFIXES) or name.startswith("word/charts/chart") and name.endswith(".xlsx") or name.endswith("thumbnail.jpeg"):
            out[name] = hashlib.sha256(data).hexdigest()
    return out


def _special_checks(fid: str, parts: dict[str, bytes], is_expected: bool) -> list[str]:
    errors: list[str] = []
    doc = etree.fromstring(parts["word/document.xml"])
    if fid == "09_story_parts":
        for required in ("word/footnotes.xml", "word/endnotes.xml", "word/comments.xml"):
            if required not in parts:
                errors.append(f"missing part {required}")
        for tag in ("footnoteReference", "endnoteReference", "commentReference", "hyperlink"):
            if not list(doc.iter(f"{W}{tag}")):
                errors.append(f"missing w:{tag}")
        headers = [n for n in parts if re.match(r"^word/header\d*\.xml$", n)]
        footers = [n for n in parts if re.match(r"^word/footer\d*\.xml$", n)]
        if len(headers) < 2 or len(footers) < 2:
            errors.append("expected default + first-page header/footer parts")
        if not any(n.startswith("word/media/") for n in parts):
            errors.append("embedded image missing")
    elif fid == "10_equations_symbols":
        if not list(doc.iter(f"{M}oMath")):
            errors.append("missing m:oMath")
        if not list(doc.iter(f"{W}sym")):
            errors.append("missing w:sym")
        numbering = parts.get("word/numbering.xml", b"").decode("utf-8", "replace")
        if "Wingdings" not in numbering or 'w:ascii="Symbol"' not in numbering:
            errors.append("missing Symbol/Wingdings bullet fonts in numbering.xml")
        if is_expected and "Cambria Math" not in parts["word/document.xml"].decode("utf-8", "replace"):
            errors.append("equation lost Cambria Math")
    elif fid == "11_tables_tracked_fields":
        for tag in ("tbl", "ins", "del", "delText", "fldSimple", "instrText", "sdt", "bookmarkStart"):
            if not list(doc.iter(f"{W}{tag}")):
                errors.append(f"missing w:{tag}")
        instr = " ".join(t.text or "" for t in doc.iter(f"{W}instrText"))
        if "PAGE" not in instr:
            errors.append("complex PAGE field missing")
        fld_instr = " ".join(f.get(f"{W}instr", "") for f in doc.iter(f"{W}fldSimple"))
        if "REF TenSanPham" not in fld_instr or "DATE" not in fld_instr:
            errors.append("REF/DATE simple fields missing")
        if not any(n.startswith("word/media/") for n in parts):
            errors.append("embedded image missing")
    elif fid == "13_already_clean":
        if is_expected:
            # The no-op fixture should not rely on exceptions.
            text = "".join(t.text or "" for t in doc.iter(f"{W}t"))
            if "Tài liệu đã đúng chuẩn" not in text:
                errors.append("clean fixture text missing")
    return errors


def validate_fixture(item: dict) -> dict:
    fid = item["id"]
    src_path = FIXTURES_DIR / item["file"]
    exp_path = FIXTURES_DIR / item["expected"]
    errors: list[str] = []
    result: dict = {"id": fid, "ok": False}
    try:
        src_parts = _read_parts(src_path)
        exp_parts = _read_parts(exp_path)
    except Exception as exc:  # noqa: BLE001
        return {"id": fid, "ok": False, "errors": [f"cannot read docx: {exc}"]}

    errors += [f"source: {e}" for e in _check_xml_and_rels(src_parts)]
    errors += [f"expected: {e}" for e in _check_xml_and_rels(exp_parts)]

    src_texts = _extracted_texts(src_parts)
    exp_texts = _extracted_texts(exp_parts)
    exp_all = "\n".join(exp_texts.values())
    src_all = "\n".join(src_texts.values())

    missing = [s for s in item.get("expect_contains", []) if s not in exp_all]
    if missing:
        errors.append(f"expected text missing: {missing}")
    leftover = [s for s in item.get("expect_not_contains", []) if s in exp_all]
    if leftover:
        errors.append(f"broken surface text still present in expected: {leftover}")
    if item.get("expect_nfc"):
        for part, text in exp_texts.items():
            if unicodedata.normalize("NFC", text) != text:
                errors.append(f"expected text is not NFC in {part}")
        # Non-NFC must actually be present in the source (otherwise fixture is vacuous).
        if not any(unicodedata.normalize("NFC", t) != t for t in src_texts.values()):
            errors.append("fixture marked expect_nfc but source has no decomposed text")

    src_fonts = _font_audit(src_parts)
    exp_fonts = _font_audit(exp_parts)
    if exp_fonts["invalid"]:
        errors.append(f"expected font audit failed: {exp_fonts['invalid'][:8]}")
    if exp_fonts["theme_attrs"]:
        errors.append(f"expected still has theme font attributes: {exp_fonts['theme_attrs'][:5]}")
    if exp_fonts["non_tnr"]:
        errors.append(f"unexpected non-TNR fonts in expected: {exp_fonts['non_tnr']}")
    if not item.get("exceptions"):
        if exp_fonts["exception_fonts"]:
            errors.append(f"unexpected exception fonts in expected: {exp_fonts['exception_fonts']}")
    else:
        expected_exc = " ".join(item["exceptions"]).lower()
        for font in exp_fonts["exception_fonts"]:
            if font.lower() not in expected_exc:
                errors.append(f"exception font not declared in manifest: {font}")
        if not exp_fonts["exception_fonts"]:
            errors.append("fixture declares exceptions but expected has no exception fonts")
    if fid == "13_already_clean":
        if src_fonts["non_tnr"] or src_fonts["exception_fonts"]:
            errors.append("clean no-op source is not fully normalized")
    elif not src_fonts["non_tnr"]:
        errors.append("source has no non-TNR font declarations; fixture is not exercising font normalization")

    # Protected binary parts must be byte-identical; added footnotes etc. are allowed.
    for name, digest in _protected_hashes(src_parts).items():
        if name not in exp_parts:
            errors.append(f"protected part missing in expected: {name}")
        elif hashlib.sha256(exp_parts[name]).hexdigest() != digest:
            errors.append(f"protected part changed in expected: {name}")
    for name in exp_parts:
        if name.startswith(PROTECTED_PREFIXES) and name not in src_parts:
            errors.append(f"unexpected protected part added in expected: {name}")

    errors += [f"source special: {e}" for e in _special_checks(fid, src_parts, False)]
    errors += [f"expected special: {e}" for e in _special_checks(fid, exp_parts, True)]

    result.update(
        {
            "ok": not errors,
            "errors": errors,
            "source_non_tnr_fonts": src_fonts["non_tnr"],
            "expected_exception_fonts": exp_fonts["exception_fonts"],
            "expected_text_checks": len(item.get("expect_contains", [])),
            "expected_font_contexts": exp_fonts["contexts"],
            "source_text_length": sum(len(t) for t in src_texts.values()),
            "expected_text_length": sum(len(t) for t in exp_texts.values()),
            "protected_parts": len(_protected_hashes(src_parts)),
        }
    )
    return result


def main() -> int:
    manifest = json.loads((FIXTURES_DIR / "manifest.json").read_text(encoding="utf-8"))
    results = []
    failed = 0
    for item in manifest["fixtures"]:
        res = validate_fixture(item)
        results.append(res)
        if res["ok"]:
            exc = ", ".join(f"{k} ({v})" for k, v in res.get("expected_exception_fonts", {}).items()) or "-"
            print(
                f"PASS {res['id']:<28} src_nonTNR={sum(res['source_non_tnr_fonts'].values()):>2} "
                f"exc={exc}"
            )
        else:
            failed += 1
            print(f"FAIL {res['id']}")
            for err in res.get("errors", []):
                print(f"     - {err}")
    report = {
        "schema": 1,
        "generated_at": datetime.now(timezone.utc).replace(microsecond=0).isoformat(),
        "validator": "tools/fixtures/validate_fixtures.py",
        "total": len(results),
        "passed": len(results) - failed,
        "failed": failed,
        "results": results,
    }
    (FIXTURES_DIR / "validation-report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"\n{len(results) - failed}/{len(results)} fixtures passed. Report: fixtures/validation-report.json")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
