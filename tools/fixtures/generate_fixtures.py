"""Generate the synthetic Word fixture corpus (source + golden expected files).

Run from the repository root:
    python tools/fixtures/generate_fixtures.py

Every fixture has a documented purpose in docs/FIXTURES.md. Source files contain
the intentionally broken fonts/encodings; expected files contain Unicode NFC
text and Times New Roman normalization, preserving documented exceptions
(equations and symbol fonts).
"""

from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
FIXTURES_DIR = ROOT / "fixtures"
SOURCE_DIR = FIXTURES_DIR / "source"
EXPECTED_DIR = FIXTURES_DIR / "expected"

sys.path.insert(0, str(Path(__file__).resolve().parent))

from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Pt  # noqa: E402

from docx_kit import (  # noqa: E402
    TNR,
    add_complex_field,
    add_hyperlink,
    add_image,
    add_para,
    add_run,
    add_simple_field,
    add_theme_run,
    append_inline,
    append_raw,
    apply_num_id,
    apply_run_style,
    ensure_aux_styles,
    ensure_wingdings_numbering,
    inject_notes,
    note_ref_run,
    p_with_ppr,
    parse_fragment,
    raw_quadratic_equation,
    raw_sdt_block,
    raw_symbol_run,
    raw_textbox_paragraph,
    raw_tracked_changes_paragraph,
    rpr_xml,
    run_xml,
    set_default_font,
    set_paragraph_mark_font,
    set_style_font,
    set_theme_fonts,
    x,
)
from vietnamese_codecs import (  # noqa: E402
    decode_legacy,
    decode_vntimeh,
    encode_legacy,
    encode_vntimeh,
    mojibake_utf8_cp1252,
    nfc,
    nfd,
    scramble_combining_order,
)

FIXTURES: list[dict] = []


def fixture(fid: str, title: str, **meta):
    def deco(fn):
        FIXTURES.append({"id": fid, "title": title, **meta, "build": fn})
        return fn

    return deco


class FixtureBuilder:
    def __init__(self, expected: bool):
        from docx import Document

        self.expected = expected
        self.doc = Document()
        ensure_aux_styles(self.doc)

    def font(self, source_font: str) -> str:
        return TNR if self.expected else source_font

    def text(self, raw_vi: str, codec: str | None = None) -> str:
        if self.expected or codec is None:
            return nfc(raw_vi)
        if codec == "tcvn3":
            return encode_legacy(raw_vi, "tcvn3")
        if codec == "vntimeh":
            return encode_vntimeh(raw_vi.lower())
        if codec == "vni":
            return encode_legacy(raw_vi, "vni")
        if codec == "viscii":
            return encode_legacy(raw_vi, "viscii")
        if codec == "viqr":
            return encode_legacy(raw_vi, "viqr")
        if codec == "mojibake":
            return mojibake_utf8_cp1252(raw_vi)
        raise ValueError(f"unknown fixture codec: {codec}")

    def run(self, p, raw_vi: str, font: str = "Calibri", codec: str | None = None, **style):
        return add_run(p, self.text(raw_vi, codec), self.font(font), **style)

    def para(
        self,
        raw_vi: str | None = None,
        font: str = "Calibri",
        codec: str | None = None,
        *,
        style: str | None = None,
        **stylekw,
    ):
        p = self.doc.add_paragraph(style=style) if style else self.doc.add_paragraph()
        if raw_vi is not None:
            self.run(p, raw_vi, font, codec, **stylekw)
        return p

    def pair(self, p, raw_vi: str, source_surface: str, font: str = "Calibri", **style):
        text = nfc(raw_vi) if self.expected else source_surface
        return add_run(p, text, self.font(font), **style)

    def save(self, path: Path, post=None, *, normalize: bool = True):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.doc.save(str(path))
        if post is not None:
            post(path)
        if self.expected and normalize:
            from docx_kit import normalize_docx_for_expected

            normalize_docx_for_expected(path)

    def theme_post(self, path: Path, major: str, minor: str):
        set_theme_fonts(path, self.font(major), self.font(minor))


# --------------------------------------------------------------------------- #
# 01 - TCVN3 / VNI fonts (.VnTime, .VnArial, .VnTimeH)
# --------------------------------------------------------------------------- #


@fixture(
    "01_tcvn3_vntime",
    "TCVN3/ABC: .VnTime, .VnArial và heading .VnTimeH",
    issues=["legacy-encoding:tcvn3", "heading-font-case:vntimeh", "legacy-fonts", "docDefaults-legacy"],
    codecs=["tcvn3", "vntimeh"],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
        "Độc lập – Tự do – Hạnh phúc",
        "Trường Đại học Bách khoa Hà Nội",
        "BÁO CÁO TỔNG KẾT CÔNG TÁC CHUYỂN ĐỔI SỐ NĂM 2026",
        "Tài liệu lưu hành nội bộ.",
    ],
    expect_not_contains=["CéNG", "§éc lËp", "ViÖt", "tr-êng"],
    notes="Heading dùng .VnTimeH: phải khôi phục chữ hoa sau khi giải mã TCVN3. "
    "Một phần run là ASCII thuần (email) trong font legacy, không được làm hỏng.",
)
def build_01(b: FixtureBuilder, path: Path):
    doc = b.doc
    set_default_font(doc, ".VnTime")
    set_style_font(doc.styles["Normal"], ".VnTime")
    set_style_font(doc.styles["Title"], ".VnTime")
    set_style_font(doc.styles["Heading 1"], ".VnTimeH")

    p = doc.add_paragraph(style="Title")
    b.run(p, "Báo cáo tổng kết công tác chuyển đổi số năm 2026", ".VnTime", "tcvn3")

    p = doc.add_paragraph(style="Heading 1")
    b.run(p, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", ".VnTimeH", "vntimeh")

    b.para("Độc lập – Tự do – Hạnh phúc", ".VnTime", "tcvn3", bold=True)
    b.para("Báo cáo tổng kết công tác chuyển đổi số năm 2026", ".VnArial", "tcvn3")

    p = b.para()
    b.run(p, "Đơn vị thực hiện: ", "Times New Roman")
    b.run(p, "Trường Đại học Bách khoa Hà Nội", ".VnTime", "tcvn3", bold=True)
    b.run(p, " — Email: lienhe@example.vn", ".VnTime")

    p = doc.add_paragraph(style="Heading 1")
    b.run(p, "BÁO CÁO TỔNG KẾT CÔNG TÁC CHUYỂN ĐỔI SỐ NĂM 2026", ".VnTimeH", "vntimeh")

    b.para("Tài liệu lưu hành nội bộ.", "Times New Roman")
    b.save(path)


# --------------------------------------------------------------------------- #
# 02 - VNI-Times
# --------------------------------------------------------------------------- #


@fixture(
    "02_vni_times",
    "VNI-Times: văn bản VNI trộn run Unicode và ASCII",
    issues=["legacy-encoding:vni", "legacy-fonts", "mixed-runs", "docDefaults-legacy"],
    codecs=["vni"],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
        "Tiếng Việt – Cộng hòa xã hội chủ nghĩa Việt Nam",
        "Độc lập – Tự do – Hạnh phúc",
        "Thư viện số, thiết bị và đội ngũ cán bộ",
        "Chuyển đổi số toàn diện — Số liệu cập nhật tháng 12/2026.",
        "Q4/2026",
    ],
    expect_not_contains=["Tieáng", "Coäng", "Ñoäc", "Thö vieän", "Chuyeån"],
    notes="Kiểm tra VNI surface: ñ=đ, ö=ư, ø=à, õ=ã. Run ASCII 'Q4/2026' trong VNI-Times phải giữ nguyên.",
)
def build_02(b: FixtureBuilder, path: Path):
    doc = b.doc
    set_default_font(doc, "VNI-Times")
    set_style_font(doc.styles["Normal"], "VNI-Times")
    set_style_font(doc.styles["Title"], "VNI-Times")

    p = doc.add_paragraph(style="Title")
    b.run(p, "Báo cáo tổng kết công tác chuyển đổi số năm 2026", "VNI-Times", "vni")
    b.para("Tiếng Việt – Cộng hòa xã hội chủ nghĩa Việt Nam", "VNI-Times", "vni", bold=True)
    b.para("Độc lập – Tự do – Hạnh phúc", "VNI-Times", "vni")
    b.para("Thư viện số, thiết bị và đội ngũ cán bộ", "VNI-Times", "vni")

    p = b.para()
    b.run(p, "Chuyển đổi số toàn diện", "VNI-Times", "vni", italic=True)
    b.run(p, " — Số liệu cập nhật tháng 12/2026.", "Times New Roman")
    b.run(p, " (Q4/2026)", "VNI-Times")
    b.save(path)


# --------------------------------------------------------------------------- #
# 03 - VIQR (plain ASCII)
# --------------------------------------------------------------------------- #


@fixture(
    "03_viqr_plain",
    "VIQR: chữ ASCII có dấu mã hóa, không có font legacy",
    issues=["legacy-encoding:viqr", "ascii-markers", "mixed-runs", "no-legacy-font-hint"],
    codecs=["viqr"],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Tiếng Việt",
        "Cộng hòa xã hội chủ nghĩa Việt Nam",
        "Chào mừng bạn đến với tài liệu WordKey.",
        "Số điện thoại: 024 3826 1234",
        "Đoạn văn này đã đúng Unicode và không cần chuyển mã.",
    ],
    expect_not_contains=["Tie^'ng", "Co^.ng", "Cha`o", "So^' ddie^.n"],
    notes="VIQR không có font legacy để làm gợi ý. Cần nhận diện theo cụm dấu ^ ( + ` ' . ~ ? và ngữ cảnh, "
    "tránh đổi nhầm dấu câu/email/số điện thoại.",
)
def build_03(b: FixtureBuilder, path: Path):
    doc = b.doc
    p = doc.add_paragraph(style="Title")
    b.run(p, "Tiếng Việt", "Arial", "viqr")
    b.para("Cộng hòa xã hội chủ nghĩa Việt Nam", "Times New Roman", "viqr")
    b.para("Chào mừng bạn đến với tài liệu WordKey.", "Times New Roman", "viqr", bold=True)
    b.para("Số điện thoại: 024 3826 1234", "Courier New", "viqr")
    b.para("Đoạn văn này đã đúng Unicode và không cần chuyển mã.", "Times New Roman")
    b.save(path)


# --------------------------------------------------------------------------- #
# 04 - VISCII
# --------------------------------------------------------------------------- #


@fixture(
    "04_viscii_legacy",
    "VISCII: font legacy 'VISCII 1.1' / 'VISCII Times'",
    issues=["legacy-encoding:viscii", "legacy-fonts", "mixed-runs"],
    codecs=["viscii"],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam",
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
        "Kiểm tra, rà soát và chuẩn hóa toàn bộ văn bản.",
        "Tài liệu lưu hành nội bộ.",
    ],
    expect_not_contains=["Tiªng", "Cµng", "chuyÓn"],
    notes="VISCII có ký tự rơi vào vùng điều khiển C1 với một số từ (ví dụ 'Ủ' = 0x9C); "
    "fixture chỉ dùng câu có byte >= 0xA0 để XML hợp lệ. Engine vẫn phải hỗ trợ đủ bảng VISCII.",
)
def build_04(b: FixtureBuilder, path: Path):
    doc = b.doc
    p = doc.add_paragraph(style="Title")
    b.run(p, "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam", "VISCII 1.1", "viscii")
    b.para("Báo cáo tổng kết công tác chuyển đổi số năm 2026", "VISCII Times", "viscii")
    b.para("Kiểm tra, rà soát và chuẩn hóa toàn bộ văn bản.", "VISCII Times", "viscii", italic=True)
    b.para("Tài liệu lưu hành nội bộ.", "Times New Roman")
    b.save(path)


# --------------------------------------------------------------------------- #
# 05 - Unicode NFD + scrambled combining marks
# --------------------------------------------------------------------------- #


@fixture(
    "05_unicode_nfd",
    "Unicode tổ hợp (NFD) và thứ tự dấu sai, nhiều font",
    issues=["unicode-nfd", "combining-order", "mixed-fonts"],
    codecs=["nfd"],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam",
        "Độc lập – Tự do – Hạnh phúc",
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
        "Tài liệu hướng dẫn sử dụng phần mềm WordKey",
        "Chương trình giáo dục phổ thông mới",
    ],
    expect_nfc=True,
    expect_not_contains=[],
    notes="Nguồn cố ý ở NFD; riêng 'Độc lập – Tự do – Hạnh phúc' và 'Chương trình…' bị đảo thứ tự dấu tổ hợp. "
    "Kết quả phải là NFC, không được còn chuỗi phân rã.",
)
def build_05(b: FixtureBuilder, path: Path):
    doc = b.doc
    p = doc.add_paragraph(style="Title")
    s = "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam"
    b.pair(p, s, nfd(s), "Calibri")

    s = "Độc lập – Tự do – Hạnh phúc"
    p = b.para()
    b.pair(p, s, scramble_combining_order(s), "Arial", bold=True)

    s = "Báo cáo tổng kết công tác chuyển đổi số năm 2026"
    p = b.para()
    b.pair(p, s, nfd(s), "Cambria")

    s = "Tài liệu hướng dẫn sử dụng phần mềm WordKey"
    p = b.para()
    b.pair(p, s, nfd(s), "Times New Roman")

    s1 = "Chương trình giáo dục phổ thông mới"
    s2 = " — Tiếng Việt"
    p = b.para()
    b.pair(p, s1, scramble_combining_order(s1), "Calibri")
    b.pair(p, s2, nfd(s2), "Tahoma")
    b.save(path)


# --------------------------------------------------------------------------- #
# 06 - Mojibake UTF-8 read as CP1252
# --------------------------------------------------------------------------- #


@fixture(
    "06_mojibake_utf8_cp1252",
    "Mojibake UTF-8 bị đọc nhầm thành Windows-1252",
    issues=["mojibake:utf8-cp1252", "mixed-fonts", "no-legacy-font-hint"],
    codecs=["mojibake"],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Báo cáo chuyển đổi số",
        "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam",
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
        "Hà Nội, ngày 26 tháng 12 năm 2026",
        "Kiểm tra, rà soát và chuẩn hóa toàn bộ văn bản.",
        "Chương trình giáo dục phổ thông mới",
    ],
    expect_not_contains=["Tiáº¿ng", "BÃ¡o", "HÃ  Ná»™i", "â€”"],
    notes="Mojibake tạo bởi UTF-8.encode → CP1252.decode; câu được chọn để mọi byte UTF-8 đều ánh xạ được trong CP1252. "
    "Không có font legacy; phải nhận diện bằng mẫu ký tự mojibake và thử giải mã ngược.",
)
def build_06(b: FixtureBuilder, path: Path):
    doc = b.doc
    p = doc.add_paragraph(style="Title")
    b.run(p, "Báo cáo chuyển đổi số", "Calibri", "mojibake")
    rows = [
        ("Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam", "Calibri"),
        ("Báo cáo tổng kết công tác chuyển đổi số năm 2026", "Arial"),
        ("Hà Nội, ngày 26 tháng 12 năm 2026", "Times New Roman"),
        ("Kiểm tra, rà soát và chuẩn hóa toàn bộ văn bản.", "Calibri"),
        ("Chương trình giáo dục phổ thông mới", "Cambria"),
    ]
    for s, font in rows:
        b.para(s, font, "mojibake")
    b.save(path)


# --------------------------------------------------------------------------- #
# 07 - Mixed codecs in one document / same paragraph
# --------------------------------------------------------------------------- #


@fixture(
    "07_mixed_codecs",
    "Trộn TCVN3, VNI, VIQR, VISCII, mojibake, NFD trong một tài liệu",
    issues=[
        "multi-codec",
        "per-run-detection",
        "mixed-fonts",
        "same-paragraph-multi-codec",
        "mojibake",
        "unicode-nfd",
    ],
    codecs=["tcvn3", "vni", "viqr", "viscii", "mojibake", "nfd"],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Báo cáo tổng hợp nhiều bảng mã",
        "Cộng hòa xã hội chủ nghĩa Việt Nam — Tiếng Việt – Chào mừng bạn đến với tài liệu WordKey.",
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026 | Hà Nội, ngày 26 tháng 12 năm 2026 | Tài liệu lưu hành nội bộ.",
        "Số điện thoại: 024 3826 1234",
        "Chương trình giáo dục phổ thông mới",
        "Tiếng Việt",
    ],
    expect_nfc=True,
    expect_not_contains=["Céng", "Tieáng", "Tie^'ng", "Tiªng", "HÃ  Ná»™i", "Coäng"],
    notes="Mỗi run được mã hóa bằng một codec khác nhau; có đoạn trộn 5 codec trong cùng paragraph. "
    "Đây là fixture tích hợp quan trọng nhất cho bộ nhận diện theo run.",
)
def build_07(b: FixtureBuilder, path: Path):
    doc = b.doc
    p = doc.add_paragraph(style="Title")
    b.run(p, "Báo cáo tổng hợp nhiều bảng mã", "Times New Roman")

    # Paragraph 1: per-run codecs, never mixing codecs inside one run.
    p = b.para()
    b.run(p, "Cộng hòa xã hội chủ nghĩa Việt Nam", ".VnTime", "tcvn3")
    b.run(p, " — ", "Times New Roman")
    b.run(p, "Tiếng Việt", "VNI-Times", "vni", bold=True)
    b.run(p, " – ", "Times New Roman")
    b.run(p, "Chào mừng bạn đến với tài liệu WordKey.", "Arial", "viqr")

    # Paragraph 2: VISCII + mojibake + clean Unicode.
    p = b.para()
    b.run(p, "Báo cáo tổng kết công tác chuyển đổi số năm 2026", "VISCII 1.1", "viscii")
    b.run(p, " | ", "Calibri")
    b.run(p, "Hà Nội, ngày 26 tháng 12 năm 2026", "Calibri", "mojibake")
    b.run(p, " | ", "Calibri")
    b.run(p, "Tài liệu lưu hành nội bộ.", "Times New Roman")

    # Paragraph 3: mixed VIQR, NFD and clean text.
    s_sdt = "Số điện thoại: 024 3826 1234"
    p = b.para()
    b.run(p, s_sdt, "Courier New", "viqr")
    b.run(p, " — ", "Calibri")
    s_nfd = "Chương trình giáo dục phổ thông mới"
    b.pair(p, s_nfd, scramble_combining_order(s_nfd), "Cambria")
    b.run(p, " — ", "Calibri")
    b.run(p, "Tiếng Việt", "Tahoma")
    b.save(path)


# --------------------------------------------------------------------------- #
# 08 - Theme fonts + styles only
# --------------------------------------------------------------------------- #


@fixture(
    "08_theme_styles",
    "Font chỉ đến từ theme/styles, không có rFonts trực tiếp trên phần lớn run",
    issues=["theme-fonts", "style-fonts", "table-style-theme", "direct-theme-refs"],
    codecs=[],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Báo cáo chuyển đổi số 2026",
        "I. TỔNG QUAN",
        "1. Mục tiêu chương trình",
        "Nội dung đoạn văn thường sử dụng font theme minor.",
        "Đoạn dùng font theme trực tiếp từ majorFont.",
        "Đoạn dùng font theme trực tiếp từ minorFont.",
        "Đoạn dùng font cụ thể Courier New.",
        "Chỉ tiêu",
        "Kế hoạch",
        "Thực hiện",
        "Tỷ lệ hoàn thành",
        "Chuyển đổi số",
        "95%",
    ],
    expect_not_contains=[],
    notes="Nguồn đặt theme majorFont=Georgia, minorFont=Verdana; phần lớn run không có rFonts trực tiếp. "
    "Kết quả phải chuẩn hóa docDefaults, style hierarchy, table style và theme major/minor về Times New Roman.",
)
def build_08(b: FixtureBuilder, path: Path):
    doc = b.doc
    # docDefaults + built-in styles stay theme-based on purpose. Runs below are
    # added without rFonts so the effective font comes from styles/theme only.

    p = doc.add_paragraph(style="Title")
    p.add_run("Báo cáo chuyển đổi số 2026")

    p = doc.add_paragraph(style="Heading 1")
    p.add_run("I. TỔNG QUAN")

    p = doc.add_paragraph(style="Heading 2")
    p.add_run("1. Mục tiêu chương trình")

    p = doc.add_paragraph()
    p.add_run("Nội dung đoạn văn thường sử dụng font theme minor.")

    p = doc.add_paragraph()
    add_theme_run(p, "Đoạn dùng font theme trực tiếp từ majorFont.", "major", bold=True)

    p = doc.add_paragraph()
    add_theme_run(p, "Đoạn dùng font theme trực tiếp từ minorFont.", "minor", )

    p = doc.add_paragraph()
    b.run(p, "Đoạn dùng font cụ thể Courier New.", "Courier New")

    p = doc.add_paragraph(style="Intense Quote")
    p.add_run("Đoạn trích dẫn dùng style Intense Quote của theme.")

    table = doc.add_table(rows=3, cols=3)
    table.style = "Light Grid Accent 1"
    data = [
        ["Chỉ tiêu", "Kế hoạch", "Thực hiện"],
        ["Chuyển đổi số", "100%", "95%"],
        ["Tỷ lệ hoàn thành", "≥ 90%", "Đạt"],
    ]
    for r, row in enumerate(data):
        for c, val in enumerate(row):
            table.cell(r, c).text = val
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    # No explicit font on table cells: table style + Normal decide.
                    rpr = run._r.find(qn("w:rPr"))
                    if rpr is not None:
                        run._r.remove(rpr)

    b.save(path, post=lambda pth: b.theme_post(pth, "Georgia", "Verdana"))


# --------------------------------------------------------------------------- #
# 09 - Header/footer, footnotes, endnotes, comments, textbox, hyperlink, image
# --------------------------------------------------------------------------- #


@fixture(
    "09_story_parts",
    "Font rải khắp header/footer, footnote, endnote, comment, textbox, hyperlink, paragraph mark",
    issues=[
        "header-footer-fonts",
        "first-page-header",
        "footnote-fonts",
        "endnote-fonts",
        "comment-fonts",
        "textbox-fonts",
        "hyperlink-fonts",
        "paragraph-mark-font",
        "embedded-image",
    ],
    codecs=[],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "PHÒNG HÀNH CHÍNH — TÀI LIỆU NỘI BỘ",
        "Trang ",
        "WordKey — Mẫu kiểm thử",
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
        "Tài liệu hướng dẫn sử dụng phần mềm WordKey.",
        "Ghi chú: Số liệu được cập nhật đến hết ngày 31/12/2026.",
        "Hà Nội, ngày 26 tháng 12 năm 2026",
        "Tài liệu tham khảo: Báo cáo chuyển đổi số 2026.",
        "Kiểm tra lại tên đơn vị trước khi phát hành.",
        "Cổng thông tin điện tử",
        "Bản quyền thuộc về đơn vị phát hành.",
        "Đoạn có định dạng dấu đoạn văn (paragraph mark) riêng.",
    ],
    expect_not_contains=[],
    notes="Kiểm tra các story part ít gặp: header/footer (kể cả first-page), footnote, endnote, comment, "
    "VML textbox, hyperlink, paragraph mark rPr và ảnh nhúng (media phải giữ nguyên byte-for-byte).",
)
def build_09(b: FixtureBuilder, path: Path):
    doc = b.doc
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True

    # Default header/footer.
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    b.run(hp, "PHÒNG HÀNH CHÍNH — TÀI LIỆU NỘI BỘ", "Arial", bold=True, size=9)
    b.run(hp, " | Lưu hành nội bộ", "Times New Roman", size=9)

    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    b.run(fp, "Trang ", "Calibri", size=9)
    add_complex_field(fp, "PAGE", "1", b.font("Calibri"))
    b.run(fp, " / ", "Calibri", size=9)
    add_complex_field(fp, "NUMPAGES", "1", b.font("Calibri"))

    # First-page header/footer.
    fh = sec.first_page_header.paragraphs[0]
    b.run(fh, "WordKey — Mẫu kiểm thử", "Tahoma", bold=True, color="185ABD")
    ff = sec.first_page_footer.paragraphs[0]
    b.run(ff, "Bản thử nghiệm — không dùng cho văn bản chính thức", "Arial", size=8, italic=True)

    # Body.
    p = doc.add_paragraph(style="Title")
    b.run(p, "Báo cáo tổng kết công tác chuyển đổi số năm 2026", "Tahoma", bold=True)

    p = b.para()
    b.run(p, "Tài liệu hướng dẫn sử dụng phần mềm WordKey.", "Calibri", size=12)
    append_inline(p, note_ref_run("footnote", 1))

    p = b.para()
    b.run(p, "Hà Nội, ngày 26 tháng 12 năm 2026", "Arial", italic=True)
    append_inline(p, note_ref_run("endnote", 1))

    p = b.para()
    b.run(p, "Nội dung cần rà soát: ", "Times New Roman")
    comment_run = b.run(p, "Tên cơ quan ban hành", "Cambria", bold=True)
    b.run(p, " trước khi phát hành chính thức.", "Times New Roman")
    comment = doc.add_comment(
        runs=[comment_run],
        text="Kiểm tra lại tên đơn vị trước khi phát hành.",
        author="WordKey QA",
        initials="QA",
    )
    for run in comment.paragraphs[0].runs:
        if run.text:
            apply_run_style(run, b.font("Calibri"), size=9)

    p = b.para()
    b.run(p, "Xem thêm tại ", "Calibri")
    add_hyperlink(p, "https://example.gov.vn", "Cổng thông tin điện tử", b.font("Arial"))
    b.run(p, ".", "Calibri")

    append_raw(
        doc,
        raw_textbox_paragraph(
            "Ghi chú phát hành: ",
            "Bản quyền thuộc về đơn vị phát hành.",
            b.font("Calibri"),
            b.font("Garamond"),
        ),
    )

    p = b.para("Đoạn có định dạng dấu đoạn văn (paragraph mark) riêng.", "Calibri")
    set_paragraph_mark_font(p, b.font("Tahoma"))

    add_image(doc, 1.6)

    b.save(
        path,
        post=lambda pth: (
            inject_notes(pth, "footnote", [(1, "Ghi chú: Số liệu được cập nhật đến hết ngày 31/12/2026.", b.font("Arial"))]),
            inject_notes(pth, "endnote", [(1, "Tài liệu tham khảo: Báo cáo chuyển đổi số 2026.", b.font("Cambria"))]),
        ),
    )


# --------------------------------------------------------------------------- #
# 10 - Equations and symbol fonts (default exceptions)
# --------------------------------------------------------------------------- #


@fixture(
    "10_equations_symbols",
    "Công thức OMML (Cambria Math) và ký hiệu (Wingdings, Symbol) — ngoại lệ mặc định",
    issues=["equation-omml", "symbol-font-runs", "numbering-bullet-fonts", "mixed-fonts"],
    codecs=[],
    exceptions=["equation:Cambria Math", "symbol-run:Wingdings", "symbol-run:Symbol", "numbering-bullet:Symbol", "numbering-bullet:Wingdings"],
    auto_fix=True,
    expect_contains=[
        "Công thức và ký hiệu đặc biệt",
        "Phương trình bậc hai có dạng:",
        "Ký hiệu hoàn thành:",
        "Biểu tượng dạng văn bản:",
        "Mục thứ nhất: kiểm tra dữ liệu.",
        "Mục thứ hai: chuẩn hóa bảng mã.",
        "Đã xác nhận hồ sơ.",
        "Đã đối chiếu số liệu.",
        "Các biểu thức toán học và ký hiệu biểu tượng nằm trong danh sách ngoại lệ mặc định.",
    ],
    expect_not_contains=[],
    notes="Mặc định GIỮ NGUYÊN Cambria Math trong m:oMath, Wingdings/Symbol trong w:sym và run ký hiệu, "
    "và font bullet Symbol/Wingdings trong numbering.xml. Chỉ chuẩn hóa văn bản thường và cấu hình chung.",
)
def build_10(b: FixtureBuilder, path: Path):
    doc = b.doc
    ensure_wingdings_numbering(doc, 99)
    p = doc.add_paragraph(style="Title")
    b.run(p, "Công thức và ký hiệu đặc biệt", "Arial", bold=True)

    p = b.para("Phương trình bậc hai có dạng:", "Calibri")
    append_raw(doc, raw_quadratic_equation())

    p = b.para()
    b.run(p, "Ký hiệu hoàn thành: ", "Arial")
    append_inline(p, raw_symbol_run("Wingdings", "F0FC"))
    b.run(p, " và ký hiệu Hy Lạp: ", "Tahoma")
    append_inline(p, raw_symbol_run("Symbol", "F061"))
    b.run(p, ".", "Tahoma")

    p = b.para()
    b.run(p, "Biểu tượng dạng văn bản: ", "Arial")
    append_inline(p, run_xml("\uf0fc", rpr_xml("Wingdings")))
    b.run(p, " (giữ nguyên font biểu tượng).", "Arial")

    p = doc.add_paragraph("Mục thứ nhất: kiểm tra dữ liệu.", style="List Bullet")
    for r in p.runs:
        apply_run_style(r, b.font("Calibri"))
    p = doc.add_paragraph("Mục thứ hai: chuẩn hóa bảng mã.", style="List Bullet")
    for r in p.runs:
        apply_run_style(r, b.font("Calibri"))

    p = b.para()
    apply_num_id(p, 99)
    b.run(p, "Đã xác nhận hồ sơ.", "Calibri")
    p = b.para()
    apply_num_id(p, 99)
    b.run(p, "Đã đối chiếu số liệu.", "Calibri")

    b.para("Các biểu thức toán học và ký hiệu biểu tượng nằm trong danh sách ngoại lệ mặc định.", "Arial")
    b.save(path)


# --------------------------------------------------------------------------- #
# 11 - Tables, tracked changes, fields, content control, numbered list, image
# --------------------------------------------------------------------------- #


@fixture(
    "11_tables_tracked_fields",
    "Bảng, tracked changes, field, content control, numbered list, ảnh nhúng",
    issues=[
        "table-style-fonts",
        "merged-cells",
        "tracked-changes",
        "field-result-fonts",
        "complex-field",
        "content-control",
        "numbered-list",
        "embedded-image",
    ],
    codecs=[],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Bảng biểu, trường dữ liệu và theo dõi chỉnh sửa",
        "Bảng tổng hợp chỉ tiêu",
        "Chỉ tiêu",
        "Kế hoạch",
        "Thực hiện",
        "Ghi chú",
        "Chuyển đổi số",
        "Tỷ lệ hoàn thành",
        "WordKey",
        "26/12/2026",
        "Đoạn văn gốc được giữ nguyên.",
        "Nội dung bổ sung cần chuẩn hóa font.",
        "Nội dung đã xóa nhưng vẫn lưu trong file.",
        "Hết đoạn.",
        "Nội dung trong content control cần được chuẩn hóa font.",
        "Mục đánh số thứ nhất.",
        "Mục đánh số thứ hai.",
    ],
    expect_not_contains=[],
    notes="Kiểm tra w:tblStylePr/table style, tracked insertion/deletion (w:ins/w:del), fldSimple + complex field "
        "(w:instrText phải giữ nguyên), sdt, List Number, paragraph mark và ảnh nhúng.",
)
def build_11(b: FixtureBuilder, path: Path):
    doc = b.doc
    p = doc.add_paragraph(style="Title")
    b.run(p, "Bảng biểu, trường dữ liệu và theo dõi chỉnh sửa", "Cambria", bold=True)

    p = doc.add_paragraph(style="Heading 2")
    p.add_run("Bảng tổng hợp chỉ tiêu")

    table = doc.add_table(rows=5, cols=4)
    table.style = "Light Grid Accent 1"
    merged = table.cell(0, 0).merge(table.cell(0, 3))
    merged.text = ""
    mr = merged.paragraphs[0].add_run("Bảng tổng hợp chỉ tiêu năm 2026")
    apply_run_style(mr, "Arial", bold=True)

    headers = ["Chỉ tiêu", "Kế hoạch", "Thực hiện", "Ghi chú"]
    for c, val in enumerate(headers):
        cell = table.cell(1, c)
        cell.text = ""
        run = cell.paragraphs[0].add_run(val)
        apply_run_style(run, ["Calibri", "Arial", "Tahoma", "Cambria"][c], bold=True, italic=(c == 3))

    rows = [
        ("Chuyển đổi số", "100%", "95%", "Đạt"),
        ("Tỷ lệ hoàn thành", "≥ 90%", "Đạt", "Vượt kế hoạch"),
        ("Hồ sơ số hóa", "12.000", "11.480", "Đang cập nhật"),
    ]
    fonts = [("Calibri", "Arial", "Times New Roman", "Tahoma"), ("Cambria", "Calibri", "Arial", "Georgia")]
    for r, row in enumerate(rows, start=2):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = ""
            run = cell.paragraphs[0].add_run(val)
            apply_run_style(run, fonts[(r + c) % 2][c])

    add_image(doc, 1.4)

    # Bookmark + REF + DATE + complex PAGE field.
    p = b.para()
    b.run(p, "Tên sản phẩm: ", "Arial")
    p._p.append(parse_fragment('<w:bookmarkStart w:id="1" w:name="TenSanPham"/>'))
    b.run(p, "WordKey", "Calibri", bold=True, color="185ABD")
    p._p.append(parse_fragment('<w:bookmarkEnd w:id="1"/>'))
    b.run(p, " — Phiên bản: ", "Arial")
    add_simple_field(p, " REF TenSanPham \\h ", "WordKey", b.font("Calibri"))
    b.run(p, " — Ngày: ", "Arial")
    add_simple_field(p, ' DATE \\@ "dd/MM/yyyy" ', "26/12/2026", b.font("Calibri"))
    b.run(p, " — Trang ", "Arial")
    add_complex_field(p, "PAGE", "1", b.font("Calibri"))

    append_raw(doc, raw_tracked_changes_paragraph(b.font("Arial"), b.font("Calibri"), b.font("Cambria")))
    append_raw(doc, raw_sdt_block("Nội dung trong content control cần được chuẩn hóa font.", b.font("Tahoma")))

    p = doc.add_paragraph("Mục đánh số thứ nhất.", style="List Number")
    for r in p.runs:
        apply_run_style(r, b.font("Arial"))
    p = doc.add_paragraph("Mục đánh số thứ hai.", style="List Number")
    for r in p.runs:
        apply_run_style(r, b.font("Calibri"))

    b.para("Hết tài liệu mẫu. Trang cuối không có nội dung thêm.", "Times New Roman", italic=True)
    b.save(path)


# --------------------------------------------------------------------------- #
# 12 - English / ASCII only in legacy fonts (false-positive guard)
# --------------------------------------------------------------------------- #


@fixture(
    "12_english_in_legacy_fonts",
    "Tiếng Anh/ASCII trong font legacy — không được giải mã sai",
    issues=["legacy-fonts", "ascii-only", "false-positive-guard"],
    codecs=[],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Invoice 2026-12-26",
        "Customer: Example Corp.",
        "Email: billing@example.com — Phone: +84 24 3826 1234",
        "Total: 1,250,000 VND",
        "Notes: A1, B2, C3, a4, a5 are plan codes, not Vietnamese marks.",
    ],
    expect_not_contains=[],
    notes="Văn bản ASCII thuần (kể cả A1/B2/a4/a5) đặt trong .VnTime, VNI-Times, VIQR font. "
    "Chỉ được đổi font về Times New Roman, tuyệt đối không 'giải mã' thành tiếng Việt.",
)
def build_12(b: FixtureBuilder, path: Path):
    doc = b.doc
    p = doc.add_paragraph(style="Title")
    b.run(p, "Invoice 2026-12-26", ".VnTime")
    b.para("Customer: Example Corp.", "VNI-Times")
    b.para("Email: billing@example.com — Phone: +84 24 3826 1234", "VNI-Times")
    b.para("Total: 1,250,000 VND", ".VnArial")
    b.para(
        "Notes: A1, B2, C3, a4, a5 are plan codes, not Vietnamese marks.",
        "Times New Roman",
    )
    b.para("Approved by: Finance Department.", "Calibri")
    b.save(path)


# --------------------------------------------------------------------------- #
# 13 - Already clean (no-op / idempotency)
# --------------------------------------------------------------------------- #


@fixture(
    "13_already_clean",
    "Đã đúng Unicode NFC + Times New Roman — kiểm tra no-op",
    issues=["clean-noop"],
    codecs=[],
    exceptions=[],
    auto_fix=True,
    expect_contains=[
        "Tài liệu đã đúng chuẩn Unicode và Times New Roman.",
        "Không có bảng mã legacy, không có font lạ.",
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
    ],
    expect_not_contains=[],
    notes="Fixture no-op: output phải giữ nguyên nội dung, font Times New Roman; cấu trúc và media không đổi.",
)
def build_13(b: FixtureBuilder, path: Path):
    doc = b.doc
    set_default_font(doc, TNR)
    for style_name in ("Normal", "Title", "Heading 1", "Heading 2", "List Bullet", "List Number"):
        set_style_font(doc.styles[style_name], TNR)
    p = doc.add_paragraph(style="Title")
    b.run(p, "Tài liệu đã đúng chuẩn Unicode và Times New Roman.", TNR)
    b.para("Không có bảng mã legacy, không có font lạ.", TNR)
    b.para("Báo cáo tổng kết công tác chuyển đổi số năm 2026", TNR, italic=True)
    from docx_kit import normalize_docx_for_expected

    # Truly clean input: theme, styles, docDefaults and numbering are already TNR.
    b.save(path, post=normalize_docx_for_expected)


# --------------------------------------------------------------------------- #
# Runner
# --------------------------------------------------------------------------- #


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main() -> None:
    SOURCE_DIR.mkdir(parents=True, exist_ok=True)
    EXPECTED_DIR.mkdir(parents=True, exist_ok=True)
    # Remove stale generated files so the manifest is the single source of truth.
    for folder in (SOURCE_DIR, EXPECTED_DIR):
        for old in folder.glob("*.docx"):
            old.unlink()

    manifest = {
        "schema": 1,
        "generated_by": "tools/fixtures/generate_fixtures.py",
        "target": {"encoding": "Unicode NFC", "font": "Times New Roman"},
        "default_exceptions": [
            "Math runs inside m:oMath/m:oMathPara keep Cambria Math",
            "Symbol runs and w:sym keep Wingdings/Symbol/Webdings",
            "Symbol/Wingdings fonts in numbering.xml bullet levels are preserved",
        ],
        "fixtures": [],
    }

    for entry in FIXTURES:
        meta = {k: v for k, v in entry.items() if k != "build"}
        fid = entry["id"]
        build_fn = entry["build"]
        src_path = SOURCE_DIR / f"{fid}.docx"
        exp_path = EXPECTED_DIR / f"{fid}.docx"
        build_fn(FixtureBuilder(expected=False), src_path)
        build_fn(FixtureBuilder(expected=True), exp_path)
        item = dict(meta)
        item.update(
            {
                "file": f"source/{fid}.docx",
                "expected": f"expected/{fid}.docx",
                "source_sha256": sha256(src_path),
                "expected_sha256": sha256(exp_path),
            }
        )
        manifest["fixtures"].append(item)
        print(f"OK  {fid}  ({src_path.stat().st_size} B -> {exp_path.stat().st_size} B)")

    (FIXTURES_DIR / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"Wrote {len(FIXTURES)} fixtures + manifest.json")


if __name__ == "__main__":
    main()
