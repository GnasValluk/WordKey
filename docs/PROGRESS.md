# Tiến độ WordKey

> Nhật ký sống. Cập nhật mỗi khi hoàn thành / bắt đầu / vướng một hạng mục có ý nghĩa.
> Ngày cập nhật gần nhất: **2026-12-26**

## Tóm tắt nhanh

| Hạng mục | Trạng thái | Ghi chú |
|---|---|---|
| M0.1 Quyết định nền tảng, quy tắc, UI | ✅ Xong | `docs/DECISIONS.md` |
| M0.2 Bảng mã 134 ký tự + codec tham chiếu | ✅ Xong | self-test OK |
| M0.3 13 fixture source + expected + manifest | ✅ Xong | `fixtures/` |
| M0.4 Validator tĩnh | ✅ Xong | **13/13 PASS** |
| M0.4 Smoke test Microsoft Word (COM) | ✅ Xong | **26/26 file mở sạch**, Word 16.0 |
| M0.5 Tài liệu + agent notes | ✅ Xong | README, AGENTS, docs/* |
| M0.6 Fixture bổ sung (chart, SmartArt, glossary, even-page…) | ⬜ Chưa làm | xem mục "Khoảng trống" |
| M0.7 Cài .NET 10 SDK | ✅ Xong | .NET SDK 10.0.405 |
| M1 Core engine | 🟡 Gần xong | engine + analyzer + normalizer + verification + **96/96 test PASS**; golden **13/13**; Word COM output **12/12**; còn CP1258, CI, script Word cho output |
| M2 Avalonia UI | ⬜ Chưa bắt đầu | |
| M3 Gia cố & phát hành v1.0 | ⬜ Chưa bắt đầu | |
| M4 `.doc` (ưu tiên ngay sau v1.0) | ⬜ Chưa bắt đầu | **bắt buộc ngay sau phát hành đầu tiên** |

## Đã hoàn thành

### 2026-12-26 — Khởi tạo dự án, nghiên cứu, tooling fixture, tài liệu

**Môi trường & khảo sát**
- Thư mục `D:\codespace\Office_Wordkey` ban đầu trống, không phải git repo. Chưa `git init`.
- Có: Python 3.12.10, python-docx 1.2.0, lxml, Pillow, fontTools, openpyxl, git 2.53; Microsoft Word 16.0 (`WINWORD.EXE`).
- Chưa có: .NET SDK (chỉ runtime 10.0.16), LibreOffice, font legacy (`.VnTime`, `VNI-Times`, …). Font hệ thống có Times New Roman, Calibri, Cambria, Wingdings, Symbol, Webdings, Arial, Tahoma.
- Chưa có file mẫu thật của người dùng → toàn bộ fixture là **tổng hợp**.

**Bảng mã & codec tham chiếu**
- `tools/fixtures/vn_legacy_tables.json`: 134 ký tự tiếng Việt dựng sẵn → byte TCVN3, VNI, VISCII (mảng byte, surface Latin-1) và chuỗi VIQR. Nguồn: `EcoDynIZW/vietnameseConverter` (R, GPL-2.0+), gốc `vietunicode.sourceforge.net/charset/`; đã mã hóa lại thành dữ liệu, không copy mã R.
- `tools/fixtures/vietnamese_codecs.py`: `encode/decode_legacy` (tcvn3, vni, viscii, viqr), `encode/decode_vntimeh`, `mojibake_utf8_cp1252` / `undo_mojibake_utf8_cp1252`, `nfc`/`nfd`, `scramble_combining_order`; tự kiểm tra bằng `python tools\fixtures\vietnamese_codecs.py`.
- Đã kiểm chứng surface: TCVN3 `Tiếng Việt` → `TiÕng ViÖt`; VNI → `Tieáng Vieät`; VISCII → `Tiªng Vi®t`; VIQR → `Tie^'ng Vie^.t`; mojibake → `Tiáº¿ng Viá»‡t`.
- Đặc thù đã xử lý: `.VnTimeH` (gõ chữ thường, font hiển thị hoa → decode xong `.upper()`); TCVN3 chữ hoa = chữ gốc + glyph dấu (2 byte); VNI = chữ gốc + byte dấu cao (2 byte, không phải chữ số); VISCII 1 byte, một số ký tự rơi vào vùng điều khiển C0/C1; VIQR thuần ASCII tối đa 3 ký tự.

**Fixture & kiểm chứng**
- `tools/fixtures/docx_kit.py`: bộ dựng OOXML (font slots, theme runs, comment, footnote/endnote, VML textbox, hyperlink, field đơn/phức, tracked changes, content control, OMML, `w:sym`, Wingdings numbering, chèn ảnh PNG, sửa ZIP part, `normalize_docx_for_expected()`).
- `tools/fixtures/generate_fixtures.py`: sinh **13 cặp** `.docx` (source + expected) và `fixtures/manifest.json` (mô tả, issues, codecs, exceptions, expect_contains/not_contains, SHA-256).
- `tools/fixtures/validate_fixtures.py`: kiểm tra ZIP/XML/relationship, văn bản mong đợi, NFC, audit font theo ngữ cảnh (normal/math/symbol/numbering), theme attr, theme1.xml, DrawingML, hash part bảo toàn, kiểm tra đặc thù 09/10/11/13. Kết quả: **13/13 PASS** (`fixtures/validation-report.json`).
- `tools/fixtures/verify-with-word.ps1`: mở ẩn, read-only, không convert 26 file trong Word thật; kiểm tra thống kê (pages, chars, comments, footnotes, endnotes, shapes, inline, tables, fields, revisions). Kết quả: **26/26 PASS**, Word 16.0 (`fixtures/word-open-report.json`).
  - 09: comments=1, footnotes=1, endnotes=1, shapes=1 (textbox), inline=1, fields=2.
  - 11: tables=1, inline=1, fields=3, revisions=2.
- Lưu ý: chưa xem trực quan rendering trong Word; source fixture chứa font legacy không cài trên máy nên hiển thị thay thế — dự kiến.

**Tài liệu**
- `README.md`, `AGENTS.md`, `.gitignore`.
- `docs/PLAN.md`, `docs/PROGRESS.md`, `docs/DECISIONS.md`, `docs/ARCHITECTURE.md`, `docs/CODECS.md`, `docs/FIXTURES.md`, `docs/UI_UX.md`.

### 2026-12-26 — M0.7 + M1: core engine .NET 10, test golden 13/13

**Môi trường**
- Cài .NET SDK **10.0.405**; NuGet restore hoạt động (DocumentFormat.OpenXml 3.5.1, xunit 2.9.3, Microsoft.NET.Test.Sdk 17.14.1).

**Solution & engine (`src/WordKey.Engine`, net10.0, nullable)**
- `WordKey.slnx` gồm `WordKey.Engine` và `WordKey.Engine.Tests` (`WordKey.App` / `WordKey.App.Tests` sẽ tạo ở M2). Build: **0 warning, 0 error**.
- Codec (`Codecs/`): `LegacyCodec`, `VietnameseCodecs`, `VietnameseScorer`. Bảng 134 ký tự nhúng từ `tools/fixtures/vn_legacy_tables.json` (một nguồn sự thật, không gõ lại). Có TCVN3, VNI, VISCII, VIQR, VnTimeH, mojibake UTF-8↔CP1252, NFC/NFD. **Chưa có CP1258** (xem khoảng trống).
- Intake (`Intake/DocumentIntake.cs`): kiểm tra phần mở rộng/kích thước/số entry, magic CFB/OLE (nhận diện cả file mã hóa có marker `EncryptedPackage`), ZIP/OOXML hợp lệ, thiếu `word/document.xml`, `_xmlsignatures/` (đã ký số), macro `vbaProject.bin`, content-type template; từ chối bằng `WordKeyException` với `WordKeyErrorCode` + thông báo tiếng Việt ngắn; khóa file → `FileLocked`; lỗi truy cập → `AccessDenied`.
- Detection (`Detection/`): `FontFacts` (nhận diện font legacy/symbol, gợi ý codec), `TextIssueDetector` (NFD → hint → mojibake → VIQR → legacy không hint; ngưỡng tại D-017), `ExceptionCollector` (equation / symbol-run / numbering-bullet chỉ với level thực dùng, `lvlOverride` aware).
- Normalization (`Ooxml/`, `Normalization/FontNormalizer.cs`): duyệt ZIP/XML trực tiếp bằng `System.Xml.Linq`; story parts, `styles.xml`, `stylesWithEffects.xml`, `numbering.xml`, `theme`, chart, diagram; giữ ngoại lệ mặc định; opt-in `OverrideExceptions`; chỉ ghi các part "dirty", part khác copy byte-for-byte, giữ thứ tự entry ZIP.
- Verification (`Verification/`): `FontAuditor` (gương `_font_audit` của validator), `OpenXmlCheck` (OpenXmlValidator so baseline nguồn), `OutputVerifier` (ZIP/entry, part bảo toàn, XML parse, font audit, NFC, phát hiện lại issue, fingerprint field/bookmark/tracked changes/`w:sym`), `WordKeyEngine` (`AnalyzeAsync` / `FixAsync`, ghi file tạm → verify → `File.Move` atomic, tên `ten_Unicode.docx` / `ten_Unicode (2).docx`…, `FixOptions` immutable gồm `Preset`, `OverrideExceptions`, `Selections`, `OutputSuffix`).
- Sửa lỗi phát hiện khi đối chiếu golden: (1) VIQR — `.`/`?` chỉ là dấu câu khi ở cuối run, tránh `chu?` bị hiểu nhầm thành `chủ`+`?`; (2) `m:oMath` — `w:rFonts` thiếu slot được ép đủ 4 slot `Cambria Math`; (3) `EffectiveNumPr` kế thừa cả `ilvl` từ style; (4) chọn codec/giữ nguyên thủ công được miễn kiểm tra lại khi verify; (5) `IsLikelyCleanVietnamese` tránh decode lại text Unicode đúng trong run còn tên font legacy.

**Kiểm chứng**
- `tests/WordKey.Engine.Tests` (xUnit): **96/96 PASS** — `CodecsTests` (vector khớp Python, round-trip, VIQR punctuation, VnTimeH, NFD/scramble, mojibake), `TextIssueDetectorTests` (hint, NFD, mojibake, VIQR, clean, ambiguous, ASCII trong font legacy), `GoldenFixtureTests` (13 fixture, gồm no-op fixture 13, cấu trúc bảo toàn, idempotent lần 2), `OptionsAndManualSelectionTests` (override ngoại lệ, giữ nguyên/chọn codec, validate selection, hậu tố, trùng tên), `IntakeTests` (17 trường hợp từ chối/lỗi file).
- Kết quả golden: **13/13 fixture PASS** ở mức ngữ nghĩa; engine chỉ ghi đúng các part mà golden thay đổi (fixture 01–08, 10–12: 4 part; 09: 11 part; fixture 13: không ghi). Audit font khớp golden; fixture 10: `Cambria Math (48)`, `Wingdings (6)`, `Symbol (2)`; exceptions báo cáo: `equation:Cambria Math x1; symbol-run:Symbol x1; symbol-run:Wingdings x2; numbering-bullet:Symbol x1; numbering-bullet:Wingdings x1`.
- Chạy `probe_fix` (tạm, ngoài repo) qua `FixAsync` cho 13 fixture: fixture 01–12 `Changed=true`, đúng `RunsFixed` (6, 5, 4, 3, 6, 6, 7, 0, 0, 0, 0, 0) và `RunsLeftForReview=0`; fixture 13 `Changed=false, OutputPath=null`, không tạo file; chạy lần 2 trên output: `Changed=false`.
- Word COM trên 12 output engine (script tạm, Word 16.0): **12/12 mở sạch**; thống kê Word trùng golden expected (pages/chars/paragraphs/comments/footnotes/endnotes/shapes/inline/tables/fields/revisions). Chưa đưa script kiểm tra output vào repo (mới kiểm tra thủ công).

## Đang làm

- M1 gần xong; việc còn lại trước khi chuyển hẳn sang M2: bổ sung CP1258 (nếu giữ trong phạm vi MVP), đưa smoke test Word cho output engine thành script/CI (khi có repo git), thêm vài fixture M0.6 (chart/DrawingML/SmartArt/glossary).

## Kế tiếp (theo thứ tự)

1. **Hoàn tất M1**: CP1258 (hoặc ghi rõ hoãn), CI `dotnet test` (cần git repo — chưa có), script Word COM kiểm tra output engine.
2. **M2 Avalonia UI**: tạo `WordKey.App` + `WordKey.App.Tests`, dùng `WordKeyEngine.AnalyzeAsync` / `FixAsync`; theo `docs/UI_UX.md`; xác nhận D-014 với người dùng.
3. Hoàn thiện các fixture M0.6 còn thiếu song song khi có thời gian.
4. M3 đóng gói/ký số/phát hành v1.0 → **M4: `.doc` ngay sau phát hành đầu tiên**.

## Khoảng trống đã biết (chưa có fixture / chưa kiểm chứng)

- **Chart/DrawingML text** (`word/charts/chart1.xml`, `word/diagrams/*`, `word/drawings/*`): codec/kit đã có hàm `normalize_drawing_fonts` nhưng **chưa có fixture** nào chứa chart hay SmartArt.
- **Glossary document** (`word/glossary/document.xml`), **even-page header/footer**, **textbox DrawingML** (`wps:txbx`), **content control trong header**, **footnote lồng nhau**, **endnote tách biệt**.
- **WordArt / shape text**, **embedded OLE object**, **embedded Excel trong chart**.
- **Tài liệu Word thật** từ người dùng (chưa có mẫu); các biến thể do Word tự sinh (rsid, `w14`, customXml phức tạp).
- **File lỗi/biên trong fixture**: `.doc`, `.docm`, `.dotx`, mã hóa, chữ ký số, ZIP hỏng, thiếu `word/document.xml`, file quá lớn/cực nhiều entry — engine đã có test dựng file lỗi trực tiếp (`IntakeTests`), nhưng chưa có fixture `.docx` cố định trong `fixtures/`; chưa test file cực lớn (hàng trăm trang/nhiều ảnh) và đường dẫn dài/tiếng Việt.
- **CP1258**: mojibake engine hiện chỉ hỗ trợ UTF-8 ↔ CP1252 (đúng fixture 06); CP1258 thuộc phạm vi MVP trong `PLAN.md` nhưng chưa hiện thực/kiểm chứng.
- **Chart/DrawingML/diagram**: engine có chuẩn hóa `a:latin|ea|cs|sym` trong story/chart/diagram nhưng chưa có fixture kiểm chứng; chưa có test riêng cho `OpenXmlValidator` với chart/SmartArt.
- **Từ bị Word tách giữa chừng nhiều run** (cùng một từ chia nhiều `w:r`): nhận diện theo từng run có thể không đủ tín hiệu → giữ nguyên/chờ người dùng chọn; chưa có fixture.
- **Preset/font khác** (Arial, giữ font hiện tại) — engine đã tham số hóa `NormalizationPreset`, nhưng chưa test preset ngoài TNR.
- **Rendering thực tế** của file expected/output trong Word (mới chỉ kiểm tra mở sạch + thống kê).
- **Smoke test Word cho output engine**: chạy thủ công bằng script tạm (12/12 PASS), chưa có script cố định trong repo.

## Nhật ký quyết định phát sinh trong ngày

- Xem `docs/DECISIONS.md` (D-001 … D-018). Các điểm mới chốt trong lúc làm fixture:
  - Fixture 13 (`13_already_clean`) được tạo bằng cách chuẩn hóa luôn theme/styles/numbering của source để source thực sự "sạch 100%" — dùng để test no-op/idempotent.
  - Fixture 11 mở rộng bảng 4 cột có ô gộp để chứa đủ tiêu đề "Kế hoạch / Thực hiện / Ghi chú".
  - Fixture 12 dùng câu tiếng Anh thuần trong font legacy; bỏ ý định nhồi mã VIQR vào câu tiếng Anh để tránh fixture tự mâu thuẫn.
  - Manifest: không có khóa `source`; đường dẫn nguồn nằm ở `file`, golden ở `expected`.
  - M1 bổ sung: `docx_kit.normalize_docx_for_expected()` và `validate_fixtures.py` xử lý `stylesWithEffects.xml` như styles (fixture được sinh lại); quyết định D-016 (chuẩn hóa font/đếm ngoại lệ), D-017 (ngưỡng nhận diện, VIQR cuối run), D-018 (verify trước khi publish).
