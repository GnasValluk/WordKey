# Tiến độ WordKey

> Nhật ký sống. Cập nhật mỗi khi hoàn thành / bắt đầu / vướng một hạng mục có ý nghĩa.
> Ngày cập nhật gần nhất: **2026-12-27**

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
| M1 Core engine | ✅ Xong | engine + analyzer + normalizer + verification + **126/126 test PASS** (101 M1 + 7 test chịu lỗi M3.3 + 18 test `.doc` M4); golden **13/13**; Word COM output **12/12** (script trong repo); CP1258; CI GitHub Actions; repo `GnasValluk/WordKey` |
| M2 Avalonia UI | ✅ Xong | `src/WordKey.App` + `tests/WordKey.App.Tests` (**52/52 test PASS**), `--smoke-test` mã 0, snapshot headless 8 trạng thái + 880×600; D-014 vẫn đề xuất; M2.7 một phần |
| M3 Gia cố & phát hành v1.0 | 🟡 Phần chính xong | publish win-x64 tự chứa (47.3 MB) + zip (41.9 MB) + GitHub Release v1.0.0 + `release.yml` + 7 test chịu lỗi + benchmark; **chưa ký số** (thiếu chứng chỉ), chưa có installer/auto-update |
| M4 `.doc` (ưu tiên ngay sau v1.0) | ✅ Xong phần `.doc` | Engine + UI hỗ trợ `.doc` qua Microsoft Word COM (kiểm tra CFB/FIB trước, từ chối mã hóa/macro/hỏng); 3 fixture `.doc` tổng hợp; `LegacyDocTests` + `LegacyDocAppTests`; **v1.1.0** (D-022). Còn lại của M4: `.docm`, đệ quy, CLI, preset khác, macOS/Linux |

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

### 2026-12-26 — Hoàn tất M1: CP1258, script Word output, CI, repo GitHub

**Repo GitHub**
- Người dùng yêu cầu tạo repo GitHub và hoàn thiện dự án → đã `git init -b main`, thêm `.gitattributes` (ép LF cho text, binary cho `.docx`/ảnh), commit đầu `5529ff6`, tạo repo công khai **https://github.com/GnasValluk/WordKey** và push `main`.

**CP1258 (D-019)**
- `VietnameseCodecs`: bảng byte CP1258 (`Cp1258High`/`Cp1258Reverse`), `MojibakeFromUtf8Cp1258`, `TryUndoMojibakeCp1258`; `IssueKind.MojibakeCp1258`; detector thử CP1258 sau CP1252 (cùng chữ ký/ngưỡng, khử trùng lặp theo text kết quả); `WordKeyEngine.ApplyCodec` hỗ trợ `MojibakeCp1258`.
- `tools/fixtures/vietnamese_codecs.py`: thêm `mojibake_utf8_cp1258` / `undo_mojibake_utf8_cp1258` + self-test (vẫn OK).
- Test mới: round-trip CP1258, khác CP1252, vùng byte dùng chung, câu có `Đ` không mã hóa được CP1258, detector nhận mojibake CP1258 không cần font hint, text sạch có `Ă`/`â` không bị nhận nhầm. Tổng **101/101 PASS**.

**Script kiểm chứng output engine**
- `tools/engine/run-fixtures.cs` (file-based .NET app): chạy `FixAsync` qua toàn bộ manifest, kiểm tra `Changed`, tên output, no-op fixture 13, chạy lần 2 idempotent.
- `tools/fixtures/verify-engine-outputs-with-word.ps1`: gọi runner, mở ẩn từng output + golden trong Word thật, so thống kê (pages/chars/comments/notes/shapes/tables/fields/revisions/math), ghi `fixtures/engine-word-report.json` (git-ignore). Kết quả: **12/12 PASS**, Word 16.0.

**CI**
- `.github/workflows/ci.yml`: job engine (.NET 10: restore → build Release → `dotnet test` → `run-fixtures.cs`) và job fixture (Python 3.12: codec self-test + `validate_fixtures.py`).

### 2026-12-26 — M2: giao diện Avalonia 11 (MVVM), branding, 45 test ViewModel

**Branding & nhúng tài nguyên**
- `tools/branding/generate_icons.py` (Pillow + vẽ tay SVG) → `assets/branding/logo.svg`, `wordkey.ico` (16/20/24/32/48/64/128/256), `wordkey-256.png`; bản sao trong `src/WordKey.App/Assets/` (`wordkey.ico` làm `ApplicationIcon` + `Window.Icon`, `logo-256.png` ở title bar/overlay Giới thiệu).
- Logo: tờ tài liệu bo góc + chữ "A" cách điệu có nét kéo thành dấu tích, Word Blue `#185ABD`.

**App (`src/WordKey.App`, Avalonia 11.3.24, net10.0, MVVM)**
- `ViewModels/`: `ObservableObject`, `RelayCommand`/`AsyncRelayCommand` (thêm `ExecuteAsync` cho test), `CodecCatalog` (nhãn 7 codec cụ thể + `PreviewLabel`), `ErrorMessages` (map `WordKeyErrorCode` → tiêu đề/chi tiết; `.doc`/`.docm` riêng, `UnsupportedFormat` từ engine thắng cho `.docx` có macro), `IssueDetailViewModel` (9 lựa chọn: Tự động + 7 codec + Giữ nguyên; preview tức thời), `RunChoiceViewModel` (phương án cho run `Ambiguous` + `Giữ nguyên nội dung`), `FileItemViewModel` (state machine `Analyzing/Ready/NeedsChoice/Fixing/Fixed/Clean/Error`; subline, badge, nhóm vấn đề, font sẽ đổi, ngoại lệ, kết quả, lựa chọn thủ công theo `RunIssue.Key`), `MainViewModel` (hàng đợi phân tích tuần tự + TCS theo item; sửa lô tuần tự có hủy; CTA/summary/status; nạp file/thư mục/hint; overlay; phím tắt logic).
- `Services/`: `IShellService`/`ShellService` (picker `StorageProvider` lọc `*.docx`, mở tệp/thư mục bằng `Process.Start`, `explorer /select,` trên Windows), `AppSettings` (lưu kích thước/vị trí cửa sổ vào `%LocalAppData%\WordKey\settings.json`, kẹp theo vùng màn hình).
- `MainWindow.axaml(.cs)`: title bar tùy biến (logo, wordmark, preset, menu `⋯`, nút min/max/close), vùng thả viền nét đứt (vẽ bằng `Rectangle` vì `Border` không hỗ trợ dashed), danh sách file + badge + `×` + menu chuột phải + double-click, panel chi tiết theo trạng thái (kế hoạch, ngoại lệ, lựa chọn codec, chi tiết mở rộng + selector codec từng run, kết quả), bottom bar (`+ Thêm tệp`, hint, status/link `N tệp cần chọn`, CTA + nút phụ), overlay kéo thả, 3 overlay (Phím tắt / Giới thiệu / Ghi đè ngoại lệ).
- Bàn phím (gắn tunnel trên Window): Ctrl+O, Ctrl+Shift+O, F1, Esc (overlay → hủy sửa → thu gọn chi tiết → bỏ chọn), Delete, ↑/↓, Enter; bỏ qua phím danh sách khi focus ở ComboBox/TextBox/MenuItem; Enter không kích hoạt khi focus Button/CheckBox. Kéo thả dùng API mới `DataTransfer`/`IAsyncDataTransfer`/`DataFormat.File` của Avalonia 11.3.
- `Styles/Theme.axaml`: token màu Word Blue (`#185ABD`, `#124A9C`, `#EAF2FB`, `#F5F6F8`, `#E1E4E8`, success `#107C10`, warning `#C77700`, danger `#C50F1F`…), typography, style button/card/badge/link/icon/caption/codec/keycap/thanh tiến trình mảnh, accent trái 3px cho hàng đang chọn.
- `Program.cs`: `--smoke-test` mở `MainWindow` ẩn, đóng ngay sau khi hiển thị và thoát mã 0 (dùng kiểm tra XAML/khởi tạo).
- Engine: thêm `IWordKeyEngine` và `WordKeyEngine.PreviewCodec(text, kind)`; `WordKey.slnx` cập nhật thêm `WordKey.App` + `WordKey.App.Tests`.

**Kiểm chứng**
- Build solution: **0 warning, 0 error**. `WordKey.exe --smoke-test`: **exit 0**.
- `tests/WordKey.App.Tests`: **45/45 PASS** — `CodecCatalogTests` (nhãn/preview round-trip, error copy), `MainViewModelTests` (rỗng, fixture 01/07/10/12/13, `.doc/.docm` → hàng lỗi, `.pdf/.txt` → hint + tự ẩn sau ~3 giây, trùng đường dẫn, thư mục không đệ quy, picker, drag state, xóa khi đang phân tích → hủy token), `FixFlowTests` (sửa 1 file: output `ten_Unicode.docx`, hash nguồn không đổi, CTA `Mở tệp` + phụ `Mở thư mục`, summary/font; trùng tên `(2)`; nhiều file + chọn file để retarget CTA; font-only fixture 12; ngoại lệ fixture 10 + `FixedExceptionItems`; ghi đè bật/tắt; `Giữ nguyên` toàn bộ → chỉ chuẩn hóa font; hủy giữa lô giữ file đã sửa; lỗi phân tích/sửa + thử lại; lỗi một file không chặn file khác; kết quả `Changed=false` → Clean không tạo bản sao; cảnh báo từ `FixResult`), `SelectionTests` (file `Ambiguous`: NeedsChoice → chọn TCVN3 → Ready → sửa ghi đè văn bản đúng, `Giữ nguyên nội dung` → Clean không gọi Fix, trộn file Ready + NeedsChoice, selector inline đổi preview/nhóm/subline và sống qua phân tích lại), `KeyboardAndOverlayTests` (chọn/xóa/clamp, Enter, overlay + Esc, Esc hủy sửa, toggle ghi đè phân tích lại + chặn khi đang phân tích, picker bất đồng bộ).
- Snapshot giao diện bằng Avalonia.Headless + Skia (script tạm ngoài repo): 8 ảnh 1040×700 (rỗng; Ready + ngoại lệ fixture 10; Cần chọn; Đã sửa; Phím tắt; Ghi đè; Giới thiệu; chi tiết mở rộng) + ảnh 880×600. Đã chỉnh từ vùng nhìn: nút `⋯` dùng 3 chấm thay glyph font, vùng thả nét đứt, bottom bar ẩn khi rỗng, accent trái thay đổi viền/padding hàng chọn, hint trong vùng thả khi danh sách rỗng.
- CI: thêm job `app` (ubuntu, `dotnet test tests/WordKey.App.Tests/... -c Release`).

**Khoảng trống M2 (trung thực)**
- Chưa có file Word thật của người dùng; toàn bộ kiểm chứng trên 13 fixture tổng hợp.
- Chưa kiểm thử bằng trình đọc màn hình thật (Narrator) và trên DPI 150/200% vật lý; panel dạng drawer cho màn hình rất hẹp chưa làm (MinWidth 880).
- M2.7 chỉ một phần: nhãn codec + copy lỗi tập trung; copy còn lại nằm trong XAML, chưa có `resx`/JSON.
- D-014 (file sạch → không tạo bản sao) vẫn là **đề xuất**, UI đang hiện thực theo hướng này chờ người dùng xác nhận.

### 2026-12-26 — M3: đóng gói phát hành v1.0.0, test chịu lỗi, benchmark, tài liệu phát hành

**Đóng gói & phát hành (D-021)**
- `tools/build/publish.ps1`: `dotnet publish src\WordKey.App -c Release -r win-x64 --self-contained true` với `PublishSingleFile=true`, `IncludeNativeLibrariesForSelfExtract=true`, `EnableCompressionInSingleFile=true`, `PublishTrimmed=false`, `DebugType=none`, `DebugSymbols=false`; chạy chính `WordKey.exe` đã publish với `--smoke-test` (timeout 30 giây, yêu cầu exit 0); đóng gói `artifacts\release\WordKey-v<Version>-win-x64.zip` gồm `WordKey.exe` + `README.txt` (UTF-8 có BOM, thay `__VERSION__`) và tệp SHA-256 `.sha256`.
- Kết quả publish v1.0.0 (máy dev): `WordKey.exe` **47.3 MB** (một tệp, tự chứa .NET 10), zip **41.9 MB**, SHA-256 `5c609be3481a6796bb5c55877c399f9c3eea2055810d0e0bf1bc7a87f4f7c03c`. Đã giải nén zip ra thư mục tạm và chạy lại smoke test: **exit 0**; nội dung zip đúng 2 tệp ở gốc, SHA khớp file `.sha256`.
- `tools/build/README-release.txt`: hướng dẫn dùng ngắn gọn kèm trong zip (yêu cầu Windows 10 22H2/11 x64, các bước dùng, phạm vi xử lý, phím tắt, lưu ý chưa ký số + mới kiểm chứng trên fixture tổng hợp).
- `CHANGELOG.md` (Keep a Changelog, tiếng Việt) + `docs/releases/v1.0.0.md` (release notes).
- `.github/workflows/release.yml`: trigger `push` tag `v*`, runner `windows-latest`, `contents: write`; chạy `publish.ps1 -Version` (kèm smoke-test) rồi `gh release create`/`upload --clobber` + `gh release edit` với notes `docs/releases/<tag>.md`.
- **GitHub Release `v1.0.0`** (https://github.com/GnasValluk/WordKey/releases/tag/v1.0.0): tag `v1.0.0` → commit `2c2a677`; workflow `Release` chạy thành công (`51912008699`: publish + smoke-test + tạo release), workflow `CI` xanh (`51912000858`). Asset thật trên GitHub: `WordKey-v1.0.0-win-x64.zip` (44.083.683 byte ≈ 42.0 MB, SHA-256 `65b6305f2a96980ac7425648ff922fb92768520a5fea00c7854e4bcc15dcdaac` — khác hash bản build local vì build không bit-for-bit reproducible giữa máy) + `WordKey-v1.0.0-win-x64.zip.sha256`. Đã tải lại asset từ GitHub, đối chiếu SHA khớp `.sha256`, giải nén và chạy smoke test: **exit 0**.

**Chịu lỗi (M3.3)**
- `tests/WordKey.Engine.Tests/RobustnessTests.cs` (7 test): tệp cắt cụt 0/4/60/512 byte, `word/document.xml` hỏng XML, payload ZIP hỏng (sửa byte trong vùng nén, giữ nguyên central directory), 40 biến thể lật 1–4 byte ngẫu nhiên (seed 20261226). Tất cả phải ném `WordKeyException` (không rò rỉ exception khác) và không để lại tệp tạm `~wordkey-*`. Tổng test engine: **108/108 PASS**.

**Hiệu năng (M3.1 — số tham khảo trên máy dev)**
- Tài liệu tổng hợp 3.007 đoạn (lặp 500 lần 6 đoạn của fixture 01; 42.031 byte; không ảnh): Analyze **659 ms**, Fix **3.105 ms** (tạo file mới, verify đầy đủ), Fix lần 2 trên output **212 ms** (`Changed=false`). Chưa đo tài liệu lớn có nhiều ảnh/batch hàng chục tệp; không tối ưu thêm ở v1.0.

**Khoảng trống M3 (trung thực)**
- **Chưa ký số** (không có chứng chỉ) → zip portable chưa ký, chưa có installer/MSIX/Velopack, chưa có auto-update. Windows SmartScreen có thể cảnh báo.
- Chưa thử Word 2016/2019; chưa xem trực quan/in ấn output.
- Chưa chọn giấy phép mã nguồn (D-012 vẫn mở).
- Chưa có trang giới thiệu riêng (dùng README + GitHub Release).

### 2026-12-27 — M4 (phần `.doc`): hỗ trợ Word 97–2003 qua Microsoft Word COM, phát hành v1.1.0

**Engine (`src/WordKey.Engine/Legacy/`, D-022)**
- `ILegacyDocConverter` (public) + `WordComDocConverter` (late-bound COM, ẩn/chỉ đọc/tắt cảnh báo/tắt macro, không lưu ngược bản gốc) + `LegacyDocProbe` (đọc CFB/OLE + FIB: từ chối không phải `.doc` Word, CFB hỏng, mã hóa qua cờ FIB/`EncryptedPackage`/`EncryptionInfo`, macro qua `Macros`/`_VBA_PROJECT_CUR`, giới hạn 200 MB).
- `WordKeyEngine(ILegacyDocConverter? = null)`: `.doc` → probe → converter (nếu không có Word: `ConverterUnavailable`) → bản `.docx` tạm trong `%TEMP%\WordKey\convert\<guid>\` (tự xóa khi dispose/hủy/lỗi) → cùng pipeline OOXML → verify trên bản chuyển đổi → công bố `ten_Unicode.docx` cạnh `.doc` gốc (trùng tên → `(2)`); lỗi từ bản chuyển đổi được báo theo đường dẫn `.doc` gốc; `ConversionFailed` khi converter lỗi/không tạo tệp; cảnh báo `Tệp .doc đã được chuyển sang .docx bằng <DisplayName>.` trong `FixResult.Warnings` (cả no-op); `ConvertedFromLegacy` trên `DocumentAnalysis`/`FixResult`; `.doc` sạch → theo D-014: `Changed=false`, `OutputPath=null`.
- Mã lỗi mới `ConverterUnavailable`, `ConversionFailed`; `tests/WordKey.Engine.Tests` bật `BuiltInComInteropSupport=true` để chạy test Word thật.

**Fixture `.doc`**
- `tools/fixtures/make_doc_fixtures/` (C# console, `BuiltInComInteropSupport=true`, `NoWarn CA1416`) + wrapper `tools/fixtures/make_doc_fixtures.ps1` → sinh `fixtures/legacy-doc/01_tcvn3_vntime.doc` (83.456 byte), `05_unicode_nfd.doc` (82.944), `12_english_in_legacy_fonts.doc` (82.944) từ fixture `.docx` tương ứng bằng Word COM (`wdFormatDocument97=0`). Đã kiểm tra không còn tiến trình `WINWORD.EXE` ẩn sau khi chạy. `.gitattributes`: `*.doc binary`.

**UI (`src/WordKey.App`)**
- Picker `*.docx`, `*.doc` (+ MIME `application/msword`); nạp `.doc` từ kéo thả tệp/thư mục (cấp 1); `.docm/.dot/.dotm/.dotx` vẫn hàng lỗi; hint `Chỉ hỗ trợ .docx và .doc.`.
- `ErrorMessages`: copy mới cho `ConverterUnavailable` (`Cần Microsoft Word để chuyển .doc`, không retryable), `ConversionFailed` (`Không chuyển được tệp .doc`, retryable), `UnsupportedFormat` chung (`Không hỗ trợ tệp này` / `Chỉ hỗ trợ tệp .docx và .doc.`), tiêu đề `Tệp có macro (.doc)` cho `.doc`; `.docm` → `Không hỗ trợ .docm` / `Bản này chỉ hỗ trợ .docx và .doc. Không xử lý tệp .docm.`.
- `FileItemViewModel.ShowLegacyConversionNote`/`LegacyConversionNote` (ghi chú trong panel kế hoạch: `Tệp .doc sẽ được chuyển sang .docx bằng Microsoft Word trước khi sửa.`); kết quả Fixed hiện `ResultWarnings` dưới mục **LƯU Ý**; `MainWindow.axaml` cập nhật copy `.docx, .doc`; overlay Giới thiệu lấy phiên bản từ assembly (`AppVersionText`) và ghi rõ `.doc` cần Microsoft Word.
- Version `1.1.0` (App csproj, `publish.ps1`), `README-release.txt`, `CHANGELOG.md`, `docs/releases/v1.1.0.md`.

**Kiểm chứng**
- Build solution: **0 warning, 0 error**. `WordKey.exe --smoke-test`: **exit 0**.
- `tests/WordKey.Engine.Tests`: **126/126 PASS** — `LegacyDocTests` (18 test): CFB dựng tay (FIB hợp lệ → chuyển đổi; cờ mã hóa; marker `EncryptedPackage`; storage `Macros`; FIB ident sai; thiếu `WordDocument`; CFB cắt cụt; thiếu tệp), pipeline với converter giả (3 fixture `.doc` thật: Analyze/Fix/warning/tên `(2)`/nguồn không đổi/temp đã xóa; `.doc` sạch no-op; `ConverterUnavailable`; `ConversionFailed` + dọn temp; converter không tạo tệp; converter tạo rác → `NotADocx` báo theo `.doc`; hủy giữa chuyển đổi), và test Word thật `Real_Word_Converter_Processes_Legacy_Doc_Fixture` (chạy trên máy dev Word 16.0: fixture 01 → 6 issue `Tcvn3`+`VnTimeH` → sửa → output `BaoCao_Unicode.docx` mở lại sạch; tự bỏ qua nếu máy không có Word).
- `tests/WordKey.App.Tests`: **52/52 PASS** — thêm `LegacyDocAppTests` (7 test, dùng `FakeLegacyConverter`, không cần Word): `.doc` → Ready + ghi chú chuyển đổi → Fixed + `LƯU Ý` + `Mở tệp`; font-only; thiếu Word (lỗi không retryable); chuyển đổi lỗi → `Thử lại` thành công; macro `.doc` → tiêu đề `Tệp có macro (.doc)`; `.doc` rác → `Không đọc được tệp`; thả thư mục có `.doc` + `.docx` (bỏ qua thư mục con, `.docm`). Các test cũ cập nhật theo copy/hành vi mới (`Unsupported_Word_Extensions...`, `Folder_Drop_Adds_Top_Level_Word_Files_Only_Non_Recursive`, `ErrorMessages_Cover_Key_Codes`).
- Thử nhanh ngoài repo (máy dev, Word 16.0): cả 3 fixture `.doc` — 01 (TCVN3/VnTimeH), 05 (NFD), 12 (chỉ đổi font) đều sửa thành công, output `ten_Unicode.docx`, phân tích lại sạch, chạy lần 2 no-op; thời gian sửa fixture 01 ≈ 4,5 giây (phần lớn là Word COM).
- Publish local (máy dev, `tools\build\publish.ps1 -Version 1.1.0`): `WordKey.exe` **47.3 MB**, zip **41.9 MB**, smoke test exe đã publish **exit 0**; kiểm tra zip: đúng 2 tệp ở gốc (`WordKey.exe` + `README.txt` UTF-8 BOM, đã thay `__VERSION__` → `v1.1.0`, có đoạn `.doc`/Microsoft Word).
- **GitHub Actions / phát hành v1.1.0:** commit `2282fc9` (tag annotated `v1.1.0`) → workflow `CI` (`52035737226`) **xanh** trên `ubuntu-latest` (Engine, App, Fixtures — gồm test `.doc` với converter giả/CFB dựng tay; test Word thật tự bỏ qua) và workflow `Release` (`52035870869`) **thành công** (publish + smoke-test + tạo release trên `windows-latest`).
- **GitHub Release `v1.1.0`** (https://github.com/GnasValluk/WordKey/releases/tag/v1.1.0, public, không draft): `WordKey-v1.1.0-win-x64.zip` (44.094.071 byte ≈ 42.1 MB, SHA-256 `4ad0d8862f8d902b4f60710caf7ac458d2e2e085205a92b550de2798abd9bce6` — khác hash build local vì build không bit-for-bit reproducible) + `WordKey-v1.1.0-win-x64.zip.sha256`; release notes lấy từ `docs/releases/v1.1.0.md`. Đã tải lại asset từ GitHub, đối chiếu SHA khớp `.sha256`, giải nén (2 tệp ở gốc) và chạy `WordKey.exe --smoke-test`: **exit 0**.
- Lưu ý kiểm chứng: exe đã publish mới chỉ được smoke-test (`--smoke-test`); luồng `.doc` được kiểm chứng qua test engine (Word COM thật trên máy dev) và test app headless (converter giả), chưa thao tác GUI thủ công với tệp `.doc` trên exe đã publish.

**Khoảng trống M4 `.doc` (trung thực)**
- `.doc` phụ thuộc **Microsoft Word** trên máy; chưa có converter thay thế (LibreOffice hoặc thư viện đọc/ghi nhị phân thuần .NET).
- Chưa có fixture `.doc` cho ảnh/bảng/field phức tạp/tracked changes/macro/mã hóa thật (các ca mã hóa/macro/hỏng dùng CFB dựng tay trong unit test); chưa có tài liệu `.doc` thật của người dùng.
- Chưa kiểm tra trực quan/in ấn output `.doc`→`.docx` trong Word; chưa thử Word 2016/2019; chưa đo hiệu năng `.doc` lớn hoặc batch nhiều `.doc`.
- Định dạng sau chuyển đổi do Word quyết định (Word thêm theme/style riêng như `Aptos`, `MS Gothic`…); engine chuẩn hóa trên bản `.docx` Word tạo.
- Chưa hỗ trợ `.docm`, `.dot`/`.dotm`/`.dotx`, thư mục đệ quy, CLI, preset/font khác, macOS/Linux.

## Đang làm

- Không có hạng mục dở dang. `.doc` (M4 ưu tiên 1) đã xong và phát hành v1.1.0. Bước tiếp theo: xác nhận D-014 với người dùng; các mục M4 còn lại (`.docm`, đệ quy/CLI, preset khác, macOS/Linux) và M0.6 fixture.

## Kế tiếp (theo thứ tự)

1. Xác nhận D-014 (tệp sạch → không tạo bản sao `_Unicode`, áp dụng cả `.doc`) với người dùng.
2. M4 phần còn lại: `.docm` (giữ `vbaProject.bin`, cảnh báo bảo mật, không chạy macro), thư mục đệ quy + CLI, preset/font khác, macOS/Linux (thay Word COM bằng LibreOffice headless/validator nội bộ).
3. Fixture M0.6 + `.doc` mở rộng: chart/DrawingML/SmartArt/glossary/even-page/CP1258 `.docx`; `.doc` có bảng/ảnh/field, macro/mã hóa thật; fixture từ tài liệu thật khi có sự đồng ý.
4. M3 còn mở: ký số installer (khi có chứng chỉ), đo hiệu năng tài liệu lớn/nhiều ảnh + batch (kể cả `.doc`), thử Word 2016/2019, xem trực quan/in ấn.

## Khoảng trống đã biết (chưa có fixture / chưa kiểm chứng)

- **Chart/DrawingML text** (`word/charts/chart1.xml`, `word/diagrams/*`, `word/drawings/*`): codec/kit đã có hàm `normalize_drawing_fonts` nhưng **chưa có fixture** nào chứa chart hay SmartArt.
- **Glossary document** (`word/glossary/document.xml`), **even-page header/footer**, **textbox DrawingML** (`wps:txbx`), **content control trong header**, **footnote lồng nhau**, **endnote tách biệt**.
- **WordArt / shape text**, **embedded OLE object**, **embedded Excel trong chart**.
- **Tài liệu Word thật** từ người dùng (chưa có mẫu); các biến thể do Word tự sinh (rsid, `w14`, customXml phức tạp).
- **File lỗi/biên trong fixture**: `.docm`, `.dotx`, mã hóa, chữ ký số, ZIP hỏng, thiếu `word/document.xml`, file quá lớn/cực nhiều entry — engine đã có test dựng file lỗi trực tiếp (`IntakeTests`, `LegacyDocTests`), nhưng chưa có fixture `.docx`/`.doc` lỗi cố định trong `fixtures/`; chưa test file cực lớn (hàng trăm trang/nhiều ảnh) và đường dẫn dài/tiếng Việt.
- **`.doc` nâng cao**: mới có 3 fixture tổng hợp (văn bản: TCVN3/VnTimeH, NFD, tiếng Anh trong font legacy); chưa có fixture `.doc` chứa bảng, ảnh, header/footer, footnote, field, tracked changes, textbox, công thức; chưa có `.doc` mã hóa/macro/hỏng thật (chỉ CFB dựng tay trong unit test); chưa có tài liệu `.doc` thật; chưa kiểm tra trực quan/in ấn; chưa thử Word 2016/2019; chưa đo hiệu năng `.doc` lớn; chưa có converter khi máy không cài Microsoft Word.
- **CP1258 fixture**: mojibake CP1258 đã hiện thực + unit test (D-019) nhưng chưa có fixture `.docx` riêng (fixture 06 vẫn là CP1252).
- **Chart/DrawingML/diagram**: engine có chuẩn hóa `a:latin|ea|cs|sym` trong story/chart/diagram nhưng chưa có fixture kiểm chứng; chưa có test riêng cho `OpenXmlValidator` với chart/SmartArt.
- **Từ bị Word tách giữa chừng nhiều run** (cùng một từ chia nhiều `w:r`): nhận diện theo từng run có thể không đủ tín hiệu → giữ nguyên/chờ người dùng chọn; chưa có fixture.
- **Preset/font khác** (Arial, giữ font hiện tại) — engine đã tham số hóa `NormalizationPreset`, nhưng chưa test preset ngoài TNR.
- **Rendering thực tế** của file expected/output trong Word (mới chỉ kiểm tra mở sạch + thống kê).
- **Smoke test Word cho output engine**: đã có script cố định `tools/fixtures/verify-engine-outputs-with-word.ps1` (12/12 PASS, Word 16.0); script cần Word trên Windows nên không chạy trong CI Linux.

## Nhật ký quyết định phát sinh trong ngày

- Xem `docs/DECISIONS.md` (D-001 … D-022: D-020 UI/MVVM, D-021 phát hành v1.0.0, D-022 `.doc` qua Microsoft Word COM + kiểm tra CFB/FIB + phát hành v1.1.0). Các điểm mới chốt trong lúc làm fixture:
  - Fixture 13 (`13_already_clean`) được tạo bằng cách chuẩn hóa luôn theme/styles/numbering của source để source thực sự "sạch 100%" — dùng để test no-op/idempotent.
  - Fixture 11 mở rộng bảng 4 cột có ô gộp để chứa đủ tiêu đề "Kế hoạch / Thực hiện / Ghi chú".
  - Fixture 12 dùng câu tiếng Anh thuần trong font legacy; bỏ ý định nhồi mã VIQR vào câu tiếng Anh để tránh fixture tự mâu thuẫn.
  - Manifest: không có khóa `source`; đường dẫn nguồn nằm ở `file`, golden ở `expected`.
  - M1 bổ sung: `docx_kit.normalize_docx_for_expected()` và `validate_fixtures.py` xử lý `stylesWithEffects.xml` như styles (fixture được sinh lại); quyết định D-016 (chuẩn hóa font/đếm ngoại lệ), D-017 (ngưỡng nhận diện, VIQR cuối run), D-018 (verify trước khi publish).
