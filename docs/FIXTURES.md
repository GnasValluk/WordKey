# Bộ fixture tổng hợp

Cập nhật: 2026-12-27 · **13 fixture `.docx`** (26 file) + **3 fixture `.doc`** (3 file, sinh bằng Word COM) · validator **13/13 PASS** · Word COM **26/26 PASS** (Word 16.0)

> Không có file mẫu thật của người dùng. Toàn bộ fixture được sinh tổng hợp, cố ý chứa lỗi font/bảng mã; mỗi fixture có một file **source** (đầu vào lỗi) và một file **expected** (đầu ra vàng: Unicode NFC + Times New Roman, giữ ngoại lệ).

## 1. Vị trí & lệnh

```
fixtures/
  manifest.json                 nguồn sự thật (mô tả, kỳ vọng, hash SHA-256)
  source/<id>.docx              13 file đầu vào
  expected/<id>.docx            13 file vàng
  legacy-doc/<id>.doc           3 file Word 97–2003 đầu vào (tổng hợp, sinh bằng Word COM)
  validation-report.json        sinh bởi validate_fixtures.py (git-ignore)
  word-open-report.json         sinh bởi verify-with-word.ps1 (git-ignore)
  engine-word-report.json       sinh bởi verify-engine-outputs-with-word.ps1 (git-ignore)
tools/engine/
  run-fixtures.cs               chạy engine qua manifest, ghi output kiểm chứng
tools/fixtures/
  vn_legacy_tables.json         bảng mã 134 ký tự
  vietnamese_codecs.py          codec tham chiếu (self-test)
  docx_kit.py                   toolkit dựng OOXML + chuẩn hóa golden
  generate_fixtures.py          sinh lại toàn bộ (xóa *.docx cũ trong source/expected)
  validate_fixtures.py          kiểm tra tĩnh
  verify-with-word.ps1          smoke test 26 fixture bằng Word thật
  verify-engine-outputs-with-word.ps1  chạy engine, so output với golden trong Word thật
  make_doc_fixtures.ps1         sinh lại fixtures/legacy-doc/*.doc bằng Word COM (Windows + Word)
  make_doc_fixtures/            tool C# (.NET 10, BuiltInComInteropSupport) được wrapper gọi
```

```powershell
$env:PYTHONUTF8 = '1'; $OutputEncoding = [System.Text.UTF8Encoding]::new($false); [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
python tools\fixtures\generate_fixtures.py
python tools\fixtures\validate_fixtures.py
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\verify-with-word.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\verify-engine-outputs-with-word.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\make_doc_fixtures.ps1   # cần Windows + Microsoft Word
```

Yêu cầu: Python 3.12 + `python-docx`, `lxml`, `Pillow`; Word desktop (chỉ cho smoke test). Không cần .NET.

## 2. Nguyên tắc sinh fixture

- Mỗi fixture được mô tả **một lần** bằng hàm `build_xx(b, path)` trong `generate_fixtures.py`. Hàm được gọi hai lần với `FixtureBuilder(expected=False)` và `FixtureBuilder(expected=True)`:
  - **Text:** `b.run(p, raw_vi, font, codec)` → source ghi surface đã mã hóa qua `codec` (`tcvn3`, `vntimeh`, `vni`, `viscii`, `viqr`, `mojibake`, `nfd` hoặc chuỗi tự chuẩn bị); expected ghi `nfc(raw_vi)`.
  - **Font:** `b.font(f)` → source giữ font gốc (`Calibri`, `.VnTime`, `Arial`…), expected thay bằng `Times New Roman` (trừ các đối tượng ngoại lệ được dựng bằng raw XML như OMML/Wingdings/Symbol).
  - **Hậu kỳ:** source có thể được chèn thêm part (theme, footnote/endnote); expected chạy `normalize_docx_for_expected()` — chuẩn hóa mọi `w:rFonts` không thuộc math/symbol về TNR (xóa theme attr), `docDefaults`/styles (kể cả `stylesWithEffects.xml`, không giữ symbol), numbering, `theme1.xml` major/minor (latin/ea/cs), và `a:latin|ea|cs|sym` trong DrawingML/chart.
- **Golden là ảnh chụp hành vi tham chiếu**, được sinh độc lập bởi tooling Python. Engine C# (M1) phải tái lập các kỳ vọng trong manifest/golden — hiện đã đối chiếu **13/13 fixture PASS** ở mức ngữ nghĩa (xem §9).
- File `.docx` sinh ra có timestamp ZIP cố định (2026-01-01) và thứ tự part ổn định; manifest lưu SHA-256 để phát hiện thay đổi ngoài ý muốn.
- Không sửa tay file `.docx`; sửa `generate_fixtures.py`/`docx_kit.py` rồi sinh lại.

## 3. Manifest

`fixtures/manifest.json` (schema 1) gồm: `generated_by`, `target` (`Unicode NFC`, `Times New Roman`), `default_exceptions`, và mảng `fixtures`. Mỗi phần tử:

| Khóa | Ý nghĩa |
|---|---|
| `id` | Định danh fixture (trùng tên file) |
| `title` | Mô tả ngắn tiếng Việt |
| `issues` | Danh sách loại lỗi/kỹ thuật được kiểm thử |
| `codecs` | Bảng mã xuất hiện trong source (`tcvn3`, `vntimeh`, `vni`, `viscii`, `viqr`, `mojibake`, `nfd`) |
| `exceptions` | Ngoại lệ mặc định được phép còn lại trong expected (rỗng với hầu hết fixture) |
| `auto_fix` | `true` — kỳ vọng tự sửa được không cần người dùng can thiệp |
| `expect_contains` | Các chuỗi Unicode đúng **bắt buộc** có trong expected (gồm cả text trong notes/comments/chart nếu có) |
| `expect_not_contains` | Các surface lỗi **bắt buộc không còn** trong expected |
| `expect_nfc` | (tùy chọn) expected phải là NFC và source phải thực sự chứa chuỗi phi-NFC |
| `notes` | Ghi chú thiết kế/kiểm thử |
| `file` | Đường dẫn source: `source/<id>.docx` (không có khóa `source`) |
| `expected` | Đường dẫn golden: `expected/<id>.docx` |
| `source_sha256`, `expected_sha256` | Hash file |

## 4. Danh sách 13 fixture

### 01 — `01_tcvn3_vntime` · TCVN3/ABC: `.VnTime`, `.VnArial`, heading `.VnTimeH`
- **Nguồn:** `docDefaults` + `Normal` + `Title` = `.VnTime`; `Heading 1` = `.VnTimeH`. Tiêu đề, câu "Độc lập – Tự do – Hạnh phúc", đoạn `.VnArial`, heading `.VnTimeH` gõ thường (`CéNG HßA X· HéI CHñ NGHÜA VIÖT NAM`), đoạn trộn run TNR Unicode + run `.VnTime` + run ASCII/email trong `.VnTime`.
- **Kỳ vọng:** decode TCVN3 → NFC; hai heading `.VnTimeH` thành chữ hoa đúng (`CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM`, `BÁO CÁO TỔNG KẾT CÔNG TÁC CHUYỂN ĐỔI SỐ NĂM 2026`); email/ASCII trong font legacy giữ nguyên; mọi font → TNR; `docDefaults`/style → TNR.
- **Issues:** `legacy-encoding:tcvn3`, `heading-font-case:vntimeh`, `legacy-fonts`, `docDefaults-legacy`.

### 02 — `02_vni_times` · VNI-Times trộn run Unicode và ASCII
- **Nguồn:** `docDefaults`/`Normal`/`Title` = `VNI-Times`; các câu VNI (`Tieáng Vieät`, `Coäng hoøa xaõ hoäi chuû nghóa Vieät Nam`, `Ñoäc laäp – Töï do – Haïnh phuùc`, `Thö vieän soá, thieát bò vaø ñoäi nguõ caùn boä`); đoạn trộn run VNI italic + run TNR Unicode + run `Q4/2026` trong VNI-Times.
- **Kỳ vọng:** decode VNI → tiếng Việt NFC; run Unicode/ASCII (`Q4/2026`) không bị đổi nội dung; font → TNR.
- **Issues:** `legacy-encoding:vni`, `legacy-fonts`, `mixed-runs`, `docDefaults-legacy`.

### 03 — `03_viqr_plain` · VIQR ASCII không có font legacy
- **Nguồn:** tiêu đề Arial `Tie^'ng Vie^.t`; câu VIQR trong TNR/Courier New (`Co^.ng ho`a xa~ ho^.i chu? nghi~a Vie^.t Nam`, `Cha`o mu+`ng ba.n dde^'n vo+'i ta`i lie^.u WordKey.`, `So^' ddie^.n thoa.i: 024 3826 1234`); một câu Unicode đúng sẵn.
- **Kỳ vọng:** nhận diện VIQR **không cần font hint**; text NFC; số điện thoại giữ nguyên; câu Unicode đúng giữ nguyên; font → TNR.
- **Issues:** `legacy-encoding:viqr`, `ascii-markers`, `mixed-runs`, `no-legacy-font-hint`.

### 04 — `04_viscii_legacy` · VISCII với font `VISCII 1.1` / `VISCII Times`
- **Nguồn:** tiêu đề `VISCII 1.1`, đoạn `VISCII Times` (kể cả italic), một đoạn TNR Unicode đúng; câu chỉ dùng byte VISCII ≥ 0xA0 để XML hợp lệ (`Tiªng Vi®t — Cµng hßa x· héi chñ nghÜa Vi®t Nam`, …).
- **Kỳ vọng:** decode VISCII → NFC; font → TNR; đoạn Unicode đúng giữ nguyên.
- **Ghi chú:** bảng VISCII đầy đủ có 38 ký tự dùng byte < 0xA0 (C0/C1) — xem `CODECS.md` §4.3; fixture này chưa bao phủ các ký tự đó.
- **Issues:** `legacy-encoding:viscii`, `legacy-fonts`, `mixed-runs`.

### 05 — `05_unicode_nfd` · Unicode NFD và thứ tự dấu sai, nhiều font
- **Nguồn:** 5 đoạn dùng NFD / `scramble_combining_order` (đảo dấu tổ hợp khác CCC) trên Calibri, Arial, Cambria, Times New Roman, Tahoma; đoạn cuối trộn 2 run khác font.
- **Kỳ vọng:** mọi text NFC (`expect_nfc: true`), giữ nguyên nội dung; font → TNR.
- **Issues:** `unicode-nfd`, `combining-order`, `mixed-fonts`.

### 06 — `06_mojibake_utf8_cp1252` · Mojibake UTF-8 đọc nhầm CP1252
- **Nguồn:** 6 câu mojibake trên Calibri, Arial, TNR, Cambria (`BÃ¡o cÃ¡o chuyá»ƒn Ä‘á»•i sá»‘`, `Tiáº¿ng Viá»‡t — Cá»™ng hÃ²a xÃ£ há»™i chá»§ nghÄ©a Viá»‡t Nam`, `HÃ  Ná»™i, ngÃ  y 26 thÃ¡ng 12 nÄƒm 2026`, …).
- **Kỳ vọng:** khôi phục đúng tiếng Việt NFC (kể cả `—` từ `â€”`); không còn `Tiáº¿ng`, `BÃ¡o`, `HÃ  Ná»™i`, `â€”`; font → TNR.
- **Ghi chú:** mọi byte UTF-8 của các câu này đều có trong CP1252 (không chứa `0x81 0x8D 0x8F 0x90 0x9D`).
- **Issues:** `mojibake:utf8-cp1252`, `mixed-fonts`, `no-legacy-font-hint`.

### 07 — `07_mixed_codecs` · Trộn 6 bảng mã trong một tài liệu
- **Nguồn:** tiêu đề TNR Unicode; 3 đoạn:
  1. TCVN3 (`.VnTime`) + TNR + VNI (`VNI-Times`, bold) + TNR + VIQR (Arial) trong cùng đoạn.
  2. VISCII (`VISCII 1.1`) + Calibri + mojibake + Calibri + TNR Unicode.
  3. VIQR (Courier New, câu số điện thoại) + Calibri + NFD đảo dấu (Cambria) + Calibri + Unicode (Tahoma).
- **Kỳ vọng:** phân tích **theo từng run**; tất cả về Unicode NFC + TNR; không còn surface lỗi (`Céng`, `Tieáng`, `Tie^'ng`, `Tiªng`, `Coäng`, …).
- **Issues:** `multi-codec`, `per-run-detection`, `mixed-fonts`, `same-paragraph-multi-codec`, `mojibake`, `unicode-nfd`.

### 08 — `08_theme_styles` · Font chỉ đến từ theme/styles
- **Nguồn:** phần lớn run **không có `rFonts` trực tiếp**: Title/Heading 1/Heading 2 dùng style theme; đoạn thường dùng `docDefaults`; 2 đoạn dùng theme trực tiếp (`asciiTheme="majorHAnsi"` / `minorHAnsi`); đoạn `Courier New` tường minh; đoạn `Intense Quote`; bảng style `Light Grid Accent 1` (ô không có font trực tiếp). Sau khi lưu, `theme1.xml` được đặt major = `Georgia`, minor = `Verdana` (chỉ `a:latin`).
- **Kỳ vọng:** chuẩn hóa `docDefaults`, style hierarchy, table style, xóa theme attr, `theme1.xml` major/minor latin/ea/cs = TNR; không còn Georgia/Verdana/Courier New trong khai báo font; nội dung giữ nguyên.
- **Issues:** `theme-fonts`, `style-fonts`, `table-style-theme`, `direct-theme-refs`.

### 09 — `09_story_parts` · Font rải khắp các story part
- **Nguồn:**
  - Header mặc định (Arial + TNR, size 9), footer có field PAGE/NUMPAGES (Calibri), first-page header (Tahoma, màu Word Blue), first-page footer (Arial italic).
  - Title Tahoma; đoạn Calibri có footnote (Arial); đoạn Arial italic có endnote (Cambria); comment của WordKey QA (Calibri) trên run Cambria; hyperlink `https://example.gov.vn` (Arial, style Hyperlink); textbox VML (`Garamond` bên trong, được chèn bằng raw XML); đoạn có `pPr/rPr` paragraph mark font Tahoma; ảnh PNG nhúng.
- **Kỳ vọng:** mọi text (header/footer/first-page, footnote, endnote, comment, textbox, hyperlink, body) → TNR; field `PAGE`/`NUMPAGES` giữ nguyên instruction; ảnh nhúng giữ nguyên byte; cấu trúc comment/footnote/endnote/shape còn đủ (Word: comments=1, footnotes=1, endnotes=1, shapes=1, inline=1, fields=2).
- **Issues:** `header-footer-fonts`, `first-page-header`, `footnote-fonts`, `endnote-fonts`, `comment-fonts`, `textbox-fonts`, `hyperlink-fonts`, `paragraph-mark-font`, `embedded-image`.

### 10 — `10_equations_symbols` · Công thức OMML + ký hiệu — ngoại lệ mặc định
- **Nguồn:** Title Arial; phương trình bậc hai OMML (`m:oMath`: phân thức, căn bậc hai, `m:sSup`, các `m:r` font Cambria Math); đoạn có `w:sym` Wingdings `F0FC` và Symbol `F061`; run ký tự PUA U+F0FC font Wingdings; 2 mục `List Bullet` (bullet `Symbol` mặc định của template); 2 mục numbering tùy chỉnh Wingdings `F0FC` (abstractNum 99/numId 99); đoạn kết luận Arial.
- **Kỳ vọng:** text thường → TNR; **giữ nguyên** Cambria Math trong `m:oMath`, run `w:sym` Wingdings/Symbol, run PUA Wingdings, font bullet `Symbol` và `Wingdings` trong `numbering.xml`. Validator audit: `Cambria Math (48)`, `Wingdings (6)`, `Symbol (2)` (không tính Symbol mặc định của numbering).
- **Issues:** `equation-omml`, `symbol-font-runs`, `numbering-bullet-fonts`, `mixed-fonts`.
- **Ghi chú:** đây là fixture duy nhất có `exceptions`; mọi fixture khác expected không được còn font ngoài TNR.

### 11 — `11_tables_tracked_fields` · Bảng, tracked changes, field, content control, list, ảnh
- **Nguồn:** Title Cambria; Heading 2 (không font trực tiếp → theme); bảng 5×4 style `Light Grid Accent 1`, ô gộp 4 cột ở hàng tiêu đề, header Arial/Calibri/Tahoma/Cambria, dữ liệu xen kẽ nhiều font; ảnh PNG; bookmark `TenSanPham` + `REF TenSanPham \h` (fldSimple) + `DATE \@ "dd/MM/yyyy"` + field phức `PAGE`; đoạn tracked changes: run gốc Arial, `w:ins` (Calibri), `w:del` chứa `w:delText` (Cambria); content control (`w:sdt`) Tahoma; 2 mục `List Number` (Arial, Calibri); đoạn cuối TNR italic.
- **Kỳ vọng:** mọi font → TNR (kể cả chữ trong `w:del`, `w:ins`, `w:sdt`, field result, numbering); **không đổi**: cấu trúc bảng/gộp ô, bookmark, `w:instrText`, `w:fldSimple/@w:instr`, metadata tracked changes, ảnh; Word: tables=1, inline=1, fields=3, revisions=2. Validator kiểm tra `w:tbl`, `w:ins`, `w:del`, `w:delText`, `w:fldSimple`, `w:instrText`, `w:sdt`, `w:bookmarkStart` và nội dung `REF TenSanPham`/`DATE`/`PAGE`.
- **Issues:** `table-style-fonts`, `merged-cells`, `tracked-changes`, `field-result-fonts`, `complex-field`, `content-control`, `numbered-list`, `embedded-image`.

### 12 — `12_english_in_legacy_fonts` · Tiếng Anh/ASCII trong font legacy (chống false-positive)
- **Nguồn:** Title `.VnTime` (`Invoice 2026-12-26`); các đoạn `VNI-Times`, `.VnArial`, TNR, Calibri chứa câu tiếng Anh, email, số điện thoại, mã `A1, B2, C3, a4, a5`.
- **Kỳ vọng:** **không giải mã** bất kỳ đoạn nào (nội dung giữ nguyên từng ký tự); chỉ đổi font legacy → TNR. Không có `expect_not_contains` vì không có surface lỗi.
- **Issues:** `legacy-fonts`, `ascii-only`, `false-positive-guard`.

### 13 — `13_already_clean` · Đã đúng chuẩn — no-op/idempotent
- **Nguồn:** được tạo giống hệt expected: `docDefaults`, `Normal`, `Title`, `Heading 1`, `Heading 2`, `List Bullet`, `List Number`, theme, numbering… đều đã là TNR; text Unicode NFC.
- **Kỳ vọng:** engine không thay đổi gì (nội dung, font, cấu trúc); validator kiểm tra source không còn khai báo font ngoài TNR nào; `expect_nfc` không đặt (không có gì để chuẩn hóa).
- **Issues:** `clean-noop`.

## 5. Ma trận bao phủ

| Loại lỗi / kỹ thuật | Fixture | Ghi chú |
|---|---|---|
| TCVN3/ABC (font thường) | 01, 07 | `.VnTime`, `.VnArial` |
| VnTimeH (heading chữ hoa) | 01 | `.VnTimeH` trên style Heading 1 |
| VNI | 02, 07, 12 (không decode) | VNI-Times |
| VIQR | 03, 07 | có và không có font legacy |
| VISCII | 04, 07 | chỉ byte ≥ 0xA0 |
| Unicode NFD | 05, 07 | nhiều font |
| Thứ tự dấu tổ hợp sai | 05, 07 | `scramble_combining_order` |
| Mojibake UTF-8↔CP1252 | 06, 07 | có `—` (`â€”`) |
| Trộn codec cùng đoạn | 07 | 5 codec trong 1 paragraph |
| Theme major/minor, styles, docDefaults | 01, 02, 08, 11 | theme Georgia/Verdana ở 08 |
| Table style, ô gộp | 08, 11 | `Light Grid Accent 1` |
| Header/footer mặc định + first-page | 09 | field PAGE/NUMPAGES |
| Footnote / endnote / comment | 09 | 1 mỗi loại |
| Textbox VML + hyperlink + paragraph mark | 09 | |
| Ảnh nhúng PNG | 09, 11 | kiểm tra hash byte-for-byte |
| OMML + Cambria Math | 10 | ngoại lệ |
| `w:sym` + run PUA + bullet Symbol/Wingdings | 10 | ngoại lệ (Symbol mặc định + Wingdings tùy chỉnh) |
| `w:ins` / `w:del` / `w:delText` | 11 | giữ metadata |
| Field đơn (REF, DATE) + phức (PAGE) + bookmark | 11 | giữ instruction |
| Content control `w:sdt` | 11 | |
| List Number | 11 | |
| Tiếng Anh trong font legacy | 12 | không decode |
| No-op / idempotent | 13 | |

### Khoảng trống (chưa có fixture — cần bổ sung ở M0.6/M1)

- **Chart** (`word/charts/chart*.xml` + embedded `.xlsx`) và **DrawingML shape text** (`wps:txbx`), **SmartArt** (`word/diagrams/*`), **WordArt**: `docx_kit.normalize_drawing_fonts` đã có nhưng chưa fixture nào chứa các part này.
- **Glossary document** (`word/glossary/document.xml`), **even-page header/footer**, textbox nằm trong header, shape có `mc:AlternateContent` (cả Choice + Fallback).
- **VISCII C0/C1** (`_xHHHH_` escape), **CP1258**, mojibake có byte CP1252 không định nghĩa.
- **Bảng lồng nhau**, bảng có style riêng đặt font, numbering có `lvlOverride`.
- **StylesWithEffects.xml đặc thù** (symbol/numbering trong part này): part đã có trong mọi template và được chuẩn hóa/audit như `styles.xml`, nhưng chưa có fixture riêng kiểm tra hành vi giữ symbol. Embedded font, `fontTable.xml`.
- **Trường hợp từ chối**: `.docm`, `.dot/.dotx/.dotm`, file mã hóa, có chữ ký số, ZIP hỏng, file quá lớn.
- **`.doc` nâng cao**: 3 fixture `.doc` hiện chỉ có văn bản (TCVN3/VnTimeH, NFD, tiếng Anh trong font legacy); chưa có `.doc` chứa bảng, ảnh, header/footer, footnote, field, tracked changes, công thức; chưa có fixture `.doc` mã hóa/macro/hỏng thật (chỉ CFB dựng tay trong `LegacyDocTests`).
- **File Word thật** do người dùng/Word tạo (rsid, `w14`, customXml phức tạp, comment threaded).
- **Đa ngôn ngữ/Unicode ngoài tiếng Việt** trộn trong tài liệu.

## 6. Validator tĩnh (`validate_fixtures.py`)

Với từng fixture (nguồn + golden):

1. **ZIP/XML:** `zipfile.testzip()` sạch; mọi part `.xml`/`.rels` parse được; mọi relationship nội bộ trỏ tới part tồn tại (bỏ qua `TargetMode="External"`).
2. **Văn bản:** nối `w:t`, `w:delText`, `a:t` của mọi part `word/document.xml`, header/footer, footnotes, endnotes, comments, glossary (và chart nếu có).
   - Tất cả `expect_contains` phải xuất hiện trong expected.
   - Không `expect_not_contains` nào còn trong expected.
   - Nếu `expect_nfc`: mọi text expected phải là NFC; **và** source phải thực sự có text phi-NFC (chống fixture rỗng nghĩa).
3. **Audit font expected:**
   - Phân loại từng `w:rFonts` theo ngữ cảnh: `math` (trong `m:oMath`/`m:oMathPara` → chỉ `Cambria Math`), `symbol` (font symbol trong document/header/… hoặc numbering → chỉ font trong danh sách symbol), còn lại `normal` (chỉ `Times New Roman`, đủ 4 slot, không theme attr).
   - `numbering.xml`/`styles.xml`/`stylesWithEffects.xml` không được tính là exception font (trừ khi là font symbol trong numbering).
   - `theme1.xml`: `majorFont`/`minorFont` `latin`/`ea`/`cs` phải là TNR.
   - Mọi `a:latin`, `a:ea`, `a:cs`, `a:sym` trong document/header/…/chart phải là TNR.
   - Không còn `asciiTheme`/`hAnsiTheme`/`eastAsiaTheme`/`cstheme` ở expected.
4. **Ngoại lệ:** fixture không khai báo `exceptions` → expected không được có exception font; fixture có `exceptions` (chỉ 10) → exception font phải nằm trong danh sách khai báo và phải tồn tại (không được rỗng).
5. **Source phải thực sự lỗi:** mọi fixture (trừ 13) phải có khai báo font ngoài TNR trong source; fixture 13 thì ngược lại — source phải sạch 100%.
6. **Part bảo toàn:** `word/media/*`, `word/embeddings/*`, `customXml/*` (và file xlsx đính kèm chart nếu có) phải giống nhau **byte-for-byte** giữa source và expected; expected không được thêm part bảo toàn mới.
7. **Kiểm tra đặc thù:**
   - 09: có `footnotes.xml`, `endnotes.xml`, `comments.xml`; có `footnoteReference`, `endnoteReference`, `commentReference`, `hyperlink`; ≥2 header + ≥2 footer; có media.
   - 10: có `m:oMath`, `w:sym`; numbering chứa `Wingdings` và `w:ascii="Symbol"`; expected còn `Cambria Math`.
   - 11: có `tbl`, `ins`, `del`, `delText`, `fldSimple`, `instrText`, `sdt`, `bookmarkStart`; lệnh field chứa `PAGE`, `REF TenSanPham`, `DATE`; có media.
   - 13: text expected còn đủ câu kiểm tra.
8. **Báo cáo:** `fixtures/validation-report.json` (schema 1, timestamp, tổng, passed/failed, chi tiết từng fixture: lỗi, font ngoài TNR ở source, exception font, contexts, độ dài text, số protected part).

Kết quả hiện tại: **13/13 PASS**. Source non-TNR counts (ví dụ): 01 = 66, 02 = 58, 03 = 30, 04 = 34, 05 = 42, 06 = 42, 07 = 70, 08 = 26, 09 = 106, 10 = 70, 11 = 146, 12 = 42, 13 = 0. Fixture 10 exception fonts: `Cambria Math (48)`, `Wingdings (6)`, `Symbol (2)`.

## 7. Smoke test Microsoft Word (`verify-with-word.ps1`)

- Mở Word ẩn (`Visible=false`), `DisplayAlerts=0`, `AutomationSecurity=ForceDisable`, mở từng file read-only, không convert (`Open(path, $false, $true, $false)`).
- Với mỗi file: đọc thống kê bằng COM (`ComputeStatistics` pages/characters/paragraphs, Comments, Footnotes, Endnotes, Shapes, InlineShapes, Tables, Fields, Revisions); fail nếu mở lỗi hoặc `characters <= 0`.
- Luôn `Close($false)`, `Quit()`, giải phóng COM, `GC.Collect()`.
- Ghi `fixtures/word-open-report.json` (Word version, timestamp, kết quả từng file).
- Kết quả 2026-12-26: **26/26 PASS**, Word **16.0**. Các chỉ số nổi bật:
  - 09 (source & expected): comments=1, footnotes=1, endnotes=1, shapes=1, inline=1, fields=2.
  - 11 (source & expected): tables=1, inline=1, fields=3, revisions=2.
  - 08: tables=1.
- **Hạn chế:** không kiểm tra trực quan rendering/định dạng hiển thị; source dùng font legacy không cài trên máy nên Word hiển thị font thay thế — dự kiến. Chưa có Word 2016/2019 khác để thử; chưa thử trên LibreOffice.

## 8. Thêm fixture mới (quy trình)

1. Thêm hàm `@fixture("14_...", "...", issues=[...], codecs=[...], exceptions=[], auto_fix=True, expect_contains=[...], expect_not_contains=[...], notes="...")` trong `generate_fixtures.py`; dùng `b.run` / `b.pair` cho text/font; raw XML qua `docx_kit` khi cần cấu trúc đặc biệt (ví dụ chart/SmartArt cần hàm mới trong `docx_kit.py`).
2. Nếu cần part mới: bổ sung helper zip-level trong `docx_kit.py` (content type override + relationship + part XML) và bảo đảm `normalize_docx_for_expected()` xử lý font trong part đó; thêm part vào regex của `validate_fixtures.py` nếu là story/DrawingML.
3. Chạy `generate_fixtures.py` → `validate_fixtures.py` → `verify-with-word.ps1`; sửa tới khi xanh.
4. Cập nhật bảng trong tài liệu này + `docs/PROGRESS.md` + `manifest` tự động.

## 9. Khuyến nghị so sánh golden khi viết engine C# (M1)

- **So sánh ngữ nghĩa**, không so byte ZIP (engine có thể ghi XML khác thứ tự attribute).
- Với mỗi fixture, kiểm tra:
  1. Tập part: giống golden (trừ part engine không tạo/không xóa được; ghi rõ nếu khác).
  2. Text run (kể cả notes/comments/textbox/chart): giống golden sau khi chuẩn hóa khoảng trắng XML (`xml:space`). **Khuyến nghị:** engine giữ nguyên ranh giới run như nguồn để test so theo từng run/text node; nếu engine tách/gộp run thì test so theo "văn bản hiển thị" của từng paragraph/story.
  3. NFC toàn bộ.
  4. Audit font giống validator: không font ngoài TNR trừ ngoại lệ; không theme attr; theme1 TNR; chart/DrawingML TNR.
  5. Field instruction, bookmark, `w:sym`, tracked-change metadata, `w:sdt` giữ nguyên; media/embeddings/customXml hash khớp.
  6. Chạy lần 2 trên output → không đổi gì (idempotent).
- Fixture 13 (no-op) là bài test idempotent tự nhiên: engine phải báo không có thay đổi (hoặc output tương đương ngữ nghĩa từng phần).

### Trạng thái đối chiếu engine M1 (2026-12-26)

- Thư viện test `tests/WordKey.Engine.Tests` (xUnit) gồm: vector codec (đối chiếu `vietnamese_codecs.py`), nhận diện text (font hint, mojibake, VIQR, NFD, chống dương tính giả), golden tích hợp 13 fixture, tùy chọn (override ngoại lệ, chọn codec/giữ nguyên, hậu tố, trùng tên), intake/từ chối file lỗi. Kết quả: **96/96 PASS**.
- `GoldenFixtureTests`: mỗi fixture được copy sang thư mục tạm, chạy `AnalyzeAsync` + `FixAsync`, rồi so với golden theo đúng các tiêu chí §9: tập/thứ tự entry ZIP, text từng part (`w:t`, `w:delText`, `a:t`), chữ ký khai báo font trong part engine xử lý, part ngoài phạm vi + part bảo toàn byte-for-byte, `expect_contains`/`not_contains`, NFC, audit font (fixture 10: `Cambria Math (48)`, `Wingdings (6)`, `Symbol (2)`), fingerprint cấu trúc (`instrText`, `fldSimple/@instr`, bookmark, metadata tracked changes, `delText`, `w:sym`), nguồn không đổi, không còn file tạm, chạy lần 2 no-op. Fixture 13 không tạo file output.
- Đối chiếu bổ sung ngoài xUnit (script tạm): 13/13 output khớp golden ở text + khai báo font + part rewrite (engine chỉ ghi đúng các part golden thay đổi); 12/12 output (fixture 01–12) mở sạch trong Word 16.0 qua COM, thống kê Word (pages/chars/tables/fields/revisions/…) trùng golden expected.
- Giới hạn: output được kiểm chứng bằng test nội bộ + Word COM, **chưa** có script Word cố định trong repo cho output engine (script hiện chỉ quét 26 fixture source/expected); chưa đối chiếu byte-for-byte XML (golden là ngữ nghĩa); chưa có fixture thật của người dùng.

## 10. Fixture `.doc` (Word 97–2003) — M4

| File | Nguồn `.docx` | Nội dung | Kỳ vọng khi sửa |
|---|---|---|---|
| `fixtures/legacy-doc/01_tcvn3_vntime.doc` | `01_tcvn3_vntime` | TCVN3/ABC (`.VnTime`, `.VnArial`, heading `.VnTimeH`) + font hỗn hợp | 6 run sửa (`Tcvn3` + `VnTimeH`), output `01_tcvn3_vntime_Unicode.docx`, phân tích lại sạch |
| `fixtures/legacy-doc/05_unicode_nfd.doc` | `05_unicode_nfd` | Unicode NFD/sai thứ tự dấu trên nhiều font | chuẩn hóa NFC, output `05_unicode_nfd_Unicode.docx`, phân tích lại sạch |
| `fixtures/legacy-doc/12_english_in_legacy_fonts.doc` | `12_english_in_legacy_fonts` | Tiếng Anh/ASCII trong font legacy (chống false-positive) | không giải mã nội dung, chỉ đổi font, output `12_english_in_legacy_fonts_Unicode.docx` |

- **Sinh tổng hợp:** `tools/fixtures/make_doc_fixtures.ps1` (Windows + Microsoft Word) chạy `dotnet run --project tools\fixtures\make_doc_fixtures -- <ids>`; tool mở `fixtures/source/<id>.docx` read-only ẩn rồi `SaveAs2(..., wdFormatDocument97=0)`. File `.doc` là nhị phân CFB/OLE, đã đánh dấu `*.doc binary` trong `.gitattributes`; không sửa tay.
- **Vì sao không có file expected `.docx`:** kết quả chuyển đổi `.doc` → `.docx` phụ thuộc phiên bản Microsoft Word (theme/style Word tự thêm), nên không thể có golden `.docx` cố định. Test kiểm chứng theo hành vi: `LegacyDocTests` (probe CFB/FIB, pipeline với converter giả, test Word thật tự bỏ qua nếu máy không có Word) + `LegacyDocAppTests` (UI với converter giả) + kiểm tra thủ công trên máy dev (Word 16.0: 3/3 fixture sửa được, output phân tích lại sạch, chạy lần 2 no-op). Validator Python `validate_fixtures.py` chỉ áp dụng cho 13 cặp `.docx`.
- **Chưa có fixture `.doc`** cho: ảnh, bảng, field, tracked changes, textbox, công thức, header/footer; `.doc` mã hóa/macro/hỏng thật (các ca này được test bằng CFB dựng tay trong `LegacyDocTests`).
- **Không đưa vào CI Linux:** các test cần Word thật tự bỏ qua khi `WordComDocConverter.IsAvailable == false` (Linux CI); test dùng converter giả chạy ở mọi nền tảng.
