# Kiến trúc WordKey

Cập nhật: 2026-12-27 · Trạng thái: engine M1 + UI M2 + phát hành M3 + `.doc` M4 (v1.1.0) đã hiện thực (`src/WordKey.Engine`, `src/WordKey.App`).

## 1. Nguyên tắc

1. **An toàn dữ liệu trước hết:** không ghi đè file gốc; chỉ sửa đúng những gì cần sửa; giữ nguyên mọi part không liên quan (byte-for-byte); lưu atomic; mở lại kiểm chứng trước khi công bố kết quả.
2. **Sửa tối thiểu, đúng chỗ:** thao tác trực tiếp trên ZIP/XML OOXML; không dựng lại tài liệu từ mô hình đối tượng cấp cao (tránh làm mất field, tracked changes, comment, theme, drawing…).
3. **Engine tách khỏi UI:** `WordKey.Engine` là thư viện .NET thuần, không phụ thuộc Avalonia; UI chỉ gọi API và hiển thị kết quả.
4. **Quy tắc là dữ liệu:** bảng mã, danh sách font ngoại lệ, preset, giới hạn an toàn nằm trong dữ liệu/cấu hình có thể kiểm thử.
5. **Định dạng cắm được:** `.docx` là pipeline chính; `.doc` (từ v1.1.0) đi qua bước tiền xử lý có kiểm soát (`LegacyDocProbe` + `ILegacyDocConverter`) rồi vào cùng pipeline OOXML; `.docm`/các định dạng khác để mở ở M4.
6. **Offline, không telemetry mặc định:** không gọi mạng, không tải file lên đâu.

## 2. Sơ đồ solution dự kiến (.NET 10)

```
WordKey.sln
├─ src/
│  ├─ WordKey.Engine/                 (net10.0, class library — không UI)
│  │  ├─ Codecs/                      bảng mã, decoder, VnTimeH, mojibake, NFC
│  │  ├─ Detection/                   analyzer theo run, scoring, confidence
│  │  ├─ Format/                      IDocumentFormat, DocxFormat (ZIP/XML), (M4) DocFormat, DocmFormat
│  │  ├─ Normalization/               text + font normalizers, exceptions
│  │  ├─ Verification/                Open XML validation + audit nội bộ
│  │  ├─ Saving/                      đặt tên, ghi atomic
│  │  └─ Models/                      DocumentIssue, RunDiagnosis, FixOptions, FixResult, ExceptionReport
│  └─ WordKey.App/                    (Avalonia 11, MVVM, net10.0-windows cho MVP)
│     ├─ Views/ ViewModels/ Styles/ Assets/ Services/
│     └─ Program.cs
├─ tests/
│  ├─ WordKey.Engine.Tests/           xUnit: codec vectors, detection, normalizer, golden integration
│  └─ WordKey.App.Tests/              xUnit: ViewModel/state tests
├─ tools/fixtures/                    (hiện có, Python — tham chiếu phát triển, không đóng gói)
└─ fixtures/                          source/, expected/, manifest.json
```

> Tên project/file có thể điều chỉnh nhẹ khi dựng M1; ranh giới `Engine` ↔ `App` và các lớp bên trong thì giữ.
> Hiện thực M4 `.doc`: `src/WordKey.Engine/Legacy/` (`ILegacyDocConverter`, `WordComDocConverter`, `LegacyDocProbe`); `WordKeyEngine` nhận `.doc`, chuyển đổi tạm trong `%TEMP%\WordKey\convert\<guid>\`, xác minh trên bản chuyển đổi (`OutputVerifier.Verify(temp, convertedDocxPath, …)`) rồi công bố `.docx` cạnh `.doc` gốc.

## 3. Pipeline xử lý một tài liệu

```
 ┌────────────┐   ┌──────────┐   ┌──────────┐   ┌──────────┐   ┌─────────┐   ┌──────────┐   ┌────────────┐
 │ 1. Intake  │ → │ 2. Read  │ → │ 3.Analyze│ → │ 4. Plan  │ → │ 5. Fix  │ → │ 6.Verify │ → │ 7. Save    │
 │ + Validate │   │   OOXML  │   │ per-run  │   │ (người   │   │ text +  │   │ reopen + │   │ atomic     │
 │            │   │          │   │          │   │  dùng)   │   │ fonts   │   │ audit    │   │ ten_Unicode│
 └────────────┘   └──────────┘   └──────────┘   └──────────┘   └─────────┘   └──────────┘   └────────────┘
```

1. **Intake & validate:** với `.docx`: kiểm tra phần mở rộng, magic bytes (`PK`), ZIP hợp lệ, có `[Content_Types].xml` và `word/document.xml`; từ chối `.docm`/`.dot`/`.dotm`/`.dotx`, file mã hóa (`EncryptedPackage`/`EncryptionInfo`), tài liệu có chữ ký số (`_xmlsignatures`), file quá lớn/zip bomb. Với `.doc` (từ v1.1.0): `LegacyDocProbe` đọc CFB/OLE + FIB để từ chối tệp không phải Word/hỏng/mã hóa/macro, sau đó `ILegacyDocConverter` (mặc định Microsoft Word COM) chuyển sang `.docx` tạm và pipeline tiếp tục như `.docx`; lỗi luôn báo theo đường dẫn `.doc` gốc. Lỗi theo từng file, không chặn batch.
2. **Read OOXML:** nạp các part cần thiết vào bộ nhớ có chọn lọc (document, styles, numbering, theme, settings, headers/footers, notes, comments, charts/drawings nếu có). Part không đụng tới được copy nguyên byte khi ghi.
3. **Analyze (từng run):** sinh `RunDiagnosis` cho mọi run text. Không sửa gì ở bước này.
4. **Plan / xác nhận:** với độ tin cậy cao → tự động chọn codec. Độ tin cậy thấp/mơ hồ → trạng thái "cần chọn" kèm danh sách codec ứng viên + xem trước; UI cho chọn inline (hoặc bỏ qua run đó). Người dùng có thể đổi codec bất kỳ run nào trước khi bấm sửa.
5. **Fix:** giải mã text (nếu cần), chuẩn hóa NFC, chuẩn hóa font toàn tài liệu (mục 5), giữ ngoại lệ (mục 6).
6. **Verify:** mở lại file kết quả trong bộ nhớ: ZIP/XML parse lại, `OpenXmlValidator` (Open XML SDK), audit nội bộ (không còn font ngoài đích trừ ngoại lệ; không còn văn bản lỗi ở các run đã sửa; mọi run đã NFC; số lượng part/media/relationship khớp; field instruction/bookmark/tracked-change metadata không đổi). Không đạt → hủy, báo lỗi, không ghi đè.
7. **Save:** ghi file tạm cùng thư mục đích → flush → đổi tên thành `ten_Unicode.docx` (nếu tồn tại → `ten_Unicode (2).docx`, …) → trả `FixResult` (đường dẫn, số thay đổi, ngoại lệ, cảnh báo).

## 4. Đơn vị văn bản & phạm vi giải mã

- **Run** (`w:r`): đơn vị phân tích cơ bản. Text của run = các `w:t` (kể cả trong `w:ins`, `w:hyperlink`, `w:fldSimple`, `w:sdt`, `w:smartTag`, `w:customXml`, textbox).
- **Không giải mã/không sửa nội dung:**
  - `w:instrText` (lệnh field), `w:fldSimple/@w:instr`, `w:fldChar` — giữ nguyên tuyệt đối.
  - `w:delText` (chữ đã xóa trong tracked changes): **chuẩn hóa font nhưng không viết lại nội dung** (chữ này không hiển thị; tránh thay đổi lịch sử không cần thiết). Ghi rõ để chốt ở M1.
  - `w:sym`, `w:tab`, `w:br`, `w:cr`, `w:noBreakHyphen`, `w:softHyphen`, ký tự vẽ shapes.
  - Run công thức OMML (`m:t`), run ký hiệu (font symbol) — chỉ giữ ngoại lệ.
- **Textbox/AlternateContent:** với `mc:AlternateContent` (ví dụ DrawingML shape chứa textbox + fallback VML), xử lý **cả** `mc:Choice` và `mc:Fallback` để hai biểu diễn luôn nhất quán.
- **Field result:** text trong kết quả field (`w:fldSimple` con, run giữa `separate`…`end`) được xử lý như text thường (giải mã nếu là legacy, chuẩn hóa font); lệnh field giữ nguyên.
- **Paragraph mark:** `w:pPr/w:rPr/w:rFonts` được chuẩn hóa (font của dấu đoạn văn, quan trọng với list/heading).
- **Nhiều run cùng codec:** có thể gom cụm run kề nhau cùng định dạng/cùng codec để tăng điểm tin cậy, nhưng quyết định vẫn ghi theo từng run và có thể ghi đè theo từng run.

## 5. Chuẩn hóa font — bản đồ đầy đủ

Nguyên tắc chung cho mọi `w:rFonts` **không thuộc ngoại lệ**:
- Xóa `w:asciiTheme`, `w:hAnsiTheme`, `w:eastAsiaTheme`, `w:cstheme`.
- Đặt `w:ascii`, `w:hAnsi`, `w:eastAsia`, `w:cs` = font đích (mặc định `Times New Roman`).
- Nếu phần tử chưa có `w:rFonts` mà font đến từ style/theme → không bắt buộc thêm vào từng run; chỉ cần chuẩn hóa style/docDefaults/theme (kết quả hiển thị đã đúng). Có thể thêm `rFonts` tường minh nếu cần chống tham chiếu theme còn sót — quyết định ở M1 dựa trên golden.

| # | Part / vị trí | Phần tử xử lý |
|---|---|---|
| 1 | `word/document.xml` | `w:r/w:rPr/w:rFonts`, `w:pPr/w:rPr/w:rFonts`, `w:rFonts` trong `w:ins`, `w:del`, `w:hyperlink`, `w:sdt`, `w:smartTag`, `w:customXml`, `w:fldSimple`, `w:txbxContent`, `mc:AlternateContent` (cả Choice/Fallback) |
| 2 | `word/styles.xml` | `w:docDefaults/w:rPrDefault/w:rPr/w:rFonts`; mọi `w:style/w:rPr/w:rFonts`; `w:style/w:pPr/w:rPr/w:rFonts`; bảng `w:style/w:tblStylePr/w:rPr/w:rFonts` |
| 3 | `word/numbering.xml` | `w:abstractNum/w:lvl/w:rPr/w:rFonts` (giữ nếu là font ký hiệu — bullet symbol), cả `w:lvlOverride` nếu có |
| 4 | `word/header*.xml`, `footer*.xml` | Toàn bộ như #1 (kể cả first-page, even-page) |
| 5 | `word/footnotes.xml`, `endnotes.xml` | Toàn bộ như #1 |
| 6 | `word/comments.xml`, `commentsExtended.xml` (nếu có) | Text run trong comment + reference (`w:rPr` của `commentReference`) |
| 7 | `word/glossary/document.xml` (nếu có) | Toàn bộ như #1 |
| 8 | `word/theme/theme1.xml` | `a:fontScheme/a:majorFont/{latin,ea,cs}`, `a:minorFont/{latin,ea,cs}` = font đích; giữ các script entry khác |
| 9 | `word/charts/chart*.xml` | `a:defRPr/a:latin|ea|cs|sym`, `a:rPr/a:latin|ea|cs|sym`, `a:latin|ea|cs|sym` trong `c:txPr`, axis titles, data labels → font đích |
| 10 | DrawingML trong document/header/… | `wps:rPr`/`a:rPr` → `a:latin`, `a:ea`, `a:cs`, `a:sym` typeface = font đích |
| 11 | SmartArt (`word/diagrams/data*.xml`) | Text run (`a:t` trong `dgm:t`) + `a:rPr/a:latin…` → font đích (chưa có fixture, M0.6) |
| 12 | Theme phụ / chart style / `stylesWithEffects.xml` | `stylesWithEffects.xml` xử lý như `styles.xml` (nếu có trong file) |
| 13 | `word/fontTable.xml` | Chỉ cập nhật khai báo font nếu cần (không bắt buộc; không xóa embed font lạ trong MVP — ghi nhận) |

**Lưu ý OOXML:** thứ tự phần tử trong `w:rPr` là schema-ordered; khi thêm `w:rFonts` mới phải chèn đúng vị trí (sau `w:rStyle`, trước `w:b`…). Khi xóa thuộc tính theme chỉ sửa attribute, không xóa phần tử. `w:sym` có `@w:font` riêng — không đổi.

## 6. Ngoại lệ mặc định

Nhận diện theo ngữ cảnh (không chỉ theo tên font):

| Ngữ cảnh | Dấu hiệu | Hành vi mặc định |
|---|---|---|
| Công thức OMML | `w:rFonts` nằm trong `m:oMath`/`m:oMathPara` (thường `m:r/w:rPr`), font `Cambria Math` | Giữ `Cambria Math` ở mọi slot hiện có; không đổi thành TNR |
| Ký hiệu `w:sym` | `w:sym/@w:font` + `w:rFonts` của run là font symbol | Giữ nguyên run, font, ký tự |
| Run ký hiệu trực tiếp | Run có font symbol và/hoặc ký tự trong vùng Private Use Area (U+F000–U+F0FF) với font symbol | Giữ nguyên |
| Bullet/numbering ký hiệu | `w:lvl/w:rPr/w:rFonts` dùng font symbol (ví dụ `Symbol` cho ``, `Wingdings` cho ``) | Giữ nguyên font của level đó |
| Tùy chọn ghi đè (opt-in) | `FixOptions.OverrideExceptions = true` (UI: tùy chọn ẩn, mặc định tắt) | Chuẩn hóa cả ngoại lệ về font đích; công thức vẫn giữ cấu trúc OMML nhưng đổi font về TNR |

Mọi ngoại lệ được thống kê vào `ExceptionReport` (loại, font, part, số lượng, vị trí đại diện) để UI hiển thị và người dùng quyết định ghi đè.

**Danh sách font ký hiệu mặc định:** `Wingdings`, `Wingdings 2`, `Wingdings 3`, `Webdings`, `Symbol`, `Marlett`, `MT Extra` (so khớp không phân biệt hoa thường, bỏ khoảng trắng thừa; có thể cấu hình).

## 7. Mô hình nhận diện (Analyzer)

Đầu vào: text surface của run + font hiệu dụng (từ `rFonts` run → `rStyle` → paragraph style → table style → `docDefaults` → theme; tính theo chuỗi kế thừa). Với mỗi codec ứng viên, thử giải mã và chấm điểm.

**Tín hiệu:**
1. **Gợi ý font legacy** (chuẩn hóa tên, bỏ khoảng trắng/hoa thường):
   - `.VnTime`, `.VnArial`, `.VnTimes`, `.VnCourier`, `.VnHelvet`, `.VnTahoma`… (họ ABC/TCVN3) → `tcvn3`.
   - Tên kết thúc bằng `H` (`.VnTimeH`, `.VnArialH`…) → `tcvn3` + chế độ chữ hoa VnTimeH.
   - `VNI-Times`, `VNI-Arial`, `VNI-…` → `vni`.
   - `VISCII…` → `viscii`.
2. **Chấm điểm tiếng Việt sau giải mã:** tỷ lệ âm tiết hợp lệ, tần suất tổ hợp chữ+dấu hợp lệ, phạt ký tự lạ/không ghép được, phạt chuỗi trông như tiếng Anh bị "bẻ dấu". So sánh điểm giữa các codec; tỷ lệ run ASCII thuần không được tính là tiếng Việt.
3. **Mẫu đặc trưng không cần font:**
   - **Mojibake UTF-8↔CP1252:** các cụm `Ã`, `Â`, `áº`, `á»`, `á»‡`, `â€”`, `â€“`, `Æ°`, `Æ¡`…; thử `undo_mojibake` rồi chấm điểm tiếng Việt; chỉ nhận khi giải mã ra chuỗi tiếng Việt hợp lệ. Hỗ trợ thêm CP1258 (tiếng Việt 8-bit) ở mức thử nghiệm.
   - **NFD / thứ tự dấu:** chuỗi có dấu tổ hợp (U+0300–U+0363) → NFC; nếu thứ tự dấu sai, NFC vẫn xử lý được khi các dấu cùng khối; trường hợp dấu không chuẩn hóa được theo NFC thì dùng bảng sắp xếp lại dấu (canonical ordering) trước/như là một phần của chuẩn hóa.
   - **VIQR:** cụm ASCII `^ ( + ` ' . ~ ?` gắn sau nguyên âm + quy tắc `dd`/`DD`; thử decode rồi chấm điểm; loại trừ nếu kết quả không phải tiếng Việt hợp lệ hoặc tỷ lệ "dấu" quá thấp.
   - **VISCII trong vùng điều khiển:** engine đọc theo bảng byte đầy đủ; text đã là Unicode surface có ký tự C0/C1 lạ chỉ được coi là VISCII khi font gợi ý VISCII (tránh nhầm với điều khiển XML).
4. **ASCII/không dấu:** nếu run chỉ gồm ASCII in được, không có dấu hiệu mojibake/VIQR → **không giải mã**; chỉ chuẩn hóa font.

**Kết quả `RunDiagnosis`:** `Kind` (Clean / LegacyCodec / Mojibake / Nfd / Ambiguous / Unsupported), `Codec`, `Confidence` (0–1), `Reason`, `PreviewBefore/After`, `FontHint`. Chỉ auto-fix khi `Confidence ≥ ngưỡng` (đề xuất 0.85–0.90, tinh chỉnh bằng fixture 03/06/12); dưới ngưỡng → trạng thái cần người dùng chọn.

## 8. Mô hình API dự kiến (C#)

```csharp
public sealed record FixOptions(
    NormalizationPreset Preset,          // default: Unicode NFC + Times New Roman
    bool OverrideExceptions = false,     // opt-in ghi đè Cambria Math / font ký hiệu
    CodecSelection? ManualCodec = null,  // ghi đè theo run/đoạn khi người dùng chọn
    string OutputSuffix = "_Unicode");

public interface IDocumentAnalyzer {
    Task<DocumentAnalysis> AnalyzeAsync(string path, AnalyzeOptions options, CancellationToken ct);
}

public interface IDocumentFixer {
    Task<FixResult> FixAsync(string path, FixOptions options, CancellationToken ct);
}

// M4: IDocumentFormat { bool CanHandle(...); DocumentModel Read(...); void Write(...); }
```

`DocumentAnalysis` chứa danh sách `FileDiagnosis` (mỗi file: trạng thái, tập codec phát hiện, số run cần sửa, run cần chọn thủ công, ngoại lệ, lỗi). `FixResult` chứa đường dẫn kết quả, `Changed`, thống kê (run đã sửa, font đã đổi, ngoại lệ giữ lại), cảnh báo.

## 9. Ghi file & xác minh

- **Tên:** `Path.GetFileNameWithoutExtension(src) + "_Unicode" + ".docx"`; nếu tồn tại → thêm ` (2)`, ` (3)`…; kiểm tra tồn tại ngay trước khi đổi tên; tạo bằng `FileMode.CreateNew` để tránh ghi đè.
- **Atomic:** ghi file tạm trong cùng thư mục đích (`~wordkey-<guid>.tmp`), đóng/flush, xác minh trên file tạm, rồi `File.Move(tmp, final)` (cùng volume); lỗi → xóa tmp. Không ghi đè file nguồn dù người dùng đặt tên gì.
- **Bảo toàn part:** các entry ZIP không sửa được copy nguyên byte; entry đã sửa được ghi lại từ XML (giữ khai báo namespace/encoding). Không thêm/xóa relationship trừ khi cần. Media, embedding, customXml, docProps giữ nguyên.
- **Xác minh:** (a) ZIP đọc lại được; (b) XML well-formed; (c) Open XML SDK `OpenXmlValidator` không lỗi cấu trúc nghiêm trọng; (d) audit font: mọi `w:rFonts` thường = TNR, không còn theme attr, theme1 latin/ea/cs = TNR, math = Cambria Math, symbol thuộc danh sách; (e) mọi run đã xử lý là NFC và không còn surface lỗi đã biết; (f) field instructions, bookmark, `w:sym`, tracked-change metadata khớp trước/sau; (g) media/relationship hash khớp.

## 10. Hiệu năng & an toàn

- Đọc ZIP theo entry (không giải nén toàn bộ nếu không cần); xử lý XML streaming hoặc DOM có giới hạn kích thước; ước lượng file lớn (vài chục MB) vẫn trong bộ nhớ vài trăm MB — đo ở M3.
- Batch: xử lý tuần tự hoặc song song có giới hạn (2–4 luồng), báo tiến trình theo file, hủy mềm giữa các file.
- Giới hạn: từ chối file có entry nén bất thường (tỷ lệ nén/tổng kích thước giải nén > ngưỡng), số part quá lớn, XML quá lớn; timeout mềm cho file lỗi.
- Không chạy macro, không tải mạng, không ghi log nội dung tài liệu.

## 11. Chiến lược kiểm thử

| Tầng | Công cụ | Nội dung |
|---|---|---|
| Unit codec | xUnit | Test vector từ `vietnamese_codecs.py` self-test + các ca biên (chữ hoa, VnTimeH, VNI 2 byte, VISCII controls, VIQR, mojibake, NFD) |
| Unit detection | xUnit | Dòng/run tiếng Việt/Anh/số/email cho từng codec; ngưỡng tin cậy; không decode tiếng Anh |
| Golden integration | xUnit + `fixtures/` | Với mỗi fixture: chạy engine trên `source/<id>.docx`, so với `expected/<id>.docx` theo text/NFC/font/ngoại lệ/part bảo toàn/cấu trúc đặc thù; chạy lại lần 2 kiểm tra idempotent |
| Static validation | `validate_fixtures.py` | Giữ fixture luôn hợp lệ khi thêm/sửa |
| Word smoke | `verify-with-word.ps1` | Mở sạch 26 file trong Word thật (Windows); sau này mở cả output của engine |
| UI | xUnit ViewModel + kiểm thủ công | Trạng thái màn hình, batch, lỗi, hủy, chọn codec |
| Hiệu năng | Benchmark | File lớn, batch nhiều file (M3) |

## 12. Mở rộng tương lai

- **Preset/font:** `NormalizationPreset { TargetFont, NormalizeToNfc, ExceptionPolicy, … }`; UI/tùy chọn đọc từ danh sách preset. Mọi chỗ trong engine dùng `preset.TargetFont` thay vì hằng số `Times New Roman`.
- **Định dạng:** `.doc` (từ v1.1.0) dùng `LegacyDocProbe` (CFB/FIB) + `ILegacyDocConverter`/`WordComDocConverter` (Microsoft Word COM, chuyển sang `.docx` tạm rồi chạy pipeline OOXML; kết quả `ten_Unicode.docx` cạnh `.doc`, cảnh báo trong `FixResult.Warnings`). Chưa có backend đọc/ghi nhị phân thuần .NET hay LibreOffice; `.docm`/`.dotx` vẫn mở.
- **CLI:** cùng engine, thêm project `WordKey.Cli` ở M4 cho batch/tự động hóa.
- **Đa nền tảng:** Avalonia hỗ trợ sẵn; thay phần kiểm chứng Word COM bằng validator nội bộ/LibreOffice headless; kiểm tra font hệ thống không có Times New Roman (Linux) — chỉ ảnh hưởng hiển thị, không ảnh hưởng việc ghi tên font.

## 13. Điểm cần chốt khi triển khai M1

- Ngưỡng tin cậy cụ thể cho từng codec (hiệu chỉnh bằng fixture 03, 06, 12).
- Có thêm `w:rFonts` tường minh cho mọi run hay chỉ chuẩn hóa style/theme (ảnh hưởng kích thước file; golden hiện chuẩn hóa cả style/theme/docDefaults).
- Xử lý text trong `w:delText` (đề xuất: chỉ đổi font, không giải mã).
- Xử lý `stylesWithEffects.xml`, `fontTable.xml`, embedded font, theme script entries.
- Có cần chuẩn hóa `w:lang` (ví dụ `w:lang w:val="vi-VN"`) không — chưa nằm trong yêu cầu; cân nhắc ở M1/M4.
