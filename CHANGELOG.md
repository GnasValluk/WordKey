# Lịch sử thay đổi (Changelog)

Định dạng theo [Keep a Changelog](https://keepachangelog.com/vi/1.1.0/), phiên bản theo [SemVer](https://semver.org/lang/vi/).

## [1.1.0] — 2026-12-27

Hỗ trợ **`.doc` (Word 97–2003)** — hạng mục ưu tiên bắt buộc ngay sau bản phát hành đầu tiên (M4).

### Thêm mới

- **Engine xử lý `.doc`**: `WordKeyEngine` nhận `.doc` qua `ILegacyDocConverter`; mặc định `WordComDocConverter` dùng Microsoft Word cài trên máy (COM ẩn, chỉ đọc, tắt cảnh báo, không lưu ngược vào bản gốc) để chuyển sang `.docx` tạm rồi chạy cùng pipeline chuẩn hóa. Kết quả vẫn là tệp mới `ten_Unicode.docx` nằm cạnh `.doc` gốc (trùng tên → `ten_Unicode (2).docx`); bản gốc `.doc` không bao giờ bị sửa; thư mục chuyển đổi tạm bị xóa sau khi dùng.
- **Kiểm tra `.doc` trước khi chuyển đổi** (`LegacyDocProbe`): đọc CFB/OLE + FIB, từ chối tệp không phải `.doc` Word (`NotADocx`), tệp hỏng (`CorruptDocument`), tệp mã hóa/mật khẩu (`EncryptedDocument`), tệp chứa macro (`UnsupportedFormat`, tiêu đề UI `Tệp có macro (.doc)`). Không đưa tệp mã hóa/macro vào Microsoft Word.
- **Mã lỗi mới**: `ConverterUnavailable` (máy chưa cài Microsoft Word — UI gợi ý lưu thành `.docx`), `ConversionFailed` (chuyển đổi thất bại — có nút **Thử lại**).
- **UI hỗ trợ `.doc`**: picker lọc `*.docx`, `*.doc`; kéo thả tệp hoặc thư mục chứa `.doc`; panel chi tiết hiện ghi chú chuyển đổi trước khi sửa; kết quả có mục **LƯU Ý** ghi rõ tệp đã được chuyển bằng Microsoft Word; `.docm/.dot/.dotm/.dotx` vẫn là hàng lỗi; dòng nhắc đổi thành `Chỉ hỗ trợ .docx và .doc.`.
- **Fixture `.doc` tổng hợp**: `fixtures/legacy-doc/01_tcvn3_vntime.doc`, `05_unicode_nfd.doc`, `12_english_in_legacy_fonts.doc` (sinh từ fixture `.docx` bằng Word COM, `tools/fixtures/make_doc_fixtures.ps1` → `tools/fixtures/make_doc_fixtures/`).
- **Test**: `LegacyDocTests` (CFB/FIB dựng tay, converter giả cho toàn bộ pipeline/lỗi/hủy/dọn temp, test Word thật tự bỏ qua khi máy không có Word) và `LegacyDocAppTests` (luồng UI `.doc` với converter giả, chạy headless).

### Thay đổi

- Phiên bản ứng dụng `1.1.0`; `README.txt` trong zip và copy trong app cập nhật `.docx, .doc`.
- `tests/WordKey.Engine.Tests` bật `BuiltInComInteropSupport=true` để test Word COM thật; `fixtures/legacy-doc` được đánh dấu binary trong `.gitattributes`.

### Kiểm chứng

- Engine: **126/126 test** xUnit (gồm test Word thật trên máy dev với Word 16.0); App: **52/52 test** ViewModel; build 0 warning; `WordKey.exe --smoke-test` mã 0.
- Golden `.docx` vẫn **13/13**; `.doc` fixture 01/05/12 qua Word thật: sửa xong phân tích lại sạch, lần 2 no-op.

### Hạn chế đã biết

- `.doc` cần **Microsoft Word** cài trên máy để chuyển đổi; chưa có phương án thay thế (LibreOffice/thư viện thuần .NET) — máy không có Word sẽ báo `Cần Microsoft Word để chuyển .doc`.
- Chưa hỗ trợ `.docm`, `.dot`/`.dotm`/`.dotx`, thư mục đệ quy, CLI, preset/font khác, macOS/Linux.
- Kiểm chứng `.doc` mới trên **3 fixture tổng hợp** (văn bản, chưa có ảnh/bảng/field phức tạp/macro/mã hóa thật); chưa có tài liệu `.doc` thật của người dùng; chưa xem trực quan/in ấn; chưa thử Word 2016/2019.
- Tệp `.doc` sạch (không có gì để sửa) không tạo bản sao kết quả (D-014 vẫn là **đề xuất**, chờ người dùng xác nhận); cảnh báo chuyển đổi chỉ nằm trong `FixResult.Warnings`.
- Chưa ký số; chưa chọn giấy phép (D-012); chưa có installer/auto-update.

## [1.0.0] — 2026-12-26

Bản phát hành đầu tiên. Chỉ hỗ trợ **`.docx`**; **`.doc` là ưu tiên bắt buộc ngay sau bản này** (M4, xem `docs/PLAN.md`).

### Thêm mới

- **Ứng dụng desktop Windows** (Avalonia 11.3.24, .NET 10, MVVM): một màn hình, kéo thả tệp/thư mục `.docx` → phân tích tự động → xem chi tiết → **Sửa N tệp** → **Mở tệp** / **Mở thư mục**. Không dialog thừa, không gọi mạng.
- **Engine chuẩn hóa** (`src/WordKey.Engine`): nhận diện TCVN3/ABC (`.VnTime*`), VNI, VISCII, VIQR, Unicode NFD/sai thứ tự dấu, mojibake UTF-8 ↔ CP1252/CP1258; giải mã về Unicode NFC; chuẩn hóa font ở run, paragraph mark, styles, `docDefaults`, numbering, table styles, theme, header/footer (kể cả first-page), footnote, endnote, comment, textbox (VML + DrawingML), hyperlink, tracked changes, chart/diagram.
- **Ngoại lệ mặc định**: giữ Cambria Math (OMML) và font ký hiệu (Wingdings, Wingdings 2/3, Webdings, Symbol, Marlett, MT Extra) trong `w:sym`/run ký hiệu/bullet numbering; báo cáo rõ trong UI; có tùy chọn opt-in **Ghi đè ngoại lệ** (mặc định tắt).
- **Chọn bảng mã thủ công** cho từng run trong panel chi tiết (Tự động, 7 codec cụ thể, Giữ nguyên) kèm xem trước tức thời; run độ tin cậy thấp (`Cần chọn`) không bao giờ bị tự động sửa.
- **An toàn dữ liệu**: không bao giờ ghi đè bản gốc; tệp mới `ten_Unicode.docx` (trùng tên → `ten_Unicode (2).docx`); ghi tạm → xác minh (ZIP/entry, part bảo toàn, font audit, NFC, phát hiện lại, fingerprint cấu trúc, `OpenXmlValidator`) → công bố atomic.
- **Từ chối rõ ràng**: `.doc`, `.docm`, `.dotx`, tệp mã hóa/mật khẩu, chữ ký số, macro, ZIP hỏng/zip bomb; tệp khác (PDF, ảnh, `.txt`…) bị bỏ qua với dòng nhắc `Chỉ hỗ trợ .docx.`.
- **Giao diện tiếng Việt** theo `docs/UI_UX.md`: thương hiệu Word Blue, logo/icon riêng, trạng thái rỗng/đang xử lý/sẵn sàng/cần chọn/đã sửa/đã chuẩn/lỗi, hủy giữa chừng an toàn, lỗi một tệp không chặn tệp khác, phím tắt đầy đủ (Ctrl+O, Ctrl+Shift+O, F1, Esc, Delete, ↑/↓, Enter), nhớ kích thước/vị trí cửa sổ.
- **Đóng gói**: `tools/build/publish.ps1` → bản self-contained single-file `win-x64` (không cần cài .NET), zip + SHA-256; workflow `Release` cho tag `v*`.

### Kiểm chứng

- Engine: **108/108 test** xUnit (gồm 7 test chịu lỗi M3.3: tệp cắt cụt, XML hỏng, ZIP hỏng payload, 40 biến thể byte ngẫu nhiên — không rò rỉ exception lạ/file tạm); golden **13/13** fixture; `run-fixtures` 12 output + 1 no-op; Word COM (Word 16.0) mở sạch **26/26** fixture và **12/12** output engine, thống kê trùng golden.
- UI: **45/45 test** ViewModel; `WordKey.exe --smoke-test` mã 0; snapshot headless 8 trạng thái + cửa sổ 880×600.
- CI GitHub Actions: job engine, app, fixtures; publish release chạy `publish.ps1` và smoke-test bản publish.

### Hạn chế đã biết

- **Chưa ký số** tệp thực thi/installer → Windows SmartScreen có thể cảnh báo.
- Chưa hỗ trợ `.doc`, `.docm`, thư mục đệ quy, CLI, preset/font khác (M4 — `.doc` trước tiên).
- Toàn bộ kiểm chứng trên **13 fixture tổng hợp**; chưa có tài liệu Word thật của người dùng; chưa kiểm tra trực quan/in ấn trong Word (mới mở sạch + thống kê), chưa thử Word 2016/2019.
- Tệp đã đúng chuẩn không tạo bản sao `_Unicode` (D-014) vẫn là **đề xuất**, chờ người dùng xác nhận.
- Chưa kiểm thử bằng trình đọc màn hình thật, DPI 150/200% vật lý, hoặc drawer cho màn hình rất hẹp (MinWidth 880).
- Chưa chọn giấy phép mã nguồn; nguồn bảng mã cần rà soát pháp lý trước khi phát hành thương mại (D-012).
