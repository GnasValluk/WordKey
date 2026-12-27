# Kế hoạch phát triển WordKey

Cập nhật: 2026-12-27 · Trạng thái tổng: **M0 xong phần chính (còn fixture bổ sung M0.6); M1 hoàn tất (engine .NET 10 + 126 test xanh, golden 13/13, CP1258, script Word output, CI); M2 hoàn tất (Avalonia 11 + MVVM, 52 test ViewModel xanh, snapshot headless 8 trạng thái, `--smoke-test` mã 0); M3 phần chính xong (v1.0.0/v1.1.0 portable win-x64 chưa ký số, zip + SHA-256, GitHub Release, `release.yml`, test chịu lỗi, benchmark); M4 `.doc` HOÀN TẤT (v1.1.0, qua Microsoft Word COM + probe CFB/FIB) — còn `.docm`, đệ quy/CLI, preset khác, macOS/Linux**

## 1. Mục tiêu sản phẩm

WordKey là ứng dụng desktop giúp người dùng Việt Nam:

1. Kéo thả một hoặc nhiều file Word vào app.
2. App tự phân tích lỗi font/bảng mã theo từng run, hiển thị rõ vấn đề và độ tin cậy.
3. Người dùng bấm **một nút duy nhất** để sửa toàn bộ, nhận file mới `ten_Unicode.docx` (không ghi đè bản gốc), rồi mở file hoặc thư mục ngay.

Giá trị cốt lõi: **đúng** (không làm hỏng văn bản sạch, giữ công thức/ký hiệu), **an toàn** (không ghi đè, lưu atomic, kiểm chứng sau khi sửa), **nhanh & dễ dùng** (một màn hình, một CTA).

## 2. Phạm vi

### Trong phạm vi MVP (bản phát hành đầu tiên)

- Nền tảng: **Windows 10 22H2 / 11 x64**, chạy offline.
- Định dạng: **`.docx`** (WordprocessingML) và từ **v1.1.0** là **`.doc`** (Word 97–2003, chuyển sang `.docx` bằng Microsoft Word trên máy sau khi kiểm tra CFB/FIB; kết quả lưu `ten_Unicode.docx` cạnh bản gốc). Từ chối rõ ràng, không sửa: `.docm`, `.dot`/`.dotm`/`.dotx`, file mã hóa/mật khẩu, tài liệu có chữ ký số, tệp `.doc` chứa macro, PDF, Excel, PowerPoint.
- Đích chuẩn hóa mặc định: **Unicode NFC + Times New Roman**; kiến trúc cho phép preset/font khác về sau.
- Bảng mã xử lý:
  - Legacy có gợi ý font: **TCVN3/ABC** (`.VnTime`, `.VnArial`, `.VnTimeH`, …), **VNI** (`VNI-Times`, …), **VISCII** (`VISCII 1.1`, `VISCII Times`, …).
  - Không phụ thuộc font: **VIQR** (ASCII), **Unicode NFD / sai thứ tự dấu tổ hợp**, **mojibake UTF-8 ↔ CP1252/CP1258**.
- Chuẩn hóa font ở mọi nơi: run, paragraph mark `rPr`, styles (kể cả style ẩn/không dùng), numbering, table styles, `docDefaults`, theme major/minor, header/footer (kể cả first-page/even-page), footnote, endnote, comment, textbox (VML + DrawingML), hyperlink, tracked changes `w:ins`/`w:del`, DrawingML/chart text.
- Ngoại lệ mặc định: **Cambria Math** (OMML), font ký hiệu (`Wingdings`, `Wingdings 2/3`, `Webdings`, `Symbol`, `Marlett`, `MT Extra`) trong `w:sym`, run ký hiệu, bullet numbering. Báo cáo ngoại lệ; có opt-in ghi đè.
- Batch drag & drop, phát hiện trùng tên, chọn codec thủ công cho run/đoạn có độ tin cậy thấp.
- Lưu file mới `ten_Unicode.docx` (trùng tên → `ten_Unicode (2).docx`), ghi atomic, không bao giờ sửa file gốc.
- UI tiếng Việt theo `docs/UI_UX.md`, logo Office-style màu Word Blue.
- Đóng gói: Velopack hoặc MSIX có ký số; auto-update (có thể bật sau bản đầu nếu chưa kịp ký).

### Ngoài phạm vi MVP (một số thuộc M4)

- `.doc` đã xong ở v1.1.0 (M4 ưu tiên 1). Còn lại: `.docm`, `.dotx`, thư mục đệ quy, CLI (M4).
- macOS/Linux: sau M4.
- OCR, sửa chính tả, dịch, so sánh văn bản, chỉnh sửa nội dung.
- Xử lý ảnh scan/PDF, email `.msg`, Excel/PowerPoint.
- Đồng bộ cloud, cộng tác nhiều người.

## 3. Lộ trình

Tổng ước tính MVP: **~2,5–3,5 tuần** (1 lập trình viên, full-time). Dev có thể chạy song song tooling/fixture với engine.

### M0 — Khóa quy tắc & fixtures (1–2 ngày) — gần xong

Mục tiêu: có "hợp đồng" rõ ràng cho engine trước khi viết code .NET; có dữ liệu test tổng hợp cho mọi loại lỗi.

| # | Hạng mục | Trạng thái |
|---|---|---|
| M0.1 | Chốt quy tắc chuẩn hóa, ngoại lệ, quy ước đặt tên/lưu file, UI | Xong (DECISIONS) |
| M0.2 | Bảng ánh xạ 134 ký tự TCVN3/VNI/VISCII/VIQR + codec tham chiếu Python + self-test | Xong |
| M0.3 | Bộ sinh fixture `.docx` (source + golden) và `fixtures/manifest.json` 13 fixture | Xong |
| M0.4 | Validator tĩnh (`validate_fixtures.py`) + smoke test Word COM (`verify-with-word.ps1`) | Xong — 13/13 PASS, 26/26 Word mở sạch |
| M0.5 | Tài liệu: README, AGENTS, PLAN, PROGRESS, DECISIONS, ARCHITECTURE, CODECS, FIXTURES, UI_UX, .gitignore | Xong |
| M0.6 | Bổ sung fixture còn thiếu: chart/DrawingML text, SmartArt, glossary, theme phụ/even-page header, `.docx` thực tế từ Word | **Còn lại** (có thể làm song song M1) |
| M0.7 | Cài .NET 10 SDK | Xong (10.0.405) |

**Tiêu chí nghiệm thu M0:** 100% fixture source/expected mở sạch trong Word; validator xanh; mỗi loại lỗi trong phạm vi MVP có ít nhất một fixture và một kỳ vọng rõ ràng; tài liệu đủ để agent/người mới tiếp quản.

### M1 — Core engine (4–6 ngày) — ✅ xong

Mục tiêu: thư viện `WordKey.Engine` (net10.0) xử lý toàn bộ pipeline trên `.docx`, không UI.
Hiện trạng 2026-12-26: engine + test đã có (**101/101 PASS**, golden 13/13, Word COM output 12/12);
CP1258, CI (`ci.yml`), script Word cho output (`verify-engine-outputs-with-word.ps1`) đã xong.
M0.6 (fixture bổ sung) vẫn để mở, không chặn M2.

| # | Hạng mục | Chi tiết |
|---|---|---|
| M1.1 | Dựng solution + projects + CI cơ bản | `WordKey.Engine`, `WordKey.App`, `WordKey.Engine.Tests`; xUnit; `dotnet test` xanh |
| M1.2 | Codec & bảng mã | Port `vn_legacy_tables.json`; decode TCVN3/VNI/VISCII/VIQR → NFC; VnTimeH uppercase; mojibake UTF-8↔CP1252/CP1258; NFD/combining order. Test vector khớp `vietnamese_codecs.py` |
| M1.3 | Intake & validate | Mở ZIP, kiểm tra OOXML, từ chối `.doc/.docm/encrypted/signed` với thông báo rõ; giới hạn an toàn (zip bomb, part lạ) |
| M1.4 | Analyzer theo run | Gợi ý font legacy + chấm điểm tiếng Việt + phát hiện mojibake/NFD/VIQR; ngưỡng tin cậy; `RunIssue` + `Confidence`; không decode văn bản sạch/tiếng Anh (fixture 12) |
| M1.5 | Normalizer font | Mọi vị trí font: run, `pPr/rPr`, styles, `docDefaults`, numbering, table style, theme, header/footer, notes, comments, textbox, hyperlink, DrawingML/chart; giữ ngoại lệ; xóa theme attr |
| M1.6 | Ghi & xác minh | Ghi đè text đã decode, thay font, giữ nguyên mọi part không đụng tới; mở lại kiểm chứng (Open XML SDK `OpenXmlValidator` + audit nội bộ); lưu atomic `ten_Unicode.docx`; không ghi đè |
| M1.7 | Kết nối fixtures | Test engine trên 13 cặp source→expected: văn bản, NFC, font, ngoại lệ, part bảo toàn; chạy Word COM như test thủ công/CI Windows |
| M1.8 | API công khai | `DocumentAnalyzer`, `DocumentFixer`, `FixOptions` (preset, exceptions override, naming); bất biến (immutable) kết quả để UI dùng |

**Tiêu chí nghiệm thu M1:** engine xử lý đúng cả 13 fixture (text + font + ngoại lệ); idempotent (chạy lại trên output không đổi gì); không sửa file gốc; file kết quả mở sạch trong Word; unit test coverage phần codec/analyzer cao.

### M2 — Giao diện desktop Windows (4–6 ngày) — ✅ xong (D-014 vẫn đề xuất)

Mục tiêu: app Avalonia 11 hoàn chỉnh theo `docs/UI_UX.md`, dùng engine M1.
Hiện trạng 2026-12-26: `src/WordKey.App` + `tests/WordKey.App.Tests` (**45/45 PASS**), build 0 warning,
`WordKey.exe --smoke-test` mã 0, snapshot headless 8 trạng thái + 880×600 đã xem xét; chưa có file Word thật của người dùng.

| # | Hạng mục | Trạng thái | Chi tiết |
|---|---|---|---|
| M2.1 | Khung app + design system | ✅ | Theme token Word Blue (`Styles/Theme.axaml`), Segoe UI Variable, logo/icon SVG+ICO (`tools/branding/generate_icons.py` → `assets/branding`, `src/WordKey.App/Assets`) |
| M2.2 | Màn hình chính | ✅ | Vùng kéo thả (viền nét đứt), danh sách file, badge trạng thái, CTA duy nhất `Sửa N tệp`, trạng thái rỗng/đang xử lý/lỗi/thành công |
| M2.3 | Phân tích tự động + chi tiết | ✅ | Phân tích tuần tự có `CancellationToken` theo item, xóa khi đang phân tích hủy; panel chi tiết: vấn đề, run/đoạn, codec, độ tin cậy, ngoại lệ |
| M2.4 | Sửa & kết quả | ✅ | Tiến trình theo file, kết quả từng file (đã sửa/lỗi/chuẩn), CTA `Mở tệp`/`Mở thư mục` + phụ, xử lý trùng tên, bản gốc giữ nguyên |
| M2.5 | Tương tác nâng cao | ✅ | Chọn codec thủ công cho từng run (kể cả khi độ tin cậy thấp), opt-in ghi đè ngoại lệ (mặc định tắt), kéo thả file/thư mục, phím tắt, ghi nhớ cửa sổ |
| M2.6 | Trạng thái lỗi & biên | ✅ | File bị khóa/đang mở, `.docm/.dot/.dotm/.dotx` thành hàng lỗi, `.pdf`/`.txt` bỏ qua + hint 3 giây, hủy giữa chừng, lỗi một file không chặn file khác, copy ngắn gọn. (Từ v1.1.0: `.doc` được xử lý, không còn là hàng lỗi; `.doc` có macro hoặc máy thiếu Word thành hàng lỗi có lý do.) |
| M2.7 | Đa ngôn ngữ (chuẩn bị) | 🟡 Một phần | Nhãn codec + copy lỗi tập trung (`CodecCatalog`, `ErrorMessages`); copy còn lại nằm trực tiếp trong XAML; chưa có `resx`/JSON — đủ cho MVP tiếng Việt |

**Tiêu chí nghiệm thu M2:** quy trình "thả → xem → một click → mở file" mượt, không nhấp nháy/không chặn UI; không có dialog thừa; UI đúng thương hiệu; test thủ công với 13 fixture và vài file Word thật do người dùng cung cấp sau này.
Đã kiểm chứng: 45 test ViewModel (engine thật trên bản sao fixture + fake shell/cancel/lỗi), `--smoke-test`, snapshot headless. Chưa kiểm chứng: file Word thật của người dùng, trình đọc màn hình thật, DPI 150/200% trên màn hình vật lý (xem `docs/PROGRESS.md`).

### M3 — Gia cố & phát hành (3–5 ngày) — 🟡 phần chính xong (v1.0.0 chưa ký số)

| # | Hạng mục | Trạng thái | Chi tiết |
|---|---|---|---|
| M3.1 | Hiệu năng & bộ nhớ | 🟡 | Đo 1 lần (máy dev, tài liệu tổng hợp 3.007 đoạn, 42 KB, không ảnh): Analyze 659 ms, Fix 3.105 ms, lần 2 212 ms. Chưa đo tài liệu lớn có ảnh / batch hàng chục tệp; chưa tối ưu thêm |
| M3.2 | Bảo mật & an toàn file | ✅ | Không thực thi macro, không ghi đè, kiểm tra đường dẫn, giới hạn zip bomb (D-015), offline hoàn toàn; test byte ngẫu nhiên/XML hỏng/payload ZIP hỏng |
| M3.3 | Fuzz/hồi quy | 🟡 | 7 test chịu lỗi (`RobustnessTests`): tệp cắt cụt, XML hỏng, payload ZIP hỏng, 40 biến thể lật byte; chưa fuzz có hệ thống/Unicode lạ chuyên sâu |
| M3.4 | Đóng gói & ký số | 🟡 | Publish self-contained single-file win-x64 (47.3 MB) + zip (41.9 MB) + SHA-256 + `--smoke-test` trên bản publish; **chưa ký số**, chưa có installer/MSIX/Velopack/auto-update (cần chứng chỉ) |
| M3.5 | Thử nghiệm Word thật | 🟡 | Word 16.0 mở sạch 26/26 fixture + 12/12 output engine, thống kê trùng golden; chưa kiểm tra trực quan/in ấn/Word 2016/2019 |
| M3.6 | Tài liệu người dùng | ✅ | Phím tắt + giới thiệu trong app, README, `CHANGELOG.md`, `docs/releases/v1.0.0.md`, `README.txt` trong zip; chưa có trang giới thiệu riêng |
| M3.7 | Phát hành v1.0 | ✅ | GitHub Release `v1.0.0` kèm zip + `.sha256`; workflow `release.yml` tái lập từ tag; `v1.1.0` (M4 `.doc`) phát hành qua cùng quy trình |

**Tiêu chí nghiệm thu M3:** bản cài chạy trên máy sạch Windows 10 22H2/11; không lỗi blocker/major; thời gian xử lý file điển hình ở mức chấp nhận được; đã ký số.

### Phát hành đầu tiên (v1.0) — xong M0–M3

### M4 — Ngay sau phát hành đầu tiên (bắt buộc, theo thứ tự)

> **`.doc` (Word 97–2003 nhị phân) PHẢI được triển khai ngay sau bản phát hành đầu tiên.** Đây là ưu tiên số 1 của M4, không chờ gom chung với các hạng mục khác. Lý do: người dùng Việt Nam còn nhiều tài liệu `.doc` cũ dùng font TCVN3/VNI.
> **Trạng thái 2026-12-27:** ưu tiên 1 (`.doc`) đã xong và phát hành **v1.1.0** (D-022): engine kiểm tra CFB/FIB, chuyển `.doc` → `.docx` tạm bằng Microsoft Word COM (ẩn, chỉ đọc), chạy cùng pipeline, lưu `ten_Unicode.docx` cạnh bản gốc; UI nhận `.doc`; 3 fixture `.doc` tổng hợp; 126 test engine + 52 test app. Các ưu tiên 2–6 còn lại.

| Ưu tiên | Hạng mục | Trạng thái | Ghi chú kỹ thuật |
|---|---|---|---|
| 1 | **`.doc`** | ✅ **Xong (v1.1.0)** | Chọn phương án **chuyển đổi có kiểm soát sang `.docx` qua Microsoft Word COM** (không đọc/ghi nhị phân trực tiếp): `LegacyDocProbe` kiểm tra CFB/FIB, từ chối `.doc` không phải Word/hỏng/mã hóa/macro trước khi chuyển; `ILegacyDocConverter` + `WordComDocConverter`; kết quả `ten_Unicode.docx` cạnh `.doc`, cảnh báo chuyển đổi trong `Warnings`; UI báo lỗi rõ khi máy thiếu Word. Hạn chế: cần Microsoft Word trên máy; chưa có converter thay thế |
| 2 | `.docm` | ⬜ Chưa làm | Như `.docx` nhưng giữ `vbaProject.bin`; cảnh báo bảo mật, không chạy macro |
| 3 | Thư mục đệ quy + CLI | ⬜ Chưa làm | `wordkey fix <path> --recursive --preset unicode-tnr` cho tự động hóa/tích hợp |
| 4 | Preset/font khác | ⬜ Chưa làm | Ví dụ "Unicode · Arial", "Unicode · giữ font hiện tại", preset do người dùng định nghĩa |
| 5 | macOS / Linux | ⬜ Chưa làm | Avalonia đa nền tảng; kiểm tra font/metrics; bỏ COM, dùng LibreOffice headless hoặc kiểm chứng nội bộ |
| 6 | Fixture bổ sung | 🟡 Một phần | Đã có 3 fixture `.doc` tổng hợp (01/05/12); còn `.doc` bảng/ảnh/field, `.doc` mã hóa/macro thật, chart, SmartArt, glossary, tài liệu thật (khi có, có sự đồng ý) |

## 4. Rủi ro & giảm thiểu

| Rủi ro | Mức | Giảm thiểu |
|---|---|---|
| Nhận diện sai giữa TCVN3/VNI/VIQR/tiếng Anh | Cao | Gợi ý font + chấm điểm + ngưỡng tin cậy + chọn codec thủ công; fixture 12 chống false-positive |
| Bỏ sót nơi khai báo font | Cao | Chuẩn hóa theo danh sách part/context trong ARCHITECTURE; audit font như validator; golden test |
| Làm hỏng cấu trúc OOXML (field, track changes, comment, công thức) | Cao | Chỉ sửa text node/font attr; giữ nguyên part khác; Open XML SDK validate; Word COM smoke test |
| Môi trường dev chưa có .NET SDK | Trung bình | Cài đặt trước M1; tooling fixture vẫn chạy bằng Python |
| Chưa có file thật của người dùng | Trung bình | Fixture tổng hợp bao phủ rộng; thu thập file thật (có đồng ý) ở M3/M4 |
| Giấy phép bảng mã (nguồn GPL-2.0+) | Trung bình | Rà soát pháp lý/ghi công; bảng là dữ liệu ánh xạ, có thể thay bằng nguồn độc lập nếu cần |
| Ký số installer tốn phí/chậm | Trung bình | Chuẩn bị chứng chỉ từ đầu M3; có thể phát hành nội bộ trước |
| Xử lý `.doc` không đủ tốt | Cao (M4) | Đánh giá thư viện sớm; phương án fallback chuyển đổi có kiểm soát; không hứa hẹn quá mức |

## 5. Định nghĩa hoàn thành (Definition of Done) cho mỗi hạng mục

- Có test tự động (unit/golden) hoặc bằng chứng kiểm chứng ghi trong `docs/PROGRESS.md`.
- Không làm hỏng 13 fixture hiện có; cập nhật validator/manifest nếu thêm fixture.
- Cập nhật tài liệu liên quan (ARCHITECTURE/CODECS/FIXTURES/UI_UX/DECISIONS) khi thay đổi hành vi.
- Không có TODO mơ hồ; không thêm dialog/copy thừa trong UI.
