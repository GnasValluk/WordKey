# WordKey

Công cụ desktop phát hiện và sửa lỗi font / bảng mã tiếng Việt trong tài liệu Word, chuẩn hóa toàn bộ về **Unicode NFC + Times New Roman** (mặc định hiện tại), giữ nguyên công thức toán và font ký hiệu.

> Trạng thái: **v1.0.0 đã phát hành** (zip portable win-x64 tự chứa, **chưa ký số**) — engine .NET 10 (`src/WordKey.Engine`) xử lý đủ 13 fixture, **108/108 test engine xanh**, golden **13/13**, Word COM mở sạch **12/12** output engine; giao diện Avalonia 11 (`src/WordKey.App`) theo `docs/UI_UX.md` với **45/45 test ViewModel xanh**, `--smoke-test` mã 0. **`.doc` (Word 97–2003) là ưu tiên bắt buộc ngay sau bản này (M4)**; xem `docs/PLAN.md`, `docs/PROGRESS.md`, `CHANGELOG.md`.

## Tải về & chạy (người dùng cuối)

Tải `WordKey-v1.0.0-win-x64.zip` (kèm `WordKey-v1.0.0-win-x64.zip.sha256`) tại [GitHub Releases](https://github.com/GnasValluk/WordKey/releases/tag/v1.0.0):

1. Giải nén ra một thư mục bất kỳ, chạy `WordKey.exe` (Windows 10 22H2 / 11 x64; không cần cài .NET).
2. Kéo thả `.docx` hoặc thư mục chứa `.docx` vào cửa sổ (hoặc `+ Thêm tệp` / `Ctrl+O`).
3. Xem chi tiết bên phải → bấm **Sửa N tệp** → **Mở tệp** / **Mở thư mục**.
4. Kết quả là tệp mới `ten_Unicode.docx` cùng thư mục (trùng tên → `ten_Unicode (2).docx`); bản gốc không bị ghi đè.

> Bản dựng **chưa ký số**: Windows SmartScreen có thể cảnh báo lần đầu (More info → Run anyway). Xem `CHANGELOG.md` và `docs/releases/v1.0.0.md` để biết phạm vi và hạn chế đã biết. Duy trì bản phát hành: `powershell -NoProfile -ExecutionPolicy Bypass -File tools\build\publish.ps1 -Version 1.0.0`; workflow `release.yml` chạy lại từ tag `v*`.

## Vì sao có repo này

Tài liệu Word tiếng Việt lỗi thường gặp ở nhiều dạng:

- Chữ hiển thị kiểu `TiÕng ViÖt`, `Tieáng Vieät`, `Tie^'ng Vie^.t`, `Tiªng Vi®t` (TCVN3/ABC, VNI, VIQR, VISCII).
- Chữ Unicode bị phân rã NFD hoặc sai thứ tự dấu tổ hợp.
- Mojibake UTF-8 bị đọc nhầm thành Windows-1252 (`Tiáº¿ng Viá»‡t`) hoặc Windows-1258 (`BĂ¡o cĂ¡o`).
- Font lẫn lộn: Calibri/Arial/Georgia/theme… ở thân văn bản, header/footer, footnote, endnote, comment, textbox, bảng, numbering, `docDefaults`, theme.

WordKey nhận diện theo từng run (kết hợp gợi ý font + chấm điểm tiếng Việt), giải mã về Unicode NFC, chuẩn hóa font ở mọi nơi font có thể xuất hiện, xác minh rồi lưu file mới `ten_Unicode.docx` — **không ghi đè file gốc**.

## Phạm vi

| Hạng mục | MVP (M1–M3) | Sau phát hành đầu tiên (M4) |
|---|---|---|
| Định dạng | `.docx` | `.doc` (**ưu tiên ngay sau bản phát hành đầu tiên**, bắt buộc), `.docm`, thư mục đệ quy, CLI |
| Nền tảng | Windows 10 22H2 / 11 x64, offline | macOS, Linux |
| Bảng mã | TCVN3/ABC (`.VnTime*`), VNI, VIQR, VISCII, Unicode NFD, mojibake UTF-8↔CP1252/CP1258 | mở rộng theo phản hồi |
| Ngoại lệ mặc định | Giữ Cambria Math (OMML), Wingdings/Webdings/Symbol/Marlett; có tùy chọn ghi đè | — |

Ngoài phạm vi MVP: `.doc`, `.docm`, file mã hóa/mật khẩu, tài liệu có chữ ký số, PDF, Excel, PowerPoint.

## Công nghệ

- **.NET 10 LTS + C# + Avalonia 11 (MVVM)** cho desktop.
- Engine thao tác trực tiếp ZIP/XML OOXML, dùng Open XML SDK để xác thực.
- Test: xUnit + golden fixtures + smoke test bằng Microsoft Word (COM) trên Windows.
- Đóng gói v1.0.0: self-contained single-file `win-x64` (`tools/build/publish.ps1`) → zip portable + SHA-256 + GitHub Release (`release.yml`). Ký số installer (Velopack/MSIX) là việc còn mở của M3, cần chứng chỉ.

## Cấu trúc repo

```
.github/workflows/ci.yml      CI: test engine, test app ViewModel, validate fixture Python
.github/workflows/release.yml Release: publish win-x64 + smoke test + GitHub Release từ tag v*
CHANGELOG.md                  Lịch sử thay đổi
tools/build/                  publish.ps1 + README-release.txt (gói zip phát hành)
AGENTS.md                  Ghi chú vận hành cho coding agent
README.md                  Tệp này
docs/
  PLAN.md                  Kế hoạch & lộ trình M0–M4
  PROGRESS.md              Nhật ký tiến độ, việc đang làm, việc kế tiếp
  DECISIONS.md             Sổ quyết định (ADR)
  ARCHITECTURE.md          Kiến trúc engine, pipeline, chiến lược lưu file
  CODECS.md                Bảng mã, tín hiệu nhận diện, trường hợp đặc biệt
  FIXTURES.md              Bộ fixture tổng hợp, manifest, cách chạy
  UI_UX.md                 Thương hiệu, màu sắc, bố cục, tương tác UI
fixtures/
  manifest.json            Nguồn sự thật của 13 fixture (mô tả, kỳ vọng, hash)
  source/*.docx            Đầu vào cố ý lỗi
  expected/*.docx          Đầu ra vàng (Unicode NFC + Times New Roman)
assets/branding/           Logo SVG, ICO đa kích thước, PNG 256 (sinh bằng tools/branding/generate_icons.py)
src/
  WordKey.Engine/          Thư viện engine .NET 10 (codec, intake, detection, normalization, verification)
  WordKey.App/             Ứng dụng desktop Avalonia 11 (MVVM): MainWindow, ViewModels, Services, Styles, Assets
tests/
  WordKey.Engine.Tests/    xUnit: codec, detector, golden fixture, tùy chọn/chọn tay, intake
  WordKey.App.Tests/       xUnit: ViewModel (luồng nạp/phân tích/sửa/hủy/lỗi, chọn codec, phím tắt, overlay)
tools/
  branding/generate_icons.py  Sinh logo/icon từ mã (Pillow)
  engine/run-fixtures.cs   Chạy engine qua toàn bộ fixture (file-based .NET app)
  fixtures/
    vn_legacy_tables.json  Bảng ánh xạ 134 ký tự tiếng Việt (TCVN3/VNI/VISCII/VIQR)
    vietnamese_codecs.py   Codec tham chiếu + self-test
    docx_kit.py            Bộ dựng OOXML cho fixture + chuẩn hóa golden
    generate_fixtures.py   Sinh source + expected + manifest
    validate_fixtures.py   Kiểm tra cấu trúc XML, văn bản, font, media
    verify-with-word.ps1   Mở thử 26 fixture bằng Microsoft Word thật
    verify-engine-outputs-with-word.ps1  Chạy engine rồi so output với golden trong Word thật
```

## Chạy nhanh

### Engine .NET 10

```powershell
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'; $env:DOTNET_NOLOGO = '1'
dotnet build WordKey.slnx -v m
dotnet test tests\WordKey.Engine.Tests\WordKey.Engine.Tests.csproj
dotnet run tools\engine\run-fixtures.cs -- --fixtures fixtures --out artifacts\engine-out
```

Kết quả kiểm chứng gần nhất: **101/101 test engine PASS**, golden **13/13**, `run-fixtures` **12 output + 1 no-op**, Word COM trên output engine **12/12 mở sạch** và thống kê trùng golden.

### Ứng dụng desktop (Avalonia 11)

```powershell
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'; $env:DOTNET_NOLOGO = '1'
dotnet test tests\WordKey.App.Tests\WordKey.App.Tests.csproj
dotnet run --project src\WordKey.App\WordKey.App.csproj
# kiểm tra nhanh khởi tạo XAML/cửa sổ (mở ẩn rồi thoát):
Start-Process src\WordKey.App\bin\Debug\net10.0\WordKey.exe -ArgumentList '--smoke-test' -PassThru -Wait
```

Luồng dùng: kéo thả `.docx` (hoặc thư mục chứa `.docx`, hoặc `+ Thêm tệp`) → app phân tích từng run → xem chi tiết bên phải → bấm **Sửa N tệp** → **Mở tệp** / **Mở thư mục**. Kết quả luôn là tệp mới `ten_Unicode.docx` (trùng tên → `ten_Unicode (2).docx`); bản gốc không bị ghi đè. Tệp đã đúng chuẩn được đánh dấu "Đã chuẩn" và không tạo bản sao (D-014 — đang chờ người dùng xác nhận).`.doc`/`.docm` hiện thành hàng lỗi kèm hướng dẫn lưu `.docx`; `.pdf`/`.txt`… bị bỏ qua với dòng nhắc `Chỉ hỗ trợ .docx.`.

### Fixture tooling (Python 3.12 + python-docx + lxml + Pillow)

```powershell
# Bắt buộc UTF-8 trong PowerShell để tiếng Việt không bị hỏng
$env:PYTHONUTF8 = '1'
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

python tools\fixtures\vietnamese_codecs.py       # self-test codec -> vietnamese_codecs self-test OK
python tools\fixtures\generate_fixtures.py       # sinh lại fixtures/source, expected, manifest.json
python tools\fixtures\validate_fixtures.py       # 13/13 passed, ghi fixtures/validation-report.json
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\verify-with-word.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\verify-engine-outputs-with-word.ps1
```

Kết quả kiểm chứng gần nhất (2026-12-26): validate **13/13 PASS**, Word COM fixture **26/26**, Word COM output engine **12/12** (Word 16.0).

## Tài liệu

- Bắt đầu với [AGENTS.md](AGENTS.md) nếu bạn là agent tiếp quản.
- Tiến độ hiện tại: [docs/PROGRESS.md](docs/PROGRESS.md).
- Kế hoạch & thứ tự ưu tiên: [docs/PLAN.md](docs/PLAN.md) (đặc biệt: `.doc` là ưu tiên ngay sau phát hành đầu tiên).
- Chi tiết kỹ thuật: [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md), [docs/CODECS.md](docs/CODECS.md), [docs/FIXTURES.md](docs/FIXTURES.md).
- Thiết kế UI: [docs/UI_UX.md](docs/UI_UX.md).
- Quyết định đã chốt: [docs/DECISIONS.md](docs/DECISIONS.md).

## Nguồn bảng mã & giấy phép

Bảng ánh xạ trong `tools/fixtures/vn_legacy_tables.json` được trích từ `EcoDynIZW/vietnameseConverter` (R, GPL-2.0+), vốn dựa trên `vietunicode.sourceforge.net/charset/`. Các sự kiện ánh xạ đã được mã hóa lại dạng JSON, không sao chép mã R. Cần rà soát giấy phép/ghi công trước khi phát hành sản phẩm (xem [docs/DECISIONS.md](docs/DECISIONS.md) — D-012).
