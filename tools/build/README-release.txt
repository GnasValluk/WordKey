WordKey __VERSION__ — chuẩn hóa font & bảng mã tiếng Việt cho tài liệu Word (.docx)
==========================================================================================

Yêu cầu: Windows 10 22H2 hoặc Windows 11 (x64). Không cần cài .NET — bản này tự chứa runtime.

CÁCH DÙNG
1. Giải nén toàn bộ thư mục này ra một nơi bất kỳ (ví dụ Desktop\WordKey).
2. Chạy WordKey.exe.
3. Kéo thả một hoặc nhiều tệp .docx (hoặc thư mục chứa .docx) vào cửa sổ, hoặc bấm "+ Thêm tệp".
4. Xem chi tiết bên phải (bảng mã, đoạn/run, font sẽ đổi, ngoại lệ được giữ nguyên).
5. Bấm "Sửa N tệp" → "Mở tệp" hoặc "Mở thư mục".

Kết quả được lưu thành tệp MỚI cùng thư mục: ten_Unicode.docx (nếu trùng tên → ten_Unicode (2).docx).
Bản gốc KHÔNG BAO GIỜ bị ghi đè. Mọi xử lý diễn ra ngoại tuyến trên máy, không gửi dữ liệu đi đâu.

WordKey làm gì
- Nhận diện TCVN3/ABC (.VnTime, .VnArial…), VNI (VNI-Times…), VISCII, VIQR, Unicode NFD/sai thứ tự dấu,
  mojibake UTF-8 ↔ CP1252/CP1258; giải mã về Unicode NFC.
- Chuẩn hóa mọi khai báo font (thân văn bản, header/footer, footnote, endnote, comment, textbox, bảng,
  numbering, styles, theme, chart/diagram) về Times New Roman.
- Giữ nguyên công thức (Cambria Math) và font ký hiệu (Wingdings, Webdings, Symbol…) mặc định, có báo cáo;
  muốn đổi cả các phần đó: menu "⋯" → "Ghi đè ngoại lệ (nâng cao)…".
- Tệp đã đúng chuẩn được đánh dấu "Đã chuẩn" và không tạo bản sao thừa.
- Chỉ hỗ trợ .docx. Tệp .doc/.docm hiện thành hàng lỗi kèm hướng dẫn lưu thành .docx trong Word
  (.doc sẽ được hỗ trợ ở bản cập nhật ngay sau bản đầu tiên). PDF/ảnh/tệp khác bị bỏ qua.

Phím tắt
- Ctrl+O            Thêm tệp
- Ctrl+Shift+O      Mở thư mục kết quả
- ↑ / ↓             Chuyển giữa các tệp
- Enter             Sửa tệp (khi sẵn sàng) hoặc mở tệp đã sửa
- Delete            Xóa tệp đang chọn khỏi danh sách
- Esc               Hủy đang sửa / thu gọn chi tiết / bỏ chọn
- F1                Bảng phím tắt

LƯU Ý
- Bản dựng này CHƯA được ký số, nên Windows SmartScreen có thể hiện cảnh báo khi mở lần đầu
  ("More info" → "Run anyway").
- Toàn bộ kiểm chứng hiện dựa trên bộ 13 tài liệu tổng hợp (chưa có tài liệu thật của người dùng).
- Kiểm tra kỹ tài liệu quan trọng (công thức, biểu mẫu, track changes) trước khi dùng chính thức;
  bản gốc luôn được giữ nguyên để đối chiếu.

Mã nguồn & phản hồi: https://github.com/GnasValluk/WordKey
