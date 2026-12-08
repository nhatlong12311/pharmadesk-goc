# PharmaDesk gốc V4.0

Ứng dụng tiếng Việt chạy trên máy cá nhân để tổng hợp phiếu lĩnh khoa, bồi hoàn tủ trực và so sánh số lượng giữa hai phiếu. Các phân hệ đi kèm gồm báo cáo ABC/VEN, tương tác thuốc, TDM và ADR.

Nhánh `main` là bản PharmaDesk gốc đã tối ưu và làm sạch. Bạn có thể tải về hoặc chỉnh sửa trực tiếp từ nhánh này.

### Ngủ xuất phiếu

Trên Windows, chọn biểu tượng **Z z z** (Ngủ xuất phiếu) cạnh **Tổng hợp phiếu**, rồi bấm **Mở cửa sổ macro**.
Nếu cần lọc, bật **Lọc theo khoa** và nhập tên khoa trong FPT. Khi tắt **Xuất RPT**,
chọn vị trí tiêu đề cột **Nơi lĩnh** để macro bấm sắp xếp một lần trước F5 mỗi vòng.
Bật **Xuất RPT** nếu muốn tạo báo cáo. Chuyển sang màn hình
**Xuất dược nội bộ** rồi nhấn **F10** để chạy, **F12** để dừng. Khi bật xuất,
file hoàn chỉnh xuất hiện trong thư mục nguồn của Tổng hợp phiếu tại thời điểm mở macro
(mặc định là thư mục `RPT` của PharmaDesk). Sau khi đổi thư mục nguồn, đóng và mở lại macro.
Xem [hướng dẫn hiệu chỉnh và kiểm tra kết quả](tools/PharmaAutoPhieu/HUONG_DAN.txt).


## Chạy trên Windows

### Cài đặt và cập nhật bản Windows x64

1. Tải bộ cài Windows x64 từ [PharmaDesk-Setup.exe](https://github.com/nhatlong12311/pharmadesk-updates/releases/latest/download/PharmaDesk-Setup.exe). Các máy thành viên chỉ cần có Internet.
2. Nếu đang dùng bản ZIP hoặc bản cập nhật cũ yêu cầu GitHub CLI, lưu công việc, đóng macro, bấm **Thoát** rồi chạy bộ cài này một lần. Chọn **đúng thư mục đang chứa PharmaDesk.exe** để dùng tiếp danh mục thuốc, phiếu RPT và báo cáo tại đó. Máy mới có thể dùng thư mục mặc định.
3. Từ lần sau, khi mở PharmaDesk, thông báo **Có bản mới** sẽ xuất hiện nếu có phiên bản cao hơn. Lưu phần đang nhập và chọn **Cập nhật và mở lại**. Sau khi tải và kiểm tra bộ cài, PharmaDesk tự thoát, cập nhật tại chỗ và mở lại. Nếu cửa sổ Ngủ xuất phiếu đang mở, đóng macro trước. Bản cũ còn hiển thị **Tải và mở bộ cài** cần bấm **Thoát** một lần khi nâng cấp sang phiên bản hỗ trợ thao tác mới. Chọn **Cập nhật → Kiểm tra lại** để kiểm tra thủ công.

GitHub Actions build và kiểm thử Windows khi có thay đổi trên `main`. Bản phát hành công khai có hai tệp do quy trình tải lên, gồm bộ cài và `windows-update.json` chứa phiên bản, kích thước, SHA-256. Máy thành viên chỉ đọc các tệp này qua HTTPS.

**Thiết lập một lần cho người quản lý.** Tạo repo public `nhatlong12311/pharmadesk-updates` có README và bật Releases. Trong Actions secrets của repo mã nguồn, đặt `PHARMADESK_RELEASE_TOKEN` bằng fine-grained token chỉ có quyền **Contents: Read and write** trên repo phát hành. Gia hạn hoặc thay token khi hết hạn. Nếu bước phát hành công khai lỗi, sửa cấu hình rồi chạy lại job publish. [Bản phát hành công khai](https://github.com/nhatlong12311/pharmadesk-updates/releases/latest)

### Chạy từ mã nguồn

Các bước sau dùng cho bản mã nguồn.

1. Cài Python 3.12 64-bit cùng trình khởi chạy `py`.
2. Nhấp đúp vào `Mo_phan_mem.bat`. Lần đầu, ứng dụng có thể cần Internet để cài thư viện.
3. Giao diện mở trong trình duyệt trên máy, mặc định tại `http://127.0.0.1:5173`. Bạn có thể nhập trực tiếp các phiếu Excel. Để chuyển phiếu `.rpt` sang Excel, máy cần Crystal Reports 10 RDC.

Trong **Tổng hợp phiếu thuốc**, PharmaDesk tự quét thư mục đã chọn trước đây hoặc thư mục `RPT` cạnh phần mềm, kể cả thư mục con. Danh sách tự cập nhật khi màn hình đang mở. Để dùng nơi khác, bấm **Chọn thư mục** ở bên trái một lần.

- **Tổng hợp** quét lại ngay và đọc toàn bộ RPT hiện có. Nếu thư mục chỉ có Excel, phần mềm tự dùng Excel. Khi có cả hai loại, bạn có thể bật **Chỉ gộp Excel có sẵn** để dùng riêng các tệp Excel.
- **Làm mới** bắt đầu phiên mới và hiển thị số tệp RPT, Excel trong thư mục. Phần mềm đọc nội dung phiếu khi bạn bấm **Tổng hợp**.
- Sau khi tổng hợp, nếu có mã chưa nằm trong Sheet2, chọn tên từ phiếu nguồn hoặc nhập tên hiển thị và phân nhóm. Bỏ dấu chọn cho mã muốn để lại. **Lưu vào mẫu và mở Excel** ghi các mã đã chọn vào `Mau tong.xlsx`, áp dụng ngay vào kết quả vừa gộp rồi mở Excel. Bước này dùng lại dữ liệu đã tổng hợp, không xuất lại RPT hoặc đọc lại các phiếu nguồn. Nếu file kết quả đang mở trong Excel, đóng file rồi bấm **Lưu** lại ngay trong cửa sổ rà soát. **Dùng phiếu hiện tại** mở kết quả theo quy tắc cũ. Bản mẫu trước lần lưu gần nhất nằm cạnh mẫu chính với tên `Mau tong.xlsx.bak`.
- **Làm sạch** đóng kết quả đang xem và xóa vĩnh viễn các tệp RPT gốc trong thư mục nguồn, kể cả thư mục con, sau khi bạn xác nhận. Phần mềm cũng xóa Excel trùng tên phiếu RPT trong cùng thư mục, Excel trong Excel_xuat, báo cáo tổng hợp và các bản tạm của phiên.

Khi gộp xong, bấm **Mở Excel** ngay cạnh **Tổng hợp** để mở tệp vừa tạo. Nếu các phiếu cùng một khoa nhận, phần mềm lập phiếu lĩnh khoa và in ba chữ số cuối của số PL. Khi có từ hai khoa nhận, phần mềm lập phiếu bồi hoàn tủ trực và in ba chữ số cuối của số PX. Các số hiển thị trùng nhau chỉ in một lần, theo thứ tự đọc phiếu. Nếu còn phiếu thiếu khoa nhận và chưa xác định được loại tổng hợp, phần mềm báo tên tệp cần kiểm tra.

Khi lập báo cáo ABC/VEN từ bốn tệp, xem bảng đối chiếu nếu có mã thuốc cần rà soát. Bạn có thể sửa tệp nguồn rồi nhập lại, hoặc xác nhận các gợi ý và các dòng tạm tính VEN E trước khi xuất.

Để tạo bản EXE, chạy `Build_exe.bat`. Khi chuyển sang máy khác, sao chép cả thư mục `dist\PharmaDesk`.

## Chỉnh tên hiển thị và phân nhóm thuốc

Trong **Tổng hợp phiếu thuốc**, bấm **Danh mục thuốc**. Bạn cũng có thể mở cùng danh mục từ màn hình **Trừ tổng**.

1. Nhập mã dược hoặc một phần tên thuốc vào ô tìm kiếm. Có thể tìm tên không dấu.
2. Chọn đúng thuốc trong danh sách. Mã dược, tên gốc, hàm lượng và đơn vị tính giúp đối chiếu trước khi sửa.
3. Sửa **Tên hiển thị**, ví dụ `Nước muối sinh lý 0,9% (chai 500 ml)`. Nhập đầy đủ phần tên và hàm lượng bạn muốn dùng. Bôi chọn một hoặc nhiều từ rồi bấm **Đậm** hoặc **Ctrl+B**. Chọn lại đoạn đó và bấm lần nữa để bỏ đậm.
4. Ở **Phân nhóm**, chọn nhóm có sẵn hoặc nhập nhóm mới, rồi bấm **Lưu thay đổi**.
5. Bấm **Tổng hợp** lại ở Tổng hợp phiếu hoặc Trừ tổng để tạo kết quả theo thông tin vừa lưu. Việc lưu danh mục không tự chạy chuyển đổi RPT.

Cả hai phân hệ dùng chung tên hiển thị và phân nhóm theo mã dược. Nếu chưa chỉnh tên, cả hai dùng tên và hàm lượng trong danh mục. Trừ tổng vẫn tính số lượng sau trừ trước, giữ các dòng tăng/giảm và bỏ dòng có chênh lệch bằng 0.

Lựa chọn được lưu trong `Mau tong.xlsx` để dùng lại khi mở phần mềm; tên gốc, hàm lượng và mã dược được giữ lại. Bản mẫu trước lần lưu gần nhất nằm ở `Mau tong.xlsx.bak`. Khi mẫu đang mở trong Excel hoặc đã bị sửa từ cửa sổ khác, phần mềm yêu cầu đóng mẫu hoặc tải lại thông tin thuốc trước khi lưu tiếp.

## Hỏi PharmaDesk AI

Bấm **Hỏi PharmaDesk AI** ở góc phải, nhập câu hỏi rồi nhấn Enter. Shift+Enter xuống dòng. Nút bên dưới câu trả lời mở phân hệ tương ứng. Bạn có thể đóng khung rồi mở lại để tiếp tục. Nút **Cuộc trò chuyện mới** hoặc tải lại trang sẽ xóa hội thoại của tab đó.

**Tra cứu tích hợp** dùng ngay khi mở phần mềm, kể cả khi ngoại tuyến. Chế độ này tìm hướng dẫn có sẵn và đọc các số đếm của phiên. Bạn có thể hỏi “Bước tiếp theo của tôi là gì?” hoặc “Số PL và PX hiển thị thế nào?”.

**Gemini qua mạng** phù hợp với máy cấu hình thấp. Google chạy mô hình Gemini 3.1 Flash-Lite, máy của bạn chỉ cần kết nối Internet.

1. Trong **Hỏi PharmaDesk AI**, chọn **Dùng Gemini qua mạng**. Nếu đang có hội thoại, mở **Nguồn trả lời → Gemini qua mạng**.
2. Bấm **Lấy khóa tại Google AI Studio**, đăng nhập Google, chọn **Create API key**, chọn dự án và sao chép khóa. [Google AI Studio](https://aistudio.google.com/apikey)
3. Trở về PharmaDesk, dán khóa vào ô **Khóa API Gemini**. Trên máy cá nhân dùng Windows, bấm **Ghi nhớ khóa trên máy này** để những lần mở sau trợ lý tự chọn Gemini và dùng lại khóa. Nhập câu hỏi rồi bấm **Gửi**. Ví dụ “Số phiếu PL và PX hiển thị thế nào?”.

Mặc định, ứng dụng gửi câu hỏi hiện tại cùng hướng dẫn sử dụng PharmaDesk đến Google. **Gửi thông tin phiên** thêm tên phân hệ, trạng thái và các số đếm. **Gửi kèm tối đa 4 lượt hỏi đáp Gemini** cho phép hỏi tiếp về những lượt kể từ khi bật. Hãy bỏ tên, mã bệnh nhân và các thông tin nhận dạng khỏi câu hỏi. Nếu chọn ghi nhớ, Windows lưu khóa trong Trình quản lý thông tin xác thực của tài khoản đang đăng nhập. Mở **Nguồn trả lời → Gemini qua mạng** để **Quên khóa đã lưu** hoặc dán khóa mới rồi bấm **Cập nhật khóa đã lưu**. Nếu chỉ nhập mà không bấm ghi nhớ, khóa vừa nhập chỉ dùng trong tab hiện tại. Hạn mức và phí áp dụng theo dự án Google. [Hạn mức Gemini API](https://ai.google.dev/gemini-api/docs/rate-limits) · [Bảng giá](https://ai.google.dev/gemini-api/docs/pricing)

**Hỏi đáp bằng mô hình trên máy** cần một mô hình hội thoại cục bộ. Trên Windows, cài và mở [Ollama](https://ollama.com/download/windows), sau đó tải một mô hình bằng PowerShell. Lần tải đầu cần Internet.

```powershell
ollama pull qwen2.5:3b
```

Trong khung trợ lý, mở **Nguồn trả lời → Làm mới** rồi chọn tên mô hình. PharmaDesk kết nối đến dịch vụ trên `127.0.0.1:11434`. Nếu dùng LM Studio hoặc llama.cpp, bật máy chủ tương thích OpenAI và đặt biến môi trường `PHARMADESK_AI_PORT` bằng số cổng trước khi mở PharmaDesk.

Với mô hình trên máy, dữ liệu đầu vào gồm câu hỏi, tối đa bốn lượt hỏi đáp trước, tên phân hệ, bước hiện tại và ba số đếm của phiên. PharmaDesk giữ hội thoại trong bộ nhớ của tab. Mô hình được cài riêng với mã nguồn PharmaDesk.

## Chỉnh sửa và kiểm thử

Từ thư mục dự án trong PowerShell, dùng các lệnh sau để làm việc trong một môi trường Python riêng.

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
.\.venv\Scripts\python.exe app.py
```

| Phần cần sửa | Tệp |
| --- | --- |
| Giao diện, bố cục và chuyển động | `ui/index.html`, `ui/assets/workspace.css` |
| Trợ lý PharmaDesk AI | `assistant_ai.py`, `ui/assets/assistant.js`, `ui/assets/assistant.css` |
| Khởi động và API tổng hợp phiếu | `app.py` |
| Gộp phiếu, chi tiết số lượng và xuất Excel | `Gop_va_sort_AZ.py` |
| Tra cứu và sửa tên hiển thị, phân nhóm dùng chung | `catalog_store.py`, `ui/assets/catalog-editor.js`, `ui/assets/catalog-editor.css` |
| So sánh hai phiếu trước và sau | `rpt_test.py` |
| Báo cáo ABC/VEN | `abcven.py` |
| Tương tác thuốc, TDM, ADR | `ttt.py`, `tdm.py`, `adr.py` |

Dữ liệu báo cáo, lịch sử và cấu hình của người dùng nằm dưới `%LOCALAPPDATA%\PharmaDesk` trên Windows. Phiếu nhập, tệp Excel trung gian và nhật ký trong thư mục chạy đã được khai báo trong `.gitignore`.

