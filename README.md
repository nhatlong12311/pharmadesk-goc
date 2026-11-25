# PharmaDesk gốc 3.0

Ứng dụng tiếng Việt chạy trên máy cá nhân để tổng hợp phiếu lĩnh khoa, bồi hoàn tủ trực và so sánh số lượng giữa hai phiếu. Các phân hệ đi kèm gồm báo cáo ABC/VEN, tương tác thuốc, TDM và ADR.

Nhánh `main` là bản PharmaDesk gốc đã tối ưu và làm sạch. Bạn có thể tải về hoặc chỉnh sửa trực tiếp từ nhánh này.

## Chạy trên Windows

1. Cài Python 3.12 64-bit cùng trình khởi chạy `py`.
2. Nhấp đúp vào `Mo_phan_mem.bat`. Lần đầu, ứng dụng có thể cần Internet để cài thư viện.
3. Giao diện mở trong trình duyệt trên máy, mặc định tại `http://127.0.0.1:5173`. Bạn có thể nhập trực tiếp các phiếu Excel. Để chuyển phiếu `.rpt` sang Excel, máy cần Crystal Reports 10 RDC.

Trong **Tổng hợp phiếu thuốc**, chọn thư mục rồi bấm **Bắt đầu tổng hợp**. Nếu các phiếu cùng một khoa nhận, phần mềm lập phiếu lĩnh khoa và in ba chữ số cuối của số PL. Khi có từ hai khoa nhận, phần mềm lập phiếu bồi hoàn tủ trực và in ba chữ số cuối của số PX. Các số hiển thị trùng nhau chỉ in một lần, theo thứ tự đọc phiếu. Nếu còn phiếu thiếu khoa nhận và chưa xác định được loại tổng hợp, phần mềm báo tên tệp cần kiểm tra.

Khi lập báo cáo ABC/VEN từ bốn tệp, xem bảng đối chiếu nếu có mã thuốc cần rà soát. Bạn có thể sửa tệp nguồn rồi nhập lại, hoặc xác nhận các gợi ý và các dòng tạm tính VEN E trước khi xuất.

Để tạo bản EXE, chạy `Build_exe.bat`. Khi chuyển sang máy khác, sao chép cả thư mục `dist\PharmaDesk_V3_0`.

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
| Khởi động và API tổng hợp phiếu | `app.py` |
| Gộp phiếu, chi tiết số lượng và xuất Excel | `Gop_va_sort_AZ.py` |
| So sánh hai phiếu trước và sau | `rpt_test.py` |
| Báo cáo ABC/VEN | `abcven.py` |
| Tương tác thuốc, TDM, ADR | `ttt.py`, `tdm.py`, `adr.py` |

Dữ liệu báo cáo, lịch sử và cấu hình của người dùng nằm dưới `%LOCALAPPDATA%\PharmaDesk` trên Windows. Phiếu nhập, tệp Excel trung gian và nhật ký trong thư mục chạy đã được khai báo trong `.gitignore`.
