# PharmaDesk gốc V4.5.2

Ứng dụng tiếng Việt chạy trên máy cá nhân để tổng hợp phiếu lĩnh khoa, bồi hoàn tủ trực và so sánh số lượng giữa hai phiếu. Các phân hệ đi kèm gồm báo cáo ABC/VEN, tương tác thuốc, TDM và ADR.

Nhánh `main` là bản PharmaDesk gốc đã tối ưu và làm sạch. Bạn có thể tải về hoặc chỉnh sửa trực tiếp từ nhánh này.

### Giao diện theo lịch Việt Nam

Bấm **dấu cộng trên logo PharmaDesk** ở góc trên bên trái để mở [bảng chọn giao diện](docs/giao-dien-theo-thang.png).

- **Theo tháng** tự đổi theo ngày trên máy. Ngày 24/12, ứng dụng hiện [Đêm Noel](docs/dem-noel.png) với phố phủ tuyết và cây thông lên đèn. Sang ngày 25/12, thiệp Giáng sinh của tháng 12 trở lại.
- Ngày 31/12, **Theo tháng** hiện [Đêm giao thừa](docs/dem-giao-thua.png) với pháo hoa bên tháp đồng hồ. Sang ngày 01/01, giao diện chuyển sang **Happy New Year**. Để xem lại pháo hoa, chọn lại **Dịp lễ → Đêm giao thừa**. Khi bật chế độ giảm chuyển động trên máy, bạn sẽ thấy tranh tĩnh.
- Với Giỗ Tổ Hùng Vương (10/3 âm lịch) và Tết Trung thu (15/8 âm lịch), chế độ **Theo tháng** hiện tranh riêng từ hai ngày trước lễ đến hết ngày lễ.
- **Chọn một tháng hoặc một dịp lễ** để giữ cố định giao diện đó. Ví dụ, chọn **Dịp lễ → Đêm Noel** để dùng quanh năm hoặc **Tháng 12** để giữ thiệp và bộ đếm ngày đến Noel. Trình duyệt ghi nhớ lựa chọn của bạn.
- **Mặc định** tắt trang trí theo mùa.

Lịch hai ngày lễ âm lịch được lưu sẵn cho các năm 2020–2099. Ngoài khoảng này, ứng dụng vẫn đổi theo tháng dương lịch. Hình trang trí và lịch ngày lễ đều dùng được khi không có mạng.

### Lịch công tác khoa

Bấm **Lịch công tác** cạnh tên PharmaDesk để mở lịch Khoa Dược trong thẻ mới. Khi cửa sổ hẹp, nút hiển thị chữ **Lịch** hoặc chỉ còn biểu tượng lịch. Trang lịch cần kết nối mạng. Bạn có thể quay lại thẻ PharmaDesk để tiếp tục phần đang nhập.

### Ngủ xuất phiếu

Macro **2.6.25** dùng cửa sổ bạn đưa ra trước. Tất cả tác vụ, kể cả hiệu chỉnh, chạy thử và chạy liên tục, đều không yêu cầu tên FPT trong tiêu đề cửa sổ hay tên tiến trình. Cửa sổ được chọn vẫn cần có đúng ô nhập, điểm bấm và phím tắt của quy trình xuất phiếu.

> **Nhấn F12 và đợi macro dừng trước khi chuyển sang ứng dụng khác.** Khi cửa sổ khác chen ngang, macro nhấn **Enter** và tiếp tục nhấn nếu cửa sổ đó vẫn ở phía trước. Mỗi lần nhấn cách nhau ít nhất **0,5 giây** và có thể xác nhận lựa chọn mặc định của ứng dụng đó. Khi cửa sổ đóng, macro tiếp tục xuất phiếu.

1. Trên Windows, chọn **Z z z** (Ngủ xuất phiếu) cạnh **Tổng hợp phiếu**, rồi bấm **Mở cửa sổ macro**.
2. Trong **Hiệu chỉnh điểm bấm**, chọn vị trí cần ghi. Đưa cửa sổ làm việc ra trước, trỏ vào đúng vị trí rồi nhấn **Ctrl+Alt+F10**. Nếu cần lọc, bật **Lọc theo khoa** và nhập tên khoa như trên màn hình.
3. Đưa màn hình **Xuất dược nội bộ** ra trước rồi nhấn **F10** để chạy ngay. Nếu bấm **Chạy liên tục** hoặc **Thử 1 vòng**, bạn có 3 giây để chọn cửa sổ. Chạy thử dừng trước Ctrl+S.

Khi tắt **Xuất RPT**, hãy chọn tiêu đề cột **Nơi lĩnh** để macro sắp xếp một lần trước F5 mỗi vòng. Nếu cũng tắt **Lọc theo khoa**, macro ưu tiên các phiếu còn lại của khoa đang làm. Nếu thiếu tên khoa hoặc cột **Nơi lĩnh**, macro tiếp tục theo mã phiếu và giữ nguyên khoa đang nhớ.

Khi không đọc được bảng, macro nhấn Enter rồi đọc mã ở ô **Số phiếu lĩnh**. Mã phải khớp với dòng đã chọn nếu đọc được. Trước Ctrl+S, macro kiểm tra lại mã và bỏ qua mã trống, bị rút gọn, đã thay đổi hoặc đã thử lưu trong phiên.

Khi bật **Xuất RPT**, tệp hoàn chỉnh xuất hiện trong thư mục nguồn của **Tổng hợp phiếu** tại thời điểm mở macro (mặc định là thư mục `RPT` của PharmaDesk). Sau khi đổi thư mục nguồn, đóng và mở lại macro.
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
- Sau khi tổng hợp, nếu có mã chưa nằm trong Sheet2, chọn tên từ phiếu nguồn hoặc nhập tên hiển thị và phân nhóm. Bỏ dấu chọn cho mã muốn để lại. **Lưu vào mẫu và mở Excel** ghi các mã đã chọn vào `Mau tong.xlsx`, áp dụng ngay vào kết quả vừa gộp rồi mở Excel. Bước này dùng lại dữ liệu đã tổng hợp, không xuất lại RPT hoặc đọc lại các phiếu nguồn. Khi lưu danh mục, nếu bạn đã mở thủ công chính phiếu đang rà soát thì đóng phiếu đó rồi bấm **Lưu** lại. Các phiếu của lần gộp trước có thể để mở. **Dùng phiếu hiện tại** mở kết quả theo quy tắc cũ. Bản mẫu trước lần lưu gần nhất nằm cạnh mẫu chính với tên `Mau tong.xlsx.bak`.
- **Làm sạch** đóng kết quả đang xem và xóa vĩnh viễn các tệp RPT gốc trong thư mục nguồn, kể cả thư mục con, sau khi bạn xác nhận. Phần mềm cũng xóa Excel trùng tên phiếu RPT trong cùng thư mục, Excel trong Excel_xuat, báo cáo tổng hợp và các bản tạm của phiên.

### Lưu và dọn phiếu tổng hợp

Mỗi lần gộp thành công, PharmaDesk tạo một tệp Excel riêng trong thư mục `Ket_qua_tong_hop` cạnh phần mềm. Ngày trong tên tệp là ngày gộp trên máy. Bạn có thể để mở các tệp trước và tiếp tục bấm **Tổng hợp**. Nút **Mở Excel** mở lại kết quả mới nhất.

- Một khoa nhận sẽ có tệp như `Phiếu lĩnh khoa Nội - 16-12-2026.xlsx`. Gộp lại cho khoa đó trong ngày sẽ thêm ` (2)`, ` (3)`… trước đuôi `.xlsx`.
- Nhiều khoa nhận sẽ có tệp như `Bồi hoàn tủ trực - 16-12-2026.xlsx`, với số thứ tự riêng.

**Để giữ kết quả lâu hơn, chọn Tải Excel và lưu ở thư mục khác trước khi qua ngày.** Nếu đã sửa nội dung trực tiếp trong Excel, dùng **Lưu thành** để giữ bản đã sửa.

PharmaDesk tự dọn kết quả từ các ngày trước khi khởi động và khi qua nửa đêm. Nếu Excel đang khóa một tệp, phần mềm thử lại mỗi phút. Chỉ các tệp do phiên bản này tạo trong `Ket_qua_tong_hop` có đúng tên và dấu nhận diện mới được dọn. Phiếu nguồn, mẫu tổng, báo cáo của phân hệ khác và tệp tên cố định của phiên bản cũ được giữ nguyên. Nút **Làm sạch** vẫn yêu cầu xác nhận riêng.

Nếu các phiếu cùng một khoa nhận, phần mềm lập phiếu lĩnh khoa và in ba chữ số cuối của số PL. Khi có từ hai khoa nhận, phần mềm lập phiếu bồi hoàn tủ trực và in ba chữ số cuối của số PX. Các số hiển thị trùng nhau chỉ in một lần, theo thứ tự đọc phiếu. Nếu còn phiếu thiếu khoa nhận và chưa xác định được loại tổng hợp, phần mềm báo tên tệp cần kiểm tra.

### Báo cáo ABC/VEN

1. Chọn kỳ và nhập Excel đã tổng hợp hoặc ba tệp xuất thuốc kèm danh mục dược. Đối chiếu số dòng, tiền và cảnh báo của từng nguồn. Mã ngắn và mã toàn số được giữ lại. Phần mềm tách các hàm lượng, đơn vị và hoạt chất khác nhau. Các dòng âm, bằng 0 hoặc thiếu dữ liệu cần rà soát riêng. VEN thiếu hoặc không hợp lệ được ghi rõ số tiền tạm xếp E.
2. Chọn dữ liệu kỳ trước trong lịch sử hoặc tải tệp thay thế. Tệp sai kỳ sẽ bị chặn. Xác nhận tháng nếu tệp cũ không ghi kỳ. Có thể nhập thêm [bảng kinh phí](HUONG_DAN_IMPORT_KINH_PHI.txt) và cấu hình hoạt chất theo dõi.
3. Chọn **Xem trước báo cáo**. Chọn một trong 9 ô ABC/VEN để xem danh sách, tra theo mã, tên hoặc hoạt chất. Kiểm tra AN, AV và các khoản tăng, giảm lớn. Mục tiêu lũy kế A và A+B được xét cùng tiêu chí chi phí và số mặt hàng đã thống nhất.
4. Rà từng nhận xét và thêm kiến nghị chuyên môn nếu cần. **Duyệt và tạo Word** cập nhật báo cáo của kỳ hiện tại, lưu dữ liệu, số kinh phí và nội dung đã duyệt trên máy. Dữ liệu kỳ trước dùng để tham chiếu được giữ riêng. Tải lại Word trong **Lịch sử**. Khi xem theo quý hoặc năm, mỗi mặt hàng được tính riêng cho từng tháng có sử dụng.

Có thể xuất [Excel tháng](HUONG_DAN_XUAT_ABC_VEN_EXCEL.txt) và [Excel so sánh](HUONG_DAN_SO_SANH_ABC_VEN.txt) riêng. Trong bảng so sánh, tổng ảnh hưởng do số lượng, do đơn giá và phần chưa tách bằng chênh lệch kinh phí hai tháng.

### Tạo bộ cài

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

## Tự đồng bộ danh mục thuốc qua mạng nội bộ

Cập nhật PharmaDesk gốc trên tất cả máy. Tính năng này mặc định **Tắt**. Chọn một máy chủ để chỉnh danh mục chung. Máy nhận chỉ xem và tự lấy thay đổi. Dùng cùng tài khoản Windows và thư mục cài đặt trên mỗi máy để giữ kết nối sau khi cập nhật ứng dụng.

1. **Trên máy chủ**, vào **Danh mục thuốc → Đồng bộ → Máy chủ → Bật máy chủ**. Mở PharmaDesk trong thời gian cần chia sẻ. Nếu Windows hỏi quyền kết nối, chỉ cho phép trên mạng riêng tin cậy của đơn vị. Chọn **Tạo mã ghép**.
2. **Trên máy nhận**, vào **Danh mục thuốc → Đồng bộ → Máy nhận**. Nhập đúng địa chỉ IP nội bộ hiển thị trên máy chủ và mã gồm 8 chữ số, rồi bấm **Ghép máy**. Mỗi mã dùng một lần trong 10 phút. Với máy tiếp theo, tạo mã mới trên máy chủ. Tạo mã mới sẽ hủy mã chưa dùng trước đó. Ghép lần đầu trên mạng tin cậy vì máy nhận sẽ ghi nhớ chứng chỉ tại lần kết nối này.
3. **Khi thêm thuốc**, trên máy chủ mở **Danh mục thuốc → Thêm thuốc**. Nhập mã dược, tên gốc, đơn vị tính, phân nhóm và hàm lượng nếu có. Có thể để trống tên hiển thị để dùng tên gốc kèm hàm lượng. Bấm **Thêm thuốc**. Ứng dụng chọn ngay thuốc vừa thêm để bạn chỉnh phần in đậm nếu cần. Mã mới lưu từ bước rà soát sau khi tổng hợp trên máy chủ cũng được chia sẻ.
4. **Khi cần sửa**, trên máy chủ chọn thuốc và bấm **Lưu thay đổi** như bình thường. Kết quả đã tạo được giữ nguyên. Bấm **Tổng hợp** lại để lập phiếu mới.

**Lịch đồng bộ**

Từ bản 4.4.1, máy nhận đã ghép **tự đồng bộ một lần ngay khi mở phiên bản mới lần đầu**, kể cả khi đã kiểm tra theo lịch trong ngày. Mở lại cùng phiên bản sẽ không tạo thêm lượt này. Nếu có mốc cần kiểm tra bù, một lượt đồng bộ thực hiện cả hai việc. Ví dụ, cập nhật lúc 10:00 thì máy kiểm tra ngay và vẫn kiểm tra lúc 15:00.

Máy nhận lấy danh mục ngay khi ghép thành công, sau đó tự kiểm tra lúc **08:00** và **15:00** hằng ngày theo đồng hồ của máy nhận. Nếu máy đang tắt, đang ngủ hoặc chưa mở PharmaDesk, máy sẽ kiểm tra bù **một lần** cho mốc gần nhất trong ngày khi hoạt động trở lại. Mở lần đầu lúc 09:00 thì máy kiểm tra bù buổi sáng và vẫn kiểm tra lúc 15:00. Mở lần đầu lúc 16:00 thì chỉ cần một lượt để lấy tất cả thay đổi. Mở lại nhiều lần không làm máy kiểm tra trùng.

Hãy giữ PharmaDesk mở trên máy chủ khi máy nhận kiểm tra. Nếu không kết nối được, máy nhận giữ danh mục gần nhất và chờ mốc kế tiếp. Bạn có thể vào **Đồng bộ** trên máy nhận để xem lần cập nhật gần nhất hoặc bấm **Đồng bộ ngay**.

**Cập nhật cả máy chủ và máy nhận** để đồng bộ tất cả mã, kể cả mã trùng và tên dài. Giữ nguyên tài khoản Windows và thư mục cài đặt để dùng lại kết nối đã ghép. Hãy cập nhật và mở PharmaDesk trên máy chủ trước khi cập nhật các máy nhận. Máy chủ cũ có thể chưa gửi đủ thông tin cho một số mã.

**Máy chủ quyết định tên hiển thị, chữ đậm và phân nhóm theo mã dược.** Nếu có nhiều dòng cùng mã trên máy chủ, ứng dụng lấy dòng cuối trong `Sheet2` như khi lập phiếu. Máy nhận áp dụng các giá trị này cho mọi dòng cùng mã. Khi chưa đặt tên riêng, máy chủ gửi tên hiển thị ghép từ tên gốc và hàm lượng. Nhóm để trống được hiển thị là **Khác**.

- **Kiểm tra các máy dùng cùng mã cho cùng thuốc và hàm lượng trước khi lập phiếu.** Dù tên gốc, hàm lượng hoặc đơn vị khác nhau, tên in trên phiếu vẫn lấy theo máy chủ. Máy nhận giữ nguyên ba cột gốc này cho mã đã có.
- Mã còn thiếu được thêm một lần với tên gốc, hàm lượng và đơn vị của máy chủ. Nếu máy chủ trống cả tên gốc và tên hiển thị, mã và nhóm vẫn đồng bộ, máy nhận giữ tên hiện có. Máy nhận giữ mã riêng, các trang tính khác và phiếu đã tạo. Ứng dụng chỉ ghi khi có thay đổi và sao lưu mẫu cũ vào `Mau tong.xlsx.bak`.
- Khi đang gộp, Trừ tổng hoặc rà soát mã mới, ứng dụng chờ hoàn tất rồi mới ghi mẫu. Nếu Excel đang khóa `Mau tong.xlsx`, hãy đóng tệp. Máy nhận tự thử ghi lại dữ liệu đã tải mà không cần kết nối lại với máy chủ.
- Dịch vụ danh mục chỉ đọc dùng HTTPS qua TCP 5188 trong mạng IPv4 riêng. Máy chủ gửi mã, dấu đối chiếu thông tin thuốc, tên hiển thị, định dạng và phân nhóm. Máy nhận chỉ yêu cầu thêm tên gốc, hàm lượng và đơn vị của các mã còn thiếu. Tệp Excel, dữ liệu phiếu, giá và số lượng vẫn nằm tại máy. Không mở cổng ra Internet. Nếu các máy khác mạng hoặc đơn vị có quy định tường lửa riêng, nhờ bộ phận CNTT kiểm tra kết nối nội bộ. Nếu máy chủ đổi IP, ghép lại bằng IP và mã mới.
- Thoát rồi mở lại PharmaDesk vẫn giữ cặp máy. Chọn **Tắt đồng bộ** trên máy chủ sẽ thu hồi quyền nhận của tất cả máy đã ghép. Muốn chia sẻ lại, bật máy chủ và ghép lại từng máy.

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
| Giao diện theo tháng và dịp lễ | `ui/assets/seasonal.js`, `ui/assets/seasonal.css`, `ui/assets/seasons/` |
| Khởi động và API tổng hợp phiếu | `app.py` |
| Gộp phiếu, chi tiết số lượng và xuất Excel | `Gop_va_sort_AZ.py` |
| Đồng bộ danh mục qua mạng nội bộ | `catalog_sync.py`, `catalog_lan.py`, `ui/assets/catalog-sync.js` |
| Tra cứu và sửa tên hiển thị, phân nhóm dùng chung | `catalog_store.py`, `ui/assets/catalog-editor.js`, `ui/assets/catalog-editor.css` |
| So sánh hai phiếu trước và sau | `rpt_test.py` |
| Báo cáo ABC/VEN | `abcven.py` |
| Tương tác thuốc, TDM, ADR | `ttt.py`, `tdm.py`, `adr.py` |

Dữ liệu báo cáo, lịch sử và cấu hình của người dùng nằm dưới `%LOCALAPPDATA%\PharmaDesk` trên Windows. Phiếu nhập, tệp Excel trung gian và nhật ký trong thư mục chạy đã được khai báo trong `.gitignore`.

