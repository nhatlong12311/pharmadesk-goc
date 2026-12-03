using System;
using PharmaAutoPhieu;

internal static class DiscardPromptRulesTests
{
    public static int Main()
    {
        int checks = 0;
        try
        {
            foreach (string message in new string[] {
                "Bạn có muốn bỏ qua dữ liệu đang nhập không?",
                "Bạn có muốn bỏ qua phiếu lĩnh thuốc này không?",
                "Những thay đổi sẽ không được lưu. Bạn có muốn bỏ qua không?",
                "Bạn có muốn hủy thao tác này không?",
                "Bạn có đồng ý không lưu dữ liệu đang nhập?",
                "Bạn có muốn hủy bỏ các thay đổi không?",
                "Bỏ qua các thay đổi?",
                "Xác nhận hủy bỏ dữ liệu đang nhập.",
                "Dữ liệu chưa lưu. Bạn có muốn bỏ qua không?",
                "Bạn có muốn không lưu dữ liệu này không?",
                "Bạn có chắc muốn bỏ thay đổi này?",
                "Bạn có muốn bỏ các thay đổi này không?",
                "Bạn có muốn thoát mà không lưu dữ liệu?",
                "BAN CO MUON BO QUA DU LIEU DANG NHAP KHONG?",
                "BẠN CÓ MUỐN HỦY THAO TÁC NÀY KHÔNG?",
                "  Bạn có muốn\r\n  bỏ qua dữ liệu\tđang nhập không?  ",
                "Bạn có muốn bỏ qua việc lưu dữ liệu không?",
                "Discard changes?",
                "Are you sure you want to cancel changes?",
                "Please confirm abandoning the changes.",
                "Are you sure you want to leave without saving?",
                "Do you want to discard your changes?",
                "Confirm cancellation of the changes.",
                "Không lưu dữ liệu？"
            })
            {
                checks++;
                if (!DiscardPromptRules.IsDiscardConfirmation(message)) throw new Exception("Rejected expected discard prompt: " + message);
            }
            foreach (string message in new string[] {
                "Bạn có muốn bỏ qua cảnh báo trùng phiếu?", "Bỏ qua?", "Có muốn bỏ qua duyệt phiếu?", "Warning. Discard changes?", null, "", "   ", "Hủy", "Đồng ý", "OK", "Cancel", "Hủy bỏ", "Discard changes",
                "Bạn có muốn lưu các thay đổi không?",
                "Bạn có đồng ý lưu dữ liệu không?",
                "Bạn có muốn thoát không?",
                "Bạn có muốn đóng cửa sổ không?",
                "Bạn có chắc chắn không?",
                "Dữ liệu chưa lưu. Bạn có muốn tiếp tục không?",
                "Bạn có muốn hủy đơn thuốc này không?",
                "Bạn có muốn hủy bỏ đơn thuốc này không?",
                "Bạn có muốn bỏ qua cảnh báo tương tác thuốc không?",
                "Không đủ thuốc. Bạn có muốn bỏ qua không?",
                "Thuốc hết hạn. Xác nhận hủy bỏ?",
                "Bạn có muốn bỏ qua kiểm tra số lượng tồn kho không?",
                "Lỗi khi lưu dữ liệu. Bạn có muốn bỏ qua lỗi không?",
                "Thao tác thất bại. Bạn có muốn hủy bỏ không?",
                "Không thể hủy bỏ dữ liệu. Bạn có muốn thử lại?",
                "Không được hủy bỏ dữ liệu. Bạn có muốn tiếp tục?",
                "Lưu không thành công. Bạn có muốn bỏ qua?",
                "Dữ liệu không hợp lệ. Xác nhận bỏ qua?",
                "Đã hủy bỏ dữ liệu. Bạn có muốn tiếp tục?",
                "Đã lưu thành công. Bạn có muốn bỏ qua?",
                "Bạn có muốn lưu dữ liệu trước khi bỏ qua không?",
                "Bạn có muốn lưu dữ liệu hay bỏ qua?",
                "Bạn có thực sự muốn lưu trước khi bỏ qua không?",
                "Thông tin chưa lưu. Lưu hay bỏ qua?",
                "Nếu không lưu, dữ liệu sẽ bị mất. Bạn có muốn lưu không?",
                "Bạn có muốn bỏ qua và lưu dữ liệu?",
                "Bạn không muốn bỏ qua dữ liệu?",
                "Bạn có muốn không hủy bỏ dữ liệu không?",
                "Save changes?",
                "Do you want to save or discard changes?",
                "Are you sure you want to save changes before discarding?",
                "Save changes before discarding?",
                "Insufficient stock. Discard changes?",
                "Are you sure you want to discard expired medication?",
                "Error occurred. Discard changes?",
                "Unable to save. Discard changes?",
                "The changes were already discarded. Continue?",
                "Do not discard changes?",
                "Do you not want to discard changes?"
            })
            {
                checks++;
                if (DiscardPromptRules.IsDiscardConfirmation(message)) throw new Exception("Accepted unrelated/error/save prompt: " + message);
            }
            Console.WriteLine("PASS " + checks + " discard-prompt assertions.");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
