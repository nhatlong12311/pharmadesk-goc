using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

namespace PharmaAutoPhieu
{
    internal enum CaptureTarget { Lookup, VoucherField, DepartmentHeader, Export }

    public static class MacroCalibration
    {
        public static MacroPoint Capture(MacroSettings settings, bool exportButton = false)
        {
            return Capture(settings, exportButton ? CaptureTarget.Export : CaptureTarget.Lookup);
        }

        internal static MacroPoint Capture(MacroSettings settings, CaptureTarget target)
        {
            Native.POINT p;
            if (!Native.GetCursorPos(out p))
                throw new WorkflowException("Không đọc được vị trí con trỏ.");
            IntPtr root = Native.Root(Native.WindowFromPoint(p));
            if (root == IntPtr.Zero || root != Native.Root(Native.GetForegroundWindow()))
                throw new WorkflowException("Đưa FPT ra trước, trỏ vào chỗ cần bấm rồi nhấn Ctrl+Alt+F10.");
            if (target == CaptureTarget.Export)
            {
                if (!RptExporter.IsReportWindow(root, Native.Pid(root)))
                    throw new WorkflowException("Mở Xem trước BCDP_021 và trỏ vào nút Export ở góc trên bên trái.");
            }
            else if (target == CaptureTarget.DepartmentHeader)
            {
                if (Native.Title(root).IndexOf(settings.LookupTitle, StringComparison.OrdinalIgnoreCase) < 0 ||
                    !IsFptLookup(root, settings))
                    throw new WorkflowException("Mở hộp Số phiếu lĩnh trong FPT rồi trỏ vào tiêu đề cột Nơi lĩnh.");
            }
            else
            {
                string title = Native.Title(root);
                if (title.IndexOf(settings.MainTitle, StringComparison.OrdinalIgnoreCase) < 0 ||
                    title.IndexOf(settings.ScreenTitle, StringComparison.OrdinalIgnoreCase) < 0)
                    throw new WorkflowException("Chọn nút ... cạnh Số phiếu lĩnh trên màn hình Xuất dược nội bộ.");
            }
            string process = Native.ProcessName(root);
            if (settings.ProcessName.Length > 0 && !String.Equals(settings.ProcessName, process, StringComparison.OrdinalIgnoreCase))
                throw new WorkflowException("Điểm bấm này không thuộc chương trình FPT đã chọn.");
            Native.RECT rect;
            if (!Native.GetClientRect(root, out rect) || !Native.ScreenToClient(root, ref p) ||
                p.X < 0 || p.Y < 0 || p.X >= rect.R || p.Y >= rect.B)
                throw new WorkflowException("Trỏ bên trong phần nội dung cửa sổ FPT.");
            int dpi = Native.Dpi(root);
            if (target == CaptureTarget.Export && !ReportPreviewWait.IsExportToolbarPoint(p.X, p.Y, rect.R, rect.B, dpi))
                throw new WorkflowException("Trỏ vào giữa biểu tượng Export đầu tiên ở góc trên bên trái của bản xem trước.");

            settings.ProcessName = process;
            return new MacroPoint { X = p.X, Y = p.Y, Width = rect.R, Height = rect.B, Dpi = dpi, Captured = true };
        }

        private static bool IsFptLookup(IntPtr dialog, MacroSettings settings)
        {
            uint pid = Native.Pid(dialog);
            IntPtr owner = Native.GetWindow(dialog, 4); // GW_OWNER
            while (owner != IntPtr.Zero && Native.Pid(owner) == pid)
            {
                string title = Native.Title(owner);
                if (title.IndexOf(settings.MainTitle, StringComparison.OrdinalIgnoreCase) >= 0 &&
                    title.IndexOf(settings.ScreenTitle, StringComparison.OrdinalIgnoreCase) >= 0) return true;
                owner = Native.GetWindow(owner, 4);
            }
            return false;
        }
    }

    public sealed class WindowsMacroDriver : IMacroDriver
    {
        private readonly MacroSettings settings;
        private readonly Action<string> log;
        private IntPtr main, dialog;
        private uint pid;
        private CancellationToken token;
        private HashSet<IntPtr> reportsBeforeSave;
        private IntPtr openedReport;
        private MacroPoint valuePoint;
        private string draftValue, selectedValue;
        private long lastRptBytes;
        private readonly HashSet<string> sentVouchers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public WindowsMacroDriver(MacroSettings settings, Action<string> log = null)
        {
            this.settings = settings;
            this.log = log ?? delegate { };
        }

        private void Note(string message)
        {
            try { log(message); } catch { }
        }

        private void CheckCancel()
        {
            token.ThrowIfCancellationRequested();
            if ((Native.GetAsyncKeyState(123) & 0x8000) != 0) throw new OperationCanceledException("Đã nhấn F12.", token);
        }
        private void Guard(IntPtr window)
        {
            CheckCancel();
            if (window == IntPtr.Zero || !Native.IsWindow(window) || Native.Pid(window) != pid || !Native.IsWindowEnabled(window) || Native.IsIconic(window))
                throw new WorkflowException("FPT chưa sẵn sàng hoặc có hộp thoại đang chặn. Macro đã dừng.");
            if (Native.Root(Native.GetForegroundWindow()) != window)
                throw new WorkflowException("Đã chuyển sang cửa sổ khác hoặc có thông báo mới. Macro đã dừng.");
            string title = Native.Title(window);
            if (window == main && (title.IndexOf(settings.MainTitle, StringComparison.OrdinalIgnoreCase) < 0 || title.IndexOf(settings.ScreenTitle, StringComparison.OrdinalIgnoreCase) < 0))
                throw new WorkflowException("Hãy mở đúng màn hình Xuất dược nội bộ.");
            if (window == dialog && title.IndexOf(settings.LookupTitle, StringComparison.OrdinalIgnoreCase) < 0)
                throw new WorkflowException("Hộp chọn phiếu đã thay đổi. Macro đã dừng.");
        }
        private void Wait(int ms, IntPtr window)
        {
            Stopwatch watch = Stopwatch.StartNew();
            while (watch.ElapsedMilliseconds < ms) { Guard(window); Thread.Sleep(25); }
            Guard(window);
        }
        private void WaitResponsive(int settleMs, IntPtr window)
        {
            Wait(settleMs, window);
            Stopwatch watch = Stopwatch.StartNew();
            while (true)
            {
                Guard(window); UIntPtr answer;
                // WM_NULL waits for the UI thread to answer; it does not verify a saved HIS transaction.
                if (Native.SendMessageTimeout(window, 0, UIntPtr.Zero, IntPtr.Zero, 2, 100, out answer) != IntPtr.Zero)
                { Guard(window); return; }
                if (watch.ElapsedMilliseconds >= 15000)
                    throw new WorkflowException("FPT chưa phản hồi. Macro đã dừng ở thao tác hiện tại.");
                Wait(50, window);
            }
        }
        private void Press(IntPtr window, ushort key, bool ctrl)
        { Guard(window); Native.Press(key, ctrl); }
        private void Step(IntPtr window, ushort key, bool ctrl)
        { Press(window, key, ctrl); Wait(settings.DelayMs, window); }

        private void Click(IntPtr window, MacroPoint p, string label)
        {
            Guard(window); Native.RECT rect; Native.GetClientRect(window, out rect);
            if (p == null || !p.Captured) throw new WorkflowException("Chưa chọn điểm bấm: " + label);
            if (rect.R != p.Width || rect.B != p.Height || (p.Dpi > 0 && Native.Dpi(window) != p.Dpi))
                throw new WorkflowException("Kích thước cửa sổ FPT đã đổi. Chọn lại riêng điểm bấm " + label + ".");
            Native.POINT screen = new Native.POINT(p.X, p.Y);
            if (p.X < 0 || p.Y < 0 || p.X >= rect.R || p.Y >= rect.B || !Native.ClientToScreen(window, ref screen))
                throw new WorkflowException("Vị trí " + label + " không hợp lệ. Hãy chọn lại điểm bấm.");
            if (Native.Root(Native.WindowFromPoint(screen)) != window) throw new WorkflowException("Điểm bấm " + label + " đang bị che.");
            Native.SetCursorPos(screen.X, screen.Y); Guard(window);
            Native.POINT current; Native.GetCursorPos(out current);
            if (current.X != screen.X || current.Y != screen.Y || Native.Root(Native.WindowFromPoint(current)) != window)
                throw new WorkflowException("Con trỏ đã di chuyển. Macro đã dừng.");
            Native.LeftClick();
        }

        public void BeginCycle(CancellationToken cancellation)
        {
            token = cancellation;
            if (main == IntPtr.Zero)
            {
                if (!settings.Ready) throw new WorkflowException("Hãy chọn nút ... cạnh Số phiếu lĩnh.");
                main = Native.Root(Native.GetForegroundWindow());
                pid = Native.Pid(main);
                Guard(main);
                if (!String.Equals(Native.ProcessName(main), settings.ProcessName, StringComparison.OrdinalIgnoreCase))
                    throw new WorkflowException("Đưa màn hình FPT Xuất dược nội bộ ra trước khi bắt đầu.");
            }

            IntPtr active = Native.Root(Native.GetForegroundWindow());
            if (dialog != IntPtr.Zero && active == dialog)
            {
                Press(dialog, 27, false);
                WaitForMain(dialog, "đóng hộp chọn phiếu bằng Esc");
            }
            else
            {
                Press(main, 27, false);
                WaitResponsive(settings.DelayMs, main);
            }
            dialog = IntPtr.Zero;

            Press(main, 87, true);
            IntPtr target = WaitAfterCloseVoucher();
            // Enter once on the FPT window returned by Ctrl+W, regardless of its prompt text.
            Press(target, 13, false);
            if (target == main) WaitResponsive(Math.Max(100, settings.DelayMs), main);
            else WaitForMain(target, "xác nhận bằng Enter");
        }

        private IntPtr WaitAfterCloseVoucher()
        {
            Stopwatch watch = Stopwatch.StartNew();
            while (true)
            {
                CheckCancel();
                IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active == main && Native.IsWindowEnabled(main))
                {
                    Guard(main);
                    // Give FPT time to display the confirmation before sending Enter to the main screen.
                    if (watch.ElapsedMilliseconds >= Math.Max(800, settings.DelayMs * 2))
                    {
                        UIntPtr answer;
                        if (Native.SendMessageTimeout(main, 0, UIntPtr.Zero, IntPtr.Zero, 2, 100, out answer) != IntPtr.Zero &&
                            Native.Root(Native.GetForegroundWindow()) == main && Native.IsWindowEnabled(main))
                            return main;
                    }
                }
                else if (active != main)
                {
                    if (!OwnedByMain(active) || !Native.IsWindowEnabled(active))
                        throw new WorkflowException("Có cửa sổ khác sau Ctrl+W. Macro đã dừng trước Enter.");
                    Guard(active);
                    return active;
                }
                if (watch.ElapsedMilliseconds >= 8000)
                    throw new WorkflowException("FPT chưa trở về màn hình xuất sau Ctrl+W. Macro đã dừng trước Enter.");
                Thread.Sleep(25);
            }
        }

        public void NewVoucher(CancellationToken cancellation)
        {
            token = cancellation;
            Press(main, 78, true);
            WaitResponsive(Math.Max(180, settings.DelayMs * 2), main);
            valuePoint = VoucherField.Resolve(main, settings);
            draftValue = VoucherField.Read(main, valuePoint);
            selectedValue = null;
        }
        public void OpenLookup(CancellationToken cancellation)
        {
            token = cancellation; Click(main, settings.Lookup, "nút ..."); Stopwatch watch = Stopwatch.StartNew();
            while (true)
            {
                CheckCancel(); IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active != main)
                {
                    if (!OwnedByMain(active) || Native.Title(active).IndexOf(settings.LookupTitle, StringComparison.OrdinalIgnoreCase) < 0)
                        throw new WorkflowException("Có cửa sổ khác khi mở danh sách phiếu. Macro đã dừng.");
                    dialog = active; Guard(dialog); WaitResponsive(Math.Max(100, settings.DelayMs), dialog); return;
                }
                if (watch.ElapsedMilliseconds > 15000) throw new WorkflowException("Chưa mở được hộp Số phiếu lĩnh. Kiểm tra lại điểm bấm nút ...");
                Thread.Sleep(30);
            }
        }
        private bool ChooseStandardCombo(string caption)
        {
            IntPtr combo = Native.Focus();
            for (int i = 0; combo != IntPtr.Zero && combo != dialog && i < 4; i++, combo = Native.GetParent(combo))
            {
                if (Native.Root(combo) != dialog) return false;
                if (Native.Class(combo).IndexOf("combobox", StringComparison.OrdinalIgnoreCase) < 0) continue;
                Guard(dialog); UIntPtr answer;
                UIntPtr fromStart = UIntPtr.Size == 8 ? new UIntPtr(UInt64.MaxValue) : new UIntPtr(UInt32.MaxValue);
                if (Native.SendStringTimeout(combo, 0x0158, fromStart, caption, 2, 800, out answer) == IntPtr.Zero || answer.ToUInt64() > 1000) return false; // CB_FINDSTRINGEXACT
                uint index = (uint)answer.ToUInt64(); Guard(dialog);
                if (Native.SendMessageTimeout(combo, 0x014E, new UIntPtr(index), IntPtr.Zero, 2, 800, out answer) == IntPtr.Zero || answer.ToUInt64() != index) return false; // CB_SETCURSEL
                IntPtr parent = Native.GetParent(combo); int controlId = Native.GetDlgCtrlID(combo);
                Guard(dialog);
                if (Native.SendMessageTimeout(parent, 0x0111, new UIntPtr((uint)((controlId & 0xffff) | (9 << 16))), combo, 2, 800, out answer) == IntPtr.Zero)
                    throw new WorkflowException("FPT chưa phản hồi khi chọn " + caption + ". Macro đã dừng."); // CBN_SELENDOK
                Guard(dialog);
                if (Native.SendMessageTimeout(parent, 0x0111, new UIntPtr((uint)((controlId & 0xffff) | (1 << 16))), combo, 2, 800, out answer) == IntPtr.Zero)
                    throw new WorkflowException("FPT chưa phản hồi khi chọn " + caption + ". Macro đã dừng."); // CBN_SELCHANGE
                Wait(settings.DelayMs, dialog); return true;
            }
            return false;
        }
        private void TypeFocused(string value)
        {
            Step(dialog, 65, true); Guard(dialog); Native.Unicode(value); Wait(settings.DelayMs, dialog);
        }
        public void ConfigureFilter(CancellationToken cancellation)
        {
            token = cancellation;
            ApplyFilter("Tổng hợp", "1");
        }
        public void FilterDepartment(string name, CancellationToken cancellation)
        {
            token = cancellation;
            ApplyFilter("Nơi lĩnh", name);
            Guard(dialog);
            Native.PressAlt(0x33); // 3 on the number row.
            WaitResponsive(Math.Max(200, settings.DelayMs * 2), dialog);
        }
        private void ApplyFilter(string field, string value)
        {
            Step(dialog, 117, false);
            if (!ChooseStandardCombo(field)) TypeFocused(field);
            Step(dialog, 119, false);
            TypeFocused(value);
            Press(dialog, 13, false);
            WaitResponsive(Math.Max(200, settings.DelayMs * 2), dialog);
        }
        public void SortDepartment(CancellationToken cancellation)
        {
            token = cancellation;
            Click(dialog, settings.Department, "tiêu đề cột Nơi lĩnh");
            WaitResponsive(Math.Max(100, settings.DelayMs), dialog);
        }

        private VoucherRow ReadLookupRow()
        {
            IntPtr target = dialog;
            Guard(target);
            // An accessibility provider may stop responding. This task only reads the captured dialog.
            var read = Task.Factory.StartNew(() => VoucherGrid.Read(target), CancellationToken.None,
                TaskCreationOptions.None, TaskScheduler.Default);
            var elapsed = Stopwatch.StartNew();
            while (!read.IsCompleted)
            {
                Guard(target);
                if (elapsed.ElapsedMilliseconds >= 3500)
                    throw new WorkflowException("Bảng FPT chưa trả về Nơi lĩnh. Đã dừng trước Enter và Ctrl+S.");
                Thread.Sleep(25);
            }
            Guard(target);
            return read.GetAwaiter().GetResult();
        }

        public bool TryChooseVoucher(CancellationToken cancellation)
        {
            token = cancellation;
            Step(dialog, 116, false);
            VoucherRow expected = null;
            if (!settings.ExportRpt)
            {
                expected = VoucherRow.FindEligible(ReadLookupRow,
                    delegate { Step(dialog, 0x24, true); }, // Ctrl+Home
                    delegate { Step(dialog, 0x28, false); WaitResponsive(settings.DelayMs, dialog); }); // Down
                if (expected == null)
                {
                    Note("Không còn dòng đủ điều kiện trong danh sách hiện tại. Bỏ qua lượt này.");
                    return false;
                }
                var current = ReadLookupRow();
                if (current == null || !VoucherRow.Same(current.Number, expected.Number) ||
                    !VoucherRow.Same(current.Department, expected.Department))
                    throw new WorkflowException("Dòng đang chọn đã thay đổi. Đã dừng trước Enter.");
            }
            Press(dialog, 13, false);
            Stopwatch watch = Stopwatch.StartNew();
            while (true)
            {
                CheckCancel();
                IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active == main)
                {
                    WaitResponsive(Math.Max(350, settings.DelayMs * 3), main);
                    dialog = IntPtr.Zero;
                    var loading = Stopwatch.StartNew();
                    do
                    {
                        Guard(main);
                        string value = VoucherField.Read(main, valuePoint);
                        if (!String.IsNullOrWhiteSpace(value) && value != draftValue &&
                            (expected == null || VoucherRow.Same(value, expected.Number)))
                        {
                            selectedValue = value;
                            return true;
                        }
                        Thread.Sleep(50);
                    } while (loading.ElapsedMilliseconds < 3000);
                    if (expected != null)
                        throw new WorkflowException("Số phiếu lĩnh chưa khớp với Số chứng từ của dòng đã kiểm tra. Đã dừng trước Ctrl+S.");
                    throw new WorkflowException("Hộp chọn đã đóng nhưng ô Số phiếu lĩnh chưa nhận phiếu. Đã dừng trước Ctrl+S.");
                }
                if (active != dialog) throw new WorkflowException("Có thông báo khác khi chọn phiếu. Macro đã dừng.");
                if (watch.ElapsedMilliseconds >= 10000)
                {
                    Guard(dialog);
                    return false;
                }
                Thread.Sleep(30);
            }
        }
        public void SaveOnce(CancellationToken cancellation, Action sent)
        {
            token = cancellation;
            Guard(main);
            if (settings.ExportRpt)
            {
                try { RptFile.CheckDestination(lastRptBytes); }
                catch (Exception e) { throw new BeforeSaveException("Chưa ghi được vào thư mục RPT. " + e.Message); }
            }
            if (selectedValue == null || VoucherField.Read(main, valuePoint) != selectedValue)
                throw new BeforeSaveException("Số phiếu lĩnh đã thay đổi trước Ctrl+S.");
            if (sentVouchers.Contains(selectedValue))
                throw new BeforeSaveException("Phiếu này đã nhận Ctrl+S trong phiên hiện tại. Kiểm tra FPT trước khi xử lý lại.");
            reportsBeforeSave = new HashSet<IntPtr>(RptExporter.ReportWindows(pid));
            openedReport = IntPtr.Zero;
            var priorNotices = settings.RequireSaveNotice ? SaveNotice.ReadStatus(main, CheckCancel) : null;
            bool saveConfirmed = false;
            var nextStatusRead = 0L;
            IntPtr acknowledged = IntPtr.Zero;
            Press(main, 83, true);
            sent();
            sentVouchers.Add(selectedValue);
            int settle = Math.Max(450, settings.DelayMs * 4);
            Note("Ctrl+S đã gửi. Đang chờ FPT phản hồi.");
            var readiness = new PostSaveReadiness(settings.DelayMs);
            Stopwatch watch = Stopwatch.StartNew();
            IntPtr lastVisible = IntPtr.Zero;
            while (true)
            {
                CheckCancel();
                IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active != IntPtr.Zero) lastVisible = active;
                if (settings.RequireSaveNotice && !saveConfirmed)
                {
                    if (active == main && Native.IsWindowEnabled(main) && watch.ElapsedMilliseconds >= nextStatusRead)
                    {
                        var notices = SaveNotice.ReadStatus(main, CheckCancel);
                        saveConfirmed = !notices.IsSubsetOf(priorNotices);
                        priorNotices.IntersectWith(notices);
                        nextStatusRead = watch.ElapsedMilliseconds + 250;
                    }
                    else if (active != acknowledged && OwnedByMain(active) && !RptExporter.IsReportWindow(active, pid) &&
                        Native.IsWindowEnabled(active) && SaveNotice.IsSuccessDialog(active, pid))
                    {
                        Press(active, 13, false);
                        acknowledged = active;
                        saveConfirmed = true;
                    }
                    if (saveConfirmed) Note("FPT đã báo lưu thành công cho lượt hiện tại.");
                }
                if (IsNewReport(active))
                {
                    if (settings.RequireSaveNotice && !saveConfirmed)
                        throw new WorkflowException("Xem trước đã mở trước khi thấy FPT báo lưu thành công. Kiểm tra phiếu trên FPT.");
                    openedReport = active;
                    if (!settings.ExportRpt)
                    {
                        ClosePreview(active);
                        return;
                    }
                    Note("FPT đã mở Xem trước ngay sau Ctrl+S.");
                    return;
                }

                UIntPtr response;
                bool ready = active == main && Native.IsWindowEnabled(main) &&
                    Native.SendMessageTimeout(main, 0, UIntPtr.Zero, IntPtr.Zero, 2, 100, out response) != IntPtr.Zero &&
                    Native.Root(Native.GetForegroundWindow()) == main;
                if (readiness.Observe(watch.ElapsedMilliseconds, ready) && (!settings.RequireSaveNotice || saveConfirmed))
                {
                    Guard(main);
                    if (VoucherField.Read(main, valuePoint) != selectedValue)
                        throw new WorkflowException("Số phiếu trên màn hình đã đổi sau Ctrl+S. Kiểm tra phiếu trong FPT.");
                    Note("FPT đã ổn định sau Ctrl+S (" + watch.ElapsedMilliseconds + " ms).");
                    return;
                }
                if (watch.ElapsedMilliseconds >= Math.Max(15000, settle + 1000))
                    throw new WorkflowException((settings.RequireSaveNotice && !saveConfirmed ? "Chưa thấy xác nhận lưu mới của FPT. " : "") + "FPT chưa sẵn sàng sau Ctrl+S. Cửa sổ gần nhất: " +
                        DescribePreviewWait(lastVisible) + ".");
                Thread.Sleep(50);
            }
        }

        public string ExportRpt(CancellationToken cancellation, RptAttempt attempt)
        {
            token = cancellation;
            CheckCancel();
            IntPtr active = Native.Root(Native.GetForegroundWindow());
            IntPtr report = IsNewReport(active) ? active : openedReport;
            if (report == IntPtr.Zero)
            {
                Guard(main);
                if (VoucherField.Read(main, valuePoint) != selectedValue)
                    throw new WorkflowException("Số phiếu lĩnh đã đổi trước khi mở Xem trước.");
                Press(main, 0x4d, true); // Ctrl+M mở Xem trước.
                Note("Đã gửi Ctrl+M. Đang chờ Xem trước BCDP_021.");
                report = ReportPreviewWait.ForForeground(
                    () => Native.Root(Native.GetForegroundWindow()),
                    IsNewReport, CheckCancel, 20000, DescribePreviewWait);
            }

            Guard(report);
            if (!IsNewReport(report))
                throw new WorkflowException("Không xác nhận được cửa sổ Xem trước của phiếu vừa lưu.");
            Note("Đã nhận diện Xem trước BCDP_021.");
            try
            {
                string path = RptExporter.Save(report, pid, settings.ExportButtonPoint, CheckCancel, Note, attempt);
                if (!SameVerifiedFile(attempt)) throw new WorkflowException("File RPT đã thay đổi trước khi đóng Xem trước.");
                ClosePreview(report);
                if (!SameVerifiedFile(attempt))
                    throw new WorkflowException("File RPT đã thay đổi trước khi kết thúc lượt.");
                lastRptBytes = attempt.VerifiedLength;
                return path;
            }
            catch
            {
                attempt.Close();
                attempt.ReadableAtStop = attempt.Submitted && RptFile.IsReadableReport(attempt.Path);
                attempt.Verified = attempt.Verified && attempt.ReadableAtStop && SameVerifiedFile(attempt);
                throw;
            }
        }

        private static bool SameVerifiedFile(RptAttempt attempt)
        {
            var file = new System.IO.FileInfo(attempt.Path);
            return file.Exists && file.Length == attempt.VerifiedLength && file.LastWriteTimeUtc == attempt.VerifiedWriteTime;
        }

        private void ClosePreview(IntPtr report)
        {
            if (Native.Root(Native.GetForegroundWindow()) != report)
            {
                Note("Đang chờ đúng cửa sổ Xem trước để đóng.");
                bool attemptedActivation = false;
                ReportPreviewWait.ForForeground(() =>
                {
                    IntPtr front = Native.Root(Native.GetForegroundWindow());
                    if (!attemptedActivation && front == main && IsNewReport(report) && Native.IsWindowEnabled(report))
                    {
                        attemptedActivation = true;
                        Native.SetForegroundWindow(report);
                    }
                    return Native.Root(Native.GetForegroundWindow());
                }, h => h == report && IsNewReport(h), CheckCancel, 8000, DescribePreviewWait,
                "Chưa đưa được Xem trước lên trước để gửi Alt+F4.");
            }
            Guard(report);
            if (!IsNewReport(report))
                throw new WorkflowException("Cửa sổ Xem trước đã thay đổi.");
            Native.PressAlt(0x73); // Alt+F4 chỉ gửi đến Xem trước vừa xuất.
            Note("Đã gửi Alt+F4 cho cửa sổ Xem trước.");
            Stopwatch closing = Stopwatch.StartNew();
            while (Native.IsWindowVisible(report) && Native.Pid(report) == pid)
            {
                CheckCancel();
                if (closing.ElapsedMilliseconds >= 8000)
                    throw new WorkflowException("Cửa sổ Xem trước chưa đóng sau Alt+F4.");
                Thread.Sleep(25);
            }
            WaitForMain(report, "đóng cửa sổ Xem trước", true);
            openedReport = IntPtr.Zero;
            reportsBeforeSave = null;
        }

        private bool IsNewReport(IntPtr window)
        {
            return reportsBeforeSave != null && !reportsBeforeSave.Contains(window) &&
                RptExporter.IsReportWindow(window, pid) && OwnedByMain(window);
        }
        private string DescribePreviewWait(IntPtr active)
        {
            if (active == IntPtr.Zero) return "chưa có cửa sổ ở phía trước";
            string title = Native.Title(active).Replace('\r', ' ').Replace('\n', ' ');
            if (title.Length > 120) title = title.Substring(0, 120);
            if (String.IsNullOrWhiteSpace(title)) title = Native.Class(active);
            if (reportsBeforeSave != null && reportsBeforeSave.Contains(active))
                title += " (cửa sổ đã mở trước Ctrl+S)";
            else if (Native.Pid(active) != pid)
                title += " (khác tiến trình FPT)";
            return title;
        }

        private void WaitForMain(IntPtr leaving, string action, bool waitThroughTransition = false)
        {
            Stopwatch watch = Stopwatch.StartNew();
            while (true)
            {
                CheckCancel(); IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active == main && Native.IsWindowEnabled(main))
                { Guard(main); WaitResponsive(Math.Max(100, settings.DelayMs), main); return; }
                if (!waitThroughTransition && active != leaving && active != main)
                    throw new WorkflowException("Có cửa sổ khác khi " + action + ". Macro đã dừng.");
                if (watch.ElapsedMilliseconds >= 8000)
                    throw new WorkflowException("FPT chưa trở về màn hình xuất sau khi " + action + ". Macro đã dừng.");
                Thread.Sleep(25);
            }
        }
        private bool OwnedByMain(IntPtr window)
        {
            if (window == IntPtr.Zero || window == main || Native.Pid(window) != pid) return false;
            IntPtr owner = window;
            for (int depth = 0; depth < 8; depth++)
            {
                owner = Native.GetWindow(owner, 4); // GW_OWNER
                if (owner == IntPtr.Zero) return false;
                if (owner == main) return true;
            }
            return false;
        }
    }
}
