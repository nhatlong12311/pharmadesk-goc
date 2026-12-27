using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;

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

    public sealed class WindowsMacroDriver : IMacroDriver, IRecoverableMacroDriver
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
        private string activeDepartment, selectedDepartment;
        // -1 follows F5. A duplicate on an unreadable grid starts a scan from Home.
        private int duplicateOffset = -1;
        private long lastRptBytes;
        private readonly HashSet<string> sentVouchers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private bool saveReserved, saveDispatchCompleted, saveObserved, saveConfirmed, failedOperationNotice, exportCanceled, previewRequested;
        private HashSet<IntPtr> priorSaveNotices;
        private int confirmedSaves;
        private bool inspectLookup, closingVoucher, useDefaultClose;
        private bool awaitingLookup;

        private bool closeDispatched;
        private IntPtr escapedNotice;

        private RptExporter.Session exportSession;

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

        private string ReadVoucher()
        {
            CheckCancel();
            return VoucherField.Read(main, valuePoint, CheckCancel);
        }

        private SkipVoucherException Unreadable(string reason)
        {
            selectedDepartment = selectedValue = null;
            return new SkipVoucherException(reason);
        }

        private string ReadBeforeSave(Func<string> read)
        {
            string code;
            try { code = read(); }
            catch (OperationCanceledException) { throw; }
            catch (Exception e) { throw Unreadable("Không đọc được mã phiếu. " + e.Message); }
            // The draft can be empty. A nonempty value must be a complete code.
            if (code == null || (code.Length != 0 && !VoucherRow.ValidCode(code)))
                throw Unreadable("Mã phiếu không đầy đủ.");
            return code;
        }

        private void RequireSavedVoucher(string message)
        {
            // The save is already on record. An unreadable field must not
            // trigger another save or keep retrying an unstarted export.
            try
            {
                if (ReadVoucher() != selectedValue) throw new WorkflowException(message);
            }
            catch (OperationCanceledException) { throw; }
            catch
            {
                failedOperationNotice = true;
                throw;
            }
        }

        private HashSet<IntPtr> ReadSaveStatus()
        {
            Stopwatch read = Stopwatch.StartNew();
            return SaveNotice.ReadStatus(main, () =>
            {
                CheckCancel();
                if (read.ElapsedMilliseconds >= 2000)
                    throw new TimeoutException("FPT chưa trả trạng thái lưu; sẽ kiểm tra lại sau.");
            });
        }
        private void Guard(IntPtr window)
        {
            CheckCancel();
            if (window == IntPtr.Zero || !Native.IsWindow(window) || Native.Pid(window) != pid || !Native.IsWindowEnabled(window) || Native.IsIconic(window))
                throw new WorkflowException("FPT chưa sẵn sàng hoặc có hộp thoại đang chặn. Chưa tiếp tục thao tác.");
            if (Native.Root(Native.GetForegroundWindow()) != window)
                throw new WorkflowException("Đã chuyển sang cửa sổ khác hoặc có thông báo mới. Chưa tiếp tục thao tác.");
            if (window != main && window != dialog) return;
            string title = Native.Title(window);
            if (window == main && (title.IndexOf(settings.MainTitle, StringComparison.OrdinalIgnoreCase) < 0 || title.IndexOf(settings.ScreenTitle, StringComparison.OrdinalIgnoreCase) < 0))
                throw new WorkflowException("Hãy mở đúng màn hình Xuất dược nội bộ.");
            if (window == dialog && title.IndexOf(settings.LookupTitle, StringComparison.OrdinalIgnoreCase) < 0)
                throw new WorkflowException("Hộp chọn phiếu đã thay đổi. Chưa tiếp tục thao tác.");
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
                    throw new WorkflowException("FPT chưa phản hồi. Chưa tiếp tục thao tác hiện tại.");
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
                throw new WorkflowException("Con trỏ đã di chuyển. Chưa tiếp tục thao tác.");
            Native.LeftClick();
        }

        public void BeginCycle(CancellationToken cancellation)
        {
            token = cancellation;
            CheckCancel();
            if (PendingWork.HasRunning)
                throw new WorkflowException("Thao tác của lượt trước chưa trả về; chưa gửi thao tác cho vòng mới.");
            if (main == IntPtr.Zero)
            {
                if (!settings.Ready) throw new WorkflowException("Hãy chọn nút ... cạnh Số phiếu lĩnh.");
                IntPtr candidate = Native.Root(Native.GetForegroundWindow());
                if (!IsMainCandidate(candidate))
                    throw new WorkflowException("Đưa màn hình FPT Xuất dược nội bộ ra trước khi bắt đầu.");
                main = candidate;
                pid = Native.Pid(main);
                Guard(main);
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
            closingVoucher = true;
            closeDispatched = false;
            IntPtr target = WaitAfterCloseVoucher();
            if (target == main)
            {
                closeDispatched = true;
                Press(main, 13, false);
                Note("Đã gửi Enter sau Ctrl+W trên màn hình xuất.");
                WaitResponsive(Math.Max(100, settings.DelayMs), main);
            }
            else
            {
                string detail;
                if (!TryConfirmClose(target, CheckCancel, out detail))
                    throw new WorkflowException(detail);
                Note(detail);
                WaitForMain(target, "đóng hộp thoại sau Ctrl+W");
            }
            escapedNotice = IntPtr.Zero;
            closingVoucher = useDefaultClose = false;
        }

        private bool IsDefaultClosePrompt(IntPtr window)
        {
            // FPT can show a custom modal without publishing a Win32 owner.
            // In that case require a disabled main and the same FPT UI thread.
            if (window == IntPtr.Zero || window == main || Native.Pid(window) != pid ||
                !Native.IsWindowVisible(window) || !Native.IsWindowEnabled(window)) return false;
            if (OwnedByMain(window)) return true;
            uint ignored;
            return !Native.IsWindowEnabled(main) &&
                Native.GetWindowThreadProcessId(window, out ignored) == Native.GetWindowThreadProcessId(main, out ignored);
        }

        private bool TryConfirmClose(IntPtr window, Action check, out string detail)
        {
            detail = "Đang chờ trở về màn hình xuất sau Ctrl+W.";
            if (closeDispatched) return false;
            if (useDefaultClose)
            {
                // Empty or unreadable lookup: use Enter once, without inspecting
                // the prompt's text or buttons. Still require the FPT window.
                check();
                if (!IsDefaultClosePrompt(window)) return false;
                closeDispatched = true;
                Press(window, 13, false);
                detail = "Đã gửi Enter sau Ctrl+W để bắt đầu lượt mới.";
                return true;
            }
            if (!IsFptNotice(window)) return false;

            // Keep the operator's explicit Yes/No choices when available. FPT
            // also draws prompts without exposing their buttons to Windows.
            bool failed, canceled;
            closeDispatched = true;
            if (!Native.TryDismissDialog(window, pid, main, check, DialogContext.CloseVoucher, out failed, out canceled, out detail))
            {
                check();
                if (!IsFptNotice(window)) return false;
                Press(window, 13, false);
                detail = "Đã gửi Enter sau Ctrl+W.";
                // Some custom prompts consume Enter but stay open until Esc.
                WaitAfterEnter(window, check);
                if (Native.Root(Native.GetForegroundWindow()) == window && OwnedByMain(window))
                {
                    return TryAdvanceNotice(window, check, false, out detail);
                }
            }
            return true;
        }

        private void WaitAfterEnter(IntPtr window, Action check)
        {
            // Let FPT switch focus before choosing where the trailing Esc goes.
            var elapsed = Stopwatch.StartNew();
            int delay = Math.Max(200, settings.DelayMs);
            while (elapsed.ElapsedMilliseconds < delay)
            {
                check();
                IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active != IntPtr.Zero && active != main && active != window) break;
                Thread.Sleep(25);
            }
            check();
        }

        private bool IsFptNotice(IntPtr window)
        {
            if (!OwnedByMain(window)) return false;
            IntPtr owner = Native.GetWindow(window, 4);
            return (owner == main || (owner == dialog && IsLookupWindow(owner))) &&
                Native.IsWindowVisible(window) && Native.IsWindowEnabled(window) &&
                !IsLookupWindow(window) && !RptExporter.IsReportWindow(window, pid) &&
                !RptExporter.IsExportDialog(window);
        }

        private bool TryAdvanceNotice(IntPtr window, Action check, bool enter, out string detail)
        {
            detail = "Chờ đóng thông báo FPT: " + DescribePreviewWait(window) + ".";
            if (window == escapedNotice || HasPendingWork() || !IsFptNotice(window)) return false;
            check();
            escapedNotice = window;
            if (enter)
            {
                Press(window, 13, false);
                WaitAfterEnter(window, check);
            }
            IntPtr active = Native.Root(Native.GetForegroundWindow());
            if (active != main && !(active == dialog && IsLookupWindow(active)) &&
                (active != window || !IsFptNotice(active))) return false;
            Press(active, 27, false);
            detail = enter ? "Đã gửi Enter → Esc cho thông báo FPT." : "Đã gửi Esc để thoát thông báo FPT.";
            return true;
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
                else if (active != IntPtr.Zero && active != main)
                {
                    if (useDefaultClose ? IsDefaultClosePrompt(active) : OwnedByMain(active) && Native.IsWindowEnabled(active))
                    {
                        Guard(active);
                        return active;
                    }
                    // Ignore a transient foreground change rather than typing into
                    // another application or abandoning this Ctrl+W immediately.
                }
                if (watch.ElapsedMilliseconds >= 8000)
                    throw new WorkflowException("FPT chưa trở về màn hình xuất sau Ctrl+W. Chưa gửi Enter.");
                Thread.Sleep(25);
            }
        }

        public void NewVoucher(CancellationToken cancellation)
        {
            token = cancellation;
            Press(main, 78, true);
            WaitResponsive(Math.Max(180, settings.DelayMs * 2), main);
            selectedDepartment = selectedValue = draftValue = null;
            saveReserved = saveDispatchCompleted = saveObserved = saveConfirmed = failedOperationNotice = exportCanceled = previewRequested = false;
            priorSaveNotices = null;
            reportsBeforeSave = null;
            openedReport = IntPtr.Zero;
            exportSession = null;
            draftValue = ReadBeforeSave(() =>
            {
                valuePoint = VoucherField.Resolve(main, settings);
                return ReadVoucher();
            });
        }
        public void OpenLookup(CancellationToken cancellation)
        {
            token = cancellation;
            Click(main, settings.Lookup, "nút ...");
            awaitingLookup = true;
            Stopwatch watch = Stopwatch.StartNew();
            while (true)
            {
                CheckCancel();
                IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (IsLookupWindow(active))
                {
                    dialog = active;
                    awaitingLookup = false;
                    Guard(dialog);
                    WaitResponsive(Math.Max(100, settings.DelayMs), dialog);
                    return;
                }
                // Foreground focus or the lookup title can be momentarily absent while FPT opens it.
                if (watch.ElapsedMilliseconds >= 15000 || (watch.ElapsedMilliseconds >= 500 && IsFptNotice(active)))
                    throw new WorkflowException("Chưa mở được hộp Số phiếu lĩnh sau khi bấm nút cạnh ô số phiếu. Cửa sổ trước mặt: " + DescribePreviewWait(active) + ".");
                Thread.Sleep(30);
            }
        }

        private bool IsLookupWindow(IntPtr window)
        {
            return OwnedByMain(window) && Native.IsWindowVisible(window) && Native.IsWindowEnabled(window) &&
                !String.IsNullOrWhiteSpace(settings.LookupTitle) &&
                Native.Title(window).IndexOf(settings.LookupTitle, StringComparison.OrdinalIgnoreCase) >= 0;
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
                    throw new WorkflowException("FPT chưa phản hồi khi chọn " + caption + ". Chưa tiếp tục thao tác."); // CBN_SELENDOK
                Guard(dialog);
                if (Native.SendMessageTimeout(parent, 0x0111, new UIntPtr((uint)((controlId & 0xffff) | (1 << 16))), combo, 2, 800, out answer) == IntPtr.Zero)
                    throw new WorkflowException("FPT chưa phản hồi khi chọn " + caption + ". Chưa tiếp tục thao tác."); // CBN_SELCHANGE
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

        private void GuardGrid(IntPtr grid)
        {
            Guard(dialog);
            if (grid == IntPtr.Zero || grid == dialog || !OwnedByMain(dialog) ||
                Native.Focus() != grid || Native.Root(grid) != dialog || Native.Pid(grid) != pid)
                throw Unreadable("Tiêu điểm đã rời bảng phiếu.");
        }

        private string ReadGrid(IntPtr grid, string kind, bool optional = false)
        {
            GuardGrid(grid);
            string result;
            try { result = VoucherReader.Read(kind, dialog, grid.ToInt64(), 0, CheckCancel); }
            catch (OperationCanceledException) { throw; }
            catch (Exception)
            {
                if (!optional) throw Unreadable("Chưa đọc được mã trong bảng phiếu sau F5.");
                result = null;
            }
            GuardGrid(grid);
            return result;
        }

        private VoucherRow[] ReadRows(IntPtr grid)
        {
            string data = ReadGrid(grid, "rows", true);
            if (data == null) return null; // Provider unavailable, distinct from a known empty list.
            if (data.Length == 0) return new VoucherRow[0];
            return Array.ConvertAll(data.Split('\n'), VoucherRow.Decode);
        }

        private VoucherRow SelectWithoutList(IntPtr grid)
        {
            // Some FPT grids expose just the focused code. Keep that evidence
            // even when neither accessibility provider can enumerate the rows.
            string code = ReadGrid(grid, "grid", true);
            if (code != null)
            {
                duplicateOffset = -1;
                if (sentVouchers.Contains(code))
                {
                    // F5 may have retained the last row while earlier rows are still new.
                    GuardGrid(grid);
                    Step(dialog, 36, true);
                    code = ReadGrid(grid, "grid");
                }
                try
                {
                    string next = SaveRecovery.FindUnsent(sentVouchers, () => code, () =>
                    {
                        GuardGrid(grid);
                        Step(dialog, 40, false);
                        code = ReadGrid(grid, "grid");
                    });
                    if (!VoucherRow.ValidCode(next)) throw Unreadable("Mã dòng đang chọn không đầy đủ.");
                    return new VoucherRow(next, null);
                }
                catch (InvalidOperationException e) { throw Unreadable(e.Message); }
            }

            // With no readable columns, Enter opens the F5 selection. Only
            // advance on a later cycle if the opened code proved to be a duplicate.
            if (duplicateOffset >= 0)
            {
                GuardGrid(grid);
                Step(dialog, 36, true); // Ctrl+Home, independent of the F5 selection
            }
            for (int i = 0; i < duplicateOffset; i++)
            {
                GuardGrid(grid);
                Step(dialog, 40, false);
            }
            Note("Không đọc được bảng sau F5. Mở phiếu và kiểm tra ô Số phiếu lĩnh trước khi lưu.");
            return null;
        }

        private VoucherRow SelectDepartmentRow(IntPtr grid, out bool empty)
        {
            VoucherRow[] rows = ReadRows(grid);
            empty = rows != null && rows.Length == 0;
            if (rows == null) return SelectWithoutList(grid);
            duplicateOffset = -1;
            if (empty) return null;
            int index = VoucherRow.Choose(rows, activeDepartment, sentVouchers);
            if (index < 0) throw Unreadable("Chưa có phiếu mới đọc đủ mã. Kiểm tra lại danh sách ở vòng sau.");
            VoucherRow expected = rows[index];

            // F5 can retain an arbitrary row, and a sort can reverse between two lookups.
            // Start at the nearer end and verify the actual focused row before Enter.
            if (rows.Length > 1)
            {
                bool fromEnd = index > (rows.Length - 1) / 2;
                GuardGrid(grid);
                Step(dialog, (ushort)(fromEnd ? 35 : 36), true); // Ctrl+End / Ctrl+Home
                int steps = fromEnd ? rows.Length - 1 - index : index;
                for (int i = 0; i < steps; i++)
                {
                    GuardGrid(grid);
                    Step(dialog, (ushort)(fromEnd ? 38 : 40), false);
                }
            }
            if (expected.Department.Length > 0 && activeDepartment != null &&
                !String.Equals(activeDepartment, expected.Department, StringComparison.OrdinalIgnoreCase))
            {
                // FPT can still be populating the grid when focus first returns after F5.
                WaitResponsive(Math.Max(150, settings.DelayMs), dialog);
                rows = ReadRows(grid);
                if (rows == null) throw Unreadable("Chưa đối chiếu được danh sách trước khi chuyển khoa.");
                int current = VoucherRow.Choose(rows, activeDepartment, sentVouchers);
                if (current < 0 || !expected.Matches(rows[current]))
                    throw Unreadable("Danh sách vừa thay đổi. Kiểm tra lại khoa đang làm.");
                expected = rows[current];
            }
            string focused = ReadGrid(grid, "focused", true);
            if (focused == null) return new VoucherRow(expected.Code, null);
            VoucherRow actual = VoucherRow.Decode(focused);
            if (!expected.Matches(actual))
                throw Unreadable("Mã phiếu hoặc khoa của dòng đang chọn đã đổi trước Enter.");
            return actual.Department.Length == 0 ? actual : expected;
        }

        public bool TryChooseVoucher(CancellationToken cancellation)
        {
            token = cancellation;
            selectedDepartment = selectedValue = null;
            Step(dialog, 116, false);
            string expected = null;
            bool emptyLookup = false;
            bool batch = !settings.FilterByDepartment && !settings.ExportRpt;
            if (batch)
            {
                IntPtr grid = Native.Focus();
                try
                {
                    var row = SelectDepartmentRow(grid, out emptyLookup);
                    if (row != null)
                    {
                        expected = row.Code;
                        if (row.Department.Length == 0)
                            Note("Không xác định được khoa. Tiếp tục theo mã phiếu " + expected + ".");
                        else
                        {
                            selectedDepartment = row.Department;
                            Note("Đã đối chiếu dòng trước Enter · " + selectedDepartment + " · " + expected + ".");
                        }
                    }
                    GuardGrid(grid);
                }
                catch (SkipVoucherException)
                {
                    // The lookup is still open. BeginCycle will send Esc before Ctrl+W.
                    useDefaultClose = true;
                    throw;
                }
                catch (FormatException)
                {
                    useDefaultClose = true;
                    throw Unreadable("Dữ liệu mã phiếu hoặc khoa sau F5 không đúng định dạng.");
                }
            }
            else if (inspectLookup && !settings.ExportRpt)
            {
                IntPtr grid = Native.Focus();
                expected = SaveRecovery.FindUnsent(sentVouchers,
                    () => ReadBeforeSave(() => ReadGrid(grid, "grid")),
                    () => { GuardGrid(grid); Step(dialog, 40, false); });
                GuardGrid(grid);
            }
            Press(dialog, 13, false);
            Stopwatch watch = Stopwatch.StartNew();
            while (true)
            {
                CheckCancel();
                IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active == main && Native.IsWindowEnabled(main))
                {
                    WaitResponsive(Math.Max(350, settings.DelayMs * 3), main);
                    dialog = IntPtr.Zero;
                    var loading = Stopwatch.StartNew();
                    string value;
                    do
                    {
                        Guard(main);
                        value = ReadBeforeSave(ReadVoucher);
                        if (VoucherRow.ValidCode(value) && !String.Equals(value, draftValue, StringComparison.OrdinalIgnoreCase))
                        {
                            if (emptyLookup)
                                throw Unreadable("Bảng trống vừa xuất hiện phiếu mới. Kiểm tra khoa ở vòng sau.");
                            if (expected != null && !String.Equals(value, expected, StringComparison.OrdinalIgnoreCase))
                                throw Unreadable("Mã phiếu mở ra khác dòng đã kiểm tra.");
                            if (batch && sentVouchers.Contains(value))
                            {
                                if (expected == null)
                                    duplicateOffset = duplicateOffset < Math.Min(sentVouchers.Count, VoucherRow.MaxRows - 1)
                                        ? duplicateOffset + 1 : 0;
                                throw Unreadable("Phiếu " + value + " đã có lệnh lưu trong phiên.");
                            }
                            duplicateOffset = -1;
                            inspectLookup = false;
                            selectedValue = value;
                            return true;
                        }
                        Thread.Sleep(50);
                    } while (loading.ElapsedMilliseconds < 3000);
                    if (expected == null && String.IsNullOrWhiteSpace(draftValue) && String.IsNullOrWhiteSpace(value))
                    {
                        useDefaultClose = true;
                        return false;
                    }
                    throw Unreadable("Hộp chọn đã đóng nhưng ô Số phiếu lĩnh chưa nhận phiếu.");
                }
                if (watch.ElapsedMilliseconds >= 10000 ||
                    (active != dialog && watch.ElapsedMilliseconds >= 500 && IsFptNotice(active)))
                {
                    if (active != dialog)
                        throw new WorkflowException("FPT chưa trở về màn hình xuất sau khi chọn phiếu. Cửa sổ trước mặt: " + DescribePreviewWait(active) + ".");
                    Guard(dialog);
                    useDefaultClose = true;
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
            if (!VoucherRow.ValidCode(selectedValue))
                throw Unreadable("Số phiếu lĩnh trống hoặc không đầy đủ trước Ctrl+S.");
            if (sentVouchers.Contains(selectedValue))
            {
                inspectLookup = !settings.ExportRpt;
                throw new BeforeSaveException("Phiếu " + selectedValue + " đã có lệnh lưu trong phiên. Bỏ lượt, giữ mã để đối chiếu.");
            }
            reportsBeforeSave = new HashSet<IntPtr>(RptExporter.ReportWindows(pid));
            openedReport = IntPtr.Zero;
            if (!settings.ExportRpt && Native.HasOwnedDialog(main, pid, reportsBeforeSave))
                throw new BeforeSaveException("FPT còn hộp thoại đang mở trước Ctrl+S. Chờ trước khi lưu phiếu.");
            priorSaveNotices = settings.RequireSaveNotice ? ReadSaveStatus() : null;
            // Re-read after checking for dialogs and save notices. The field may
            // have changed while FPT was populating the opened voucher.
            if (ReadBeforeSave(ReadVoucher) != selectedValue)
                throw Unreadable("Số phiếu lĩnh đã thay đổi trước Ctrl+S.");
            saveConfirmed = false;
            saveObserved = false;
            try { Guard(main); Native.CheckModifiers(); }
            catch (OperationCanceledException) { throw; }
            catch (Exception error) { throw new BeforeSaveException(error.Message); }
            // Reserve before SendInput: Windows can accept only part of the key sequence.
            // Recovery observes this voucher; it must never send Ctrl+S a second time.
            sentVouchers.Add(selectedValue);
            saveReserved = true;
            saveDispatchCompleted = false;
            Native.Press(83, true);
            saveDispatchCompleted = true;
            if (selectedDepartment != null && !String.Equals(activeDepartment, selectedDepartment, StringComparison.OrdinalIgnoreCase))
            {
                activeDepartment = selectedDepartment;
                Note("Đang xử lý các phiếu của " + activeDepartment + ".");
            }
            sent();
            Note("Ctrl+S đã gửi. Đang chờ FPT phản hồi.");
            ResumeSave(cancellation);
        }

        public void ResumeSave(CancellationToken cancellation)
        {
            token = cancellation;
            CheckCancel();
            if (!saveReserved) throw new BeforeSaveException("Lượt này chưa gửi Ctrl+S; sẽ bắt đầu lại sau khi FPT sẵn sàng.");
            if (saveObserved) return;
            int settle = Math.Max(450, settings.DelayMs * 4);
            var nextStatusRead = 0L;
            var readiness = new PostSaveReadiness(settings.DelayMs);
            Stopwatch watch = Stopwatch.StartNew();
            IntPtr lastVisible = IntPtr.Zero;
            while (true)
            {
                CheckCancel();
                IntPtr active = Native.Root(Native.GetForegroundWindow());
                if (active != IntPtr.Zero) lastVisible = active;
                if (!saveConfirmed && active != main && OwnedByMain(active) && IsMainCandidate(main) &&
                    !RptExporter.IsReportWindow(active, pid))
                {
                    string detail;
                    if (Native.TryAcknowledgeSaveSuccess(active, pid, main, CheckCancel, out detail))
                        ConfirmSave();
                    else if (watch.ElapsedMilliseconds >= settle && IsFptNotice(active) && active != escapedNotice)
                    {
                        // Let the recovery state machine retain the pending save
                        // when the workflow requires a receipt or report.
                        if (settings.ExportRpt || settings.RequireSaveNotice)
                            throw new WorkflowException("FPT hiện thông báo sau Ctrl+S. Đang kiểm tra lượt lưu.");
                        bool failed, canceled;
                        if (Native.TryDismissDialog(active, pid, main, CheckCancel, DialogContext.FptNotice,
                            out failed, out canceled, out detail) || TryAdvanceNotice(active, CheckCancel, true, out detail))
                        {
                            Note(detail);
                            WaitForMain(active, "thoát thông báo sau Ctrl+S");
                            escapedNotice = IntPtr.Zero;
                            saveObserved = true;
                            Note("Đã gửi Ctrl+S cho phiếu " + selectedValue + ". Chưa có xác nhận lưu, cần đối chiếu trên FPT.");
                            return;
                        }
                    }
                }
                if (settings.RequireSaveNotice && !saveConfirmed && active == main &&
                    Native.IsWindowEnabled(main) && watch.ElapsedMilliseconds >= nextStatusRead)
                {
                    Guard(main);
                    var notices = ReadSaveStatus();
                    if (!notices.IsSubsetOf(priorSaveNotices)) ConfirmSave();
                    priorSaveNotices.IntersectWith(notices);
                    nextStatusRead = watch.ElapsedMilliseconds + 250;
                }
                if (IsNewReport(active))
                {
                    if (settings.RequireSaveNotice && !saveConfirmed)
                        throw new WorkflowException("Xem trước đã mở trước khi thấy FPT báo lưu thành công. Kiểm tra phiếu trên FPT.");
                    openedReport = active;
                    if (!settings.ExportRpt)
                    {
                        ClosePreview(active);
                        saveObserved = true;
                        return;
                    }
                    Note("FPT đã mở Xem trước ngay sau Ctrl+S.");
                    saveObserved = true;
                    return;
                }

                UIntPtr response;
                bool ready = active == main && Native.IsWindowEnabled(main) &&
                    Native.SendMessageTimeout(main, 0, UIntPtr.Zero, IntPtr.Zero, 2, 100, out response) != IntPtr.Zero &&
                    Native.Root(Native.GetForegroundWindow()) == main;
                if (readiness.Observe(watch.ElapsedMilliseconds, ready) && (!settings.RequireSaveNotice || saveConfirmed))
                {
                    Guard(main);
                    RequireSavedVoucher("Số phiếu trên màn hình đã đổi sau Ctrl+S. Kiểm tra phiếu trong FPT.");
                    Note("FPT đã ổn định sau Ctrl+S (" + watch.ElapsedMilliseconds + " ms).");
                    saveObserved = true;
                    return;
                }
                if (watch.ElapsedMilliseconds >= Math.Max(15000, settle + 1000))
                    throw new WorkflowException((settings.RequireSaveNotice && !saveConfirmed ? "Chưa thấy xác nhận lưu mới của FPT. " : "") + "FPT chưa sẵn sàng sau Ctrl+S. Cửa sổ gần nhất: " +
                        DescribePreviewWait(lastVisible) + ".");
                Thread.Sleep(50);
            }
        }

        private void ConfirmSave()
        {
            if (saveConfirmed) return;
            saveConfirmed = true;
            Note("FPT xác nhận lưu phiếu " + selectedValue + ". Số phiếu được FPT xác nhận trong phiên: " + (++confirmedSaves) + ".");
        }

        public string ExportRpt(CancellationToken cancellation, RptAttempt attempt)
        {
            token = cancellation;
            try
            {
                CheckCancel();
                if (exportSession == null)
                {
                    IntPtr active = Native.Root(Native.GetForegroundWindow());
                    IntPtr report = IsNewReport(active) ? active : openedReport;
                    if (report == IntPtr.Zero)
                    {
                        Guard(main);
                        RequireSavedVoucher("Số phiếu lĩnh đã đổi trước khi mở Xem trước.");
                        if (!previewRequested)
                        {
                            previewRequested = true;
                            Press(main, 0x4d, true); // Ctrl+M mở Xem trước, chỉ một lần cho lượt này.
                            Note("Đã gửi Ctrl+M. Đang chờ Xem trước BCDP_021.");
                        }
                        report = ReportPreviewWait.ForForeground(
                            () => Native.Root(Native.GetForegroundWindow()),
                            IsNewReport, CheckCancel, 20000, DescribePreviewWait);
                    }
                    Guard(report);
                    if (!IsNewReport(report))
                        throw new WorkflowException("Không xác nhận được cửa sổ Xem trước của phiếu vừa lưu.");
                    openedReport = report;
                    Note("Đã nhận diện Xem trước BCDP_021.");
                    exportSession = new RptExporter.Session(report, pid, settings.ExportButtonPoint, CheckCancel, Note, attempt);
                }
                if (!Object.ReferenceEquals(exportSession.Attempt, attempt))
                    throw new WorkflowException("Lượt xuất trước chưa kết thúc; chưa tạo lượt Save mới.");
                string path = exportSession.Wait(CheckCancel);
                if (!SameVerifiedFile(attempt))
                {
                    exportSession.InvalidateVerification();
                    throw new WorkflowException("File RPT đã thay đổi trước khi đóng Xem trước; sẽ kiểm tra lại cùng file.");
                }
                if (Native.IsWindowVisible(exportSession.Report)) ClosePreview(exportSession.Report);
                if (!SameVerifiedFile(attempt))
                {
                    exportSession.InvalidateVerification();
                    throw new WorkflowException("File RPT đã thay đổi trước khi kết thúc lượt; sẽ kiểm tra lại cùng file.");
                }
                lastRptBytes = attempt.VerifiedLength;
                return path;
            }
            catch
            {
                // Cancel future UI actions, retain the task/attempt and inspect it on recovery.
                // Do not close the shared attempt merely because this observation timed out.
                if (exportSession != null) exportSession.Cancel();
                throw;
            }
        }

        private bool IsMainCandidate(IntPtr window)
        {
            if (window == IntPtr.Zero || !Native.IsWindow(window) || !Native.IsWindowVisible(window) ||
                String.IsNullOrWhiteSpace(settings.MainTitle) || String.IsNullOrWhiteSpace(settings.ScreenTitle)) return false;
            string title = Native.Title(window);
            if (title.IndexOf(settings.MainTitle, StringComparison.OrdinalIgnoreCase) < 0 ||
                title.IndexOf(settings.ScreenTitle, StringComparison.OrdinalIgnoreCase) < 0) return false;
            try { return String.Equals(Native.ProcessName(window), settings.ProcessName, StringComparison.OrdinalIgnoreCase); }
            catch (ArgumentException) { return false; }
            catch (InvalidOperationException) { return false; }
        }

        private void CancelPendingWork()
        {
            PendingWork.CancelAll();
            if (exportSession != null) exportSession.Cancel();
        }

        private bool HasPendingWork()
        {
            return (exportSession != null && exportSession.HasPendingWork) || PendingWork.HasRunning;
        }

        public RecoveryOutcome TryRecover(RecoveryPhase phase, RptAttempt attempt, CancellationToken cancellation, out string detail)
        {
            token = cancellation;
            detail = "Đang chờ đúng màn hình FPT sẵn sàng.";
            Stopwatch recovery = Stopwatch.StartNew();
            Action check = () =>
            {
                CheckCancel();
                if (recovery.ElapsedMilliseconds >= 8000) throw new TimeoutException("FPT chưa phục hồi trong lượt kiểm tra này.");
            };
            var dismissed = new HashSet<IntPtr>();
            try
            {
                check();
                // Cancel future work first. A provider may be waiting for its own
                // modal dialog, so allow only safe native dismissal while it drains.
                if (HasPendingWork()) CancelPendingWork();
                bool lost = main == IntPtr.Zero || !Native.IsWindow(main) || Native.Pid(main) != pid;
                if (lost || (phase == RecoveryPhase.BeforeSave && !IsMainCandidate(main)))
                {
                    IntPtr candidate = Native.Root(Native.GetForegroundWindow());
                    if (!SaveRecovery.CanRebind(phase, settings.ExportRpt, HasPendingWork()) ||
                        !settings.Ready || !IsMainCandidate(candidate) || !Native.IsWindowEnabled(candidate) ||
                        Native.IsIconic(candidate) || Native.GetWindow(candidate, 4) != IntPtr.Zero)
                    {
                        detail = "Đang chờ đúng màn hình Xuất dược nội bộ và thao tác cũ kết thúc.";
                        return RecoveryOutcome.Wait;
                    }
                    main = candidate;
                    pid = Native.Pid(candidate);
                    dialog = openedReport = escapedNotice = IntPtr.Zero;
                    awaitingLookup = false;
                    reportsBeforeSave = null;
                    closingVoucher = useDefaultClose = false;
                    Note("Đã nhận lại cửa sổ FPT; giữ lịch sử mã phiếu trong phiên.");
                }
                if (!IsMainCandidate(main)) return RecoveryOutcome.Wait;
                long readySince = -1;
                while (true)
                {
                    check();
                    IntPtr active = Native.Root(Native.GetForegroundWindow());
                    if (phase == RecoveryPhase.BeforeSave && closingVoucher && useDefaultClose && active != main)
                    {
                        // Never reclassify this prompt or send Enter a second time during recovery.
                        if (!TryConfirmClose(active, check, out detail)) return RecoveryOutcome.Wait;
                        Note(detail);
                        WaitForMain(active, "đóng phiếu để bắt đầu lượt mới");
                        continue;
                    }
                    if (active != main && !OwnedByMain(active))
                    {
                        detail = "Cửa sổ trước mặt chưa thuộc đúng phiên FPT; chờ rồi kiểm tra lại.";
                        return RecoveryOutcome.Wait;
                    }
                    if (active != main)
                    {
                        readySince = -1;
                        if (phase == RecoveryPhase.SavePending && saveReserved && reportsBeforeSave == null)
                        {
                            detail = "Chưa xác định được hộp thoại thuộc lượt lưu cũ. Chờ màn hình xuất.";
                            return RecoveryOutcome.Wait;
                        }
                        if (RptExporter.IsReportWindow(active, pid))
                        {
                            if (HasPendingWork())
                            {
                                detail = "Thao tác xuất trước chưa trả về; chờ trước khi đóng bản xem trước hoặc gửi thao tác mới.";
                                return RecoveryOutcome.Wait;
                            }
                            if (!IsNewReport(active))
                            {
                                detail = "Đang có bản xem trước mở từ trước lượt này; không tự đóng bản khác.";
                                return RecoveryOutcome.Wait;
                            }
                            openedReport = active;
                            if (phase == RecoveryPhase.SavePending)
                            {
                                if (!settings.ExportRpt)
                                {
                                    ClosePreview(active);
                                    continue;
                                }
                                detail = "Đã thấy bản xem trước của phiếu hiện tại; tiếp tục kiểm tra kết quả lưu.";
                                return RecoveryOutcome.Ready;
                            }
                            if (phase == RecoveryPhase.ExportPending)
                                return RecoverExport(attempt, check, out detail);
                            ClosePreview(active);
                            continue;
                        }
                        if (active == escapedNotice || !dismissed.Add(active))
                        {
                            detail = "Đã yêu cầu đóng hộp thoại nhưng FPT chưa phản hồi; sẽ kiểm tra lại sau.";
                            return RecoveryOutcome.Wait;
                        }
                        if ((active == dialog || (awaitingLookup && phase == RecoveryPhase.BeforeSave)) && IsLookupWindow(active))
                        {
                            dialog = active;
                            awaitingLookup = false;
                            Press(dialog, 27, false);
                            Note("Đã gửi Esc cho hộp chọn phiếu của lượt trước.");
                        }
                        else
                        {
                            if (phase == RecoveryPhase.SavePending && saveReserved && reportsBeforeSave != null &&
                                Native.TryAcknowledgeSaveSuccess(active, pid, main, check, out detail))
                            {
                                ConfirmSave();
                            }
                            else if (closingVoucher && phase == RecoveryPhase.BeforeSave)
                            {
                                if (!TryConfirmClose(active, check, out detail) &&
                                    !TryAdvanceNotice(active, check, false, out detail)) return RecoveryOutcome.Wait;
                            }
                            else
                            {
                                bool operationFailed, canceled;
                                var context = IsFptNotice(active) ? DialogContext.FptNotice : DialogContext.Recovery;
                                if (!Native.TryDismissDialog(active, pid, main, check, context,
                                    out operationFailed, out canceled, out detail))
                                {
                                    if (context != DialogContext.FptNotice ||
                                        !TryAdvanceNotice(active, check, true, out detail)) return RecoveryOutcome.Wait;
                                    canceled = true;
                                }
                                if (context == DialogContext.FptNotice) escapedNotice = active;
                                failedOperationNotice |= operationFailed || (canceled && phase == RecoveryPhase.SavePending);
                                exportCanceled |= canceled && phase == RecoveryPhase.ExportPending;
                            }
                            Note(detail);
                        }
                        Thread.Sleep(100);
                        continue;
                    }

                    if (HasPendingWork())
                    {
                        detail = "Thao tác FPT trước vẫn chưa trả về; chưa bắt đầu lượt hoặc Save mới.";
                        return RecoveryOutcome.Wait;
                    }
                    UIntPtr answer;
                    bool ready = Native.Pid(main) == pid && IsMainCandidate(main) && Native.IsWindowEnabled(main) && !Native.IsIconic(main) &&
                        Native.SendMessageTimeout(main, 0, UIntPtr.Zero, IntPtr.Zero, 2, 100, out answer) != IntPtr.Zero &&
                        Native.Root(Native.GetForegroundWindow()) == main;
                    if (!ready) readySince = -1;
                    else if (readySince < 0) readySince = recovery.ElapsedMilliseconds;
                    else if (recovery.ElapsedMilliseconds - readySince >= 350)
                    {
                        if (phase == RecoveryPhase.SavePending && !settings.ExportRpt &&
                            Native.HasOwnedDialog(main, pid, reportsBeforeSave))
                        {
                            detail = "FPT còn cửa sổ của thao tác khác đang mở. Chờ trước khi kết thúc lượt lưu.";
                            return RecoveryOutcome.Wait;
                        }
                        Guard(main);
                        escapedNotice = IntPtr.Zero;
                        if (closingVoucher) useDefaultClose = false;
                        closingVoucher = false;
                        awaitingLookup = false;
                        dialog = IntPtr.Zero;
                        if (phase == RecoveryPhase.ExportPending) return RecoverExport(attempt, check, out detail);
                        if (phase == RecoveryPhase.SavePending && SaveRecovery.OnStableMain(settings.ExportRpt,
                            saveReserved, failedOperationNotice, saveDispatchCompleted, saveConfirmed) == RecoveryOutcome.SkipVoucher)
                        {
                            string outcome = !saveReserved ? "chưa gửi lệnh lưu" : saveConfirmed
                                ? "đã nhận xác nhận lưu của FPT" : "kết quả lưu chưa xác minh, cần đối chiếu trên FPT";
                            detail = "Kết thúc lượt phiếu " + (selectedValue ?? "chưa chọn") + ": " + outcome + ".";
                            reportsBeforeSave = null;
                            openedReport = IntPtr.Zero;
                            return RecoveryOutcome.SkipVoucher;
                        }
                        detail = phase == RecoveryPhase.SavePending
                            ? "FPT đã phản hồi; chỉ kiểm tra lượt Ctrl+S cũ, không gửi lại lệnh lưu."
                            : "FPT đã sẵn sàng cho vòng tiếp theo.";
                        return RecoveryOutcome.Ready;
                    }
                    Thread.Sleep(25);
                }
            }
            catch (OperationCanceledException)
            {
                CancelPendingWork();
                throw;
            }
            catch (TimeoutException error)
            {
                CancelPendingWork();
                detail = error.Message;
                return RecoveryOutcome.Wait;
            }
        }

        private RecoveryOutcome RecoverExport(RptAttempt attempt, Action check, out string detail)
        {
            check();
            detail = "Đang kiểm tra lượt xuất RPT trước.";
            if (exportSession == null)
            {
                if (failedOperationNotice)
                {
                    detail = "Bỏ lượt lỗi trước khi mở bản xem trước, phiếu " + (selectedValue ?? "chưa chọn") + ". Không gửi lại Ctrl+S.";
                    Note(detail);
                    return RecoveryOutcome.SkipVoucher;
                }
                if (previewRequested && Native.Root(Native.GetForegroundWindow()) == main)
                {
                    // Ctrl+M may have been ignored. Reopen only this same voucher,
                    // after checking that no new owned preview is still appearing.
                    foreach (IntPtr report in RptExporter.ReportWindows(pid))
                    {
                        check();
                        if (reportsBeforeSave != null && !reportsBeforeSave.Contains(report) && OwnedByMain(report))
                        {
                            detail = "Bản xem trước của lượt trước vẫn đang mở; chưa gửi Ctrl+M lần nữa.";
                            return RecoveryOutcome.Wait;
                        }
                    }
                    Guard(main);
                    RequireSavedVoucher("Số phiếu đã đổi trước khi thử mở lại Xem trước.");
                    check();
                    previewRequested = false;
                    detail = "FPT sẵn sàng trên cùng phiếu; sẽ thử mở lại bản xem trước, không gửi Ctrl+S.";
                }
                return RecoveryOutcome.Ready;
            }
            if (!Object.ReferenceEquals(exportSession.Attempt, attempt) || exportSession.HasPendingWork || exportSession.HasOpenExportDialog())
                return RecoveryOutcome.Wait;
            if (exportSession.Completed || exportSession.InspectExisting(check, Note))
            {
                detail = "File của lượt xuất trước đã hoàn tất; tiếp tục đóng đúng bản xem trước.";
                return RecoveryOutcome.Ready;
            }
            if (!attempt.Submitted || exportCanceled || failedOperationNotice)
            {
                if (Native.IsWindowVisible(exportSession.Report)) ClosePreview(exportSession.Report);
                detail = "Đã hủy lượt xuất RPT lỗi của phiếu " + (selectedValue ?? "chưa chọn") +
                    " và trở về FPT. Phiếu này không nhận thêm Ctrl+S hoặc Save.";
                if (attempt.Submitted) detail += " File chưa xác minh cần kiểm tra: " + attempt.Path;
                Note(detail);
                return RecoveryOutcome.SkipVoucher;
            }
            detail = "Crystal đã nhận Save nhưng chưa xác minh xong file. Giữ cùng đường dẫn và kiểm tra lại; không xuất trùng.";
            return RecoveryOutcome.Wait;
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
            if (reportsBeforeSave == null || reportsBeforeSave.Contains(window) ||
                !RptExporter.IsReportWindow(window, pid) || !OwnedByMain(window)) return false;
            if (!settings.ExportRpt)
            {
                if (!saveReserved || (openedReport != IntPtr.Zero && openedReport != window)) return false;
                foreach (IntPtr other in RptExporter.ReportWindows(pid))
                    if (other != window && !reportsBeforeSave.Contains(other) && OwnedByMain(other) &&
                        Native.IsWindowVisible(other)) return false;
            }
            return true;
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
                if (!waitThroughTransition && active != IntPtr.Zero && active != leaving && active != main)
                    throw new WorkflowException("Có cửa sổ khác khi " + action + ". Chưa tiếp tục thao tác.");
                if (watch.ElapsedMilliseconds >= 8000)
                    throw new WorkflowException("FPT chưa trở về màn hình xuất sau khi " + action + ". Chưa tiếp tục thao tác.");
                Thread.Sleep(25);
            }
        }
        private bool OwnedByMain(IntPtr window)
        {
            return Native.OwnedBy(window, main, pid);
        }
    }
}
