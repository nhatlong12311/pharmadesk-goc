using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Automation;

namespace PharmaAutoPhieu
{
    internal static class RptExporter
    {
        // One session owns one export attempt, including a blocked UIA provider.
        // It is retained across cooldowns; a timeout never starts a second Save.
        internal sealed class Session
        {
            internal readonly IntPtr Report;
            internal readonly uint Pid;
            internal readonly RptAttempt Attempt;
            internal IntPtr SaveWindow;
            internal string FinalPath;
            internal Task SaveTask;
            private readonly PendingOperation<string> operation;
            private PendingOperation<string> inspection;
            private bool completedInvalid;

            internal Session(IntPtr report, uint pid, MacroPoint point, Action check, Action<string> note, RptAttempt attempt)
            {
                Report = report;
                Pid = pid;
                Attempt = attempt;
                operation = new PendingOperation<string>(guard => Save(report, pid, point, guard, note, attempt, this), check);
            }

            internal bool HasPendingWork
            {
                get { return operation.IsRunning || (SaveTask != null && !SaveTask.IsCompleted) ||
                    (inspection != null && inspection.IsRunning); }
            }

            internal bool Completed { get { return (!completedInvalid && operation.IsSuccessful) || (inspection != null && inspection.IsSuccessful && inspection.Result != null); } }
            internal string CompletedPath { get { return !completedInvalid && operation.IsSuccessful ? operation.Result : inspection.Result; } }

            internal void InvalidateVerification()
            {
                completedInvalid = true;
                Attempt.Verified = false;
                if (inspection != null && !inspection.IsRunning) inspection = null;
            }

            internal string Wait(Action check)
            {
                if (Completed) return CompletedPath;
                if (completedInvalid) throw new WorkflowException("File RPT đã đổi; cần kiểm tra lại cùng file trước khi kết thúc lượt.");
                try { return operation.Wait(check, 90000, "Lần xuất RPT chưa phản hồi; giữ lượt này để kiểm tra lại sau."); }
                catch { operation.Cancel(); throw; }
            }

            internal void Cancel()
            {
                operation.Cancel();
                if (inspection != null) inspection.Cancel();
            }

            internal bool HasOpenExportDialog()
            {
                return (SaveWindow != IntPtr.Zero && IsOpenSaveWindow(SaveWindow, Pid)) ||
                    Windows(ProgressTitle.IsMatch, Pid).Any(window => IsOwnedBy(window, Report)) ||
                    Windows(RptCompletionRules.MatchesTitle, Pid).Any(window => IsOwnedBy(window, Report));
            }

            internal bool InspectExisting(Action check, Action<string> note)
            {
                if (Completed) return true;
                if (HasPendingWork || !Attempt.Submitted || String.IsNullOrEmpty(Attempt.Path) || HasOpenExportDialog()) return false;
                // A missing/unfinished file may become valid during the cooldown.
                // Retain a running probe, but refresh a completed negative or canceled one.
                if (inspection != null && !inspection.IsRunning &&
                    (!inspection.IsSuccessful || inspection.Result == null)) inspection = null;
                if (inspection == null)
                {
                    inspection = new PendingOperation<string>(guard =>
                    {
                        string path = Attempt.Path;
                        var file = new FileInfo(path);
                        guard();
                        if (!file.Exists || file.Length == 0) return null;
                        long length = file.Length;
                        DateTime writeTime = file.LastWriteTimeUtc;
                        Stopwatch stable = Stopwatch.StartNew();
                        while (stable.ElapsedMilliseconds < 500) { guard(); Thread.Sleep(25); }
                        file.Refresh();
                        if (!file.Exists || file.Length != length || file.LastWriteTimeUtc != writeTime) return null;
                        guard();
                        if (!RptFile.IsReadableReport(path)) return null;
                        guard();
                        RptFile.OpenWithCrystalIfAvailable(path);
                        guard();
                        if (!String.IsNullOrEmpty(FinalPath) && !String.Equals(path, FinalPath, StringComparison.OrdinalIgnoreCase))
                        {
                            File.Move(path, FinalPath);
                            path = FinalPath;
                            Attempt.Path = path;
                        }
                        Attempt.VerifiedLength = length;
                        Attempt.VerifiedWriteTime = writeTime;
                        Attempt.Verified = true;
                        Attempt.ReadableAtStop = true;
                        note("Đã xác minh file của lượt xuất trước; không gửi Save lần nữa: " + path);
                        return path;
                    }, check);
                }
                return inspection.Wait(check, 15000, "Đang chờ kiểm tra file của lượt xuất trước; chưa gửi Save mới.") != null;
            }
        }

        private static readonly Regex SaveDialogTitle = Pattern(
            @"^(Export(?: Report)?|Save As|Lưu dưới dạng|Lưu thành|Xuất(?: báo cáo)?)\b");
        private static readonly Regex ProgressTitle = Pattern(
            @"^(Exporting(?: Report| Data)?|Export Progress|Đang (?:kết )?xuất(?: báo cáo)?)\b");
        private static readonly Regex FilenameLabel = Pattern(@"^(File name|Tên (?:tệp|tập tin|file))\s*:?$");
        private static readonly Regex SaveLabel = Pattern(@"^&?(Save|Lưu)$");
        private static readonly Regex FormatLabel = Pattern(@"^(Save as type|File type|Loại (?:tệp|tập tin|file)|Định dạng)\s*:?$");
        private static readonly Regex RptFormat = Pattern(@"\*\.rpt(?=[)\s]|$)");
        private static readonly Regex OtherFormat = Pattern(@"\*\.(rptr|xlsx?|pdf)(?=[)\s]|$)");


        internal static bool IsExportDialog(IntPtr window)
        {
            string title = Native.Title(window);
            return SaveDialogTitle.IsMatch(title) || ProgressTitle.IsMatch(title);
        }

        internal static bool IsReportWindow(IntPtr window, uint pid)
        {
            return window != IntPtr.Zero && Native.IsWindowVisible(window) &&
                Native.Pid(window) == pid && ReportPreviewWait.MatchesTitle(Native.Title(window));
        }

        internal static IEnumerable<IntPtr> ReportWindows(uint pid)
        {
            return Windows(ReportPreviewWait.MatchesTitle, pid, true);
        }

        private static string Save(IntPtr report, uint pid, MacroPoint exportPoint, Action checkCancel, Action<string> note, RptAttempt attempt, Session session)
        {
            Action guardReport = () => GuardTarget(report, pid, ReportPreviewWait.MatchesTitle,
                "cửa sổ Xem trước BCDP_021", checkCancel);
            guardReport();
            Stopwatch timing = Stopwatch.StartNew();
            Native.POINT screen;
            if (!TryGetExportPoint(report, exportPoint, out screen))
                throw new WorkflowException("Chọn lại vị trí nút Export trên bản Xem trước đang mở. " +
                    "Điểm phải khớp kích thước và tỷ lệ hiển thị của cửa sổ.");
            note("Đã tìm nút Export qua vị trí đã chọn (" + timing.ElapsedMilliseconds + " ms).");

            var existing = new HashSet<IntPtr>(Windows(SaveDialogTitle.IsMatch, pid));
            Func<IntPtr> findSave = () => FindSaveWindow(report, pid, existing);
            timing.Restart();
            if (ClickSelectedExport(report, exportPoint, guardReport, findSave))
                note("Đã bấm nút Export tại vị trí đã chọn.");

            var window = WaitFor(() =>
            {
                IntPtr handle = findSave();
                if (handle != IntPtr.Zero) return new DialogPlacement(handle, pid, SaveDialogTitle);

                return null;
            }, 20, "Đã bấm nút Export nhưng chưa thấy hộp lưu Crystal Reports. Hãy kiểm tra lại vị trí nút.",
                checkCancel, null, 25);

            using (window)
            {
                session.SaveWindow = window.Handle;
                note("Đã nhận diện hộp lưu RPT (" + timing.ElapsedMilliseconds + " ms).");
                timing.Restart();
                Action guardDialog = () => {
                    GuardTarget(window.Handle, pid, SaveDialogTitle.IsMatch, "hộp lưu RPT", checkCancel);
                    if (!IsOwnedBy(window.Handle, report)) throw new WorkflowException("Hộp lưu đã đổi cửa sổ chủ.");
                };
                var dialog = AutomationElement.FromHandle(window.Handle);
                SelectRptFormat(dialog, guardDialog);
                var filename = WaitFor(() => ById(dialog, ControlType.Edit, "1001") ??
                    Controls(dialog, ControlType.Edit).FirstOrDefault(e => FilenameLabel.IsMatch(e.Current.Name)),
                    10, "Không tìm thấy ô tên file trong hộp lưu RPT.", guardDialog);

                var value = GetPattern<ValuePattern>(filename, ValuePattern.Pattern);
                if (value == null || value.Current.IsReadOnly)
                    throw new WorkflowException("Không điền được đường dẫn lưu RPT.");
                string filenamePart = "BCDP_021_" +
                    DateTime.Now.ToString("yyyyMMdd_HHmmss_fff") + "_" +
                    Guid.NewGuid().ToString("N").Substring(0, 8) + ".rpt";
                string finalPath = Path.Combine(RptFile.OutputFolder, filenamePart);
                session.FinalPath = finalPath;
                string path = String.IsNullOrEmpty(RptFile.DeskFolder) ? finalPath : Path.Combine(RptFile.OutputFolder, "~$" + filenamePart);
                guardDialog();
                value.SetValue(path);
                if (!String.Equals(path, value.Current.Value, StringComparison.OrdinalIgnoreCase))
                    throw new WorkflowException("Hộp lưu chưa nhận đúng đường dẫn RPT.");
                attempt.Path = path;

                var save = WaitFor(() =>
                {
                    var known = ById(dialog, ControlType.Button, "1");
                    if (known != null && known.Current.IsEnabled) return known;
                    return Controls(dialog, ControlType.Button).FirstOrDefault(e =>
                        e.Current.IsEnabled && SaveLabel.IsMatch(e.Current.Name));
                }, 10, "Không tìm thấy nút Save.", guardDialog);

                var progress = new Dictionary<IntPtr, DialogPlacement>();
                var existingProgress = new HashSet<IntPtr>(Windows(ProgressTitle.IsMatch, pid));
                var existingNotices = new HashSet<IntPtr>(Windows(RptCompletionRules.MatchesTitle, pid));
                IntPtr acknowledged = IntPtr.Zero;
                Stopwatch stable = new Stopwatch();
                long lastLength = -1;
                DateTime lastWrite = DateTime.MinValue;
                guardDialog();
                var saveClick = Invoke(save, guardDialog, attempt);
                session.SaveTask = saveClick;
                PendingWork.Register(() => !saveClick.IsCompleted, session.Cancel);
                note("Đã chọn Save (" + timing.ElapsedMilliseconds + " ms chuẩn bị hộp lưu).");
                timing.Restart();
                try
                {
                    string saved = WaitFor(() =>
                    {
                        IntPtr active = Native.Root(Native.GetForegroundWindow());
                        if (acknowledged == IntPtr.Zero &&
                            IsNewCompletionWindow(active, window.Handle, report, pid, existingNotices) &&
                            IsCompletionAcknowledgement(active, pid))
                        {
                            checkCancel();
                            if (Native.Root(Native.GetForegroundWindow()) == active && Native.Pid(active) == pid &&
                                Native.IsWindowEnabled(active) && IsOwnedBy(active, report) && RptCompletionRules.MatchesTitle(Native.Title(active)))
                            {
                                Native.Press(0x0d, false); // Enter for the Crystal Reports completion notice.
                                acknowledged = active;
                                note("Đã gửi Enter cho thông báo Export completed.");
                            }
                            return null;
                        }

                        if (active != IntPtr.Zero && active != window.Handle && Native.Pid(active) == pid &&
                            IsOwnedBy(active, report) && !existingProgress.Contains(active) && ProgressTitle.IsMatch(Native.Title(active)) &&
                            !progress.ContainsKey(active))
                            progress.Add(active, new DialogPlacement(active, pid, ProgressTitle));

                        if (!saveClick.IsCompleted || IsOpenSaveWindow(window.Handle, pid) ||
                            Windows(ProgressTitle.IsMatch, pid).Any(h => !existingProgress.Contains(h) && IsOwnedBy(h, report)) ||
                            Windows(RptCompletionRules.MatchesTitle, pid)
                                .Any(h => IsNewCompletionWindow(h, window.Handle, report, pid, existingNotices)))
                        {
                            stable.Reset();
                            return null;
                        }
                        var file = new FileInfo(path);
                        if (!file.Exists || file.Length == 0) { stable.Reset(); return null; }
                        if (!stable.IsRunning || file.Length != lastLength || file.LastWriteTimeUtc != lastWrite)
                        {
                            lastLength = file.Length;
                            lastWrite = file.LastWriteTimeUtc;
                            stable.Restart();
                            return null;
                        }
                        if (stable.ElapsedMilliseconds < 500) return null;
                        if (!RptFile.IsReadableReport(path)) { stable.Restart(); return null; }
                        checkCancel();
                        bool opened = RptFile.OpenWithCrystalIfAvailable(path);
                        note(opened ? "Crystal Reports đã mở lại được file." : "Đã kiểm tra cấu trúc RPT và dữ liệu báo cáo.");
                        checkCancel();
                        if (path != finalPath)
                        {
                            File.Move(path, finalPath);
                            attempt.Path = finalPath;
                        }
                        attempt.VerifiedLength = lastLength;
                        attempt.VerifiedWriteTime = lastWrite;
                        attempt.Verified = true;
                        note("Đã xác nhận ghi xong file RPT: " + finalPath);
                        return finalPath;
                    }, 45, "Chưa xác nhận được file RPT ghi xong và thông báo xuất đã đóng.", checkCancel, saveClick, 25);
                    return saved;
                }
                catch (WorkflowException error)
                {
                    string title = Native.Title(Native.Root(Native.GetForegroundWindow())).Replace('\r', ' ').Replace('\n', ' ');
                    if (title.Length > 120) title = title.Substring(0, 120);
                    string output = attempt.Submitted ? " Đường dẫn cần kiểm tra: " + path + "." : "";
                    throw new WorkflowException(error.Message + output + " Cửa sổ hiện tại: " + title + ".");
                }
                finally
                {
                    foreach (var dialogProgress in progress.Values) dialogProgress.Dispose();
                }
            }
        }

        private static bool TryGetExportPoint(IntPtr report, MacroPoint point, out Native.POINT screen)
        {
            screen = new Native.POINT();
            if (point == null || !point.Captured || !Native.IsWindowEnabled(report) ||
                Native.Root(Native.GetForegroundWindow()) != report)
                return false;

            Native.RECT client;
            if (!Native.GetClientRect(report, out client) || client.R != point.Width || client.B != point.Height ||
                Native.Dpi(report) != point.Dpi ||
                !ReportPreviewWait.IsExportToolbarPoint(point.X, point.Y, client.R, client.B, point.Dpi))
                return false;

            screen = new Native.POINT(point.X, point.Y);
            return Native.ClientToScreen(report, ref screen) &&
                Native.Root(Native.WindowFromPoint(screen)) == report;
        }

        private static IntPtr FindSaveWindow(IntPtr report, uint pid, HashSet<IntPtr> existing)
        {
            IntPtr active = Native.Root(Native.GetForegroundWindow());
            if (IsNewSaveDialog(active, pid, existing) && !IsOwnedBy(active, report))
                throw new WorkflowException("Hộp lưu thuộc màn hình FPT khác. Chưa điền đường dẫn.");
            var owned = Windows(SaveDialogTitle.IsMatch, pid)
                .Where(handle => !existing.Contains(handle) && IsOwnedBy(handle, report)).ToArray();
            if (owned.Length > 1) throw new WorkflowException("Có nhiều hộp lưu thuộc Xem trước.");
            return owned.Length == 1 ? owned[0] : IntPtr.Zero;
        }

        private static bool ClickSelectedExport(IntPtr report, MacroPoint point, Action guardReport, Func<IntPtr> findSave)
        {
            guardReport();
            if (findSave() != IntPtr.Zero) return false;

            Native.POINT screen, current;
            if (!TryGetExportPoint(report, point, out screen) || !Native.SetCursorPos(screen.X, screen.Y))
                throw new WorkflowException("Không đưa được con trỏ tới nút Export đã chọn.");

            // Let the Crystal toolbar process the pointer move before sending the click.
            Stopwatch hover = Stopwatch.StartNew();
            while (hover.ElapsedMilliseconds < 240)
            {
                guardReport();
                if (findSave() != IntPtr.Zero) return false;
                Thread.Sleep(20);
            }

            UIntPtr response;
            if (Native.SendMessageTimeout(report, 0, UIntPtr.Zero, IntPtr.Zero, 2, 250, out response) == IntPtr.Zero)
                throw new WorkflowException("Cửa sổ Xem trước chưa phản hồi để bấm Export.");

            guardReport();
            if (findSave() != IntPtr.Zero) return false;
            Native.POINT target;
            if (!TryGetExportPoint(report, point, out target) || target.X != screen.X || target.Y != screen.Y ||
                !Native.GetCursorPos(out current) || current.X != target.X || current.Y != target.Y)
                throw new WorkflowException("Vị trí nút Export hoặc con trỏ đã thay đổi trước khi bấm.");

            Native.LeftClick(60);
            return true;
        }

        private static bool IsOpenSaveWindow(IntPtr window, uint pid)
        {
            return Native.IsWindowVisible(window) && Native.Pid(window) == pid &&
                SaveDialogTitle.IsMatch(Native.Title(window));
        }

        private static bool IsNewCompletionWindow(IntPtr window, IntPtr saveWindow, IntPtr report, uint pid,
            HashSet<IntPtr> existing)
        {
            return window != IntPtr.Zero && Native.IsWindowVisible(window) && Native.Pid(window) == pid &&
                IsOwnedBy(window, report) && (window == saveWindow || !existing.Contains(window)) &&
                RptCompletionRules.MatchesTitle(Native.Title(window));
        }

        private static bool IsCompletionAcknowledgement(IntPtr window, uint pid)
        {
            var text = new List<string>();
            var buttons = new List<string>();
            foreach (IntPtr child in Native.Children(window))
            {
                if (!Native.IsWindowVisible(child) || Native.Pid(child) != pid || Native.Root(child) != window)
                    continue;
                string kind = Native.Class(child);
                if (String.Equals(kind, "Static", StringComparison.OrdinalIgnoreCase))
                    text.Add(Native.Text(child));
                else if (String.Equals(kind, "Button", StringComparison.OrdinalIgnoreCase) &&
                    Native.IsWindowEnabled(child))
                    buttons.Add(Native.Text(child));
            }

            if (text.Count > 0 && buttons.Count > 0)
                return RptCompletionRules.IsAcknowledgement(Native.Title(window), text, buttons);

            var modal = AutomationElement.FromHandle(window);
            return RptCompletionRules.IsAcknowledgement(Native.Title(window),
                Controls(modal, ControlType.Text).Select(e => e.Current.Name),
                Controls(modal, ControlType.Button).Where(e => e.Current.IsEnabled &&
                    e.Current.AutomationId != "Close").Select(e => e.Current.Name));
        }

        private static bool IsNewSaveDialog(IntPtr window, uint pid, HashSet<IntPtr> existing)
        {
            return window != IntPtr.Zero && Native.IsWindowVisible(window) && Native.Pid(window) == pid &&
                !existing.Contains(window) && SaveDialogTitle.IsMatch(Native.Title(window));
        }

        private static bool IsOwnedBy(IntPtr child, IntPtr parent)
        {
            for (int depth = 0; child != IntPtr.Zero && depth < 8; depth++)
            {
                child = Native.GetWindow(child, 4); // GW_OWNER
                if (child == parent) return true;
            }
            return false;
        }

        private static void GuardTarget(IntPtr expected, uint pid, Predicate<string> title,
            string stage, Action checkCancel)
        {
            checkCancel();
            if (!Native.IsWindowVisible(expected) || Native.Pid(expected) != pid ||
                !title(Native.Title(expected)))
                throw new WorkflowException("Đã mất " + stage + " trong lúc xuất RPT.");
        }

        private static void SelectRptFormat(AutomationElement dialog, Action guard)
        {
            var known = ById(dialog, ControlType.ComboBox, "1136") ??
                ById(dialog, ControlType.ComboBox, "FileTypeControl");
            if (known != null && RptFormat.IsMatch(SelectedText(known))) return;

            var combos = WaitFor(() =>
            {
                var items = Controls(dialog, ControlType.ComboBox).ToArray();
                return items.Length == 0 ? null : items;
            }, 10, "Không tìm thấy danh sách định dạng lưu.", guard);

            var format = known ?? combos.FirstOrDefault(c => c.Current.AutomationId == "1136" ||
                c.Current.AutomationId == "FileTypeControl" || FormatLabel.IsMatch(c.Current.Name))
                ?? combos.FirstOrDefault(c => OtherFormat.IsMatch(SelectedText(c)));
            if (format == null) throw new WorkflowException("Không nhận diện được ô Save as type.");
            if (RptFormat.IsMatch(SelectedText(format))) return;
            var expand = GetPattern<ExpandCollapsePattern>(format, ExpandCollapsePattern.Pattern);
            if (expand == null) throw new WorkflowException("Không mở được danh sách định dạng.");
            guard();
            expand.Expand();
            var option = WaitFor(() => Controls(format, ControlType.ListItem)
                .Concat(Controls(dialog, ControlType.ListItem)).FirstOrDefault(e =>
                    RptFormat.IsMatch(e.Current.Name) &&
                    GetPattern<SelectionItemPattern>(e, SelectionItemPattern.Pattern) != null),
                10, "Không tìm thấy Crystal Reports (*.rpt).", guard);
            guard();
            GetPattern<SelectionItemPattern>(option, SelectionItemPattern.Pattern).Select();
            guard();
            if (expand.Current.ExpandCollapseState == ExpandCollapseState.Expanded) expand.Collapse();
            WaitFor(() => RptFormat.IsMatch(SelectedText(format)) ? format : null,
                5, "Chưa xác nhận định dạng Crystal Reports (*.rpt).", guard);
        }

        private static string SelectedText(AutomationElement element)
        {
            var selection = GetPattern<SelectionPattern>(element, SelectionPattern.Pattern);
            var value = GetPattern<ValuePattern>(element, ValuePattern.Pattern);
            return (selection == null ? "" : String.Join(" ", selection.Current.GetSelection()
                .Select(item => item.Current.Name))) + " " + (value == null ? "" : value.Current.Value);
        }

        private static Task Invoke(AutomationElement button, Action guard, RptAttempt attempt)
        {
            var action = GetPattern<InvokePattern>(button, InvokePattern.Pattern);
            if (action == null) throw new WorkflowException("Nút không hỗ trợ thao tác tự động.");
            return Task.Factory.StartNew(() =>
            {
                attempt.StartSave(guard);
                action.Invoke();
            }, CancellationToken.None, TaskCreationOptions.None, TaskScheduler.Default);
        }

        private static T GetPattern<T>(AutomationElement element, AutomationPattern pattern) where T : class
        {
            object result;
            return element.TryGetCurrentPattern(pattern, out result) ? result as T : null;
        }

        private static AutomationElement ById(AutomationElement parent, ControlType type, string id)
        {
            return parent.FindFirst(TreeScope.Descendants, new AndCondition(
                new PropertyCondition(AutomationElement.ControlTypeProperty, type),
                new PropertyCondition(AutomationElement.AutomationIdProperty, id)));
        }

        private static IEnumerable<AutomationElement> Controls(AutomationElement parent, ControlType type)
        {
            return parent.FindAll(TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, type)).Cast<AutomationElement>();
        }

        private static T WaitFor<T>(Func<T> probe, int seconds, string message, Action check,
            Task pending = null, int pause = 60) where T : class
        {
            Stopwatch watch = Stopwatch.StartNew();
            do
            {
                check();
                if (pending != null && pending.IsFaulted) throw pending.Exception.GetBaseException();
                try
                {
                    T result = probe();
                    if (result != null) return result;
                }
                catch (ElementNotAvailableException) { }
                Thread.Sleep(pause);
            } while (watch.Elapsed.TotalSeconds < seconds);
            throw new WorkflowException(message);
        }

        private static IEnumerable<IntPtr> Windows(Predicate<string> title, uint pid, bool includeHidden = false)
        {
            var windows = new List<IntPtr>();
            Native.EnumWindows((window, ignored) =>
            {
                if ((includeHidden || Native.IsWindowVisible(window)) && Native.Pid(window) == pid &&
                    title(Native.Title(window))) windows.Add(window);
                return true;
            }, IntPtr.Zero);
            return windows;
        }

        private sealed class DialogPlacement : IDisposable
        {
            // Keep the dialog accessible to UI Automation and move it without changing focus.
            private const uint PositionFlags = 0x4000 | 0x0010 | 0x0004 | 0x0001;
            private const int VirtualScreenLeft = 76;
            private readonly uint pid;
            private readonly Regex title;
            private readonly Native.RECT bounds;
            private readonly bool moved;
            internal readonly IntPtr Handle;

            internal DialogPlacement(IntPtr window, uint pid, Regex title)
            {
                Handle = window;
                this.pid = pid;
                this.title = title;
                if (!Native.GetWindowRect(window, out bounds)) return;
                int x = Native.GetSystemMetrics(VirtualScreenLeft) - (bounds.R - bounds.L) - 64;
                moved = Native.SetWindowPos(window, IntPtr.Zero, x, bounds.T, 0, 0, PositionFlags);
            }

            public void Dispose()
            {
                if (moved && Native.IsWindowVisible(Handle) && Native.Pid(Handle) == pid &&
                    title.IsMatch(Native.Title(Handle)))
                    Native.SetWindowPos(Handle, IntPtr.Zero, bounds.L, bounds.T, 0, 0, PositionFlags);
            }
        }

        private static Regex Pattern(string text)
        {
            return new Regex(text, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }
    }
}
