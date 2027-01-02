using System;
using System.Threading;

namespace PharmaAutoPhieu
{
    public interface IMacroDriver
    {
        void BeginCycle(CancellationToken token);
        void NewVoucher(CancellationToken token);
        void OpenLookup(CancellationToken token);
        void ConfigureFilter(CancellationToken token);
        void FilterDepartment(string name, CancellationToken token);
        void SortDepartment(CancellationToken token);
        bool TryChooseVoucher(CancellationToken token);
        void SaveOnce(CancellationToken token, Action sent);
        string ExportRpt(CancellationToken token, RptAttempt attempt);
    }

    public enum RecoveryPhase { BeforeSave, SavePending, ExportPending }
    public enum RecoveryOutcome { Ready, Wait, SkipVoucher }

    public interface IRecoverableMacroDriver
    {
        RecoveryOutcome TryRecover(RecoveryPhase phase, RptAttempt attempt,
            CancellationToken token, out string detail);
        void ResumeSave(CancellationToken token);
    }

    public sealed class RptAttempt
    {
        private readonly object sync = new object();
        private bool closed;
        public string Path { get; internal set; }
        public bool Submitted { get; private set; }
        internal long VerifiedLength { get; set; }
        internal DateTime VerifiedWriteTime { get; set; }
        public bool ReadableAtStop { get; internal set; }
        public bool Verified { get; internal set; }

        internal void StartSave(Action guard)
        {
            lock (sync)
            {
                if (closed) throw new OperationCanceledException();
                guard();
                Submitted = true;
            }
        }
        internal void Close() { lock (sync) { closed = true; } }
    }

    public sealed class MacroOptions
    {
        public bool PreviewOnly = true;
        public bool ExportRpt;
        public string DepartmentName;
    }

    // Only raised before dispatch. No save or export needs to be resumed.
    internal sealed class SkipVoucherException : Exception
    {
        internal SkipVoucherException(string message) : base(message) { }
    }

    internal sealed class BeforeSaveException : Exception
    {
        internal BeforeSaveException(string message) : base(message) { }
    }

    public sealed class MacroResult
    {
        public int Prepared;
        public int SaveCommands;
        public int RptExports;
        public string Message = "";
    }

    public sealed class MacroRunException : Exception
    {
        public readonly int Prepared;
        public readonly int SaveCommands;
        public readonly bool SaveUncertain;
        public readonly bool Canceled;

        public MacroRunException(string message, Exception inner, int prepared, int saveCommands, bool saveUncertain, bool canceled)
            : base(message, inner)
        {
            Prepared = prepared;
            SaveCommands = saveCommands;
            SaveUncertain = saveUncertain;
            Canceled = canceled;
        }
    }

    public sealed class MacroEngine
    {
        // The first recovery probe is immediate. Only repeated probes yield
        // briefly if the application is still busy, so a missing window cannot spin the CPU.
        public const int RetryDelayMilliseconds = 250;
        private readonly IMacroDriver driver;
        private readonly Action<string> log;
        private readonly Action<string> status;
        private readonly Action<int, CancellationToken> wait;

        public MacroEngine(IMacroDriver driver, Action<string> log, Action<string> status = null,
            Action<int, CancellationToken> wait = null)
        {
            if (driver == null) throw new ArgumentNullException("driver");
            this.driver = driver;
            this.log = log ?? delegate { };
            this.status = status ?? delegate { };
            this.wait = wait ?? WaitCancelable;
        }

        public MacroResult Run(MacroOptions options, CancellationToken token)
        {
            if (options == null) throw new ArgumentNullException("options");
            string department = options.DepartmentName == null ? null : options.DepartmentName.Trim();
            if (department != null && department.Length == 0)
                throw new ArgumentException("Nhập tên khoa trước khi chạy lọc theo khoa.", "options");
            MacroResult result = new MacroResult();
            string step = "bắt đầu";
            int iteration = 0;
            int recoveryCount = 0;
            bool sendingSave = false;
            bool recovering = false;
            RecoveryPhase phase = RecoveryPhase.BeforeSave;
            string recoveryReason = "";
            RptAttempt report = null;
            IRecoverableMacroDriver recovery = driver as IRecoverableMacroDriver;
            try
            {
                token.ThrowIfCancellationRequested();
                Note(options.PreviewOnly ? "Chạy thử 1 vòng, dừng trước Ctrl+S." : "Bắt đầu chạy liên tục. F12 để dừng.");
                while (true)
                {
                    token.ThrowIfCancellationRequested();
                    try
                    {
                        if (recovering)
                        {
                            if (++recoveryCount > 1) wait(RetryDelayMilliseconds, token);
                            token.ThrowIfCancellationRequested();
                            step = "phục hồi " + PhaseName(phase);
                            Report("Đang thử phục hồi " + PhaseName(phase) + " lần " + recoveryCount +
                                " · " + recoveryReason + " F12 để dừng.");
                            string detail = "Driver chưa hỗ trợ phục hồi ở bước hiện tại.";
                            RecoveryOutcome outcome = recovery == null ? RecoveryOutcome.Wait :
                                recovery.TryRecover(phase, report, token, out detail);
                            token.ThrowIfCancellationRequested();
                            if (!String.IsNullOrWhiteSpace(detail) && detail != recoveryReason) Note(detail);
                            if (outcome == RecoveryOutcome.SkipVoucher)
                            {
                                if (report != null)
                                {
                                    report.Close();
                                    if (report.Verified) result.RptExports++;
                                    else if (report.Submitted)
                                        Note("Lượt xuất RPT còn cần kiểm tra: " + report.Path);
                                }
                                report = null;
                                sendingSave = false;
                                phase = RecoveryPhase.BeforeSave;
                                recovering = false;
                                recoveryCount = 0;
                                Note("Chuyển sang vòng tiếp theo sau phục hồi; giữ lịch sử các phiếu đã gửi Ctrl+S.");
                                continue;
                            }
                            if (outcome != RecoveryOutcome.Ready)
                            {
                                recoveryReason = String.IsNullOrWhiteSpace(detail)
                                    ? "Ứng dụng chưa sẵn sàng để tiếp tục." : detail;
                                continue;
                            }
                            recovering = false;
                            if (phase == RecoveryPhase.SavePending)
                            {
                                step = "chờ kết quả Ctrl+S đã gửi";
                                // A failed input call can have dispatched part of Ctrl+S. Never send it again here.
                                recovery.ResumeSave(token);
                                sendingSave = false;
                                phase = options.ExportRpt ? RecoveryPhase.ExportPending : RecoveryPhase.BeforeSave;
                                token.ThrowIfCancellationRequested();
                                Note("Đã tiếp tục được sau lệnh Ctrl+S đang chờ.");
                                if (!options.ExportRpt)
                                {
                                    recoveryCount = 0;
                                    continue;
                                }
                            }
                        }

                        if (phase == RecoveryPhase.BeforeSave)
                        {
                            iteration++;
                            Note("Vòng " + iteration + ".");
                            Report("Đang chạy vòng " + iteration + " · đã gửi Ctrl+S " + result.SaveCommands + " lượt. F12 để dừng.");

                            step = "Esc → Ctrl+W → đóng phiếu";
                            driver.BeginCycle(token);
                            token.ThrowIfCancellationRequested();

                            step = "Ctrl+N";
                            driver.NewVoucher(token);
                            token.ThrowIfCancellationRequested();

                            step = "mở Số phiếu lĩnh";
                            driver.OpenLookup(token);
                            token.ThrowIfCancellationRequested();

                            step = "F6 Tổng hợp → F8 1 → Enter";
                            driver.ConfigureFilter(token);
                            token.ThrowIfCancellationRequested();

                            if (department != null)
                            {
                                step = "lọc Nơi lĩnh: " + department + " (F6 → F8 → Enter → Alt+3)";
                                driver.FilterDepartment(department, token);
                                token.ThrowIfCancellationRequested();
                            }

                            if (!options.ExportRpt)
                            {
                                step = "bấm tiêu đề cột Nơi lĩnh";
                                driver.SortDepartment(token);
                                token.ThrowIfCancellationRequested();
                            }

                            step = "F5 → Enter";
                            bool selected = driver.TryChooseVoucher(token);
                            if (selected) result.Prepared++;
                            token.ThrowIfCancellationRequested();

                            if (options.PreviewOnly)
                            {
                                result.Message = selected
                                    ? "Đã chạy thử 1 vòng. Phiếu đang mở trong ứng dụng và chưa gửi Ctrl+S."
                                    : "Đã chạy thử 1 vòng. Chưa chọn được phiếu sau F5 → Enter.";
                                return result;
                            }
                            if (!selected)
                            {
                                Note("Chưa chọn được phiếu. Bắt đầu vòng mới bằng Esc → Ctrl+W → Enter → Ctrl+N.");
                                continue;
                            }

                            step = "Ctrl+S";
                            phase = RecoveryPhase.SavePending;
                            sendingSave = true;
                            driver.SaveOnce(token, () => { result.SaveCommands++; sendingSave = false; });
                            sendingSave = false;
                            phase = options.ExportRpt ? RecoveryPhase.ExportPending : RecoveryPhase.BeforeSave;
                            Note("Đã gửi Ctrl+S " + result.SaveCommands + " lượt.");
                            token.ThrowIfCancellationRequested();
                            if (!options.ExportRpt)
                            {
                                recoveryCount = 0;
                                continue;
                            }
                        }

                        if (phase == RecoveryPhase.ExportPending)
                        {
                            step = "Ctrl+M → xuất RPT → Enter → Alt+F4";
                            Report("Đang xuất RPT cho phiếu vừa lưu. F12 để dừng.");
                            if (report == null) report = new RptAttempt();
                            string path = driver.ExportRpt(token, report);
                            report.Close();
                            report = null;
                            result.RptExports++;
                            Note("Đã lưu RPT " + result.RptExports + " lượt. " + path);
                            token.ThrowIfCancellationRequested();
                            phase = RecoveryPhase.BeforeSave;
                            recoveryCount = 0;
                        }
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception error)
                    {
                        token.ThrowIfCancellationRequested();
                        if (error is BeforeSaveException || error is SkipVoucherException)
                        {
                            sendingSave = false;
                            phase = RecoveryPhase.BeforeSave;
                        }
                        if (options.PreviewOnly) throw;
                        if (error is SkipVoucherException)
                        {
                            Note("Bỏ qua lượt này, không gửi Ctrl+S. " + error.Message);
                            recoveryCount = 0;
                            recovering = false;
                            continue;
                        }
                        recoveryReason = "Vòng " + iteration + ", bước " + step + ": " + error.Message;
                        Note("Thử phục hồi ngay. " + recoveryReason);
                        recovering = true;
                    }
                }
            }
            catch (Exception error)
            {
                bool canceled = error is OperationCanceledException;
                if (error is BeforeSaveException) sendingSave = false;
                string message = "Đã gửi Ctrl+S " + result.SaveCommands + " lượt. " +
                    (canceled ? "Đã dừng macro." : "Macro dừng ở vòng " + iteration + ", bước " + step + ". " + error.Message);
                if (options.ExportRpt && !options.PreviewOnly)
                {
                    if (report != null) report.Close();
                    int files = result.RptExports + (report != null && report.Verified ? 1 : 0);
                    message += " Đã xác minh " + files + " file RPT.";
                    if (report != null && report.Submitted)
                        message += (report.Verified ? " File đã ghi: " : report.ReadableAtStop ? " File đã có nhưng chưa xác nhận hoàn tất xuất: " : " Đã yêu cầu Crystal lưu, file có thể xuất hiện sau khi dừng. Kiểm tra: ") + report.Path;
                }
                bool saveUncertain = sendingSave || phase == RecoveryPhase.SavePending;
                if (saveUncertain)
                    message += " Ctrl+S đã hoặc có thể đã được gửi nhưng chưa xác nhận kết quả của phiếu hiện tại. Kiểm tra phiếu trong ứng dụng.";
                Note(message); Report(message);
                throw new MacroRunException(message, error, result.Prepared, result.SaveCommands, saveUncertain, canceled);
            }
        }

        private static void WaitCancelable(int milliseconds, CancellationToken token)
        {
            if (token.WaitHandle.WaitOne(milliseconds)) token.ThrowIfCancellationRequested();
        }

        private static string PhaseName(RecoveryPhase phase)
        {
            return phase == RecoveryPhase.SavePending ? "lệnh lưu đang chờ" :
                phase == RecoveryPhase.ExportPending ? "lượt xuất RPT đang chờ" : "màn hình chọn phiếu";
        }

        private void Note(string text)
        {
            try { log(text); } catch { }
        }

        private void Report(string text)
        {
            try { status(text); } catch { }
        }
    }
}
