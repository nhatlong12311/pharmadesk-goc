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
        private readonly IMacroDriver driver;
        private readonly Action<string> log;
        private readonly Action<string> status;

        public MacroEngine(IMacroDriver driver, Action<string> log, Action<string> status = null)
        {
            if (driver == null) throw new ArgumentNullException("driver");
            this.driver = driver;
            this.log = log ?? delegate { };
            this.status = status ?? delegate { };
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
            bool sendingSave = false;
            RptAttempt report = null;
            try
            {
                token.ThrowIfCancellationRequested();
                Note(options.PreviewOnly ? "Chạy thử 1 vòng, dừng trước Ctrl+S." : "Bắt đầu chạy liên tục. F12 để dừng.");
                while (true)
                {
                    iteration++;
                    token.ThrowIfCancellationRequested();
                    Note("Vòng " + iteration + ".");
                    Report("Đang chạy vòng " + iteration + " · đã gửi Ctrl+S " + result.SaveCommands + " lượt. F12 để dừng.");

                    step = "Esc → Ctrl+W → Enter";
                    token.ThrowIfCancellationRequested();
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

                    step = options.ExportRpt ? "F5 → Enter" : "F5 → kiểm tra Nơi lĩnh → Enter";
                    bool selected = driver.TryChooseVoucher(token);
                    if (selected) result.Prepared++;
                    token.ThrowIfCancellationRequested();

                    if (options.PreviewOnly)
                    {
                        result.Message = selected
                            ? "Đã chạy thử 1 vòng. Phiếu đang mở trong FPT và chưa gửi Ctrl+S."
                            : (options.ExportRpt ? "Đã chạy thử 1 vòng. Hộp chọn phiếu vẫn mở sau F5 → Enter." : "Đã chạy thử 1 vòng. Chưa chọn phiếu để lưu.");
                        return result;
                    }
                    if (!selected)
                    {
                        Note(options.ExportRpt ? "Hộp chọn phiếu vẫn mở sau F5 → Enter. Chuyển sang vòng tiếp theo." :
                            "Chưa chọn phiếu để lưu. Chuyển sang vòng tiếp theo.");
                        continue;
                    }

                    step = "Ctrl+S";
                    sendingSave = true;
                    driver.SaveOnce(token, () => { result.SaveCommands++; sendingSave = false; });
                    sendingSave = false;
                    Note("Đã gửi Ctrl+S " + result.SaveCommands + " lượt.");
                    token.ThrowIfCancellationRequested();

                    if (options.ExportRpt)
                    {
                        step = "Ctrl+M → xuất RPT → Enter → Alt+F4";
                        Report("Đang xuất RPT cho phiếu vừa lưu. F12 để dừng.");
                        report = new RptAttempt();
                        string path = driver.ExportRpt(token, report);
                        report = null;
                        result.RptExports++;
                        Note("Đã lưu RPT " + result.RptExports + " lượt. " + path);
                        token.ThrowIfCancellationRequested();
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
                if (sendingSave)
                    message += " Vòng hiện tại bị gián đoạn khi gửi Ctrl+S. Lệnh có thể đã được gửi.";
                Note(message); Report(message);
                throw new MacroRunException(message, error, result.Prepared, result.SaveCommands, sendingSave, canceled);
            }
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
