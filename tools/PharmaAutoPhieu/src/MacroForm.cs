using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace PharmaAutoPhieu
{
    internal sealed class MacroForm : Form
    {
        private static readonly Color Ink = Palette(Color.FromArgb(24, 22, 19), SystemColors.ControlText),
            Muted = Palette(Color.FromArgb(84, 79, 73), SystemColors.ControlText),
            Surface = Palette(Color.FromArgb(244, 241, 237), SystemColors.Control),
            CardColor = Palette(Color.FromArgb(253, 252, 251), SystemColors.Window),
            Edge = Palette(Color.FromArgb(132, 124, 115), SystemColors.WindowFrame);
        private static readonly string MacroVersion = typeof(MacroForm).Assembly.GetName().Version.ToString(3);
        private readonly ToolTip tips = new ToolTip();
        private MacroSettings settings;
        private readonly Label status = new Label();
        private readonly Label lookupStatus = new Label();
        private readonly Button fieldButton = new MacroButton();
        private readonly Button modePointButton = new MacroButton();
        private readonly RichTextBox logBox = new RichTextBox();
        private readonly Button lookupButton = new MacroButton();
        private readonly Button previewButton = new MacroButton();
        private readonly Button runButton = new MacroButton(Color.FromArgb(228, 239, 227), Color.FromArgb(49, 87, 59));
        private readonly Button stopButton = new MacroButton(Color.FromArgb(64, 64, 64), Color.White);
        private readonly Button fastButton = new MacroButton();
        private readonly CheckBox requireSaveNotice = new CheckBox();
        private readonly CheckBox exportRpt = new CheckBox();
        private readonly CheckBox filterByDepartment = new CheckBox();
        private readonly Label departmentSummary = new Label();
        private readonly TextBox departmentName = new TextBox();
        private readonly NumericUpDown delay = new NumericUpDown();
        private readonly System.Windows.Forms.Timer countdownTimer = new System.Windows.Forms.Timer();
        private CancellationTokenSource cancellation;
        private bool running, closeAfterStop, captureHotkeyAvailable, runHotkeyAvailable;
        private bool keepTargetFocus;
        private CaptureTarget? pendingCapture;
        private int countdown;
        private MacroOptions nextOptions;
        private IntPtr keyboardHook;
        private MacroGuiNative.KeyboardHook hookCallback;
        private const int CaptureHotkey = 6020;
        private const int RunHotkey = 6021;

        public MacroForm()
        {
            Text = "Ngủ xuất phiếu · PharmaDesk";
            Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(870, 705); MinimumSize = new Size(620, 460);
            Font = new Font("Segoe UI", 9.5F); AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96F, 96F);
            BackColor = Palette(Color.FromArgb(247, 245, 243), SystemColors.Control); ForeColor = Ink;
            string loadError = "";
            try { settings = MacroSettingsStore.Load(); }
            catch (Exception ex) { settings = new MacroSettings(); loadError = ex.Message; }
            BuildLayout();
            delay.Value = Math.Max(delay.Minimum, Math.Min(delay.Maximum, settings.DelayMs));
            departmentName.Text = settings.TypedDepartmentName ?? "";
            filterByDepartment.Checked = settings.FilterByDepartment;
            exportRpt.Checked = settings.ExportRpt;
            requireSaveNotice.Checked = settings.RequireSaveNotice;
            countdownTimer.Interval = 1000; countdownTimer.Tick += CountdownTick;
            FormClosing += ClosingForm;
            Shown += delegate
            {
                FitWindow(); UpdateControls();
                if (loadError.Length > 0) SetStatus("Chưa đọc được điểm bấm cũ: " + loadError, true);
                else ShowReadiness();
                ReportHotkeyProblems();
                Log("Macro " + MacroVersion + " · F10 chạy liên tục · F12 dừng.");
                Log("F10 chọn cửa sổ đang ở phía trước. Nếu cửa sổ khác chen ngang, macro nhấn lại Enter cách nhau ít nhất 0,5 giây cho đến khi cửa sổ đó đóng.");
            };
        }

        private void BuildLayout()
        {
            var viewport = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            var root = Grid(1);
            root.Padding = new Padding(18, 12, 18, 12);
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            foreach (int height in new[] { 239, 68, 36, 50, 52, 26 }) root.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowCount = root.RowStyles.Count;
            viewport.Controls.Add(root);
            Controls.Add(viewport);
            viewport.AutoScrollMinSize = new Size(710, 625);
            Shown += delegate {
                viewport.AutoScrollMinSize = new Size(710 * DeviceDpi / 96, 625 * DeviceDpi / 96);
            };

            var header = Grid(100, 1);
            header.AutoSize = true;
            header.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            header.Dock = DockStyle.Top;
            header.Padding = new Padding(0, 0, 0, 8);
            header.ColumnStyles[1].SizeType = SizeType.AutoSize;
            header.RowCount = 2;
            header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var brand = Label("PharmaDesk   /   Macro", 9F, FontStyle.Bold);
            brand.AutoSize = true;
            brand.ForeColor = Muted;
            var title = Label("Ngủ xuất phiếu", 19F, FontStyle.Bold);
            title.AutoSize = true;
            title.AccessibleName = title.Text;
            var version = Label(MacroVersion, 9F, FontStyle.Regular);
            version.AutoSize = true;
            version.ForeColor = Muted;
            version.TextAlign = ContentAlignment.MiddleRight;
            header.Controls.Add(brand, 0, 0);
            header.Controls.Add(title, 0, 1);
            header.Controls.Add(version, 1, 1);
            root.Controls.Add(header, 0, 0);

            var columns = Row(55, 45);
            var filters = Card("Thiết lập phiên", 29, 31, 37, 34, 38, 33);
            var points = Card("Hiệu chỉnh điểm bấm", 29, 35, 35, 35, 33, 35);
            filters.Margin = new Padding(0, 1, 6, 6);
            points.Margin = new Padding(6, 1, 0, 6);
            columns.Controls.Add(filters, 0, 0);
            columns.Controls.Add(points, 1, 0);
            root.Controls.Add(columns, 0, 1);

            filterByDepartment.Text = "Lọc theo khoa";
            filterByDepartment.Dock = DockStyle.Fill;
            filters.Controls.Add(filterByDepartment, 0, 1);
            departmentName.AccessibleName = "Tên khoa cần lọc";
            departmentName.Dock = DockStyle.Top;
            departmentName.HandleCreated += delegate {
                MacroGuiNative.SetCueBanner(departmentName.Handle, 0x1501, new IntPtr(1), "Nhập tên khoa cần lọc…");
            };
            var departmentArea = new Panel { Dock = DockStyle.Fill, Margin = new Padding(3) };
            departmentArea.Controls.Add(departmentName);
            departmentSummary.Dock = DockStyle.Fill;
            departmentSummary.TextAlign = ContentAlignment.MiddleLeft;
            departmentSummary.ForeColor = Muted;
            departmentArea.Controls.Add(departmentSummary);
            filters.Controls.Add(departmentArea, 0, 2);

            var options = Row(42, 58);
            exportRpt.Text = "Xuất RPT";
            requireSaveNotice.Text = "Chờ xác nhận lưu";
            exportRpt.Dock = requireSaveNotice.Dock = DockStyle.Fill;
            options.Controls.Add(exportRpt, 0, 0);
            options.Controls.Add(requireSaveNotice, 1, 0);
            filters.Controls.Add(options, 0, 3);
            var speed = Row(46, 22, 32);
            speed.Controls.Add(Label("Chờ mỗi bước (ms)", 9F, FontStyle.Regular), 0, 0);
            delay.Minimum = 50; delay.Maximum = 3000; delay.Value = 100; delay.Increment = 50;
            delay.Dock = DockStyle.Fill;
            speed.Controls.Add(delay, 1, 0);
            ButtonStyle(fastButton, "Nhanh 100 ms", Surface, Ink);
            fastButton.Click += delegate { ChooseFastPreset(); };
            speed.Controls.Add(fastButton, 2, 0);
            filters.Controls.Add(speed, 0, 4);
            var location = Row(1, 100);
            location.ColumnStyles[0].SizeType = SizeType.AutoSize;
            var folderCaption = Label("Thư mục RPT", 9F, FontStyle.Regular);
            folderCaption.AutoSize = true;
            location.Controls.Add(folderCaption, 0, 0);
            var folder = new TextBox {
                AccessibleName = "Đường dẫn thư mục RPT", Text = RptFile.OutputFolder, ReadOnly = true,
                Dock = DockStyle.Fill, BackColor = CardColor, ForeColor = Ink, BorderStyle = BorderStyle.FixedSingle
            };
            location.Controls.Add(folder, 1, 0);
            tips.SetToolTip(folder, RptFile.OutputFolder);
            filters.Controls.Add(location, 0, 5);
            tips.SetToolTip(departmentName, "Macro điền tên bạn nhập vào F8 của điều kiện Nơi lĩnh.");
            tips.SetToolTip(requireSaveNotice, "Chờ ứng dụng báo lưu thành công. Khi tắt Xuất RPT, lượt chưa rõ kết quả được ghi để đối chiếu sau khi phục hồi.");

            ButtonStyle(lookupButton, "Chọn nút … cạnh Số phiếu lĩnh", Surface, Ink);
            ButtonStyle(fieldButton, "Chọn ô Số phiếu lĩnh", Surface, Ink);
            ButtonStyle(modePointButton, "Chọn nút Export", Surface, Ink);
            lookupButton.Click += delegate { ArmCapture(CaptureTarget.Lookup); };
            fieldButton.Click += delegate { ArmCapture(CaptureTarget.VoucherField); };
            modePointButton.Click += delegate { ArmCapture(exportRpt.Checked ? CaptureTarget.Export : CaptureTarget.DepartmentHeader); };
            points.Controls.Add(lookupButton, 0, 1);
            points.Controls.Add(fieldButton, 0, 2);
            points.Controls.Add(modePointButton, 0, 3);
            var captureHint = Label("Trỏ vào vị trí cần ghi và nhấn Ctrl+Alt+F10.", 8.5F, FontStyle.Regular);
            captureHint.ForeColor = Muted;
            points.Controls.Add(captureHint, 0, 4);
            lookupStatus.Dock = DockStyle.Fill;
            lookupStatus.TextAlign = ContentAlignment.MiddleLeft;
            lookupStatus.Font = new Font(Font.FontFamily, 8.5F);
            points.Controls.Add(lookupStatus, 0, 5);

            var flow = Label("", 9F, FontStyle.Regular);
            flow.BackColor = Surface;
            flow.Padding = new Padding(10, 0, 8, 0);
            root.Controls.Add(flow, 0, 2);
            Action updateFlow = delegate {
                flow.Text = "Esc → Ctrl+W → Enter → Ctrl+N → Số phiếu lĩnh → F6 Tổng hợp → F8 1 → Enter" +
                    (filterByDepartment.Checked ? "\nF6 Nơi lĩnh → F8 tên khoa → Enter → Alt+3" : "") +
                    (exportRpt.Checked ? "\n" : "\nNơi lĩnh → ") + "F5 → " +
                    (!exportRpt.Checked && !filterByDepartment.Checked ? "Ưu tiên theo khoa → " : "") + "Enter → Ctrl+S" + (exportRpt.Checked ? " → Xem trước → Xuất RPT → Đóng Xem trước" : "") + " → Lặp lại";
            };
            filterByDepartment.CheckedChanged += delegate {
                updateFlow(); UpdateControls();
                if (!running) ShowReadiness();
            };
            departmentName.TextChanged += delegate {
                UpdateControls();
                if (!running) ShowReadiness();
            };
            exportRpt.CheckedChanged += delegate {
                updateFlow(); UpdateControls();
                if (!running) ShowReadiness();
            };
            updateFlow();

            var warning = Label("Macro nhấn lặp Enter cả ở ứng dụng khác. Nhấn F12 để dừng trước khi chuyển cửa sổ.", 9F, FontStyle.Bold);
            warning.Padding = new Padding(10, 0, 8, 0);
            warning.ForeColor = Palette(Color.FromArgb(102, 63, 14), SystemColors.InfoText);
            warning.BackColor = Palette(Color.FromArgb(245, 234, 212), SystemColors.Info);
            root.Controls.Add(warning, 0, 3);

            var actions = Row(43, 35, 22);
            ActionButtonStyle(runButton, "Chạy liên tục · F10", Color.FromArgb(51, 115, 68),
                Color.FromArgb(43, 98, 57), Color.FromArgb(33, 79, 45));
            ButtonStyle(previewButton, "Thử 1 vòng · Chưa lưu", CardColor, Ink);
            ActionButtonStyle(stopButton, "Dừng · F12", Color.Black, Color.FromArgb(35, 35, 35), Color.FromArgb(16, 16, 16));
            runButton.Click += delegate { StartRun(false, IntPtr.Zero); };
            previewButton.Click += delegate { StartRun(true, IntPtr.Zero); };
            stopButton.Click += delegate { RequestStop(); };
            tips.SetToolTip(runButton, "Nhấn F10 ở cửa sổ cần chạy hoặc bấm Chạy rồi đưa cửa sổ đó ra trước trong 3 giây. F12 để dừng.");
            tips.SetToolTip(stopButton, "Dừng phiên chạy, kể cả lúc đang chờ thử lại.");
            actions.Controls.Add(runButton, 0, 0);
            actions.Controls.Add(previewButton, 1, 0);
            actions.Controls.Add(stopButton, 2, 0);
            root.Controls.Add(actions, 0, 4);
            status.Dock = DockStyle.Fill;
            status.Padding = new Padding(10, 0, 10, 0);
            status.TextAlign = ContentAlignment.MiddleLeft;
            status.AutoEllipsis = true;
            root.Controls.Add(status, 0, 5);
            root.Controls.Add(Label("Nhật ký hoạt động", 10F, FontStyle.Bold), 0, 6);
            logBox.Dock = DockStyle.Fill;
            logBox.ReadOnly = true;
            logBox.BorderStyle = BorderStyle.FixedSingle;
            logBox.BackColor = CardColor;
            logBox.ForeColor = Ink;
            logBox.Font = new Font("Consolas", 9F);
            root.Controls.Add(logBox, 0, 7);
        }

        private static TableLayoutPanel Grid(params int[] weights)
        {
            var table = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, ColumnCount = weights.Length };
            foreach (int weight in weights) table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, weight));
            return table;
        }

        private static TableLayoutPanel Row(params int[] weights)
        {
            var row = Grid(weights);
            row.RowCount = 1;
            row.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            return row;
        }

        private static Color Palette(Color normal, Color accessible)
        {
            return SystemInformation.HighContrast ? accessible : normal;
        }

        private TableLayoutPanel Card(string heading, params int[] rows)
        {
            var card = Grid(100);
            card.BackColor = CardColor;
            card.Padding = new Padding(11, 8, 11, 8);
            card.RowCount = rows.Length;
            foreach (int height in rows) card.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            card.Controls.Add(Label(heading, 11F, FontStyle.Bold), 0, 0);
            card.Paint += delegate(object sender, PaintEventArgs e) {
                ControlPaint.DrawBorder(e.Graphics, card.ClientRectangle, Edge, ButtonBorderStyle.Solid);
            };
            return card;
        }

        private Label Label(string text, float size, FontStyle style)
        {
            return new Label { Text = text, Dock = DockStyle.Fill, Font = new Font(Font.FontFamily, size, style),
                ForeColor = Ink, TextAlign = ContentAlignment.MiddleLeft };
        }

        private void ButtonStyle(Button button, string text, Color back, Color fore)
        {
            button.Text = text;
            button.Dock = DockStyle.Fill;
            button.Margin = new Padding(2, 3, 3, 3);
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderColor = Edge;
            button.BackColor = back;
            button.ForeColor = fore;
            button.Font = new Font(Font.FontFamily, 9F, FontStyle.Bold);
            button.UseVisualStyleBackColor = false;
        }
        private void ActionButtonStyle(Button button, string text, Color back, Color hover, Color pressed)
        {
            ButtonStyle(button, text, Palette(back, SystemColors.Highlight), Palette(Color.White, SystemColors.HighlightText));
            button.FlatAppearance.BorderColor = button.BackColor;
            button.FlatAppearance.MouseOverBackColor = Palette(hover, SystemColors.Highlight);
            button.FlatAppearance.MouseDownBackColor = Palette(pressed, SystemColors.Highlight);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) tips.Dispose();
            base.Dispose(disposing);
        }

        private void FitWindow()
        {
            Rectangle r = Screen.FromControl(this).WorkingArea;
            MinimumSize = new Size(Math.Min(MinimumSize.Width, r.Width - 16), Math.Min(MinimumSize.Height, r.Height - 16));
            Size = new Size(Math.Min(Width, r.Width - 16), Math.Min(Height, r.Height - 16));
            Location = new Point(Math.Max(r.Left + 8, Math.Min(Left, r.Right - Width - 8)), Math.Max(r.Top + 8, Math.Min(Top, r.Bottom - Height - 8)));
        }
        private void UpdateControls()
        {
            bool export = exportRpt.Checked;
            modePointButton.Text = export ? "Chọn nút Export" : "Chọn tiêu đề cột Nơi lĩnh";
            bool modePointSet = export ? settings.ExportButtonPoint != null && settings.ExportButtonPoint.Captured : settings.HasDepartmentPoint;
            lookupStatus.Text = (settings.Lookup != null && settings.Lookup.Captured ? "Nút …: đã chọn" : "Nút …: chưa chọn") +
                (export ? "  ·  Export: " : "  ·  Cột Nơi lĩnh: ") + (modePointSet ? "đã chọn" : "chưa chọn");
            fieldButton.Enabled = lookupButton.Enabled = modePointButton.Enabled = !running && captureHotkeyAvailable;
            requireSaveNotice.Enabled = filterByDepartment.Enabled = exportRpt.Enabled = !running;
            departmentName.Visible = filterByDepartment.Checked && !running;
            departmentSummary.Visible = !filterByDepartment.Checked || running;
            departmentSummary.Text = filterByDepartment.Checked ? "Khoa: " + departmentName.Text.Trim() :
                (export ? "Áp dụng cho tất cả khoa" : "Xử lý tất cả khoa");
            previewButton.Enabled = !running && StartProblem(true) == null;
            runButton.Enabled = !running && StartProblem(false) == null;
            delay.Enabled = fastButton.Enabled = !running;
            stopButton.Enabled = running;
            runButton.Text = runHotkeyAvailable ? "Chạy liên tục · F10" : "Chạy liên tục";
        }
        private string StartProblem(bool preview)
        {
            if (!settings.Ready) return "Chọn nút … cạnh Số phiếu lĩnh để bật Chạy và Thử.";
            if (!exportRpt.Checked && !settings.HasDepartmentPoint)
                return "Chọn tiêu đề cột Nơi lĩnh để sắp xếp khi tắt Xuất RPT.";
            if (filterByDepartment.Checked && String.IsNullOrWhiteSpace(departmentName.Text))
                return "Nhập tên khoa cần lọc.";
            if (!preview && exportRpt.Checked && (settings.ExportButtonPoint == null || !settings.ExportButtonPoint.Captured))
                return "Chọn nút Export để chạy xuất RPT. Bạn vẫn có thể thử một vòng.";
            return null;
        }

        private void ShowReadiness()
        {
            string problem = StartProblem(false);
            if (problem != null) SetStatus(problem, true);
            else SetStatus("Sẵn sàng · " + (filterByDepartment.Checked ? departmentName.Text.Trim() : "Tất cả khoa") + ".", false);
        }

        private void ChooseFastPreset()
        {
            if (running) return;
            delay.Value = 100;
            settings.DelayMs = 100;
            try
            {
                MacroSettingsStore.Save(settings);
                SetStatus("Đã chọn Nhanh 100 ms. Nhấn F10 ở cửa sổ cần chạy.", false);
            }
            catch (Exception ex) { SetStatus("Đã chọn 100 ms, nhưng chưa lưu được tùy chọn: " + ex.Message, true); }
        }
        private void SetStatus(string text, bool warning)
        {
            status.Text = text;
            tips.SetToolTip(status, text);
            status.ForeColor = warning ? Palette(Color.FromArgb(102, 63, 14), SystemColors.InfoText) : Ink;
            status.BackColor = warning ? Palette(Color.FromArgb(245, 234, 212), SystemColors.Info) : Surface;
        }
        private void Log(string text)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) { try { BeginInvoke((Action<string>)Log, text); } catch (InvalidOperationException) { } return; }
            logBox.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + text + Environment.NewLine);
            if (logBox.TextLength > 64000)
            {
                int firstLine = logBox.GetLineFromCharIndex(16000) + 1;
                logBox.Select(0, logBox.GetFirstCharIndexFromLine(firstLine));
                logBox.SelectedText = "";
            }
            logBox.SelectionStart = logBox.TextLength;
            logBox.ScrollToCaret();
        }
        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            captureHotkeyAvailable = MacroGuiNative.RegisterHotKey(Handle, CaptureHotkey, 0x0001 | 0x0002 | 0x4000, (uint)Keys.F10);
            runHotkeyAvailable = MacroGuiNative.RegisterHotKey(Handle, RunHotkey, 0x4000, (uint)Keys.F10);
            BeginInvoke((Action)delegate { UpdateControls(); ReportHotkeyProblems(); });
        }
        protected override void OnHandleDestroyed(EventArgs e)
        {
            MacroGuiNative.UnregisterHotKey(Handle, CaptureHotkey);
            MacroGuiNative.UnregisterHotKey(Handle, RunHotkey);
            RemoveHook(); base.OnHandleDestroyed(e);
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x0312 && !running)
            {
                int id = m.WParam.ToInt32();
                if (id == CaptureHotkey && pendingCapture.HasValue) CaptureSelection();
                else if (id == RunHotkey && runHotkeyAvailable && !pendingCapture.HasValue)
                {
                    // Resolve the target before saving settings or preparing the output folder.
                    IntPtr target = ForegroundTarget();
                    if (target == IntPtr.Zero) SetStatus("Đưa cửa sổ cần chạy ra trước rồi nhấn F10.", true);
                    else StartRun(false, target);
                }
            }
            base.WndProc(ref m);
        }
        private void ReportHotkeyProblems()
        {
            if (!runHotkeyAvailable)
                SetStatus("Chưa đăng ký được F10. Bạn vẫn có thể bấm CHẠY; đóng ứng dụng đang dùng F10 rồi mở lại để dùng phím tắt.", true);
            else if (!captureHotkeyAvailable)
                SetStatus("Ctrl+Alt+F10 đang được ứng dụng khác sử dụng. Điểm đã lưu vẫn dùng được; mở lại công cụ sau khi giải phóng phím để chọn điểm mới.", true);
        }
        private IntPtr ForegroundTarget()
        {
            IntPtr hwnd = Native.Root(Native.GetForegroundWindow());
            if (hwnd == IntPtr.Zero || hwnd == Handle || Native.GetAncestor(hwnd, 3) == Handle || // GA_ROOTOWNER
                !Native.IsWindowVisible(hwnd) || !Native.IsWindowEnabled(hwnd) || Native.IsIconic(hwnd))
                return IntPtr.Zero;
            return hwnd;
        }
        private void ArmCapture(CaptureTarget target)
        {
            if (running || !captureHotkeyAvailable) return;
            pendingCapture = target;
            string instructions;
            switch (target)
            {
                case CaptureTarget.Export: instructions = "Mở bản xem trước, trỏ vào nút Export đầu tiên"; break;
                case CaptureTarget.VoucherField: instructions = "Trỏ vào bên trong ô chứa giá trị Số phiếu lĩnh"; break;
                case CaptureTarget.DepartmentHeader: instructions = "Mở hộp Số phiếu lĩnh, trỏ vào tiêu đề cột Nơi lĩnh"; break;
                default: instructions = "Trỏ vào nút ... cạnh Số phiếu lĩnh"; break;
            }
            instructions += " rồi nhấn Ctrl+Alt+F10.";
            SetStatus(instructions, false);
            Log(instructions);
            WindowState = FormWindowState.Minimized;
        }
        private void CaptureSelection()
        {
            CaptureTarget target = pendingCapture.Value;
            pendingCapture = null;
            try
            {
                IntPtr window = ForegroundTarget();
                if (window == IntPtr.Zero)
                    throw new WorkflowException("Đưa cửa sổ cần hiệu chỉnh ra trước rồi nhấn Ctrl+Alt+F10.");
                var point = MacroCalibration.Capture(settings, target);
                if (ForegroundTarget() != window)
                    throw new WorkflowException("Cửa sổ đã thay đổi. Hãy chọn lại điểm bấm.");
                string message;
                switch (target)
                {
                    case CaptureTarget.VoucherField:
                        VoucherField.Read(window, point, delegate { });
                        settings.VoucherField = point; message = "Đã chọn ô Số phiếu lĩnh."; break;
                    case CaptureTarget.Export:
                        settings.ExportButtonPoint = point; message = "Đã lưu vị trí nút Export."; break;
                    case CaptureTarget.DepartmentHeader:
                        settings.Department = point; message = "Đã lưu tiêu đề cột Nơi lĩnh."; break;
                    default:
                        settings.Lookup = point; message = "Đã chọn nút ... cạnh Số phiếu lĩnh."; break;
                }
                MacroSettingsStore.Save(settings);
                UpdateControls();
                SetStatus(message, false);
                Log(message);
            }
            catch (Exception ex) { SetStatus(ex.Message, true); Log(ex.Message); }
            RestoreWindow();
        }
        private void RestoreWindow()
        { WindowState = FormWindowState.Normal; Show(); Activate(); }
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData != Keys.Escape || !pendingCapture.HasValue)
                return base.ProcessCmdKey(ref msg, keyData);
            pendingCapture = null;
            SetStatus("Đã hủy chọn điểm bấm.", false);
            return true;
        }
        private void StartRun(bool preview, IntPtr initialWindow)
        {
            if (running) return;
            bool immediate = initialWindow != IntPtr.Zero;
            string problem = StartProblem(preview);
            if (problem != null) { SetStatus(problem, true); return; }
            pendingCapture = null; settings.DelayMs = (int)delay.Value;
            settings.FilterByDepartment = filterByDepartment.Checked;
            settings.ExportRpt = exportRpt.Checked;
            settings.RequireSaveNotice = requireSaveNotice.Checked;
            settings.TypedDepartmentName = departmentName.Text.Trim();
            try
            {
                if (!preview && settings.ExportRpt) RptFile.CheckDestination();
                MacroSettingsStore.Save(settings);
            }
            catch (Exception ex) { SetStatus("Chưa chuẩn bị được thiết lập hoặc thư mục xuất: " + ex.Message, true); return; }
            cancellation = new CancellationTokenSource();
            if (!InstallHook()) { cancellation.Dispose(); cancellation = null; SetStatus("Chưa tạo được phím dừng F12. Đóng và mở lại công cụ.", true); return; }
            running = true; keepTargetFocus = immediate; countdown = 3;
            nextOptions = new MacroOptions
            {
                PreviewOnly = preview, ExportRpt = settings.ExportRpt,
                DepartmentName = settings.FilterByDepartment ? settings.TypedDepartmentName : null
            };
            UpdateControls();
            if (immediate)
            {
                SetStatus("Đang chạy liên tục. Nhấn F12 để dừng.", false);
                BeginWorker(initialWindow);
            }
            else
            {
                SetStatus("Bắt đầu sau 3 giây. Đưa cửa sổ cần chạy ra trước.", false);
                countdownTimer.Start();
            }
        }
        private void CountdownTick(object sender, EventArgs e)
        {
            if (!running) { countdownTimer.Stop(); return; }
            if (cancellation.IsCancellationRequested) { countdownTimer.Stop(); CompleteRun(null, new OperationCanceledException()); return; }
            countdown--;
            if (countdown > 0) { SetStatus("Bắt đầu sau " + countdown + " giây. Đưa cửa sổ cần chạy ra trước.", false); return; }
            countdownTimer.Stop();
            WindowState = FormWindowState.Minimized;
            BeginWorker(ForegroundTarget());
        }
        private void BeginWorker(IntPtr initialWindow)
        {
            if (!running || cancellation == null) return;
            if (cancellation.IsCancellationRequested) { CompleteRun(null, new OperationCanceledException()); return; }
            if (initialWindow == IntPtr.Zero)
            {
                CompleteRun(null, new WorkflowException("Chưa chọn được cửa sổ. Đưa cửa sổ cần chạy ra trước rồi nhấn F10."));
                return;
            }
            IntPtr macroWindow = Handle;
            MacroOptions options = nextOptions; CancellationTokenSource session = cancellation;
            CancellationToken token = session.Token;
            Thread worker = new Thread(delegate()
            {
                MacroResult result = null; Exception error = null;
                try
                {
                    result = new MacroEngine(new WindowsMacroDriver(settings, Log, initialWindow, macroWindow), Log,
                        delegate(string message) { PostRunStatus(session, message); }).Run(options, token);
                }
                catch (Exception ex) { error = ex; }
                MacroResult finished = result; Exception failure = error;
                if (!IsDisposed && IsHandleCreated)
                {
                    try
                    {
                        BeginInvoke((Action)delegate
                        { if (Object.ReferenceEquals(cancellation, session)) CompleteRun(finished, failure); });
                    }
                    catch (InvalidOperationException) { }
                }
            });
            try { worker.IsBackground = true; worker.SetApartmentState(ApartmentState.MTA); worker.Start(); }
            catch (Exception ex) { CompleteRun(null, ex); }
        }
        private void RequestStop()
        {
            if (!running || cancellation == null) return;
            cancellation.Cancel(); SetStatus("Đã yêu cầu dừng. Đang chờ thao tác hiện tại kết thúc.", true);
        }
        private void PostRunStatus(CancellationTokenSource session, string message)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try
            {
                BeginInvoke((Action)delegate
                {
                    if (running && Object.ReferenceEquals(cancellation, session) && !session.IsCancellationRequested)
                        SetStatus(message, false);
                });
            }
            catch (InvalidOperationException) { }
        }
        private void CompleteRun(MacroResult result, Exception error)
        {
            countdownTimer.Stop(); RemoveHook(); running = false;
            if (cancellation != null) { cancellation.Dispose(); cancellation = null; }
            UpdateControls();
            if (error != null)
            {
                MacroRunException macroError = error as MacroRunException;
                string text = macroError != null
                    ? macroError.Message
                    : (error is OperationCanceledException ? "Đã dừng macro." : "Đã dừng: " + error.Message);
                SetStatus(text, true); Log(text);
            }
            else if (result != null)
            {
                SetStatus(result.Message, false);
                Log(result.Message);
            }
            if (closeAfterStop) { Close(); return; }
            // Do not bring the macro to the foreground after a hotkey run.
            if (!keepTargetFocus) RestoreWindow();
        }
        private bool InstallHook()
        {
            hookCallback = delegate(int code, IntPtr w, IntPtr l)
            {
                if (code >= 0 && running && Marshal.ReadInt32(l) == (int)Keys.F12)
                {
                    if (w.ToInt32() == 0x0100 || w.ToInt32() == 0x0104)
                    {
                        CancellationTokenSource stopping = cancellation;
                        if (stopping != null) stopping.Cancel();
                        try
                        {
                            BeginInvoke((Action)delegate
                            {
                                if (running && Object.ReferenceEquals(cancellation, stopping))
                                    SetStatus("Đã nhận F12. Đang dừng macro...", true);
                            });
                        }
                        catch (InvalidOperationException) { }
                    }
                    return new IntPtr(1);
                }
                return MacroGuiNative.CallNextHookEx(keyboardHook, code, w, l);
            };
            keyboardHook = MacroGuiNative.SetWindowsHookEx(13, hookCallback, MacroGuiNative.GetModuleHandle(null), 0);
            return keyboardHook != IntPtr.Zero;
        }
        private void RemoveHook()
        { if (keyboardHook != IntPtr.Zero) { MacroGuiNative.UnhookWindowsHookEx(keyboardHook); keyboardHook = IntPtr.Zero; } }
        private void ClosingForm(object sender, FormClosingEventArgs e)
        {
            if (!running) return;
            e.Cancel = true; closeAfterStop = true; RequestStop();
            if (countdownTimer.Enabled)
            { countdownTimer.Stop(); BeginInvoke((Action)delegate { CompleteRun(null, new OperationCanceledException()); }); }
        }
    }

    internal static class MacroGuiNative
    {
        [DllImport("user32.dll", EntryPoint = "SendMessageW", CharSet = CharSet.Unicode)]
        internal static extern IntPtr SetCueBanner(IntPtr edit, uint message, IntPtr showWhenFocused, string text);
        internal delegate IntPtr KeyboardHook(int code, IntPtr w, IntPtr l);
        [DllImport("user32.dll", SetLastError = true)] internal static extern bool RegisterHotKey(IntPtr hwnd, int id, uint modifiers, uint key);
        [DllImport("user32.dll")] internal static extern bool UnregisterHotKey(IntPtr hwnd, int id);
        [DllImport("user32.dll", SetLastError = true)] internal static extern IntPtr SetWindowsHookEx(int kind, KeyboardHook callback, IntPtr module, uint thread);
        [DllImport("user32.dll")] internal static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] internal static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr w, IntPtr l);
        [DllImport("kernel32.dll", CharSet = CharSet.Auto)] internal static extern IntPtr GetModuleHandle(string name);
    }
}
