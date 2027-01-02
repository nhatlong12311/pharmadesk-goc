using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using PharmaAutoPhieu;

internal static partial class MissingNoticeTest
{
    private const string HospitalTitle = "Bàn làm việc";
    private const BindingFlags Members = BindingFlags.Instance | BindingFlags.NonPublic;

    private sealed class Lookup : Form
    {
        private readonly TextBox filter = new TextBox { Location = new Point(20, 20) };
        internal readonly DataGridView Grid = new DataGridView {
            Location = new Point(20, 65), Size = new Size(340, 100),
            ReadOnly = true, AllowUserToAddRows = false, MultiSelect = false
        };
        internal Action Choose;
        internal Action Escape;
        internal Action Search;
        private bool selecting;

        internal Lookup()
        {
            Text = "Danh sách phiếu";
            ClientSize = new Size(380, 180);
            Controls.Add(filter);
            Grid.Columns.Add("department", "Nơi lĩnh");
            Grid.Columns.Add("number", "Số chứng từ");
            Grid.Columns[0].SortMode = DataGridViewColumnSortMode.NotSortable;
            Grid.Columns[0].Width = Grid.Columns[1].Width = 140;
            Grid.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (LookupKey(e.KeyData)) e.SuppressKeyPress = true;
            };
            Controls.Add(Grid);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            return LookupKey(keys) || base.ProcessCmdKey(ref msg, keys);
        }

        private bool LookupKey(Keys keys)
        {
            if (keys == Keys.Escape && Escape != null) { selecting = false; Escape(); return true; }
            if (keys == Keys.F6 || keys == Keys.F8) { filter.Focus(); return true; }
            if (keys == Keys.F5)
            {
                Search();
                selecting = true;
                Grid.Focus();
                if (Grid.Rows.Count > 0) Grid.CurrentCell = Grid.Rows[0].Cells[0];
                return true;
            }
            if (keys != Keys.Enter) return false; // Ctrl+Home, Up and Down use the grid's own navigation.
            if (selecting) { selecting = false; Choose(); }
            return true;
        }
    }

    // Record the key itself, so clicking Yes instead of sending Enter also fails.
    private sealed class ClosePrompt : Form
    {
        internal int Enters;

        internal ClosePrompt(string title, bool standardButtons = false)
        {
            Text = title;
            ClientSize = new Size(300, 100);
            if (!standardButtons) return;
            Controls.Add(new Label { Text = "Kết thúc lượt tìm hiện tại?", AutoSize = true });
            var yes = new Button { Text = "Yes", Top = 40, DialogResult = DialogResult.Yes };
            var no = new Button { Text = "No", Top = 40, Left = 90, DialogResult = DialogResult.No };
            Controls.Add(yes);
            Controls.Add(no);
            AcceptButton = yes;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (AcceptButton != null) return;
            e.Graphics.DrawString("Kết thúc lượt tìm hiện tại?\n\n[Có]    Không", Font, Brushes.Black, 12, 12);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            if (keys != Keys.Enter) return base.ProcessCmdKey(ref msg, keys);
            Enters++;
            if (AcceptButton != null) return base.ProcessCmdKey(ref msg, keys);
            DialogResult = DialogResult.Yes;
            return true;
        }
    }

    private sealed class SavePopup : Form
    {
        internal string Steps = "";

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            if (keys == Keys.Enter) { Steps += "Enter"; return true; }
            if (keys != Keys.Escape) return base.ProcessCmdKey(ref msg, keys);
            Steps += "Esc";
            DialogResult = DialogResult.Cancel;
            return true;
        }
    }

    private sealed class Hospital : Form
    {
        internal readonly TextBox Field = new TextBox { Location = new Point(20, 40), Width = 150 };
        internal readonly Button Open = new Button { Text = "...", Location = new Point(185, 40) };
        internal readonly Lookup List = new Lookup();
        internal readonly List<string> Saves = new List<string>();
        internal int OpenRequests, LateLookupEscapes;
        internal readonly List<long> ExternalEnters = new List<long>();
        internal Form PersistentPopup;
        internal readonly List<string> EmptySteps = new List<string>();
        internal readonly List<string> DepartmentSteps = new List<string>();
        internal readonly List<string> SavedSteps = new List<string>();
        internal bool Unreadable, SkippedUnreadable;
        private int lookups;
        private bool empty;

        // Start a separate popup-chain test at a known point in this synthetic dataset.
        private Func<Keys, bool> beforeCommand;

        internal void StartChain(int previousLookups, Func<Keys, bool> onKey)
        {
            OpenRequests = 1;
            lookups = previousLookups;
            beforeCommand = onKey;
        }

        internal Hospital()
        {
            Text = HospitalTitle;
            ClientSize = new Size(420, 220);
            StartPosition = FormStartPosition.Manual;
            Location = new Point(50, 50);
            Controls.Add(Field);
            Controls.Add(Open);
            Open.Click += delegate {
                if (++OpenRequests == 1 || PersistentPopup != null)
                {
                    // The first unowned popup closes on the third Enter. The final one stays open for F12.
                    var popup = PersistentPopup ?? new Form();
                    popup.ClientSize = new Size(180, 80);
                    popup.KeyPreview = true;
                    ExternalEnters.Clear();
                    var elapsed = Stopwatch.StartNew();
                    popup.KeyDown += delegate(object sender, KeyEventArgs e) {
                        if (e.KeyData != Keys.Enter) throw new Exception("Unexpected key " + e.KeyData);
                        e.SuppressKeyPress = true;
                        ExternalEnters.Add(elapsed.ElapsedMilliseconds);
                        if (PersistentPopup != null || ExternalEnters.Count < 3) return;
                        popup.Close();
                        Activate();
                        Field.Focus();
                    };
                    popup.Show();
                    popup.Activate();
                    return;
                }
                List.Grid.Rows.Clear();
                if (lookups == 5)
                {
                    // Blank department. The first row has already received Ctrl+S.
                    List.Grid.Rows.Add("Khoa Nội", "SIM-1");
                    List.Grid.Rows.Add("", "SIM-2");
                }
                else if (lookups == 6)
                {
                    // Only the voucher column is identifiable. Skip both sent codes.
                    List.Grid.Columns[0].HeaderText = "Thông tin";
                    List.Grid.Rows.Add("Khoa Nội", "SIM-2");
                    List.Grid.Rows.Add("Khoa Nội", "SIM-1");
                    List.Grid.Rows.Add("Khoa Ngoại", "SIM-3");
                }
                else if (lookups == 7)
                {
                    // Restore department names. Keep SIM-1's priority and SIM-3's history.
                    List.Grid.Columns[0].HeaderText = "Nơi lĩnh";
                    List.Grid.Rows.Add("Khoa Ngoại", "SIM-OTHER");
                    List.Grid.Rows.Add("Khoa Nội", "SIM-3");
                    List.Grid.Rows.Add("Khoa Nội", "SIM-4");
                }
                else if (lookups >= 3)
                    List.Grid.Rows.Add("Khoa Nội", lookups == 3 ? "SIM-UNREADABLE" : "SIM-" + (lookups - 3));
                List.Show(this);
                List.Activate();
            };
            List.Search = delegate { if (lookups >= 5 && lookups <= 7) DepartmentSteps.Add("F5"); };
            List.Escape = delegate {
                if (OpenRequests == 1) LateLookupEscapes++;
                if (empty) EmptySteps.Add("Esc");
                if (lookups >= 5 && lookups <= 7) DepartmentSteps.Add("Esc");
                List.Hide();
                Activate();
                Field.Focus();
            };
            List.Choose = delegate {
                lookups++;
                empty = lookups <= 3;
                Require(List.Grid.Focused && (List.Grid.CurrentRow == null) == empty, "F5 missed the voucher grid");
                if (lookups == 1 || lookups == 3) return; // No rows; F5/Enter leaves the lookup open.
                if (lookups == 4)
                {
                    // A real selected voucher, but the captured point now hits
                    // the form background rather than the value field.
                    Unreadable = true;
                    Field.Top = Open.Top + 60;
                }
                if (!empty) Field.Text = (string)List.Grid.CurrentRow.Cells["number"].Value;
                if (lookups >= 6 && lookups <= 8) DepartmentSteps.Add("Enter " + Field.Text);
                List.Hide();
                Activate();
                Field.Focus();
            };
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            if (beforeCommand != null && beforeCommand(keys)) return true;
            if (empty)
            {
                if (keys == Keys.Escape) EmptySteps.Add("Esc");
                if (keys == Keys.Enter) EmptySteps.Add("Enter");
                if (keys == (Keys.Control | Keys.W))
                {
                    EmptySteps.Add("Ctrl+W");
                    if (lookups == 1 || lookups == 3)
                    {
                        using (var prompt = new ClosePrompt("Phiếu trống", lookups == 1))
                        {
                            var choice = prompt.ShowDialog(this);
                            EmptySteps.Add("Enter x" + prompt.Enters);
                            EmptySteps.Add(choice.ToString());
                        }
                    }
                    return true;
                }
                if (keys == (Keys.Control | Keys.N))
                {
                    EmptySteps.Add("Ctrl+N");
                    empty = false;
                }
            }
            if (Unreadable && keys == (Keys.Control | Keys.N))
            {
                SkippedUnreadable = Saves.Count == 0;
                Unreadable = false;
                Field.Top = Open.Top;
            }
            if (!empty && Field.Text == "SIM-1")
            {
                if (keys == Keys.Escape) SavedSteps.Add("Esc");
                if (keys == Keys.Enter) SavedSteps.Add("Unexpected Enter");
                if (keys == (Keys.Control | Keys.W))
                {
                    SavedSteps.Add("Ctrl+W");
                    using (var prompt = new ClosePrompt("Kết thúc lượt xuất"))
                    {
                        var choice = prompt.ShowDialog(this);
                        SavedSteps.Add("Enter x" + prompt.Enters);
                        SavedSteps.Add(choice.ToString());
                    }
                    return true;
                }
                if (keys == (Keys.Control | Keys.N)) SavedSteps.Add("Ctrl+N");
            }
            if (keys == (Keys.Control | Keys.S))
            {
                Saves.Add(Field.Text);
                Console.WriteLine("Received Ctrl+S for " + Field.Text);
                if (Field.Text == "SIM-1")
                {
                    using (var popup = new SavePopup { Text = "Thông báo mới" })
                    {
                        popup.ShowDialog(this);
                        SavedSteps.Add(popup.Steps);
                    }
                }
                return true; // The other vouchers save silently.
            }
            if (keys == (Keys.Control | Keys.M)) throw new Exception("Unexpected report shortcut");
            if (keys == (Keys.Control | Keys.N)) { Field.Clear(); Field.Focus(); return true; }
            if (keys == (Keys.Control | Keys.W) || keys == Keys.Escape || keys == Keys.Enter) return true;
            return base.ProcessCmdKey(ref msg, keys);
        }
    }

    [DllImport("user32.dll")] private static extern void keybd_event(byte key, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();

    private static T Member<T>(Form form, string name)
    { return (T)form.GetType().GetField(name, Members).GetValue(form); }

    private static void Require(bool value, string message)
    { if (!value) throw new Exception(message); }

    private static MacroPoint PointFor(Form form, Control control)
    {
        return new MacroPoint { X = control.Left + 6, Y = control.Top + 6,
            Width = form.ClientSize.Width, Height = form.ClientSize.Height, Captured = true };
    }

    private static void PressKey(Form target, Keys key)
    {
        Require(GetForegroundWindow() == target.Handle, "The test window must have focus");
        keybd_event((byte)key, 0, 0, UIntPtr.Zero);
        keybd_event((byte)key, 0, 2, UIntPtr.Zero);
    }

    private static async Task WaitFor(Func<bool> condition, int timeoutMs, string message, Func<bool> active = null)
    {
        var elapsed = Stopwatch.StartNew();
        while (!condition())
        {
            Require(elapsed.ElapsedMilliseconds < timeoutMs && (active == null || active()), message);
            await Task.Delay(80);
        }
    }

    private static async Task Exercise(Form macro, Hospital hospital)
    {
        var settings = Member<MacroSettings>(macro, "settings");
        // Neither the target nor the chooser matches any legacy FPT settings.
        settings.ProcessName = "";
        settings.MainTitle = "FPT.eHospital";
        settings.ScreenTitle = "Xuất dược nội bộ";
        hospital.Activate();
        await Task.Delay(150);
        Cursor.Position = hospital.Open.PointToScreen(new Point(6, 6));
        settings.Lookup = MacroCalibration.Capture(settings);
        Require(settings.Ready && settings.Lookup.Captured, "Calibration required the legacy window");
        settings.VoucherField = PointFor(hospital, hospital.Field);
        settings.Department = PointFor(hospital.List, hospital.List.Grid);
        settings.Department.X += hospital.List.Grid.RowHeadersWidth + 50;
        settings.Department.Y += 5;

        var notice = Member<CheckBox>(macro, "requireSaveNotice");
        var status = Member<Label>(macro, "status");
        var log = Member<RichTextBox>(macro, "logBox");
        var stop = Member<Button>(macro, "stopButton");
        Func<bool> running = () => Member<bool>(macro, "running");
        Require(!Member<CheckBox>(macro, "exportRpt").Checked, "Expected no-RPT mode");

        var clock = Stopwatch.StartNew();
        var recoveries = new List<string>();
        int ticks = 0, recoveryTicks = 0;
        bool sawCountdown = false;
        long recoveryStarted = -1;
        status.TextChanged += delegate {
            string message = status.Text;
            if (message.StartsWith("Chờ thử lại lần") || message.Contains("00:30")) sawCountdown = true;
            if (!message.StartsWith("Đang thử phục hồi ")) return;
            if (hospital.Unreadable) return; // The failed pre-save read can also trigger immediate recovery.
            recoveries.Add(message);
            recoveryStarted = clock.ElapsedMilliseconds;
            recoveryTicks = ticks;
            Console.WriteLine(message);
            // React here, before the driver finishes its short main-window stability check.
            if (recoveries.Count == 1 && hospital.OpenRequests == 1 && hospital.Saves.Count == 0)
            {
                hospital.List.Show(hospital);
                hospital.List.Activate();
            }
            else if (hospital.Saves.Count == 5) stop.PerformClick();
        };

        Func<bool, Task> start = async requireNotice => {
            notice.Checked = requireNotice;
            macro.GetType().GetMethod("UpdateControls", Members).Invoke(macro, null);
            hospital.Activate();
            hospital.Field.Focus();
            await Task.Delay(150);
            PressKey(hospital, Keys.F10);
            await WaitFor(running, 3000, "F10 did not start the macro");
        };
        Func<int, string, Task> awaitRecovery = async (number, reason) => {
            // Includes the driver's 15 s timeout for the lookup or save notice,
            // but never enough time for an additional 30 s retry delay.
            await WaitFor(() => sawCountdown || recoveries.Count >= number, 28000, "Recovery did not start promptly");
            Require(!sawCountdown, "Unexpected retry countdown");
            string message = recoveries[number - 1];
            Require(message.Contains("lần 1") && message.Contains(reason), "Unexpected recovery: " + message);
        };
        Func<Task> awaitStop = async () => {
            await WaitFor(() => !running(), 3000, "The macro did not stop");
            Require(!stop.Enabled && status.Text.Contains("Đã dừng macro"), "Unexpected stopped state: " + status.Text);
        };

        using (var timer = new System.Windows.Forms.Timer { Interval = 200 })
        {
            timer.Tick += delegate { ticks++; };
            timer.Start();
            try
            {
                await start(false);
                await awaitRecovery(1, "Số phiếu lĩnh");
                await WaitFor(() => hospital.OpenRequests == 2, 12000, "Late lookup blocked the next cycle", running);
                long lookupWaitMs = clock.ElapsedMilliseconds - recoveryStarted;
                var enters = hospital.ExternalEnters;
                Require(enters.Count == 3 && enters[1] - enters[0] >= 450 && enters[2] - enters[1] >= 450,
                    "Expected three spaced Enters before the late chooser, got (ms): " + String.Join(", ", enters));
                Console.WriteLine("Unowned popup closed after Enter at (ms): " + String.Join(", ", enters));
                Require(lookupWaitMs < 12000 && hospital.LateLookupEscapes == 1 &&
                    hospital.Saves.Count == 0, "Invalid lookup recovery: " + lookupWaitMs + " ms");
                Console.WriteLine("Restarted the cycle after the late lookup in {0} ms", lookupWaitMs);
                await WaitFor(() => hospital.Saves.Count == 1, 75000, "SIM-1 was not saved", running);
                await WaitFor(() => hospital.Saves.Count == 2, 15000, "Blank department blocked SIM-2", running);
                await WaitFor(() => hospital.Saves.Count == 3, 15000, "Missing department column blocked SIM-3", running);
                await WaitFor(() => hospital.Saves.Count == 4, 15000, "Khoa Nội did not resume with SIM-4", running);
                Require(hospital.EmptySteps.SequenceEqual(new[] { "Esc", "Ctrl+W", "Enter x1", "Yes", "Ctrl+N",
                    "Esc", "Ctrl+W", "Enter", "Ctrl+N", "Esc", "Ctrl+W", "Enter x1", "Yes", "Ctrl+N" }), "Wrong empty-list restart: " + String.Join(", ", hospital.EmptySteps));
                Require(hospital.SkippedUnreadable && hospital.Saves.SequenceEqual(new[] { "SIM-1", "SIM-2", "SIM-3", "SIM-4" }),
                    "Empty or unreadable voucher was saved, or the next valid one was missed: " + String.Join(", ", hospital.Saves));
                Console.WriteLine("PASS empty-list restarts and automatic skip of unreadable voucher before SIM-1.");
                Require(hospital.DepartmentSteps.SequenceEqual(new[] { "F5", "Enter SIM-2", "F5", "Enter SIM-3", "F5", "Enter SIM-4" }),
                    "Wrong department fallback sequence: " + String.Join(", ", hospital.DepartmentSteps));
                Console.WriteLine("PASS blank department and missing column save once by code, then resume Khoa Nội.");
                Require(hospital.SavedSteps.SequenceEqual(new[] { "EnterEsc", "Esc", "Ctrl+W", "Enter x1", "Yes", "Ctrl+N" }),
                    "Wrong restart after SIM-1: " + String.Join(", ", hospital.SavedSteps));
                Require(!sawCountdown && recoveries.Count == 1, "Unexpected recovery with confirmation disabled");
                PressKey(hospital, Keys.F12);
                await awaitStop();

                await start(true);
                await awaitRecovery(2, "xác nhận lưu mới");
                await awaitStop();
                Require(hospital.Saves.Count == 5, "Stop allowed an extra save");

                await start(true);
                await awaitRecovery(3, "xác nhận lưu mới");
                await WaitFor(() => hospital.Saves.Count == 7, 12000, "Recovery did not advance to the next voucher", running);
                long waitMs = clock.ElapsedMilliseconds - recoveryStarted;
                Require(waitMs < 12000 && ticks - recoveryTicks >= 3,
                    "Unexpected recovery timing or blocked UI: " + waitMs + " ms");
                Require(log.Text.Contains("SIM-6: kết quả lưu chưa xác minh"), "Missing unverified voucher in the log");
                Console.WriteLine("Resumed after {0} ms with {1} UI timer ticks", waitMs, ticks - recoveryTicks);
                await awaitRecovery(4, "xác nhận lưu mới");
                PressKey(hospital, Keys.F12);
                await awaitStop();
                Require(!sawCountdown && recoveries.Count == 4 && hospital.Saves.SequenceEqual(new[] { "SIM-1", "SIM-2", "SIM-3", "SIM-4", "SIM-5", "SIM-6", "SIM-7" }),
                    "Unexpected retry or save sequence: " + String.Join(", ", hospital.Saves));
                Console.WriteLine("PASS no-RPT GUI recovery and cancellation after a missing save notice.");

                using (var popup = new Form())
                {
                    hospital.PersistentPopup = popup;
                    int requests = hospital.OpenRequests;
                    await start(false);
                    await WaitFor(() => popup.Visible && hospital.ExternalEnters.Count >= 3, 10000,
                        "The persistent popup did not receive repeated Enter", running);
                    int beforeStop = hospital.ExternalEnters.Count;
                    PressKey(popup, Keys.F12);
                    await awaitStop();
                    await Task.Delay(1400);
                    Require(popup.Visible && GetForegroundWindow() == popup.Handle &&
                        hospital.ExternalEnters.Count == beforeStop && hospital.OpenRequests == requests + 1 &&
                        hospital.Saves.Count == 7, "F12 did not stop repeated Enter or allowed another cycle");
                    Console.WriteLine("PASS F12 stopped repeated Enter with the unowned popup still open.");
                }
            }
            finally { Console.WriteLine(log.Text); }
        }
    }

    [STAThread]
    private static int Main()
    {
        // StartRun persists calibration. Run on a fresh Windows runner to protect live operator settings.
        if (Directory.Exists(MacroSettingsStore.DirectoryPath))
        {
            Console.Error.WriteLine("Run this UI test in a disposable Windows profile with no PharmaAutoPhieu settings.");
            return 1;
        }
        Application.EnableVisualStyles();
        int result = 1;
        Type type = typeof(MacroSettings).Assembly.GetType("PharmaAutoPhieu.MacroForm", true);
        using (var macro = (Form)Activator.CreateInstance(type, true))
        using (var hospital = new Hospital())
        {
            macro.Shown += async delegate {
                try { hospital.Show(); await Exercise(macro, hospital); result = 0; }
                catch (Exception error) { Console.Error.WriteLine(error); }
                finally { Application.ExitThread(); }
            };
            Application.Run(macro);
        }
        return result;
    }
}
