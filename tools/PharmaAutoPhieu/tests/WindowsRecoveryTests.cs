using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using PharmaAutoPhieu;

// Exercise the packaged driver on windows owned by this test process only.
internal static class WindowsRecoveryTests
{
    private const string MainTitle = "Synthetic FPT - Xuất dược nội bộ";
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr FindWindow(string kind, string title);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint pid);
    private static readonly CancellationToken None = CancellationToken.None;

    private static void Require(bool value, string message)
    {
        if (!value) throw new Exception(message);
    }

    private static FieldInfo Field(string name)
    {
        return typeof(WindowsMacroDriver).GetField(name, BindingFlags.Instance | BindingFlags.NonPublic);
    }

    private static Task<RecoveryOutcome> Probe(WindowsMacroDriver driver, RecoveryPhase phase)
    {
        return Task.Run(() => {
            string detail;
            var result = driver.TryRecover(phase, null, None, out detail);
            Console.WriteLine(phase + " -> " + result + " " + detail);
            return result;
        });
    }

    private static void CheckBlockedReader(bool cancel)
    {
        var reader = typeof(WindowsMacroDriver).Assembly.GetType("PharmaAutoPhieu.VoucherReader", true);
        var run = reader.GetMethod("Run", BindingFlags.Static | BindingFlags.NonPublic, null,
            new[] { typeof(ProcessStartInfo), typeof(Action), typeof(int) }, null);
        Require(run != null, "Missing isolated voucher reader");
        var start = new ProcessStartInfo(Application.ExecutablePath, "--stuck-read")
            { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true };
        var elapsed = Stopwatch.StartNew();
        Action check = () => {
            if (cancel && elapsed.ElapsedMilliseconds >= 150) throw new OperationCanceledException();
        };
        try
        {
            run.Invoke(null, new object[] { start, check, cancel ? 5000 : 350 });
            throw new Exception("A blocked reader returned a voucher code");
        }
        catch (TargetInvocationException e)
        {
            Require(cancel ? e.InnerException is OperationCanceledException : e.InnerException is TimeoutException,
                "Unexpected reader failure: " + e.InnerException);
            Require(elapsed.ElapsedMilliseconds >= (cancel ? 150 : 300) && elapsed.ElapsedMilliseconds < 2000,
                "Blocked reader failed to respect cancellation or timeout: " + elapsed.ElapsedMilliseconds + " ms");
        }
    }

    private static Form Popup(Form owner, string message, Action<Form> onClick)
    {
        var popup = new Form { Text = "Synthetic FPT notice", ClientSize = new Size(280, 100) };
        popup.Controls.Add(new Label { Text = message, AutoSize = true });
        var button = new Button { Text = "OK", Top = 40 };
        button.Click += delegate { onClick(popup); };
        popup.Controls.Add(button);
        if (owner == null) popup.Show();
        else popup.Show(owner);
        popup.Activate();
        return popup;
    }

    private sealed class MainScreen : Form
    {
        internal int Escapes;

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            if (keys != Keys.Escape) return base.ProcessCmdKey(ref msg, keys);
            Escapes++;
            return true;
        }
    }

    private sealed class CustomNotice : Form
    {
        internal string Steps = "";

        internal CustomNotice(bool yesNo)
        {
            Text = "Synthetic FPT notice";
            Controls.Add(new Label { Text = yesNo ? "Tiếp tục tìm phiếu?" : "Danh sách vừa được làm mới.", AutoSize = true });
            if (!yesNo) return;
            var yes = new Button { Text = "Yes", Top = 40 };
            var no = new Button { Text = "No", Top = 40, Left = 90 };
            yes.Click += delegate { Steps += "Yes"; Dismiss(); };
            no.Click += delegate { Steps += "No"; Dismiss(); };
            Controls.Add(yes);
            Controls.Add(no);
            AcceptButton = yes;
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            if (keys == Keys.Enter)
            {
                Steps += "Enter";
                if (AcceptButton == null) return true; // Stay open until Escape.
            }
            if (keys != Keys.Escape) return base.ProcessCmdKey(ref msg, keys);
            Steps += "Esc";
            Dismiss();
            return true;
        }

        private void Dismiss()
        {
            Form owner = Owner;
            Close();
            owner.Activate();
        }
    }

    private static async Task ExpectSkipped(Task operation, string reason)
    {
        try { await operation; }
        catch (Exception e)
        {
            Require(e.GetType().Name == "SkipVoucherException", reason + ": " + e);
            return;
        }
        throw new Exception("Expected a skipped voucher: " + reason);
    }

    private static async Task CheckDepartmentBatch(MainScreen main)
    {
        var settings = new MacroSettings {
            MainTitle = "Synthetic FPT", ScreenTitle = "Xuất dược nội bộ",
            ProcessName = Process.GetCurrentProcess().ProcessName, Lookup = new MacroPoint { Captured = true },
            VoucherField = new MacroPoint { Captured = true, X = 22, Y = 22,
                Width = main.ClientSize.Width, Height = main.ClientSize.Height },
            FilterByDepartment = false, ExportRpt = false, RequireSaveNotice = false
        };
        var driver = new WindowsMacroDriver(settings, Console.WriteLine);
        Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready, "Cannot bind batch test");
        using (var field = new TextBox { Location = new Point(15, 15), Width = 150 })
        using (var lookup = new Form { Text = "List of Values", Width = 430, Height = 230 })
        using (var grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false })
        {
            main.Controls.Add(field);
            lookup.Controls.Add(grid);
            grid.Columns.Add("number", "Số chứng từ");
            grid.Columns.Add("department", "Nơi lĩnh");
            var saved = new List<string>();
            int commands = 0, searches = 0, opens = 0;
            bool race = false, repeatFirst = false;
            field.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (e.KeyData != (Keys.Control | Keys.S)) return;
                saved.Add(field.Text);
                e.SuppressKeyPress = true;
            };
            grid.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (e.KeyCode == Keys.F5)
                {
                    // Simulate FPT retaining a selection in the wrong department.
                    grid.CurrentCell = grid.Rows[searches++ == 1 || repeatFirst ? 0 : grid.Rows.Count - 1].Cells[0];
                    e.SuppressKeyPress = true;
                }
                if (e.KeyCode != Keys.Enter) return;
                opens++;
                field.Text = race ? "OTHER-99" : (string)grid.CurrentRow.Cells[0].Value;
                e.SuppressKeyPress = true;
                lookup.Hide();
                main.Activate();
                field.Focus();
            };

            // F5 initially highlights B. Then B sorts first while A still has a pending voucher.
            // Keep the sent rows visible to verify switching after A is exhausted.
            string[] expected = { "A-01", "A-02", "B-01" };
            for (int i = 0; i <= expected.Length; i++)
            {
                race = i == expected.Length;
                field.Clear();
                field.Focus();
                await Task.Run(() => driver.NewVoucher(None));
                grid.Rows.Clear();
                grid.Columns[1].HeaderText = i == 0 ? "Nơi lĩnh" : "Tên khoa";
                if (i != 0) { grid.Rows.Add("B-01", "Khoa B"); grid.Rows.Add("B-02", "Khoa B"); }
                grid.Rows.Add("A-01", "Khoa A");
                grid.Rows.Add("A-02", "Khoa A");
                if (i == 0) grid.Rows.Add("B-01", "Khoa B");
                lookup.Show(main);
                lookup.Activate();
                grid.Focus();
                Field("dialog").SetValue(driver, lookup.Handle);
                if (race)
                {
                    try { await Task.Run(() => driver.TryChooseVoucher(None)); throw new Exception("Opened wrong voucher"); }
                    catch (Exception e) { Require(e.GetType().Name == "SkipVoucherException", e.ToString()); }
                    Require(field.Text == "OTHER-99" && String.IsNullOrEmpty((string)Field("selectedValue").GetValue(driver)) &&
                        saved.Count == i && commands == i, "Changed selection was saved or reused");
                    break;
                }
                Require(await Task.Run(() => driver.TryChooseVoucher(None)) && field.Text == expected[i],
                    "Expected " + expected[i] + " after F5, got " + field.Text);
                await Task.Run(() => driver.SaveOnce(None, () => commands++));
                Require(commands == i + 1 && saved.Count == commands && saved[i] == expected[i], "Wrong Ctrl+S sequence");
            }
            Require(searches == 4 && opens == 4, "Expected one F5 and one Enter per lookup");
            Console.WriteLine("PASS unfiltered department batches, changed F5 focus and mismatched voucher.");

            // Keep the same session. A fallback save must not replace Khoa B or forget earlier codes.
            Func<string, string, Task> showRow = async (code, department) => {
                field.Clear();
                field.Focus();
                await Task.Run(() => driver.NewVoucher(None));
                grid.Rows.Clear();
                grid.Rows.Add(code, department);
                lookup.Show(main);
                lookup.Activate();
                grid.Focus();
                Field("dialog").SetValue(driver, lookup.Handle);
            };
            race = false;
            await showRow("C-01", "");
            Require(await Task.Run(() => driver.TryChooseVoucher(None)) && field.Text == "C-01",
                "A blank department blocked a readable code");
            await Task.Run(() => driver.SaveOnce(None, () => commands++));
            Require(saved.Count == 4 && saved[3] == "C-01" && commands == 4, "Blank department save failed");

            // The remaining number column still identifies the expected voucher before Enter.
            grid.Columns[1].HeaderText = "Unknown department";
            race = true;
            await showRow("C-02", "Khoa C");
            await ExpectSkipped(Task.Run(() => driver.TryChooseVoucher(None)), "code changed on open without department header");
            Require(field.Text == "OTHER-99" && String.IsNullOrEmpty((string)Field("selectedValue").GetValue(driver)),
                "A missing department header bypassed the code comparison or prevented Enter");

            // Neither header is recognizable. Only the opened voucher can supply the code.
            grid.Columns[0].HeaderText = "Unknown number";
            race = false;
            await showRow("D-01", "Khoa D");
            Require(await Task.Run(() => driver.TryChooseVoucher(None)) && field.Text == "D-01",
                "A grid without recognized headers blocked a readable opened voucher");
            await Task.Run(() => driver.SaveOnce(None, () => commands++));
            Require(saved.Count == 5 && saved[4] == "D-01" && commands == 5, "Opened voucher was not saved once");

            await showRow("D-02", "Khoa D");
            Require(await Task.Run(() => driver.TryChooseVoucher(None)) && field.Text == "D-02", "Failed to open D-02");
            field.Text = "D-03";
            await ExpectSkipped(Task.Run(() => driver.SaveOnce(None, () => commands++)), "code changed before Ctrl+S");
            await showRow("D-…", "Khoa D");
            await ExpectSkipped(Task.Run(() => driver.TryChooseVoucher(None)), "truncated code on the opened voucher");
            await showRow("a-01", "Khoa A");
            await ExpectSkipped(Task.Run(() => driver.TryChooseVoucher(None)), "already sent code on the opened voucher");
            Require(searches == 10 && opens == 10, "Expected a single F5 and Enter for each fallback");
            var history = (HashSet<string>)Field("sentVouchers").GetValue(driver);
            Require(saved.Count == 5 && commands == 5 && history.SetEquals(new[] { "A-01", "A-02", "B-01", "C-01", "D-01" }),
                "An invalid or duplicate fallback code was saved or reserved");
            Require((string)Field("activeDepartment").GetValue(driver) == "Khoa B", "Fallback changed the active department");
            // F5 keeps highlighting the duplicate. Restart at Home, then
            // advance on the next cycle when the first row also proves to be sent.
            repeatFirst = true;
            await showRow("a-01", "Khoa A");
            grid.Rows.Add("D-04", "Khoa D");
            await ExpectSkipped(Task.Run(() => driver.TryChooseVoucher(None)), "first row already sent");
            await showRow("a-01", "Khoa A");
            grid.Rows.Add("D-04", "Khoa D");
            Require(await Task.Run(() => driver.TryChooseVoucher(None)) && field.Text == "D-04",
                "Unrecognized headers caused a loop on the same duplicate");
            await Task.Run(() => driver.SaveOnce(None, () => commands++));
            Require(saved.Count == 6 && commands == 6 && saved[5] == "D-04" && history.Count == 6,
                "The first new code after the duplicate did not save exactly once");
            // F5 can also retain the final row. Down alone would keep reopening D-04.
            repeatFirst = false;
            await showRow("D-05", "Khoa D");
            grid.Rows.Add("D-04", "Khoa D");
            await ExpectSkipped(Task.Run(() => driver.TryChooseVoucher(None)), "last row already sent");
            await showRow("D-05", "Khoa D");
            grid.Rows.Add("D-04", "Khoa D");
            Require(await Task.Run(() => driver.TryChooseVoucher(None)) && field.Text == "D-05",
                "Last row duplicate blocked an earlier unsent code");
            await Task.Run(() => driver.SaveOnce(None, () => commands++));
            Require(saved.Count == 7 && commands == 7 && saved[6] == "D-05" && history.Count == 7 &&
                searches == 14 && opens == 14, "Incorrect repeated-duplicate recovery");
            Console.WriteLine("PASS missing department, unavailable headers, fallback code checks and retained session history.");
        }
    }

    private static async Task Exercise(MainScreen main)
    {
        await CheckDepartmentBatch(main);
        var settings = new MacroSettings { MainTitle = "Synthetic FPT", ScreenTitle = "Xuất dược nội bộ",
            ProcessName = Process.GetCurrentProcess().ProcessName, Lookup = new MacroPoint { Captured = true } };
        var driver = new WindowsMacroDriver(settings, Console.WriteLine);
        Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready, "Cannot bind synthetic main");
        await Task.Run(() => CheckBlockedReader(false));
        await Task.Run(() => CheckBlockedReader(true));
        Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready,
            "A timed-out or canceled voucher reader blocked the next cycle");
        using (var notice = new CustomNotice(false))
        {
            notice.Show(main);
            notice.Activate();
            Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready &&
                notice.Steps == "EnterEsc" && main.Escapes == 0 && GetForegroundWindow() == main.Handle,
                "A persistent FPT notice should receive Enter followed by Escape exactly once: " + notice.Steps);
        }
        using (var prompt = new CustomNotice(true))
        {
            prompt.Show(main);
            prompt.Activate();
            Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready &&
                prompt.Steps == "EnterYes" && main.Escapes == 1 && GetForegroundWindow() == main.Handle,
                "Enter should select the default Yes, then Escape should reach the main screen: " +
                prompt.Steps + ", main Escapes=" + main.Escapes);
        }
        var field = new TextBox { Text = "TEST-01", Location = new Point(15, 15), Width = 150 };
        main.Controls.Add(field);
        field.Focus();
        Field("selectedValue").SetValue(driver, field.Text);
        int keys = 0, commands = 0;
        main.KeyPreview = true;
        main.KeyDown += delegate(object sender, KeyEventArgs e) {
            if (e.Control && e.KeyCode == Keys.S) { keys++; field.Text = "NEW-DRAFT"; e.SuppressKeyPress = true; }
            if (e.Control && e.KeyCode == Keys.M) throw new Exception("Unexpected report shortcut");
        };
        Environment.SetEnvironmentVariable("PHARMADESK_RPT_FOLDER", "missing-relative-test-folder");
        // A resize made the selected code unreadable just before dispatch.
        Field("valuePoint").SetValue(driver, new MacroPoint { X = 22, Y = 22,
            Width = main.ClientSize.Width + 1, Height = main.ClientSize.Height, Captured = true });
        try { await Task.Run(() => driver.SaveOnce(None, () => commands++)); throw new Exception("Unreadable voucher saved"); }
        catch (Exception e)
        {
            Require(e.GetType().Name == "BeforeSaveException" || e.GetType().Name == "SkipVoucherException", e.ToString());
        }
        Require(keys == 0 && commands == 0 && String.IsNullOrEmpty((string)Field("selectedValue").GetValue(driver)) &&
            ((HashSet<string>)Field("sentVouchers").GetValue(driver)).Count == 0,
            "An unreadable code was saved, reserved or reused");

        // A later readable selection must still save. The field changes only after the real Ctrl+S input.
        Field("selectedValue").SetValue(driver, field.Text);
        Field("valuePoint").SetValue(driver, new MacroPoint { X = 22, Y = 22,
            Width = main.ClientSize.Width, Height = main.ClientSize.Height, Captured = true });
        try { await Task.Run(() => driver.SaveOnce(None, () => commands++)); throw new Exception("Expected changed voucher"); }
        catch (WorkflowException e) { Require(e.Message.Contains("đổi sau Ctrl+S"), e.Message); }
        Require(commands == 1 && keys == 1, "Save must be dispatched exactly once");

        using (var other = Popup(null, "Lỗi hệ thống.", f => { throw new Exception("Clicked unrelated window"); }))
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait, "Unowned popup accepted");
        using (var unknown = Popup(main, "Mất kết nối. Xóa phiếu?", f => { throw new Exception("Clicked unknown OK"); }))
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait, "Unknown dialog accepted");
        int clicks = 0;
        using (var network = Popup(main, "Lỗi kết nối.", f => { clicks++; f.Close(); main.Activate(); }))
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.SkipVoucher && clicks == 1,
                "Network popup did not close or old Save was resumed");
        Require(!(bool)Field("saveConfirmed").GetValue(driver), "Network recovery confirmed a Save");

        field.Text = "TEST-01";
        field.Focus();
        try { await Task.Run(() => driver.SaveOnce(None, () => commands++)); throw new Exception("Duplicate Save accepted"); }
        catch (Exception e) { Require(e.Message.Contains("TEST-01"), e.Message); }
        Require(commands == 1 && keys == 1, "Repeated Ctrl+S");

        // Force the duplicate-head path on a real two-row grid with the code column second.
        using (var lookup = new Form { Text = "List of Values", Width = 400, Height = 220 })
        using (var grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false })
        {
            grid.Columns.Add("department", "Nơi lĩnh");
            grid.Columns.Add("number", "Số chứng từ");
            grid.Rows.Add("TEST A", "TEST-01");
            grid.Rows.Add("TEST B", "TEST-02");
            lookup.Controls.Add(grid);
            lookup.Show(main);
            lookup.Activate();
            grid.Focus();
            grid.CurrentCell = grid.Rows[0].Cells[0];
            grid.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (e.KeyCode != Keys.Enter) return;
                field.Text = (string)grid.CurrentRow.Cells[1].Value;
                e.SuppressKeyPress = true;
                lookup.Hide();
                main.Activate();
            };
            Field("dialog").SetValue(driver, lookup.Handle);
            Require(await Task.Run(() => driver.TryChooseVoucher(None)) && field.Text == "TEST-02", "Duplicate head did not advance");
        }
        using (var oldPreview = new Form { Text = "Show Report - [BCDP_021 - ReportCommon]" })
        {
            oldPreview.Show(main);
            oldPreview.Hide();
            main.Activate();
            field.Focus();
            try { await Task.Run(() => driver.SaveOnce(None, () => commands++)); throw new Exception("Expected changed voucher"); }
            catch (WorkflowException e) { Require(e.Message.Contains("đổi sau Ctrl+S"), e.Message); }
            Require(commands == 2 && keys == 2, "Second distinct voucher was not saved exactly once");
            oldPreview.Show();
            oldPreview.Activate();
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait && oldPreview.Visible,
                "Recovery closed an old preview");
        }
        // RequireSaveNotice is off. Only a recognized popup that actually closes can confirm.
        using (var sticky = Popup(main, "Đã lưu thành công.", f => { clicks++; }))
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait &&
                !(bool)Field("saveConfirmed").GetValue(driver), "Stuck popup confirmed a Save");
        using (var success = Popup(main, "Đã lưu thành công.", f => { clicks++; f.Close(); main.Activate(); }))
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.SkipVoucher &&
                (bool)Field("saveConfirmed").GetValue(driver), "Closed success popup was not recognized");

        field.Text = "TEST-03";
        main.Activate();
        field.Focus();
        Field("selectedValue").SetValue(driver, field.Text);
        try { await Task.Run(() => driver.SaveOnce(None, () => commands++)); throw new Exception("Expected changed voucher"); }
        catch (WorkflowException e) { Require(e.Message.Contains("đổi sau Ctrl+S"), e.Message); }
        settings.RequireSaveNotice = true;
        using (var fresh = new Form { Text = "Show Report - [BCDP_021 - ReportCommon]" })
        {
            fresh.FormClosed += delegate { main.Activate(); };
            fresh.Show(main);
            fresh.Activate();
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.SkipVoucher &&
                !fresh.Visible && !(bool)Field("saveConfirmed").GetValue(driver), "Current preview was not closed safely");
        }
        Require(commands == 3 && keys == 3, "Recovery repeated a save command");

        using (var replacement = new Form { Text = "Wrong screen" })
        {
            main.Close();
            replacement.Show();
            replacement.Activate();
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait, "Wrong replacement accepted");
            replacement.Text = MainTitle;
            settings.ExportRpt = true;
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait, "RPT rebound to a new window");
            settings.ExportRpt = false;
        }

        using (var launcher = new Form { Text = "Synthetic test launcher" })
        {
            launcher.Show();
            launcher.Activate();
            await CheckReplacement(driver);
        }
    }

    private static async Task CheckReplacement(WindowsMacroDriver driver)
    {
        var start = new ProcessStartInfo(Application.ExecutablePath, "--replacement")
            { UseShellExecute = false, CreateNoWindow = true };
        using (var child = Process.Start(start))
        {
            try
            {
                IntPtr window = IntPtr.Zero;
                uint visiblePid = 0;
                for (int i = 0; i < 100; i++)
                {
                    window = FindWindow(null, MainTitle);
                    if (window != IntPtr.Zero && GetWindowThreadProcessId(window, out visiblePid) != 0 &&
                        visiblePid == child.Id)
                    {
                        if (GetForegroundWindow() == window) break;
                        SetForegroundWindow(window);
                    }
                    await Task.Delay(50);
                }
                Require(window != IntPtr.Zero && visiblePid == child.Id && GetForegroundWindow() == window,
                    "Synthetic replacement form did not reach foreground");
                Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.SkipVoucher &&
                    (uint)Field("pid").GetValue(driver) == child.Id, "No-RPT did not bind the replacement process");
                var history = (HashSet<string>)Field("sentVouchers").GetValue(driver);
                Require(history.SetEquals(new[] { "TEST-01", "TEST-02", "TEST-03" }), "Reconnect lost voucher history");
            }
            finally
            {
                child.CloseMainWindow();
                if (!child.WaitForExit(3000)) child.Kill();
            }
        }
    }

    [STAThread]
    public static int Main(string[] args)
    {
        if (args.Length == 1 && args[0] == "--stuck-read")
        {
            Thread.Sleep(12000);
            return 0;
        }
        int result = 1;
        Application.EnableVisualStyles();
        if (args.Length == 1 && args[0] == "--replacement")
        {
            using (var replacement = new Form { Text = MainTitle })
            {
                replacement.Shown += delegate { replacement.Activate(); };
                Application.Run(replacement);
            }
            return 0;
        }
        using (var context = new ApplicationContext())
        using (var main = new MainScreen { Text = MainTitle })
        using (var guard = new System.Windows.Forms.Timer { Interval = 60000 })
        {
            guard.Tick += delegate { Console.Error.WriteLine("Synthetic FPT window test timed out"); context.ExitThread(); };
            main.Shown += async delegate {
                try { main.Activate(); await Exercise(main); result = 0; Console.WriteLine("PASS Windows no-RPT recovery on synthetic forms."); }
                catch (Exception e) { Console.Error.WriteLine(e); }
                finally { context.ExitThread(); }
            };
            guard.Start();
            main.Show();
            Application.Run(context);
        }
        return result;
    }
}
