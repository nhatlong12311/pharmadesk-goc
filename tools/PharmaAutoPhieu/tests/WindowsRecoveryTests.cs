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

// Use only synthetic forms in this test process and its child test process.
internal static class WindowsRecoveryTests
{
    private const string MainTitle = "Bàn làm việc thử nghiệm";
    private const string ChildTitle = "PharmaAutoPhieu synthetic child window";
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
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

    private static async Task FocusForm(Form form)
    {
        form.Activate();
        for (int i = 0; i < 20 && GetForegroundWindow() != form.Handle; i++)
        {
            SetForegroundWindow(form.Handle);
            await Task.Delay(50);
        }
        Require(GetForegroundWindow() == form.Handle, "Could not focus test window " + form.Text);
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

    private static Form Popup(Form owner, string message, Action<Form> onClick, bool acceptOnEnter = false)
    {
        var popup = new Form { Text = "Synthetic FPT notice", ClientSize = new Size(280, 100) };
        popup.Controls.Add(new Label { Text = message, AutoSize = true });
        var button = new Button { Text = "OK", Top = 40 };
        button.Click += delegate { onClick(popup); };
        popup.Controls.Add(button);
        if (acceptOnEnter) popup.AcceptButton = button;
        popup.Show(owner);
        popup.Activate();
        return popup;
    }

    private sealed class MainScreen : Form
    {
        internal int Escapes, KeyCount;

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            KeyCount++;
            if (keys != Keys.Escape) return base.ProcessCmdKey(ref msg, keys);
            Escapes++;
            return true;
        }
    }

    private sealed class UnexpectedWindow : Form
    {
        internal string Steps = "";
        internal int CloseAfter;
        internal Action Dismiss;
        private int enters;
        private readonly Stopwatch interval = new Stopwatch();

        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            if (keys != Keys.Enter)
            {
                Steps += keys == Keys.Escape ? "Esc" : "[" + keys + "]";
                return true;
            }
            // Measure delivery in the receiving process, independently of the probe cadence.
            long gap = interval.ElapsedMilliseconds;
            if (interval.IsRunning && gap < 500) Steps += "[only " + gap + " ms]";
            interval.Restart();
            Steps += "Enter";
            if (++enters == CloseAfter)
            {
                enters = 0;
                interval.Reset();
                if (Dismiss != null) Dismiss();
                else Close();
            }
            return true;
        }
    }

    private static async Task CheckInterruption(MainScreen main, WindowsMacroDriver driver, IntPtr window,
        RecoveryPhase phase = RecoveryPhase.BeforeSave)
    {
        int before = main.KeyCount;
        var timeout = Stopwatch.StartNew();
        RecoveryOutcome outcome = RecoveryOutcome.Wait;
        Require(IsWindowVisible(window), "Expected an open interruption");
        while (IsWindowVisible(window))
        {
            Require(timeout.ElapsedMilliseconds < 6000, "Enter retries did not dismiss the interruption");
            Require(GetForegroundWindow() == window, "Synthetic interruption lost focus");
            outcome = await Probe(driver, phase);
            Require((IntPtr)Field("main").GetValue(driver) == main.Handle, "Recovery replaced the live target");
            if (!IsWindowVisible(window)) break;
            Require(outcome == RecoveryOutcome.Wait, "Resumed while the interruption was open");
            await Task.Delay(MacroEngine.RetryDelayMilliseconds);
        }
        await FocusForm(main);
        // Keep pumping messages past the retry interval to catch a late key on the main form.
        await Task.Delay(550);
        if (outcome == RecoveryOutcome.Wait) outcome = await Probe(driver, phase);
        Require(outcome == (phase == RecoveryPhase.SavePending ? RecoveryOutcome.SkipVoucher : RecoveryOutcome.Ready),
            "Did not resume after the interruption: " + outcome);
        Require(main.KeyCount == before && GetForegroundWindow() == main.Handle &&
            (IntPtr)Field("main").GetValue(driver) == main.Handle, "Unexpected key or target change after dismissal");
    }

    private static async Task CheckRepeatedWindow(MainScreen main, WindowsMacroDriver driver)
    {
        using (var popup = new UnexpectedWindow { CloseAfter = 2 })
        {
            // Hide and reopen the same untitled form, including the same HWND.
            popup.Dismiss = delegate { popup.Hide(); main.Activate(); };
            IntPtr window = IntPtr.Zero;
            for (int i = 0; i < 2; i++)
            {
                popup.Steps = "";
                popup.Show();
                await FocusForm(popup);
                if (i == 0) window = popup.Handle;
                Require(popup.Handle == window, "Test must reuse the same window handle");
                await CheckInterruption(main, driver, window);
                Require(popup.Steps == "EnterEnter", "Expected two spaced Enter keys, got " + popup.Steps);
            }
        }
    }

    private static async Task CheckNestedAndMinimized(MainScreen main, WindowsMacroDriver driver)
    {
        using (var owner = new UnexpectedWindow { Text = "Cửa sổ trung gian" })
        using (var nested = new UnexpectedWindow { CloseAfter = 3 })
        {
            nested.Dismiss = delegate { nested.Close(); owner.Close(); main.Activate(); };
            owner.Show(main);
            nested.Show(owner);
            await FocusForm(nested);
            await CheckInterruption(main, driver, nested.Handle);
            Require(nested.Steps == "EnterEnterEnter" && owner.Steps == "",
                "Expected three Enter keys on the nested window only, got " + nested.Steps + " / " + owner.Steps);
        }

        using (var other = new UnexpectedWindow { Text = "Ứng dụng khác", CloseAfter = 2 })
        {
            bool stayedMinimized = false;
            other.Dismiss = delegate {
                stayedMinimized = main.WindowState == FormWindowState.Minimized;
                other.Close();
                main.WindowState = FormWindowState.Normal;
                main.Activate();
            };
            main.WindowState = FormWindowState.Minimized;
            other.Show();
            await FocusForm(other);
            Require(main.WindowState == FormWindowState.Minimized, "Test target did not minimize");
            await CheckInterruption(main, driver, other.Handle);
            Require(other.Steps == "EnterEnter" && stayedMinimized,
                "Expected two Enter keys while the target stayed minimized, got " + other.Steps);
        }
    }

    private static int RunChildChain()
    {
        var targets = new[] { 1, 2, 3, 1 };
        var inputs = new List<string>();
        using (var context = new ApplicationContext())
        using (var timeout = new System.Windows.Forms.Timer { Interval = 20000 })
        {
            Action showNext = null;
            showNext = delegate {
                var popup = new UnexpectedWindow { Text = ChildTitle, CloseAfter = targets[inputs.Count] };
                popup.Dismiss = delegate {
                    IntPtr handle = popup.Handle;
                    popup.Close();
                    if (IsWindowVisible(handle)) { context.ExitThread(); return; }
                    inputs.Add(popup.Steps);
                    // The next form does not exist until the preceding form has closed.
                    if (inputs.Count == targets.Length) context.ExitThread();
                    else showNext();
                };
                popup.Show();
                popup.Activate();
            };
            timeout.Tick += delegate { context.ExitThread(); };
            timeout.Start();
            showNext();
            Application.Run(context);
        }
        Console.WriteLine(String.Join("|", inputs));
        return inputs.Count == targets.Length ? 0 : 1;
    }

    private static async Task CheckChildChain(MainScreen main)
    {
        // Keep this pending save and its voucher history separate from the other recovery cases.
        var settings = new MacroSettings { Lookup = new MacroPoint { Captured = true }, ExportRpt = false };
        var driver = new WindowsMacroDriver(settings, Console.WriteLine);
        Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready &&
            (IntPtr)Field("main").GetValue(driver) == main.Handle, "Cannot bind main for the window chain");
        using (var field = new TextBox { Text = "CHAIN-01", Location = new Point(15, 15), Width = 150 })
        {
            int saves = 0, commands = 0;
            main.Controls.Add(field);
            field.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (e.KeyData != (Keys.Control | Keys.S)) return;
                saves++;
                field.Text = "NEW-DRAFT";
                e.SuppressKeyPress = true;
            };
            field.Focus();
            Field("selectedValue").SetValue(driver, field.Text);
            Field("valuePoint").SetValue(driver, new MacroPoint { X = 22, Y = 22, Captured = true,
                Width = main.ClientSize.Width, Height = main.ClientSize.Height });
            try { await Task.Run(() => driver.SaveOnce(None, () => commands++)); throw new Exception("Expected changed voucher"); }
            catch (WorkflowException e) { Require(e.Message.Contains("đổi sau Ctrl+S"), e.Message); }
            Require(saves == 1 && commands == 1, "Missing initial Ctrl+S for CHAIN-01");

            int before = main.KeyCount;
            var start = new ProcessStartInfo(Application.ExecutablePath, "--window-chain")
                { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true };
            using (var child = Process.Start(start))
            {
                try
                {
                    await ChildForeground(child);
                    var elapsed = Stopwatch.StartNew();
                    RecoveryOutcome outcome = RecoveryOutcome.Wait;
                    while (!child.HasExited && outcome == RecoveryOutcome.Wait)
                    {
                        Require(elapsed.ElapsedMilliseconds < 12000, "Timed out during the window chain");
                        IntPtr active = GetForegroundWindow();
                        uint activePid;
                        Require(active == main.Handle || (GetWindowThreadProcessId(active, out activePid) != 0 &&
                            activePid == child.Id), "Window chain lost foreground to an unrelated process");
                        outcome = await Probe(driver, RecoveryPhase.SavePending);
                        Require((IntPtr)Field("main").GetValue(driver) == main.Handle, "Window chain replaced the target");
                        if (outcome == RecoveryOutcome.Wait) await Task.Delay(MacroEngine.RetryDelayMilliseconds);
                    }
                    Require(await Task.Run(() => child.WaitForExit(3000)), "Recovery resumed before the chain closed");
                    string input = child.StandardOutput.ReadToEnd().Trim();
                    Require(child.ExitCode == 0 && input == "Enter|EnterEnter|EnterEnterEnter|Enter",
                        "Unexpected child window sequence: " + input);
                    var counts = new List<int>();
                    foreach (string steps in input.Split('|')) counts.Add(steps.Length / "Enter".Length);

                    await FocusForm(main);
                    if (outcome == RecoveryOutcome.Wait) outcome = await Probe(driver, RecoveryPhase.SavePending);
                    Require(outcome == RecoveryOutcome.SkipVoucher && !(bool)Field("saveConfirmed").GetValue(driver),
                        "Window chain confirmed or restarted the pending save");
                    await Task.Delay(550);
                    Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready &&
                        (IntPtr)Field("main").GetValue(driver) == main.Handle && GetForegroundWindow() == main.Handle,
                        "Did not resume on the original target after the final window");
                    Require(main.KeyCount == before && saves == 1 && commands == 1, "Stray key or repeated Ctrl+S on main");
                    Console.WriteLine("PASS external window chain, Enter counts [{0}], main extra keys={1}, Ctrl+S={2}, resumed on main.",
                        String.Join(", ", counts), main.KeyCount - before, saves);
                }
                finally
                {
                    if (!child.HasExited) child.Kill();
                }
            }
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
            ProcessName = "LegacyTarget", Lookup = new MacroPoint { Captured = true },
            VoucherField = new MacroPoint { Captured = true, X = 22, Y = 22,
                Width = main.ClientSize.Width, Height = main.ClientSize.Height },
            FilterByDepartment = false, ExportRpt = false, RequireSaveNotice = false
        };
        var driver = new WindowsMacroDriver(settings, Console.WriteLine);
        Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready &&
            (IntPtr)Field("main").GetValue(driver) == main.Handle, "Cannot bind batch test");
        using (var field = new TextBox { Location = new Point(15, 15), Width = 150 })
        using (var lookup = new Form { Text = "Danh sách chứng từ", Width = 430, Height = 230 })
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
            ProcessName = "LegacyTarget", Lookup = new MacroPoint { Captured = true } };
        var driver = new WindowsMacroDriver(settings, Console.WriteLine);
        Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready &&
            (IntPtr)Field("main").GetValue(driver) == main.Handle, "Legacy name or title blocked initial binding");
        main.Text = "Tiêu đề thay đổi trong phiên";
        await CheckRepeatedWindow(main, driver);
        await CheckNestedAndMinimized(main, driver);
        await CheckChildChain(main);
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
        using (var stubborn = new UnexpectedWindow { Text = "Thông báo", CloseAfter = 3 })
        {
            stubborn.Dismiss = delegate { stubborn.Close(); main.Activate(); };
            stubborn.Show(main);
            await FocusForm(stubborn);
            await CheckInterruption(main, driver, stubborn.Handle);
            Require(stubborn.Steps == "EnterEscEnterEnter",
                "Expected Enter and Esc once, then Enter until dismissed, got " + stubborn.Steps);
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

        int deletions = 0;
        using (var unknown = Popup(main, "Mất kết nối. Xóa phiếu?", f => { deletions++; }, acceptOnEnter: true))
        {
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait, "Unknown dialog accepted");
            await Task.Delay(550);
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait && deletions == 0,
                "A retry accepted a destructive prompt");
        }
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

        // Let the external window close itself on Enter #3 during a separate pending save.
        settings.RequireSaveNotice = false;
        field.Text = "TEST-04";
        await FocusForm(main);
        field.Focus();
        Field("selectedValue").SetValue(driver, field.Text);
        try { await Task.Run(() => driver.SaveOnce(None, () => commands++)); throw new Exception("Expected changed voucher"); }
        catch (WorkflowException e) { Require(e.Message.Contains("đổi sau Ctrl+S"), e.Message); }
        Require(commands == 4 && keys == 4, "The fourth save was not dispatched exactly once");
        await CheckChildWindow(driver, main);
        Require(commands == 4 && keys == 4 && !(bool)Field("saveConfirmed").GetValue(driver),
            "External Enter retried or confirmed a save");

        using (var replacement = new UnexpectedWindow { Text = "Another target" })
        {
            IntPtr original = main.Handle;
            main.Close();
            replacement.Show();
            await FocusForm(replacement);
            settings.ExportRpt = true;
            Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.Wait, "RPT rebound to a new window");
            Require(await Probe(driver, RecoveryPhase.ExportPending) == RecoveryOutcome.Wait, "Export changed targets");
            Require((IntPtr)Field("main").GetValue(driver) == original && replacement.Steps == "",
                "Recovery redirected the pending export to a replacement");
            settings.ExportRpt = false;
            Require(await Probe(driver, RecoveryPhase.BeforeSave) == RecoveryOutcome.Ready &&
                (IntPtr)Field("main").GetValue(driver) == replacement.Handle,
                "A different title blocked replacement before saving");
        }

        using (var launcher = new Form { Text = "Synthetic test launcher" })
        {
            launcher.Show();
            launcher.Activate();
            await CheckChildWindow(driver, interrupted: null);
        }
    }

    private static async Task<IntPtr> ChildForeground(Process child)
    {
        for (int i = 0; i < 100 && !child.HasExited; i++)
        {
            IntPtr window = FindWindow(null, ChildTitle);
            uint visiblePid;
            if (window != IntPtr.Zero && GetWindowThreadProcessId(window, out visiblePid) != 0 &&
                visiblePid == child.Id)
            {
                if (GetForegroundWindow() == window) return window;
                SetForegroundWindow(window);
            }
            await Task.Delay(50);
        }
        throw new Exception("Synthetic child form did not reach foreground");
    }

    private static async Task CheckChildWindow(WindowsMacroDriver driver, MainScreen interrupted)
    {
        bool replacement = interrupted == null;
        var start = new ProcessStartInfo(Application.ExecutablePath, replacement ? "--test-window" : "--interruption")
            { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true };
        using (var child = Process.Start(start))
        {
            try
            {
                IntPtr window = await ChildForeground(child);
                if (replacement)
                {
                    Require(await Probe(driver, RecoveryPhase.SavePending) == RecoveryOutcome.SkipVoucher &&
                        (IntPtr)Field("main").GetValue(driver) == window &&
                        (uint)Field("pid").GetValue(driver) == child.Id, "No-RPT did not bind the replacement process");
                    var history = (HashSet<string>)Field("sentVouchers").GetValue(driver);
                    Require(history.SetEquals(new[] { "TEST-01", "TEST-02", "TEST-03", "TEST-04" }), "Reconnect lost voucher history");
                    Require(child.CloseMainWindow(), "Replacement window did not accept close");
                }
                else await CheckInterruption(interrupted, driver, window, RecoveryPhase.SavePending);

                // Let WinForms process activation messages as the foreground child closes.
                Require(await Task.Run(() => child.WaitForExit(3000)), "External test window did not close");
                string steps = child.StandardOutput.ReadToEnd().Trim();
                Require(child.ExitCode == 0 && steps == (replacement ? "" : "EnterEnterEnter"),
                    "Unexpected child input: " + steps + ", replacement=" + replacement);
            }
            finally
            {
                if (!child.HasExited) child.Kill();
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
        if (args.Length == 1 && args[0] == "--window-chain") return RunChildChain();
        if (args.Length == 1 && (args[0] == "--test-window" || args[0] == "--interruption"))
        {
            using (var other = new UnexpectedWindow { Text = ChildTitle, CloseAfter = args[0] == "--interruption" ? 3 : 0 })
            using (var timeout = new System.Windows.Forms.Timer { Interval = 15000 })
            {
                timeout.Tick += delegate { other.Close(); };
                timeout.Start();
                other.Shown += delegate { other.Activate(); };
                Application.Run(other);
                Console.WriteLine(other.Steps);
            }
            return 0;
        }
        using (var context = new ApplicationContext())
        using (var main = new MainScreen { Text = MainTitle })
        using (var guard = new System.Windows.Forms.Timer { Interval = 110000 })
        {
            guard.Tick += delegate { Console.Error.WriteLine("Synthetic window test timed out"); context.ExitThread(); };
            main.Shown += async delegate {
                try { await FocusForm(main); await Exercise(main); result = 0; Console.WriteLine("PASS Windows recovery on synthetic forms."); }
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
