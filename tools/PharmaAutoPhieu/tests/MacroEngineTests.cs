using System;
using System.Collections.Generic;
using System.Threading;
using PharmaAutoPhieu;

internal static class MacroEngineTests
{
    private const string Filtered = "EscCtrlWEnter,New,Open,Filter";
    private const string Cycle = Filtered + ",Sort,F5Enter";
    private const string RptCycle = Filtered + ",F5Enter";
    private static int passed;

    public static int Main()
    {
        try
        {
            Test("Preview uses the full sequence once and leaves the voucher unsaved", Preview);
            Test("Preview finishes once when the lookup stays open", PreviewNoSelection);
            Test("Continuous mode starts each cycle with Esc, Ctrl+W and Enter", Continuous);
            Test("Continuous mode has no 200-cycle cap", ContinuousBeyondOldCap);
            Test("A lookup that stays open goes to the next cycle without saving", RetryLookup);
            Test("Department filter runs before selection in each cycle", FilterByDepartment);
            Test("RPT uses the typed department and never sorts", ExportFiltered);
            Test("Failed sort sends neither F5 nor Ctrl+S", SortFailure);
            Test("Blank department is rejected before sending input", BlankDepartment);
            Test("Department filter failure prevents selecting or saving", DepartmentFailure);
            Test("Cancellation before the first cycle sends no input", CancelBeforeRun);
            Test("Cancellation during the opening sequence prevents Ctrl+N", CancelDuringStart);
            Test("Cancellation after selection prevents Ctrl+S", CancelAfterSelection);
            Test("An unexpected selection failure prevents saving or restarting", SelectionFailure);
            Test("An interrupted save leaves its result uncertain and is not retried", SaveFailure);
            Test("Status and log exceptions do not interrupt input", FailedCallbacks);
            Test("RPT export closes preview before the next voucher cycle", ExportRptEachCycle);
            Test("Preview-only still stops before save and RPT export", ExportRptPreviewOnly);
            Test("Failed RPT export stops without re-saving the voucher", ExportRptFailure);
            Test("Cancellation after saving skips RPT export", CancelBeforeExportRpt);
            Test("Ctrl+M waits through transient focus before the BCDP_021 viewer", WaitThroughReportTransition);
            Test("Preview detection rejects lookalike codes and unrelated windows", RejectUnexpectedReportWindow);
            Test("Ctrl+M waits at least 1500 ms after Ctrl+S", WaitAfterCtrlSMinimum);
            Test("An interrupted ready window restarts the stable interval", WaitAfterCtrlSStability);
            Test("Enter acknowledges the exact Crystal Reports completion prompt", AcknowledgeExportCompleted);
            Test("Enter skips the Save dialog and export errors", RejectUnrelatedExportPrompts);
            Test("The calibrated point is confined to the first Crystal toolbar button", ExportPointBounds);
            Test("A closed export cannot hand a queued Save to Crystal", ClosedExport);
            Console.WriteLine("PASS " + passed + " macro workflow tests.");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }

    private static void ClosedExport()
    {
        var attempt = new RptAttempt();
        attempt.Close();
        try { attempt.StartSave(() => { }); }
        catch (OperationCanceledException) { Equal(false, attempt.Submitted); return; }
        throw new Exception("Canceled export was submitted.");
    }

    private static void Preview()
    {
        FakeDriver driver = new FakeDriver();
        MacroResult result = new MacroEngine(driver, null).Run(new MacroOptions(), CancellationToken.None);
        Equal(Cycle, driver.Sequence);
        Equal(1, result.Prepared);
        Equal(0, result.SaveCommands);
    }

    private static void PreviewNoSelection()
    {
        FakeDriver driver = new FakeDriver();
        driver.Selected.Enqueue(false);
        MacroResult result = new MacroEngine(driver, null).Run(new MacroOptions(), CancellationToken.None);
        Equal(Cycle, driver.Sequence);
        Equal(0, result.Prepared);
        Equal(0, result.SaveCommands);
    }

    private static void Continuous()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            FakeDriver driver = new FakeDriver { CancelAt = "CtrlS", CancelOccurrence = 2, Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Cycle + ",CtrlS," + Cycle + ",CtrlS", driver.Sequence);
            Equal(2, error.SaveCommands);
            Equal(false, error.SaveUncertain);
            Equal(true, error.Canceled);
        }
    }

    private static void ContinuousBeyondOldCap()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            FakeDriver driver = new FakeDriver { CancelAt = "CtrlS", CancelOccurrence = 205, Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(205, error.SaveCommands);
            Equal(205 * 7, driver.Events.Count);
        }
    }

    private static void RetryLookup()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            FakeDriver driver = new FakeDriver { CancelAt = "CtrlS", Stop = stop };
            driver.Selected.Enqueue(false);
            driver.Selected.Enqueue(true);
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Cycle + "," + Cycle + ",CtrlS", driver.Sequence);
            Equal(1, error.Prepared);
            Equal(1, error.SaveCommands);
        }
    }

    private static void FilterByDepartment()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            FakeDriver driver = new FakeDriver { CancelAt = "CtrlS", CancelOccurrence = 2, Stop = stop };
            var options = new MacroOptions { PreviewOnly = false, DepartmentName = "  Khoa thử  " };
            MacroRunException error = RunUntilStop(driver, stop.Token, options);
            string cycle = Filtered + ",Department:Khoa thử,Sort,F5Enter";
            Equal(cycle + ",CtrlS," + cycle + ",CtrlS", driver.Sequence);
            Equal(2, error.SaveCommands);
        }
    }

    private static void ExportFiltered()
    {
        var driver = new FakeDriver();
        const string name = "Khoa mới (A+B) – 02";
        new MacroEngine(driver, null).Run(new MacroOptions { ExportRpt = true, DepartmentName = name }, CancellationToken.None);
        Equal(Filtered + ",Department:" + name + ",F5Enter", driver.Sequence);
    }

    private static void SortFailure()
    {
        var driver = new FakeDriver { FailAt = "Sort" };
        MacroRunException error = RunUntilStop(driver, CancellationToken.None);
        Equal(Filtered + ",Sort", driver.Sequence);
        Equal(0, error.SaveCommands);
    }

    private static void BlankDepartment()
    {
        FakeDriver driver = new FakeDriver();
        try { new MacroEngine(driver, null).Run(new MacroOptions { DepartmentName = " " }, CancellationToken.None); }
        catch (ArgumentException)
        {
            Equal(0, driver.Events.Count);
            return;
        }
        throw new Exception("Expected validation to reject a blank department.");
    }

    private static void DepartmentFailure()
    {
        FakeDriver driver = new FakeDriver { FailAt = "Department:Khoa thử" };
        var options = new MacroOptions { PreviewOnly = false, DepartmentName = "Khoa thử" };
        MacroRunException error = RunUntilStop(driver, CancellationToken.None, options);
        Equal(Filtered + ",Department:Khoa thử", driver.Sequence);
        Equal(0, error.SaveCommands);
    }

    private static void CancelBeforeRun()
    {
        FakeDriver driver = new FakeDriver();
        MacroRunException error = RunUntilStop(driver, new CancellationToken(true));
        Equal(0, driver.Events.Count);
        Equal(true, error.Canceled);
    }

    private static void CancelDuringStart()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            FakeDriver driver = new FakeDriver { CancelAt = "EscCtrlWEnter", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal("EscCtrlWEnter", driver.Sequence);
            Equal(0, error.Prepared);
        }
    }

    private static void CancelAfterSelection()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            FakeDriver driver = new FakeDriver { CancelAt = "F5Enter", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Cycle, driver.Sequence);
            Equal(1, error.Prepared);
            Equal(0, error.SaveCommands);
        }
    }

    private static void SelectionFailure()
    {
        FakeDriver driver = new FakeDriver { FailAt = "F5Enter" };
        MacroRunException error = RunUntilStop(driver, CancellationToken.None);
        Equal(Cycle, driver.Sequence);
        Equal(0, error.SaveCommands);
        Equal(false, error.Canceled);
        Equal(false, error.SaveUncertain);
    }

    private static void SaveFailure()
    {
        FakeDriver driver = new FakeDriver { FailAt = "CtrlS" };
        MacroRunException error = RunUntilStop(driver, CancellationToken.None);
        Equal(Cycle + ",CtrlS", driver.Sequence);
        Equal(1, error.Prepared);
        Equal(0, error.SaveCommands);
        Equal(true, error.SaveUncertain);
    }

    private static void FailedCallbacks()
    {
        FakeDriver driver = new FakeDriver();
        Action<string> fail = delegate { throw new InvalidOperationException(); };
        MacroResult result = new MacroEngine(driver, fail, fail).Run(new MacroOptions(), CancellationToken.None);
        Equal(Cycle, driver.Sequence);
        Equal(1, result.Prepared);
    }

    private static void ExportRptEachCycle()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { CancelAt = "CtrlM-ExportRpt-Enter-AltF4", CancelOccurrence = 2, Stop = stop };
            var options = new MacroOptions { PreviewOnly = false, ExportRpt = true };
            MacroRunException error = RunUntilStop(driver, stop.Token, options);
            string cycle = RptCycle + ",CtrlS,CtrlM-ExportRpt-Enter-AltF4";
            Equal(cycle + "," + cycle, driver.Sequence);
            Equal(2, error.SaveCommands);
            Equal(false, error.SaveUncertain);
        }
    }

    private static void ExportRptPreviewOnly()
    {
        var driver = new FakeDriver();
        MacroResult result = new MacroEngine(driver, null).Run(
            new MacroOptions { ExportRpt = true }, CancellationToken.None);
        Equal(RptCycle, driver.Sequence);
        Equal(0, result.SaveCommands);
        Equal(0, result.RptExports);
    }

    private static void ExportRptFailure()
    {
        var driver = new FakeDriver { FailAt = "CtrlM-ExportRpt-Enter-AltF4" };
        MacroRunException error = RunUntilStop(driver, CancellationToken.None,
            new MacroOptions { PreviewOnly = false, ExportRpt = true });
        Equal(RptCycle + ",CtrlS,CtrlM-ExportRpt-Enter-AltF4", driver.Sequence);
        Equal(1, error.SaveCommands);
        Equal(false, error.SaveUncertain);
        Equal(false, error.Canceled);
    }

    private static void CancelBeforeExportRpt()
    {
        using (CancellationTokenSource stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { CancelAt = "CtrlS", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token,
                new MacroOptions { PreviewOnly = false, ExportRpt = true });
            Equal(RptCycle + ",CtrlS", driver.Sequence);
            Equal(1, error.SaveCommands);
            Equal(true, error.Canceled);
        }
    }

    private static void WaitThroughReportTransition()
    {
        IntPtr main = new IntPtr(1), loading = new IntPtr(2), report = new IntPtr(3);
        var frames = new Queue<IntPtr>(new[] { main, IntPtr.Zero, loading, report });
        IntPtr actual = ReportPreviewWait.ForForeground(() => frames.Dequeue(),
            h => h == report && ReportPreviewWait.MatchesTitle("Show Report - [BCDP_021 - ReportCommon]"),
            () => { }, 1000, h => h.ToString());
        Equal(report, actual);
        Equal(0, frames.Count);
    }

    private static void RejectUnexpectedReportWindow()
    {
        Equal(false, ReportPreviewWait.MatchesTitle("Show Report - [BCDP_0210 - ReportCommon]"));
        Equal(false, ReportPreviewWait.MatchesTitle("Show Report - [BCDP_022 - ReportCommon]"));
        Equal(false, ReportPreviewWait.MatchesTitle("Choose Printer"));
        Equal(true, ReportPreviewWait.MatchesTitle("Show Report - [BCDP_021]"));
        IntPtr unrelated = new IntPtr(42);
        try
        {
            ReportPreviewWait.ForForeground(() => unrelated, h => false, () => { }, 30,
                h => h == unrelated ? "Choose Printer" : "");
        }
        catch (TimeoutException error)
        {
            Equal(true, error.Message.Contains("Choose Printer"));
            return;
        }
        throw new Exception("Unexpected window must not be accepted.");
    }

    private static void WaitAfterCtrlSMinimum()
    {
        var normal = new PostSaveReadiness(100);
        Equal(false, normal.Observe(100, true));
        Equal(false, normal.Observe(1499, true));
        Equal(true, normal.Observe(1500, true));

        var slower = new PostSaveReadiness(500);
        Equal(false, slower.Observe(1000, true));
        Equal(false, slower.Observe(1999, true));
        Equal(true, slower.Observe(2000, true));
    }

    private static void WaitAfterCtrlSStability()
    {
        var ready = new PostSaveReadiness(100);
        Equal(false, ready.Observe(1200, true));
        Equal(false, ready.Observe(1480, false));
        Equal(false, ready.Observe(1500, true));
        Equal(false, ready.Observe(1849, true));
        Equal(true, ready.Observe(1850, true));
    }

    private static void AcknowledgeExportCompleted()
    {
        Equal(true, RptCompletionRules.IsAcknowledgement(
            "Export Report", new[] { "Export completed." }, new[] { "&OK" }));
        Equal(true, RptCompletionRules.IsAcknowledgement(
            "Export Report", new[] { "Export completed successfully." }, new[] { "OK" }));
    }

    private static void RejectUnrelatedExportPrompts()
    {
        Equal(false, RptCompletionRules.IsAcknowledgement(
            "Export Report", new[] { "Export failed." }, new[] { "OK" }));
        Equal(false, RptCompletionRules.IsAcknowledgement(
            "Export Report", new[] { "File name", "Save as type" }, new[] { "Save", "Cancel" }));
        Equal(false, RptCompletionRules.IsAcknowledgement(
            "Export Report", new[] { "Export completed." }, new[] { "OK", "Cancel" }));
        Equal(false, RptCompletionRules.IsAcknowledgement(
            "Some other window", new[] { "Export completed." }, new[] { "OK" }));
    }

    private static void ExportPointBounds()
    {
        Equal(true, ReportPreviewWait.IsExportToolbarPoint(14, 14, 1366, 700, 96));
        Equal(true, ReportPreviewWait.IsExportToolbarPoint(18, 18, 1366, 700, 120));
        Equal(false, ReportPreviewWait.IsExportToolbarPoint(43, 14, 1366, 700, 96));
        Equal(false, ReportPreviewWait.IsExportToolbarPoint(14, 51, 1366, 700, 96));
        Equal(false, ReportPreviewWait.IsExportToolbarPoint(-1, 14, 1366, 700, 96));
        Equal(false, ReportPreviewWait.IsExportToolbarPoint(14, 14, 10, 700, 96));
        Equal(false, ReportPreviewWait.IsExportToolbarPoint(14, 14, 1366, 700, 0));
    }

    private static MacroRunException RunUntilStop(FakeDriver driver, CancellationToken token, MacroOptions options = null)
    {
        try { new MacroEngine(driver, null).Run(options ?? new MacroOptions { PreviewOnly = false }, token); }
        catch (MacroRunException error) { return error; }
        throw new Exception("Expected a stop or failure.");
    }

    private static void Test(string name, Action action)
    {
        action();
        passed++;
        Console.WriteLine("PASS " + name);
    }

    private static void Equal<T>(T expected, T actual)
    {
        if (!EqualityComparer<T>.Default.Equals(expected, actual))
            throw new Exception("Expected " + expected + ", actual " + actual);
    }

    private sealed class FakeDriver : IMacroDriver
    {
        internal readonly List<string> Events = new List<string>();
        internal readonly Queue<bool> Selected = new Queue<bool>();
        internal CancellationTokenSource Stop;
        internal string CancelAt, FailAt;
        internal int CancelOccurrence = 1;
        internal string Sequence { get { return String.Join(",", Events.ToArray()); } }

        private void Record(string name)
        {
            Events.Add(name);
            if (name == FailAt) throw new InvalidOperationException("Simulated driver failure");
            if (name == CancelAt && --CancelOccurrence == 0) Stop.Cancel();
        }

        public void BeginCycle(CancellationToken token) { Record("EscCtrlWEnter"); }
        public void NewVoucher(CancellationToken token) { Record("New"); }
        public void OpenLookup(CancellationToken token) { Record("Open"); }
        public void ConfigureFilter(CancellationToken token) { Record("Filter"); }
        public void FilterDepartment(string name, CancellationToken token) { Record("Department:" + name); }
        public void SortDepartment(CancellationToken token) { Record("Sort"); }
        public bool TryChooseVoucher(CancellationToken token)
        {
            Record("F5Enter");
            return Selected.Count == 0 || Selected.Dequeue();
        }
        public void SaveOnce(CancellationToken token, Action sent) { Record("CtrlS"); sent(); }
        public string ExportRpt(CancellationToken token, RptAttempt attempt)
        {
            Record("CtrlM-ExportRpt-Enter-AltF4");
            return "BCDP_021.rpt";
        }
    }
}
