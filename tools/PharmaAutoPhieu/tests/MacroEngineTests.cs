using System;
using System.Collections.Generic;
using System.Diagnostics;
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
            Test("An unreadable code skips the current voucher before dispatch", SkipUnreadable);
            Test("A preview ends after a single unreadable selection", UnreadablePreview);
            Test("Department filter runs before selection in each cycle", FilterByDepartment);
            Test("RPT uses the typed department and never sorts", ExportFiltered);
            Test("Preview sort failure sends neither F5 nor Ctrl+S", SortFailure);
            Test("Blank department is rejected before sending input", BlankDepartment);
            Test("Preview department failure prevents selecting or saving", DepartmentFailure);
            Test("Cancellation before the first cycle sends no input", CancelBeforeRun);
            Test("Cancellation during the opening sequence prevents Ctrl+N", CancelDuringStart);
            Test("Cancellation after selection prevents Ctrl+S", CancelAfterSelection);
            Test("Preview selection failure prevents saving or restarting", SelectionFailure);
            Test("Cancellation between recovery probes preserves uncertain partial Save dispatch", SaveFailure);
            Test("A pre-save failure starts recovery immediately", RecoverBeforeSave);
            Test("Recovery retries continue beyond 205 failures", UnlimitedRecovery);
            Test("An unresolved recovery waits again without sending workflow input", RecoveryStillWaiting);
            Test("Recovery probe exceptions also wait and retry", RecoveryProbeFailure);
            Test("A confirmed before-save failure can restart without resuming Save", BeforeSaveFailure);
            Test("A partial Save dispatch is observed without another Ctrl+S", ResumePartialSave);
            Test("A sent Save is resumed without another Ctrl+S", ResumeSentSave);
            Test("Stop after a sent but unresolved Save reports an uncertain result", StopAfterSentSave);
            Test("A resumed Save continues directly to its current RPT export", ResumeSaveThenExport);
            Test("A resumed Save failure stays in the same pending phase", ResumeFailure);
            Test("Recovery can skip a voucher while retaining the same driver", SkipVoucher);
            Test("Skipping a voucher resets its recovery attempt counter", SkipResetsRecoveryCounter);
            Test("No-RPT skips an uncertain Save after repeated waits and saves another voucher", NoRptAfterTimeout);
            Test("Only a settled no-RPT Save can abandon the old window", ReplacementPolicy);
            Test("Unfiltered lists finish one department before moving on", DepartmentOrder);
            Test("Changed codes and different known departments are not interchangeable", DepartmentIdentity);
            Test("A missing department falls back to a valid code without losing priority", EmptyDepartment);
            Test("Code-only rows skip duplicate codes and reject incomplete codes", CodeOnlyRows);
            Test("Duplicate rows advance only over identified reserved codes", ReservedRows);
            Test("Cancellation from a driver is never retried", DriverCancellation);
            Test("Cancellation during recovery prevents subsequent input", CancelDuringRecovery);
            Test("The real retry wait wakes immediately when Stop cancels its token", RealWaitCancellation);
            Test("Recovery reports the cause immediately and only throttles repeated probes", ImmediateRecoveryStatus);
            Test("Status and log exceptions do not interrupt input", FailedCallbacks);
            Test("RPT export closes preview before the next voucher cycle", ExportRptEachCycle);
            Test("Preview-only still stops before save and RPT export", ExportRptPreviewOnly);
            Test("Failed RPT export resumes the same attempt without re-saving", ExportRptFailure);
            Test("Cancellation between export recovery probes closes the pending attempt", CancelExportRetry);
            Test("Cancellation after saving skips RPT export", CancelBeforeExportRpt);
            Test("Ctrl+M waits through transient focus before the BCDP_021 viewer", WaitThroughReportTransition);
            Test("Preview detection rejects lookalike codes and unrelated windows", RejectUnexpectedReportWindow);
            Test("Ctrl+M waits at least 1500 ms after Ctrl+S", WaitAfterCtrlSMinimum);
            Test("An interrupted ready window restarts the stable interval", WaitAfterCtrlSStability);
            Test("Enter acknowledges the exact Crystal Reports completion prompt", AcknowledgeExportCompleted);
            Test("Enter skips the Save dialog and export errors", RejectUnrelatedExportPrompts);
            Test("The calibrated point is confined to the first Crystal toolbar button", ExportPointBounds);
            Test("A closed export cannot hand a queued Save to Crystal", ClosedExport);
            Test("Recovery buttons require exact non-confirming labels", RecoveryButtonLabels);
            Test("Only recognized single-OK notices are acknowledged", RecoveryNoticeRules);
            Test("Discard confirmations reject unrelated or destructive prompts", RecoveryDiscardRules);
            Test("A timed-out operation stays quarantined and cannot send late input", PendingTimeout);
            Test("Stop cancels a blocked operation before its next input", PendingCancellation);
            Test("An operation result is reused without starting its work twice", PendingSuccess);
            Test("The shared quarantine retains canceled work until its provider returns", PendingAcrossRuns);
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

    private static void SkipUnreadable()
    {
        foreach (string step in new[] { "New", "F5Enter", "CtrlS" })
        foreach (bool export in new[] { false, true })
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = step, FailuresRemaining = 1,
                Failure = new SkipVoucherException("Unreadable"), CancelAt = "CtrlS", Stop = stop };
            var result = RunUntilStop(driver, stop.Token, new MacroOptions { PreviewOnly = false, ExportRpt = export });
            Equal(2, Count(driver, "EscCtrlWEnter"));
            Equal(2, Count(driver, "New"));
            Equal(0, driver.RecoveryPhases.Count);
            Equal(0, driver.WaitCalls);
            Equal(0, driver.Exports.Count);
            Equal(1, result.SaveCommands);
            Equal(false, result.SaveUncertain);
        }
    }

    private static void UnreadablePreview()
    {
        var driver = new FakeDriver { FailAt = "F5Enter", Failure = new SkipVoucherException("Unreadable") };
        var result = RunUntilStop(driver, CancellationToken.None, new MacroOptions());
        Equal(Cycle, driver.Sequence);
        Equal(0, result.SaveCommands);
        Equal(0, driver.WaitCalls);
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
        MacroRunException error = RunUntilStop(driver, CancellationToken.None, new MacroOptions());
        Equal(Filtered + ",Sort", driver.Sequence);
        Equal(0, error.SaveCommands);
        Equal(0, driver.WaitCalls);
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
        var options = new MacroOptions { DepartmentName = "Khoa thử" };
        MacroRunException error = RunUntilStop(driver, CancellationToken.None, options);
        Equal(Filtered + ",Department:Khoa thử", driver.Sequence);
        Equal(0, error.SaveCommands);
        Equal(0, driver.WaitCalls);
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
        MacroRunException error = RunUntilStop(driver, CancellationToken.None, new MacroOptions());
        Equal(Cycle, driver.Sequence);
        Equal(0, error.SaveCommands);
        Equal(false, error.Canceled);
        Equal(false, error.SaveUncertain);
        Equal(0, driver.WaitCalls);
    }

    private static void SaveFailure()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "CtrlS", Stop = stop, CancelOnWaitCall = 1 };
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Cycle + ",CtrlS,Recover:SavePending", driver.Sequence);
            Equal(1, error.Prepared);
            Equal(0, error.SaveCommands);
            Equal(true, error.SaveUncertain);
            Equal(true, error.Canceled);
            Equal(1, driver.WaitCalls);
            Equal(1, driver.RecoveryPhases.Count);
        }
    }

    private static void RecoverBeforeSave()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "Sort", FailuresRemaining = 1, CancelAt = "CtrlS", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Filtered + ",Sort,Recover:BeforeSave," + Cycle + ",CtrlS", driver.Sequence);
            Equal(1, error.SaveCommands);
            Equal(0, driver.WaitMilliseconds);
            Equal(RecoveryPhase.BeforeSave, driver.RecoveryPhases[0]);
        }
    }

    private static void UnlimitedRecovery()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "Open", FailuresRemaining = 206, CancelAt = "CtrlS", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(206, driver.RecoveryPhases.Count);
            Equal(205 * MacroEngine.RetryDelayMilliseconds, driver.WaitMilliseconds);
            Equal(207, Count(driver, "Open"));
            Equal(1, Count(driver, "CtrlS"));
            Equal(1, error.SaveCommands);
            Equal(true, error.Canceled);
        }
    }

    private static void RecoveryStillWaiting()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "F5Enter", FailuresRemaining = 1, CancelAt = "CtrlS", Stop = stop };
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            driver.Outcomes.Enqueue(RecoveryOutcome.Ready);
            RunUntilStop(driver, stop.Token);
            Equal(3, driver.RecoveryPhases.Count);
            Equal(2 * MacroEngine.RetryDelayMilliseconds, driver.WaitMilliseconds);
            Equal(2, Count(driver, "F5Enter"));
            Equal(1, Count(driver, "CtrlS"));
        }
    }

    private static void RecoveryProbeFailure()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "Sort", FailuresRemaining = 1,
                RecoveryFailuresRemaining = 1, CancelAt = "CtrlS", Stop = stop };
            RunUntilStop(driver, stop.Token);
            Equal(2, driver.RecoveryPhases.Count);
            Equal(MacroEngine.RetryDelayMilliseconds, driver.WaitMilliseconds);
            Equal(1, Count(driver, "CtrlS"));
        }
    }

    private static void BeforeSaveFailure()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "CtrlS", FailuresRemaining = 1,
                Failure = new BeforeSaveException("Nothing was dispatched."), CancelAt = "CtrlS", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(RecoveryPhase.BeforeSave, driver.RecoveryPhases[0]);
            Equal(2, Count(driver, "New"));
            Equal(0, Count(driver, "ResumeSave"));
            Equal(1, error.SaveCommands);
            Equal(false, error.SaveUncertain);
        }
    }

    private static void ResumePartialSave()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "CtrlS", FailuresRemaining = 1,
                CancelAt = "ResumeSave", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Cycle + ",CtrlS,Recover:SavePending,ResumeSave", driver.Sequence);
            Equal(0, error.SaveCommands);
            Equal(1, Count(driver, "CtrlS"));
            Equal(RecoveryPhase.SavePending, driver.RecoveryPhases[0]);
            Equal(true, error.Canceled);
        }
    }

    private static void ResumeSentSave()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { SaveFailuresAfterSent = 1, CancelAt = "ResumeSave", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Cycle + ",CtrlS,Recover:SavePending,ResumeSave", driver.Sequence);
            Equal(0, driver.WaitCalls);
            Equal(1, error.SaveCommands);
            Equal(1, Count(driver, "CtrlS"));
        }
    }

    private static void StopAfterSentSave()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { SaveFailuresAfterSent = 1, CancelOnWaitCall = 1, Stop = stop };
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(1, error.SaveCommands);
            Equal(true, error.SaveUncertain);
            Equal(true, error.Message.Contains("chưa xác nhận kết quả"));
            Equal(true, error.Canceled);
            Equal(0, Count(driver, "ResumeSave"));
        }
    }

    private static void ResumeSaveThenExport()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { SaveFailuresAfterSent = 1,
                CancelAt = "CtrlM-ExportRpt-Enter-AltF4", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token,
                new MacroOptions { PreviewOnly = false, ExportRpt = true });
            Equal(RptCycle + ",CtrlS,Recover:SavePending,ResumeSave,CtrlM-ExportRpt-Enter-AltF4", driver.Sequence);
            Equal(1, error.SaveCommands);
            Equal(1, driver.Exports.Count);
            AssertClosed(driver.Exports[0]);
        }
    }

    private static void ResumeFailure()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { SaveFailuresAfterSent = 1, FailAt = "ResumeSave",
                FailuresRemaining = 1, CancelAt = "ResumeSave", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(2, driver.RecoveryPhases.Count);
            Equal(RecoveryPhase.SavePending, driver.RecoveryPhases[0]);
            Equal(RecoveryPhase.SavePending, driver.RecoveryPhases[1]);
            Equal(2, Count(driver, "ResumeSave"));
            Equal(1, Count(driver, "CtrlS"));
            Equal(1, error.SaveCommands);
        }
    }

    private static void SkipVoucher()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { SaveFailuresAfterSent = 1,
                CancelAt = "CtrlS", CancelOccurrence = 2, Stop = stop };
            driver.Outcomes.Enqueue(RecoveryOutcome.SkipVoucher);
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Cycle + ",CtrlS,Recover:SavePending," + Cycle + ",CtrlS", driver.Sequence);
            Equal(2, error.SaveCommands);
            Equal(0, Count(driver, "ResumeSave"));
        }
    }

    private static void SkipResetsRecoveryCounter()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { SaveFailuresAfterSent = 2,
                CancelAt = "CtrlS", CancelOccurrence = 3, Stop = stop };
            driver.Outcomes.Enqueue(RecoveryOutcome.SkipVoucher);
            var statuses = new List<string>();
            RunUntilStop(driver, stop.Token, null, statuses.Add);
            Equal(2, driver.RecoveryPhases.Count);
            Equal(2, statuses.FindAll(s => s.StartsWith("Đang thử phục hồi ") && s.Contains(" lần 1 ")).Count);
            Equal(0, driver.WaitCalls);
        }
    }

    private static void DriverCancellation()
    {
        var driver = new FakeDriver { FailAt = "Sort", Failure = new OperationCanceledException("F12") };
        MacroRunException error = RunUntilStop(driver, CancellationToken.None);
        Equal(true, error.Canceled);
        Equal(0, driver.WaitCalls);
        Equal(0, driver.RecoveryPhases.Count);
        Equal(0, error.SaveCommands);
    }

    private static void CancelDuringRecovery()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "Sort", FailuresRemaining = 1,
                CancelAt = "Recover:BeforeSave", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token);
            Equal(Filtered + ",Sort,Recover:BeforeSave", driver.Sequence);
            Equal(0, error.SaveCommands);
            Equal(true, error.Canceled);
        }
    }

    private static void RealWaitCancellation()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "Sort" };
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            stop.CancelAfter(50);
            Stopwatch elapsed = Stopwatch.StartNew();
            try { new MacroEngine(driver, null).Run(new MacroOptions { PreviewOnly = false }, stop.Token); }
            catch (MacroRunException error)
            {
                Equal(true, error.Canceled);
                Equal(true, elapsed.ElapsedMilliseconds < 2000);
                Equal(1, driver.RecoveryPhases.Count);
                Equal(1, Count(driver, "Sort"));
                return;
            }
            throw new Exception("Stop must cancel a retry wait.");
        }
    }

    private static void ImmediateRecoveryStatus()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "Sort", FailuresRemaining = 1, CancelAt = "CtrlS", Stop = stop };
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            var statuses = new List<string>();
            RunUntilStop(driver, stop.Token, null, statuses.Add);
            var probes = statuses.FindAll(s => s.StartsWith("Đang thử phục hồi "));
            Equal(2, probes.Count);
            Equal(true, probes[0].Contains(" lần 1 ") && probes[0].Contains("Simulated driver failure"));
            Equal(true, probes[1].Contains(" lần 2 ") && probes[1].Contains("Fake recovery result."));
            Equal(false, statuses.Exists(s => s.Contains("Chờ thử lại") || s.Contains("00:30")));
            Equal(1, driver.WaitCalls);
            Equal(250, driver.WaitMilliseconds);
        }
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
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "CtrlM-ExportRpt-Enter-AltF4", FailuresRemaining = 1,
                SubmitExport = true, CancelAt = "CtrlM-ExportRpt-Enter-AltF4", Stop = stop };
            MacroRunException error = RunUntilStop(driver, stop.Token,
                new MacroOptions { PreviewOnly = false, ExportRpt = true });
            Equal(RptCycle + ",CtrlS,CtrlM-ExportRpt-Enter-AltF4,Recover:ExportPending,CtrlM-ExportRpt-Enter-AltF4", driver.Sequence);
            Equal(1, error.SaveCommands);
            Equal(1, Count(driver, "New"));
            Equal(2, driver.Exports.Count);
            Equal(true, Object.ReferenceEquals(driver.Exports[0], driver.Exports[1]));
            Equal(0, driver.WaitMilliseconds);
            Equal(true, Object.ReferenceEquals(driver.Exports[0], driver.RecoveryAttempts[0]));
            AssertClosed(driver.Exports[0]);
        }
    }

    private static void CancelExportRetry()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { FailAt = "CtrlM-ExportRpt-Enter-AltF4",
                SubmitExport = true, CancelOnWaitCall = 1, Stop = stop };
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            MacroRunException error = RunUntilStop(driver, stop.Token,
                new MacroOptions { PreviewOnly = false, ExportRpt = true });
            Equal(1, driver.Exports.Count);
            Equal(1, error.SaveCommands);
            Equal(true, error.Canceled);
            Equal(1, driver.RecoveryPhases.Count);
            Equal(RecoveryPhase.ExportPending, driver.RecoveryPhases[0]);
            AssertClosed(driver.Exports[0]);
        }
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

    private static void RecoveryButtonLabels()
    {
        Equal(true, RecoveryRules.IsCancel(" &Cancel "));
        Equal(true, RecoveryRules.IsCancel("Huỷ"));
        Equal(true, RecoveryRules.IsClose("Đóng"));
        Equal(true, RecoveryRules.IsNo("&No"));
        Equal(false, RecoveryRules.IsCancel("Cancel and save"));
        Equal(false, RecoveryRules.IsClose("Close and delete"));
        Equal(false, RecoveryRules.IsOk("Continue"));
        Equal(false, RecoveryRules.IsNo("No, delete all"));
    }

    private static void NoRptAfterTimeout()
    {
        using (var stop = new CancellationTokenSource())
        {
            var driver = new FakeDriver { SaveFailuresAfterSent = 1, CancelAt = "CtrlS", CancelOccurrence = 2, Stop = stop };
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            driver.Outcomes.Enqueue(RecoveryOutcome.Wait);
            driver.Outcomes.Enqueue(SaveRecovery.OnStableMain(false, true, false, true, false));
            var result = RunUntilStop(driver, stop.Token);
            Equal(Cycle + ",CtrlS,Recover:SavePending,Recover:SavePending,Recover:SavePending," + Cycle + ",CtrlS", driver.Sequence);
            Equal(2, result.SaveCommands);
            Equal(2 * MacroEngine.RetryDelayMilliseconds, driver.WaitMilliseconds);
            Equal(0, driver.Exports.Count);
        }
    }

    private static void ReplacementPolicy()
    {
        Equal(true, SaveRecovery.CanRebind(RecoveryPhase.BeforeSave, true, false));
        Equal(true, SaveRecovery.CanRebind(RecoveryPhase.SavePending, false, false));
        Equal(false, SaveRecovery.CanRebind(RecoveryPhase.SavePending, false, true));
        Equal(false, SaveRecovery.CanRebind(RecoveryPhase.SavePending, true, false));
        Equal(false, SaveRecovery.CanRebind(RecoveryPhase.ExportPending, true, false));
        Equal(RecoveryOutcome.Ready, SaveRecovery.OnStableMain(true, true, false, true, false));
        Equal(RecoveryOutcome.SkipVoucher, SaveRecovery.OnStableMain(true, true, true, true, false));
    }

    private static void DepartmentOrder()
    {
        var sent = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var rows = new[] { new VoucherRow("A1", "Nội"), new VoucherRow("B1", "Nội 1"),
            new VoucherRow("A2", " NỘI "), new VoucherRow("A3", "Nội"), new VoucherRow("C1", "Ngoại") };
        Equal(0, VoucherRow.Choose(rows, null, sent));
        sent.Add("a1");
        Equal(2, VoucherRow.Choose(rows, "Nội", sent));
        sent.Add("A2");
        Array.Reverse(rows);
        Equal(1, VoucherRow.Choose(rows, "Nội", sent));
        sent.Add("A3");
        Equal(0, VoucherRow.Choose(rows, "Nội", sent));
        sent.Add("C1");
        Equal(3, VoucherRow.Choose(rows, "Ngoại", sent));
        sent.Add("B1");
        Equal(-1, VoucherRow.Choose(rows, "Nội 1", sent));
        Equal(-1, VoucherRow.Choose(new VoucherRow[0], "Nội", sent));
    }

    private static void DepartmentIdentity()
    {
        var sent = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var valid = new VoucherRow("A-01", "Khoa  Nội");
        Equal(true, valid.Matches(VoucherRow.Decode(valid.Encode())));
        Equal(true, valid.Matches(new VoucherRow("a-01", " KHOA\tNỘI ".Normalize(System.Text.NormalizationForm.FormD))));
        Equal(false, valid.Matches(new VoucherRow("A-02", "Khoa Nội")));
        Equal(false, valid.Matches(new VoucherRow("A-01", "Khoa Nội 2")));
        Equal(false, valid.Matches(new VoucherRow("A-01", "Khoa Noi")));
        Equal(true, VoucherRow.IsDepartment(" Nơi lĩnh "));
        Equal(true, VoucherRow.IsDepartment("Tên khoa"));
        Equal(false, VoucherRow.IsDepartment("Mã khoa"));
        Equal(true, VoucherRow.IsCode("Số chứng từ"));
        Equal(true, VoucherRow.IsCode("Số phiếu lĩnh"));
        foreach (var missing in new[] { new VoucherRow("P...", "Khoa A"), new VoucherRow("", "Khoa A") })
        {
            Equal(-1, VoucherRow.Choose(new[] { missing }, null, sent));
            Equal(-1, VoucherRow.Choose(new[] { valid, missing }, "Khoa A", sent));
            Equal(1, VoucherRow.Choose(new[] { missing, valid }, "Khoa Nội", sent));
        }
    }

    private static void EmptyDepartment()
    {
        var sent = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "A1" };
        var current = new VoucherRow("A1", "Khoa Nội");
        var other = new VoucherRow("B1", "Khoa Ngoại");
        foreach (var name in new[] { "", "  ", "(null)", " (NULL) ", "(nulo)", "(なし)", "Khoa…" })
        {
            var missing = new VoucherRow("A2", name);
            Equal("", missing.Department);
            Equal(true, missing.Matches(VoucherRow.Decode(missing.Encode())));
            Equal(true, missing.Matches(new VoucherRow("a2", "Khoa Nội")));
            Equal(false, missing.Matches(other));
            Equal(0, VoucherRow.Choose(new[] { missing, other }, null, sent));
            Equal(2, VoucherRow.Choose(new[] { other, current, missing }, "Khoa Nội", sent));
            Equal(1, VoucherRow.Choose(new[] { missing, new VoucherRow("A3", "Khoa Nội") }, "Khoa Nội", sent));
        }
        var next = new VoucherRow("A2", "Khoa Nội");
        Equal(2, VoucherRow.Choose(new[] { other, current, next }, "Khoa Nội", sent));
    }

    private static void CodeOnlyRows()
    {
        var sent = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "A1" };
        var selected = new VoucherRow("a1", null);
        var valid = new VoucherRow("B2", "");
        foreach (string bad in new[] { null, "", "  ", "(NULL)", "(nulo)", "(なし)", "P…", "P...", "P\t02", "P\n02" })
        {
            var invalid = new VoucherRow(bad, null);
            Equal(false, VoucherRow.ValidCode(bad));
            Equal(false, invalid.Matches(invalid));
            Equal(-1, VoucherRow.Choose(new[] { selected, invalid }, null, sent));
            Equal(2, VoucherRow.Choose(new[] { selected, invalid, valid }, "Khoa Nội", sent));
        }
        sent.Add("b2");
        Equal(-1, VoucherRow.Choose(new[] { selected, valid }, "Khoa Nội", sent));
    }

    private static void ReservedRows()
    {
        var sent = new HashSet<string>(new[] { "P01", "P02" }, StringComparer.OrdinalIgnoreCase);
        string[] rows = { "p01", "P02", "P03" };
        int position = 0;
        Equal("P03", SaveRecovery.FindUnsent(sent, () => rows[position], () => position++));
        Equal(2, position);
        int moves = 0;
        try { SaveRecovery.FindUnsent(sent, () => "P01", () => moves++); throw new Exception("Repeated row accepted"); }
        catch (InvalidOperationException) { Equal(1, moves); }
        try { SaveRecovery.FindUnsent(sent, () => "", () => moves++); throw new Exception("Unknown row accepted"); }
        catch (InvalidOperationException) { Equal(1, moves); }
    }

    private static void RecoveryNoticeRules()
    {
        foreach (string message in new[] { "Lưu phiếu thất bại.", "Lỗi hệ thống.", "Connection lost.", "Failed to save the voucher." })
            Equal(true, RecoveryRules.CanAcknowledge("FPT", new[] { message }, new[] { "OK" }));
        Equal(false, RecoveryRules.CanAcknowledge("FPT", new[] { "Mất kết nối. Xóa phiếu?" }, new[] { "OK" }));
        Equal(false, RecoveryRules.CanAcknowledge("FPT", new[] { "Mất kết nối", "Thử ghi đè?" }, new[] { "OK" }));
        Equal(false, RecoveryRules.CanAcknowledge("Xóa phiếu", new[] { "Lỗi hệ thống." }, new[] { "OK" }));
        Equal(true, RecoveryRules.CanAcknowledge("FPT", new[] { "Mất kết nối máy chủ." }, new[] { "OK" }));
        Equal(true, RecoveryRules.CanAcknowledge("FPT", new[] { "A network error occurred." }, new[] { "&OK" }));
        Equal(true, RecoveryRules.CanAcknowledge("FPT", new[] { "Đã lưu phiếu xuất thành công." }, new[] { "OK" }));
        Equal(true, RecoveryRules.CanAcknowledge("Export Report", new[] { "Export completed." }, new[] { "OK" }));
        Equal(false, RecoveryRules.CanAcknowledge("FPT", new[] { "Confirm deleting the voucher?" }, new[] { "OK" }));
        Equal(false, RecoveryRules.CanAcknowledge("FPT", new[] { "Connection timed out." }, new[] { "Yes", "No" }));
        Equal(false, RecoveryRules.CanAcknowledge("FPT", new[] { "Network failure." }, new[] { "OK", "Cancel" }));
        Equal(false, RecoveryRules.CanAcknowledge("Export Report", new[] { "Export failed." }, new[] { "OK" }));
    }

    private static void RecoveryDiscardRules()
    {
        Equal(false, RecoveryRules.IsDestructivePrompt("FPT · Kết thúc lượt xuất", new string[0]));
        Equal(true, RecoveryRules.IsDestructivePrompt("Ghi đè", new string[0]));
        Equal(true, RecoveryRules.IsDestructivePrompt("Thông báo", new[] { "Bạn có muốn xóa phiếu hay không?" }));
        Equal(true, RecoveryRules.CanDiscardChanges(new[] { "Do you want to save changes?" }, new[] { "Yes", "No", "Cancel" }));
        Equal(true, RecoveryRules.CanDiscardChanges(new[] { "Bạn có muốn lưu dữ liệu không?" }, new[] { "Có", "Không" }));
        Equal(false, RecoveryRules.CanDiscardChanges(new[] { "Delete all records?" }, new[] { "Yes", "No" }));
        Equal(false, RecoveryRules.CanDiscardChanges(new[] { "Save changes?" }, new[] { "Yes", "No", "Delete" }));
        Equal(false, RecoveryRules.CanConfirmDiscard(new[] { "Bạn có muốn bỏ qua hay không?" }, new[] { "Có", "Không" }, "Xóa phiếu"));
        Equal(true, RecoveryRules.CanConfirmDiscard(new[] { "Bạn có muốn bỏ qua hay không?" }, new[] { "Có", "Không" }));
        Equal(false, RecoveryRules.CanConfirmDiscard(new[] { "Bạn có muốn xóa phiếu hay không?" }, new[] { "Có", "Không" }));
        Equal(false, RecoveryRules.CanConfirmDiscard(new[] { "Bạn có muốn bỏ qua hay không?", "Xóa toàn bộ dữ liệu." }, new[] { "Có", "Không" }));
    }

    private static void PendingTimeout()
    {
        using (var started = new ManualResetEventSlim())
        using (var release = new ManualResetEventSlim())
        {
            int inputs = 0;
            var operation = new PendingOperation<int>(check =>
            {
                started.Set(); release.Wait(); check();
                return Interlocked.Increment(ref inputs);
            }, () => { });
            try
            {
                Equal(true, started.Wait(2000));
                try { operation.Wait(() => { }, 0, "blocked"); }
                catch (TimeoutException)
                {
                    Equal(true, operation.IsRunning);
                    release.Set();
                    Equal(true, SpinWait.SpinUntil(() => !operation.IsRunning, 2000));
                    Equal(0, inputs);
                    Equal(false, operation.IsSuccessful);
                    try { operation.Wait(() => { }, 0, "still blocked"); }
                    catch (TimeoutException) { return; }
                    throw new Exception("An internally canceled task must remain a recoverable timeout.");
                }
                throw new Exception("The blocked operation did not time out.");
            }
            finally
            {
                release.Set();
                SpinWait.SpinUntil(() => !operation.IsRunning, 2000);
            }
        }
    }

    private static void PendingCancellation()
    {
        using (var stop = new CancellationTokenSource())
        using (var started = new ManualResetEventSlim())
        using (var release = new ManualResetEventSlim())
        {
            int inputs = 0;
            Action checkStop = stop.Token.ThrowIfCancellationRequested;
            var operation = new PendingOperation<int>(check =>
            {
                started.Set(); release.Wait(); check();
                return Interlocked.Increment(ref inputs);
            }, checkStop);
            try
            {
                Equal(true, started.Wait(2000));
                stop.Cancel();
                try { operation.Wait(checkStop, 1000, "blocked"); }
                catch (OperationCanceledException)
                {
                    Equal(true, operation.IsRunning);
                    release.Set();
                    Equal(true, SpinWait.SpinUntil(() => !operation.IsRunning, 2000));
                    Equal(0, inputs);
                    return;
                }
                throw new Exception("Stop did not cancel the operation wait.");
            }
            finally
            {
                release.Set();
                SpinWait.SpinUntil(() => !operation.IsRunning, 2000);
            }
        }
    }

    private static void PendingSuccess()
    {
        int calls = 0;
        var operation = new PendingOperation<int>(check =>
        {
            check(); Interlocked.Increment(ref calls); return 42;
        }, () => { });
        Equal(42, operation.Wait(() => { }, 2000, "unexpected timeout"));
        Equal(42, operation.Wait(() => { }, 2000, "unexpected timeout"));
        Equal(1, calls);
        Equal(true, operation.IsSuccessful);
    }

    private static void PendingAcrossRuns()
    {
        Equal(false, PendingWork.HasRunning);
        using (var started = new ManualResetEventSlim())
        using (var release = new ManualResetEventSlim())
        {
            int inputs = 0;
            var operation = new PendingOperation<int>(check =>
            {
                started.Set(); release.Wait(); check();
                return Interlocked.Increment(ref inputs);
            }, () => { });
            try
            {
                Equal(true, started.Wait(2000));
                Equal(true, PendingWork.HasRunning);
                PendingWork.CancelAll();
                // A new driver sees the same quarantine after the old run has stopped.
                Equal(true, PendingWork.HasRunning);
                Equal(true, operation.IsRunning);
                release.Set();
                Equal(true, SpinWait.SpinUntil(() => !operation.IsRunning, 2000));
                Equal(0, inputs);
                Equal(false, PendingWork.HasRunning);
            }
            finally
            {
                PendingWork.CancelAll();
                release.Set();
                SpinWait.SpinUntil(() => !operation.IsRunning, 2000);
            }
        }
    }

    private static int Count(FakeDriver driver, string name)
    {
        return driver.Events.FindAll(e => e == name).Count;
    }

    private static void AssertClosed(RptAttempt attempt)
    {
        try { attempt.StartSave(() => { }); }
        catch (OperationCanceledException) { return; }
        throw new Exception("Export attempt remained open after completion or cancellation.");
    }

    private static MacroRunException RunUntilStop(FakeDriver driver, CancellationToken token,
        MacroOptions options = null, Action<string> status = null)
    {
        try { new MacroEngine(driver, null, status, driver.WaitForRetry).Run(options ?? new MacroOptions { PreviewOnly = false }, token); }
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

    private sealed class FakeDriver : IMacroDriver, IRecoverableMacroDriver
    {
        internal readonly List<string> Events = new List<string>();
        internal readonly Queue<bool> Selected = new Queue<bool>();
        internal readonly Queue<RecoveryOutcome> Outcomes = new Queue<RecoveryOutcome>();
        internal readonly List<RecoveryPhase> RecoveryPhases = new List<RecoveryPhase>();
        internal readonly List<RptAttempt> RecoveryAttempts = new List<RptAttempt>();
        internal readonly List<RptAttempt> Exports = new List<RptAttempt>();
        internal CancellationTokenSource Stop;
        internal string CancelAt, FailAt;
        internal Exception Failure;
        internal int CancelOccurrence = 1;
        internal int FailuresRemaining = -1;
        internal int SaveFailuresAfterSent, RecoveryFailuresRemaining;
        internal int WaitCalls, WaitMilliseconds, CancelOnWaitCall;
        internal bool SubmitExport;
        internal string Sequence { get { return String.Join(",", Events.ToArray()); } }

        private void Record(string name)
        {
            Events.Add(name);
            if (name == FailAt && FailuresRemaining != 0)
            {
                if (FailuresRemaining > 0) FailuresRemaining--;
                throw Failure ?? new InvalidOperationException("Simulated driver failure");
            }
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
        public void SaveOnce(CancellationToken token, Action sent)
        {
            Record("CtrlS"); sent();
            if (SaveFailuresAfterSent > 0)
            {
                SaveFailuresAfterSent--;
                throw new TimeoutException("Save result is not ready.");
            }
        }
        public void ResumeSave(CancellationToken token) { Record("ResumeSave"); }
        public RecoveryOutcome TryRecover(RecoveryPhase phase, RptAttempt attempt,
            CancellationToken token, out string detail)
        {
            RecoveryPhases.Add(phase);
            RecoveryAttempts.Add(attempt);
            Record("Recover:" + phase);
            if (RecoveryFailuresRemaining > 0)
            {
                RecoveryFailuresRemaining--;
                throw new InvalidOperationException("Recovery is still unavailable.");
            }
            detail = "Fake recovery result.";
            return Outcomes.Count == 0 ? RecoveryOutcome.Ready : Outcomes.Dequeue();
        }
        internal void WaitForRetry(int milliseconds, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            WaitCalls++;
            WaitMilliseconds += milliseconds;
            if (WaitCalls == CancelOnWaitCall) Stop.Cancel();
            token.ThrowIfCancellationRequested();
        }
        public string ExportRpt(CancellationToken token, RptAttempt attempt)
        {
            Exports.Add(attempt);
            if (SubmitExport)
            {
                attempt.Path = "BCDP_021.rpt";
                attempt.StartSave(() => { });
            }
            Record("CtrlM-ExportRpt-Enter-AltF4");
            return "BCDP_021.rpt";
        }
    }
}
