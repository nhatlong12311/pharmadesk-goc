using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Threading.Tasks;
using PharmaAutoPhieu;

// A disposable Windows desktop. The only input the test sends is F10 and F12.
// All other keystrokes are delivered by the released macro to real WinForms HWNDs.
internal static partial class MissingNoticeTest
{
    private sealed class ChainPopup : Form
    {
        internal int Enters, Escapes;
        internal int Required;
        internal readonly List<string> Other = new List<string>();
        internal readonly List<long> Times = new List<long>();
        private readonly Stopwatch clock = new Stopwatch();
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            clock.Start();
            Activate();
        }
        protected override bool ProcessCmdKey(ref Message msg, Keys keys)
        {
            if (keys == Keys.Enter)
            {
                Times.Add(clock.ElapsedMilliseconds);
                if (++Enters == Required) Close();
            }
            else if (keys == Keys.Escape) Escapes++; // deliberately ignore Esc
            else Other.Add(keys.ToString());
            return true;
        }
    }

    private sealed class Chain
    {
        internal string Name;
        internal bool Owned, AfterSave, Empty;
        internal int Delay;
        internal int[] Counts;
        internal readonly List<ChainPopup> Popups = new List<ChainPopup>();
        internal int EarlyKeys, ExtraEnter, NextNew;
        internal bool Started, Complete, Aborted;
        internal readonly Stopwatch Elapsed = new Stopwatch();
        private bool expectMainEnter;

        internal async Task ShowSequence(Hospital target)
        {
            for (int i = 0; i < Counts.Length && !Aborted; i++)
            {
                if (i > 0 && Delay > 0) await Task.Delay(Delay);
                if (Aborted) return;
                var popup = new ChainPopup { Required = Counts[i], Text = i % 2 == 0 ? "Thông báo" : "",
                    ClientSize = new Size(235, 90), StartPosition = FormStartPosition.CenterScreen };
                Popups.Add(popup);
                Console.WriteLine("OPEN {0} #{1} t={2} ms, target={3}", Name, i+1, Elapsed.ElapsedMilliseconds, Counts[i]);
                if (Owned) popup.ShowDialog(target);
                else
                {
                    popup.Show();
                    while (!Aborted && popup.Visible) await Task.Delay(10);
                }
                Console.WriteLine("CLOSE {0} #{1} t={2} ms, Enter={3}, Esc={4}, Enter times=[{5}]",
                    Name, i+1, Elapsed.ElapsedMilliseconds, popup.Enters, popup.Escapes, String.Join(",", popup.Times));
                if (Aborted) return;
                Require(!popup.Visible && popup.Enters == Counts[i] && popup.Other.Count == 0,
                    Name + " did not close by Enter or received extra keys");
                for (int j=1; j<popup.Times.Count; j++)
                    Require(popup.Times[j]-popup.Times[j-1] >= 450, "Rapid Enter burst on the same window");
                popup.Dispose();
            }
            Complete = true;
            target.Activate();
            target.Field.Focus();
        }

        internal Task Sequence;
        internal bool Key(Hospital target, Keys keys)
        {
            bool close = keys == (Keys.Control | Keys.W);
            bool save = keys == (Keys.Control | Keys.S);
            if (!Started && (AfterSave ? save : (close && (!Empty || target.OpenRequests > 1))))
            {
                Started = true;
                Elapsed.Start();
                // Return from the host's key handler first so the original command completes.
                target.BeginInvoke((Action)delegate { if (!Aborted) Sequence = ShowSequence(target); });
                return close;
            }
            if (!Started) return false;
            if (!Complete && (keys == Keys.Enter || close || save || keys == (Keys.Control | Keys.N))) EarlyKeys++;
            if (close && Complete) expectMainEnter = true;
            if (keys == Keys.Enter)
            {
                if (!expectMainEnter) ExtraEnter++;
                expectMainEnter = false;
            }
            if (keys == (Keys.Control | Keys.N)) { NextNew++; expectMainEnter = false; }
            return false;
        }

        internal string Snapshot(Hospital h)
        {
            return String.Format("{0}: Enter=[{1}] Esc=[{2}] Ctrl+N={3} saves=[{4}] early={5} extraEnter={6} elapsed={7}ms",
                Name, String.Join(",", Popups.Select(p=>p.Enters)), String.Join(",", Popups.Select(p=>p.Escapes)),
                NextNew, String.Join(",", h.Saves), EarlyKeys, ExtraEnter, Elapsed.ElapsedMilliseconds);
        }
    }

    private static async Task TestOneChain(Form macro, Chain chain)
    {
        using (var hospital = new Hospital())
        {
            Func<bool> running = () => Member<bool>(macro, "running");
            var log = Member<RichTextBox>(macro, "logBox");
            // Start at the single-row SIM-5 lookup, skipping the multi-department fixture.
            hospital.StartChain(chain.Empty ? 1 : 8, keys => chain.Key(hospital, keys));
            hospital.Show();
            hospital.Activate();
            hospital.Field.Focus();
            var settings = Member<MacroSettings>(macro, "settings");
            settings.Lookup = PointFor(hospital, hospital.Open);
            settings.VoucherField = PointFor(hospital, hospital.Field);
            settings.Department = PointFor(hospital.List, hospital.List.Grid);
            settings.Department.X += hospital.List.Grid.RowHeadersWidth + 50;
            settings.Department.Y += 5;
            Member<CheckBox>(macro, "requireSaveNotice").Checked = false;
            macro.GetType().GetMethod("UpdateControls", Members).Invoke(macro, null);
            Exception failure = null;
            try
            {
                await Task.Delay(180);
                Console.WriteLine("BEGIN " + chain.Name);
                PressKey(hospital, Keys.F10);
                await WaitFor(running, 3000, "F10 failed");
                await WaitFor(() => chain.Started, 15000, "Did not reach popup trigger", running);
                while (chain.Elapsed.ElapsedMilliseconds < 13500 && running())
                {
                    if (chain.Sequence != null && chain.Sequence.IsFaulted) await chain.Sequence;
                    if (chain.Complete && chain.NextNew > 0 && (chain.Empty ? hospital.OpenRequests >= 3 :
                        hospital.Saves.Count >= (chain.AfterSave ? 2 : 1))) break;
                    await Task.Delay(40);
                }
                var expected = chain.Empty ? new string[0] : (chain.AfterSave ? new[]{"SIM-5", "SIM-6"} : new[]{"SIM-5"});
                Require(chain.Complete && chain.NextNew == 1 && chain.EarlyKeys == 0 && chain.ExtraEnter == 0 &&
                    hospital.Saves.SequenceEqual(expected) && (!chain.Empty || hospital.OpenRequests >= 3),
                    "Incomplete chain or incorrect resume");
                Console.WriteLine("PASS CHAIN " + chain.Snapshot(hospital));
            }
            catch (Exception ex)
            {
                Console.WriteLine("FAIL CHAIN " + chain.Snapshot(hospital) + " " + ex.Message);
                foreach (var line in log.Lines.Reverse().Take(8).Reverse()) Console.WriteLine("TRACE " + line);
                failure = ex;
            }
            {
                chain.Aborted = true;
                if (running())
                {
                    var front = Form.ActiveForm;
                    if (front != null && GetForegroundWindow() == front.Handle) PressKey(front, Keys.F12);
                    else Member<Button>(macro, "stopButton").PerformClick();
                    await WaitFor(() => !running(), 4000, "Macro did not stop");
                }
                foreach (var popup in chain.Popups.ToArray()) if (!popup.IsDisposed) popup.Close();
                if (chain.Sequence != null && !chain.Sequence.IsFaulted) await chain.Sequence;
                hospital.List.Dispose();
                await Task.Delay(150);
            }
            if (failure != null) throw failure;
        }
    }

    [STAThread]
    internal static int RunChains()
    {
        if (Directory.Exists(MacroSettingsStore.DirectoryPath)) throw new Exception("Disposable test profile only");
        Application.EnableVisualStyles();
        int result = 1;
        var type = typeof(MacroSettings).Assembly.GetType("PharmaAutoPhieu.MacroForm", true);
        using (var macro = (Form)Activator.CreateInstance(type, true))
        {
            macro.Shown += async delegate {
                int failed = 0;
                try
                {
                    foreach (var test in new[] {
                        new Chain { Name="close-independent", Counts=new[]{1,2,3,1} },
                        new Chain { Name="save-independent", AfterSave=true, Counts=new[]{2,1,3,1,2}, Delay=120 },
                        new Chain { Name="save-owned", AfterSave=true, Owned=true, Counts=new[]{1,2,1} },
                        new Chain { Name="close-owned", Owned=true, Counts=new[]{1,1,1} },
                        new Chain { Name="empty-owned", Owned=true, Empty=true, Counts=new[]{1,1} }
                    })
                    {
                        try { await TestOneChain(macro, test); }
                        catch (Exception ex) { failed++; Console.WriteLine("ERROR " + test.Name + " " + ex.Message); }
                    }
                    Console.WriteLine("F10 CHAINS failed={0}/5", failed);
                    result = failed == 0 ? 0 : 1;
                }
                finally { Application.ExitThread(); }
            };
            Application.Run(macro);
        }
        return result;
    }
}

internal static class PopupChainTest
{
    [STAThread]
    private static int Main() { return MissingNoticeTest.RunChains(); }
}
