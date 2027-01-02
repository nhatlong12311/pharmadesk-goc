using System;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Threading.Tasks;

namespace PharmaAutoPhieu
{
    // A UIA / MSAA provider can block inside Windows even after cancellation.
    // Isolate only these reads, never any keyboard, save or Crystal operations.
    internal static class VoucherReader
    {
        internal const string Switch = "--read-voucher";
        private const int TimeoutMs = 3500;

        internal static string Read(string kind, IntPtr window, long first, long second, Action check)
        {
            string args = String.Format(CultureInfo.InvariantCulture, "{0} {1} {2} {3} {4} {5}",
                Switch, kind, window.ToInt64(), Native.Pid(window), first, second);
            return Run(new ProcessStartInfo(typeof(VoucherReader).Assembly.Location, args), check, TimeoutMs);
        }

        internal static string Run(ProcessStartInfo info, Action check, int timeoutMs)
        {
            info.UseShellExecute = false;
            info.CreateNoWindow = true;
            info.RedirectStandardOutput = true;
            info.StandardOutputEncoding = Encoding.UTF8;
            check();
            var elapsed = Stopwatch.StartNew();
            using (Process reader = Process.Start(info))
            {
                try
                {
                    // Drain larger lists while the worker runs so a full pipe cannot block it.
                    var output = reader.StandardOutput.ReadToEndAsync();
                    while (!reader.WaitForExit(25))
                    {
                        check();
                        if (elapsed.ElapsedMilliseconds >= timeoutMs)
                            throw new TimeoutException("Ứng dụng chưa trả mã phiếu trong thời gian chờ.");
                    }
                    check();
                    if (reader.ExitCode != 0) throw new WorkflowException("Không đọc được mã phiếu trong ứng dụng.");
                    string reply = output.GetAwaiter().GetResult();
                    if (!reply.StartsWith("OK:", StringComparison.Ordinal))
                        throw new WorkflowException("Thiếu kết quả đọc mã phiếu.");
                    return reply.Substring(3);
                }
                finally
                {
                    // Terminate only our own disposable reader on timeout or F12.
                    if (!reader.HasExited)
                    {
                        try { reader.Kill(); }
                        catch (InvalidOperationException) { } // Exited between the two calls.
                    }
                }
            }
        }

        internal static int ReadChild(string[] args)
        {
            if (args.Length != 6 || !Console.IsOutputRedirected) return 1;
            try
            {
                IntPtr target = new IntPtr(Int64.Parse(args[2], CultureInfo.InvariantCulture));
                uint pid = UInt32.Parse(args[3], CultureInfo.InvariantCulture);
                long first = Int64.Parse(args[4], CultureInfo.InvariantCulture);
                long second = Int64.Parse(args[5], CultureInfo.InvariantCulture);
                if (pid == 0 || Native.Pid(target) != pid || Native.Root(Native.GetForegroundWindow()) != target) return 1;

                // UI Automation runs in a multithreaded apartment.
                string value = Task.Run(() =>
                {
                    if (args[1] == "field") return VoucherField.ReadAccessible(target, checked((int)first), checked((int)second));
                    if (args[1] == "grid" || args[1] == "rows" || args[1] == "focused")
                        return LookupVoucher.Read(target, new IntPtr(first), args[1]);
                    throw new ArgumentException();
                }).GetAwaiter().GetResult();
                if (Native.Pid(target) != pid || Native.Root(Native.GetForegroundWindow()) != target) return 1;
                byte[] bytes = Encoding.UTF8.GetBytes("OK:" + value);
                if (bytes.Length > (args[1] == "rows" ? 4 * 1024 * 1024 : 1024)) return 1;
                using (var output = Console.OpenStandardOutput()) output.Write(bytes, 0, bytes.Length);
                return 0;
            }
            catch (Exception) { return 1; }
        }
    }
}
