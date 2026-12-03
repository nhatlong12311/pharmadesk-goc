using System;
using System.Diagnostics;
using System.Text.RegularExpressions;
using System.Threading;

namespace PharmaAutoPhieu
{
    internal sealed class PostSaveReadiness
    {
        private const int MinimumMs = 1500;
        private const int StableMs = 350;
        private readonly int settleMs;
        private long readySince = -1;

        internal PostSaveReadiness(int stepDelayMs)
        {
            settleMs = Math.Max(MinimumMs, stepDelayMs * 4);
        }

        internal bool Observe(long elapsedMs, bool ready)
        {
            if (!ready)
            {
                readySince = -1;
                return false;
            }
            if (readySince < 0) readySince = elapsedMs;
            return elapsedMs >= settleMs && elapsedMs - readySince >= StableMs;
        }
    }

    internal static class ReportPreviewWait
    {
        private static readonly Regex Title = new Regex(
            @"\[\s*BCDP_021\s*(?:\]|[-–—]\s*)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool MatchesTitle(string title)
        {
            return !String.IsNullOrEmpty(title) && Title.IsMatch(title);
        }

        internal static bool IsExportToolbarPoint(int x, int y, int width, int height, int dpi)
        {
            if (dpi <= 0 || x < 0 || y < 0 || x >= width || y >= height) return false;
            // The Export icon is the first button in the Crystal Reports toolbar.
            return x <= (28L * dpi + 95) / 96 && y <= (32L * dpi + 95) / 96;
        }

        internal static IntPtr ForForeground(Func<IntPtr> readForeground, Predicate<IntPtr> isExpected,
            Action checkCancel, int timeoutMs, Func<IntPtr, string> describe,
            string failure = "Chưa thấy Xem trước BCDP_021 sau Ctrl+M.")
        {
            Stopwatch elapsed = Stopwatch.StartNew();
            IntPtr lastVisible = IntPtr.Zero;
            do
            {
                checkCancel();
                IntPtr active = readForeground();
                if (active != IntPtr.Zero)
                {
                    lastVisible = active;
                    if (isExpected(active)) return active;
                }
                Thread.Sleep(25);
            } while (elapsed.ElapsedMilliseconds < timeoutMs);
            throw new TimeoutException(failure + " Cửa sổ gần nhất: " + describe(lastVisible) + ".");
        }
    }
}
