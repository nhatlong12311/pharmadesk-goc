using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace PharmaAutoPhieu
{
    internal static class SaveNoticeRules
    {
        private static readonly Regex Success = new Regex(
            @"^(?:(?:đã )?lưu(?: (?:dữ liệu|phiếu(?: xuất(?: dược)?| lĩnh)?))? thành công|(?:voucher|record) saved successfully)[.!]?$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool Matches(string text)
        { return text != null && Success.IsMatch(Regex.Replace(text.Trim(), @"\s+", " ")); }
    }

    // Only labels with a defined, non-confirming meaning are eligible for recovery.
    internal static class RecoveryRules
    {
        private static readonly Regex NetworkFailure = new Regex(
            @"(?:mất kết nối|lỗi kết nối|không (?:thể )?kết nối|kết nối[^\r\n]*(?:thất bại|bị (?:ngắt|đóng))|lỗi mạng|network (?:error|failure|unavailable)|connection[^\r\n]*(?:failed|failure|lost|closed|broken)|(?:cannot|unable to|could not) connect|timed? out|timeout|server[^\r\n]*unavailable|transport-level error)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex SaveChanges = new Regex(
            @"(?:save (?:the )?changes|lưu[^\r\n]*(?:thay đổi|dữ liệu)|(?:thay đổi|dữ liệu)[^\r\n]*lưu)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static string Normalize(string text)
        { return Regex.Replace((text ?? "").Replace("&", "").Trim(), @"\s+", " "); }

        private static bool OneOf(string text, params string[] values)
        { return values.Any(value => String.Equals(Normalize(text), value, StringComparison.OrdinalIgnoreCase)); }

        internal static bool IsCancel(string label)
        { return OneOf(label, "Cancel", "Hủy", "Huỷ"); }

        internal static bool IsClose(string label)
        { return OneOf(label, "Close", "Đóng"); }

        internal static bool IsOk(string label)
        { return OneOf(label, "OK"); }

        internal static bool IsNo(string label)
        { return OneOf(label, "No", "Không"); }

        internal static bool IsYes(string label)
        { return OneOf(label, "Yes", "Có"); }

        internal static bool IsNetworkFailure(IEnumerable<string> labels)
        { return labels.Any(label => NetworkFailure.IsMatch(Normalize(label))); }

        internal static bool CanAcknowledge(string title, IEnumerable<string> labels, IEnumerable<string> buttons)
        {
            string[] text = labels.Select(Normalize).Where(value => value.Length > 0).ToArray();
            string[] choices = buttons.Select(Normalize).ToArray();
            if (choices.Length != 1 || !IsOk(choices[0])) return false;
            return (text.Length > 0 && text.All(SaveNoticeRules.Matches)) ||
                RptCompletionRules.IsAcknowledgement(title, text, choices) || IsNetworkFailure(text);
        }

        internal static bool CanDiscardChanges(IEnumerable<string> labels, IEnumerable<string> buttons)
        {
            string[] choices = buttons.Select(Normalize).ToArray();
            return labels.Any(label => SaveChanges.IsMatch(Normalize(label))) &&
                choices.Any(IsNo) && choices.Any(value => OneOf(value, "Yes", "Có")) &&
                choices.All(value => IsNo(value) || OneOf(value, "Yes", "Có") || IsCancel(value));
        }

        internal static bool CanConfirmDiscard(IEnumerable<string> labels, IEnumerable<string> buttons)
        {
            string[] text = labels.Select(Normalize).Where(value => value.Length > 0).ToArray();
            string[] choices = buttons.Select(Normalize).ToArray();
            return text.Length == 1 &&
                String.Equals(text[0].TrimEnd('?', '.', '!'), "Bạn có muốn bỏ qua hay không", StringComparison.OrdinalIgnoreCase) &&
                choices.Any(IsYes) && choices.Any(IsNo) &&
                choices.All(value => IsNo(value) || IsYes(value) || IsCancel(value));
        }
    }

    // Keep quarantined work visible even if the user stops and starts a new run.
    internal static class PendingWork
    {
        private sealed class Entry
        {
            internal Func<bool> Running;
            internal Action Cancel;
        }
        private static readonly object sync = new object();
        private static readonly List<Entry> entries = new List<Entry>();

        internal static void Register(Func<bool> running, Action cancel)
        {
            lock (sync) entries.Add(new Entry { Running = running, Cancel = cancel });
        }

        internal static bool HasRunning
        {
            get
            {
                lock (sync)
                {
                    entries.RemoveAll(entry => !entry.Running());
                    return entries.Count > 0;
                }
            }
        }

        internal static void CancelAll()
        {
            Entry[] active;
            lock (sync) active = entries.Where(entry => entry.Running()).ToArray();
            foreach (Entry entry in active) entry.Cancel();
        }
    }

    // A timeout cancels future actions but retains the original task. Callers must
    // quarantine it until IsRunning is false, including a provider blocked in UIA.
    internal sealed class PendingOperation<T>
    {
        private readonly CancellationTokenSource cancellation = new CancellationTokenSource();
        private readonly Task<T> task;

        internal PendingOperation(Func<Action, T> work, Action checkSession)
        {
            Action check = () => { checkSession(); cancellation.Token.ThrowIfCancellationRequested(); };
            task = Task.Factory.StartNew(() =>
            {
                check();
                T result = work(check);
                check();
                return result;
            }, CancellationToken.None, TaskCreationOptions.None, TaskScheduler.Default);
            PendingWork.Register(() => IsRunning, Cancel);
        }

        internal bool IsRunning { get { return !task.IsCompleted; } }
        internal bool IsSuccessful { get { return task.Status == TaskStatus.RanToCompletion; } }
        internal T Result { get { return task.Result; } }
        internal void Cancel() { cancellation.Cancel(); }

        internal T Wait(Action checkSession, int timeoutMs, string message)
        {
            Stopwatch watch = Stopwatch.StartNew();
            try
            {
                while (!task.IsCompleted)
                {
                    checkSession();
                    if (watch.ElapsedMilliseconds >= timeoutMs)
                    {
                        Cancel();
                        throw new TimeoutException(message);
                    }
                    Thread.Sleep(25);
                }
                checkSession();
                if (task.IsCanceled) throw new TimeoutException(message);
                if (task.IsFaulted)
                {
                    Exception error = task.Exception.GetBaseException();
                    // Internal operation cancellation is a recoverable timeout.
                    if (error is OperationCanceledException) throw new TimeoutException(message, error);
                    throw error;
                }
                return task.Result;
            }
            catch (OperationCanceledException)
            {
                Cancel();
                throw;
            }
        }
    }
}
