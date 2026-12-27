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
        // Whole informational messages only. A failure followed by a question is a different dialog.
        private static readonly Regex OperationFailure = new Regex(
            @"^(?:mất kết nối(?: mạng| (?:với |đến )?máy chủ)?|lỗi (?:kết nối|mạng|hệ thống)|" +
            @"(?:không (?:thể )?kết nối|kết nối (?:bị (?:ngắt|đóng)|thất bại))(?: (?:với |đến |tới )?máy chủ)?|" +
            @"kết nối (?:đến |tới )?máy chủ thất bại|lỗi (?:khi )?lưu(?: phiếu| dữ liệu)?|" +
            @"không (?:thể )?lưu (?:được )?(?:phiếu|dữ liệu)|lưu (?:phiếu |dữ liệu )?thất bại|" +
            @"(?:a )?network (?:error(?: occurred)?|failure|unavailable)|(?:the )?connection (?:was |is )?(?:lost|closed|broken|timed out|failed)|" +
            @"(?:cannot|unable to|could not) connect(?: to (?:the )?(?:remote )?server)?|" +
            @"(?:request |operation |execution )?timed? out|(?:execution )?timeout(?: expired)?|(?:the )?server (?:is )?unavailable|" +
            @"(?:a )?transport-level error(?: has occurred when receiving results from the server)?|" +
            @"save failed|failed to save (?:the )?(?:voucher|record)|(?:a )?system error(?: occurred)?)[.!]?$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex SaveChanges = new Regex(
            @"^(?:(?:do you want to )?save (?:the )?changes|(?:bạn có muốn )?lưu (?:lại )?(?:dữ liệu|(?:các |những )?thay đổi)(?: (?:hay )?không)?)[?.!]?$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex DangerousTitle = new Regex(
            @"(?:[?]|\b(?:discard|thay đổi|confirm|xác nhận)\b)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex DestructiveTitle = new Regex(
            @"\b(?:xóa|xoá|delete|ghi đè|overwrite|hủy phiếu|huỷ phiếu)\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool IsDestructivePrompt(string title, IEnumerable<string> labels)
        {
            return DestructiveTitle.IsMatch(title ?? "") || labels.Any(label => DestructiveTitle.IsMatch(Normalize(label)));
        }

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

        internal static bool IsOperationFailure(IEnumerable<string> labels)
        {
            string[] text = labels.Select(Normalize).Where(label => label.Length > 0).ToArray();
            return text.Length > 0 && text.All(label => OperationFailure.IsMatch(label));
        }

        internal static bool CanAcknowledge(string title, IEnumerable<string> labels, IEnumerable<string> buttons)
        {
            string[] text = labels.Select(Normalize).Where(value => value.Length > 0).ToArray();
            string[] choices = buttons.Select(Normalize).ToArray();
            if (DestructiveTitle.IsMatch(title ?? "") || DangerousTitle.IsMatch(title ?? "") || choices.Length != 1 || !IsOk(choices[0])) return false;
            return (text.Length > 0 && text.All(SaveNoticeRules.Matches)) ||
                (text.Length == 1 && RptCompletionRules.IsAcknowledgement(title, text, choices)) || IsOperationFailure(text);
        }

        internal static bool CanDiscardChanges(IEnumerable<string> labels, IEnumerable<string> buttons, string title = "")
        {
            string[] choices = buttons.Select(Normalize).ToArray();
            return !DestructiveTitle.IsMatch(title) && labels.Count() == 1 && labels.All(label => SaveChanges.IsMatch(Normalize(label))) &&
                choices.Any(IsNo) && choices.Any(value => OneOf(value, "Yes", "Có")) &&
                choices.All(value => IsNo(value) || OneOf(value, "Yes", "Có") || IsCancel(value));
        }

        internal static bool CanConfirmDiscard(IEnumerable<string> labels, IEnumerable<string> buttons, string title = "")
        {
            string[] text = labels.Select(Normalize).Where(value => value.Length > 0).ToArray();
            string[] choices = buttons.Select(Normalize).ToArray();
            return !DestructiveTitle.IsMatch(title) && text.Length == 1 &&
                String.Equals(text[0].TrimEnd('?', '.', '!'), "Bạn có muốn bỏ qua hay không", StringComparison.OrdinalIgnoreCase) &&
                choices.Any(IsYes) && choices.Any(IsNo) &&
                choices.All(value => IsNo(value) || IsYes(value) || IsCancel(value));
        }
    }

    internal static class SaveRecovery
    {
        internal static bool CanRebind(RecoveryPhase phase, bool exportRpt, bool pendingWork)
        {
            return !pendingWork && (phase == RecoveryPhase.BeforeSave ||
                (phase == RecoveryPhase.SavePending && !exportRpt));
        }

        // Called only after the original or verified replacement main window has settled.
        internal static RecoveryOutcome OnStableMain(bool exportRpt, bool reserved, bool failed,
            bool dispatched, bool confirmed)
        {
            if (!exportRpt || !reserved || failed || (!dispatched && !confirmed))
                return RecoveryOutcome.SkipVoucher;
            return RecoveryOutcome.Ready;
        }

        internal static string FindUnsent(HashSet<string> sent, Func<string> read, Action next)
        {
            var visited = new HashSet<string>(sent.Comparer);
            while (true)
            {
                string code = read();
                if (String.IsNullOrWhiteSpace(code))
                    throw new InvalidOperationException("Chưa đọc được mã dòng đang chọn. Chờ trước khi chọn phiếu.");
                if (!sent.Contains(code)) return code;
                if (!visited.Add(code))
                    throw new InvalidOperationException("Chưa có dòng kế tiếp sau phiếu đã thử lưu " + code + ". Chờ danh sách thay đổi.");
                next();
            }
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
