using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace PharmaAutoPhieu
{
    internal enum DialogContext { Recovery, FptNotice, CloseVoucher, CloseEmptyVoucher, SaveSuccess }

    internal static class Native
    {
        internal delegate bool EnumProc(IntPtr hwnd, IntPtr data);
        [StructLayout(LayoutKind.Sequential)] internal struct POINT { public int X, Y; public POINT(int x, int y) { X = x; Y = y; } }
        [StructLayout(LayoutKind.Sequential)] internal struct RECT { public int L, T, R, B; }
        [StructLayout(LayoutKind.Sequential)] internal struct GUITHREADINFO
        { public int cbSize; public uint flags; public IntPtr active, focus, capture, menu, move, caret; public RECT rect; }
        [StructLayout(LayoutKind.Sequential)] internal struct KEYBDINPUT
        { public ushort vk, scan; public uint flags, time; public IntPtr extra; }
        [StructLayout(LayoutKind.Sequential)] internal struct MOUSEINPUT
        { public int dx, dy; public uint data, flags, time; public IntPtr extra; }
        [StructLayout(LayoutKind.Explicit)] internal struct INPUTUNION
        { [FieldOffset(0)] public KEYBDINPUT key; [FieldOffset(0)] public MOUSEINPUT mouse; }
        [StructLayout(LayoutKind.Sequential)] internal struct INPUT { public uint type; public INPUTUNION value; }

        [DllImport("user32.dll")] internal static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] internal static extern bool SetForegroundWindow(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
        [DllImport("user32.dll")] internal static extern IntPtr GetParent(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern IntPtr GetWindow(IntPtr hwnd, uint command);
        [DllImport("user32.dll")] internal static extern IntPtr WindowFromPoint(POINT point);
        [DllImport("user32.dll")] internal static extern bool GetCursorPos(out POINT point);
        [DllImport("user32.dll")] internal static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")] internal static extern bool GetClientRect(IntPtr hwnd, out RECT rect);
        [DllImport("user32.dll")] internal static extern bool GetWindowRect(IntPtr hwnd, out RECT rect);
        [DllImport("user32.dll")] internal static extern bool ClientToScreen(IntPtr hwnd, ref POINT point);
        [DllImport("user32.dll")] internal static extern bool ScreenToClient(IntPtr hwnd, ref POINT point);
        [DllImport("user32.dll")] internal static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern bool IsWindowEnabled(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongW", ExactSpelling = true)] internal static extern int GetWindowLong(IntPtr hwnd, int index);
        [DllImport("user32.dll")] internal static extern int GetDlgCtrlID(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
        [DllImport("user32.dll")] internal static extern bool GetGUIThreadInfo(uint thread, ref GUITHREADINFO data);
        [DllImport("user32.dll")] internal static extern bool EnumWindows(EnumProc callback, IntPtr data);
        [DllImport("user32.dll")] internal static extern int GetSystemMetrics(int index);
        [DllImport("user32.dll")] internal static extern bool SetWindowPos(IntPtr hwnd, IntPtr insertAfter, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll")] internal static extern bool EnumChildWindows(IntPtr hwnd, EnumProc callback, IntPtr data);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hwnd, StringBuilder text, int count);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd, StringBuilder text, int count);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern IntPtr SendMessageTimeout(IntPtr hwnd, uint msg, UIntPtr w, StringBuilder l, uint flags, uint timeout, out UIntPtr result);
        [DllImport("user32.dll", SetLastError = true)] internal static extern IntPtr SendMessageTimeout(IntPtr hwnd, uint msg, UIntPtr w, IntPtr l, uint flags, uint timeout, out UIntPtr result);
        [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", CharSet = CharSet.Unicode, SetLastError = true)] internal static extern IntPtr SendStringTimeout(IntPtr hwnd, uint msg, UIntPtr w, string l, uint flags, uint timeout, out UIntPtr result);
        [DllImport("user32.dll", SetLastError = true)] private static extern uint SendInput(uint count, INPUT[] input, int size);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);

        internal static IntPtr Root(IntPtr h) { return h == IntPtr.Zero ? IntPtr.Zero : GetAncestor(h, 2); }
        internal static uint Pid(IntPtr h) { uint p; GetWindowThreadProcessId(h, out p); return p; }
        internal static string ProcessName(IntPtr h)
        { using (var process = Process.GetProcessById((int)Pid(h))) return process.ProcessName; }
        internal static string Title(IntPtr h) { StringBuilder b = new StringBuilder(1024); GetWindowText(h, b, b.Capacity); return b.ToString(); }
        internal static string Class(IntPtr h) { StringBuilder b = new StringBuilder(256); GetClassName(h, b, b.Capacity); return b.ToString(); }
        internal static string Text(IntPtr h)
        {
            string text; return TryText(h, out text) ? text : "";
        }
        internal static bool TryText(IntPtr h, out string text)
        { return TryText(h, 400, out text); }

        internal static bool TryText(IntPtr h, uint timeoutMs, out string text)
        {
            StringBuilder b = new StringBuilder(4096); UIntPtr result;
            bool ok = SendMessageTimeout(h, 13, new UIntPtr((uint)b.Capacity), b, 2, timeoutMs, out result) != IntPtr.Zero;
            text = ok ? b.ToString() : ""; return ok;
        }
        internal static int Dpi(IntPtr h)
        {
            try { return (int)GetDpiForWindow(h); }
            catch (EntryPointNotFoundException) { using (Graphics g = Graphics.FromHwnd(h)) return (int)Math.Round(g.DpiX); }
        }
        internal static List<IntPtr> Children(IntPtr h)
        { return Children(h, 1500); }

        internal static List<IntPtr> Children(IntPtr h, int limit)
        {
            List<IntPtr> result = new List<IntPtr>();
            EnumChildWindows(h, delegate(IntPtr c, IntPtr d) { if (result.Count < limit) result.Add(c); return result.Count < limit; }, IntPtr.Zero);
            return result;
        }

        internal static bool TryDismissDialog(IntPtr window, uint pid, IntPtr main, Action check,
            DialogContext context, out bool operationFailure, out bool operationCanceled, out string detail)
        {
            operationFailure = false;
            operationCanceled = false;
            detail = "Chờ đóng thông báo FPT.";
            check();
            if (!OwnedBy(window, main, pid) || !IsWindowVisible(window) ||
                !IsWindowEnabled(window) || Root(GetForegroundWindow()) != window) return false;
            bool emptyVoucher = context == DialogContext.CloseEmptyVoucher;
            var labels = new List<string>();
            var buttons = new List<KeyValuePair<IntPtr, string>>();
            var children = Children(window, 129);
            if (children.Count >= 129) return false;
            Stopwatch reading = Stopwatch.StartNew();
            bool hasInput = false;
            foreach (IntPtr child in children)
            {
                check();
                if (reading.ElapsedMilliseconds >= 1800) return false;
                if (!IsWindowVisible(child) || Pid(child) != pid || Root(child) != window) continue;
                string kind = Class(child);
                bool button = kind.IndexOf("button", StringComparison.OrdinalIgnoreCase) >= 0;
                bool label = SaveNotice.IsLabel(kind);
                hasInput |= kind.IndexOf("edit", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    kind.IndexOf("combobox", StringComparison.OrdinalIgnoreCase) >= 0;
                if ((!button || !IsWindowEnabled(child)) && !label) continue;
                string value;
                if (!TryText(child, 80, out value)) return false;
                if (button && IsWindowEnabled(child)) buttons.Add(new KeyValuePair<IntPtr, string>(child, value));
                else if (label && !String.IsNullOrWhiteSpace(value)) labels.Add(value);
            }
            string[] choices = buttons.Select(button => button.Value).ToArray();
            operationFailure = !hasInput && RecoveryRules.IsOperationFailure(labels);
            Func<string, bool> select = RecoveryRules.IsCancel;
            if ((emptyVoucher || context == DialogContext.CloseVoucher || context == DialogContext.FptNotice) &&
                (hasInput || RecoveryRules.IsDestructivePrompt(Title(window), labels)))
            {
                // Do not submit an input form or agree to deletion/overwrite.
                check();
                if (!OwnedBy(window, main, pid) || Root(GetForegroundWindow()) != window || !IsWindowEnabled(window))
                    throw new WorkflowException("FPT đã chuyển cửa sổ.");
                Press(27, false);
                operationCanceled = true;
                detail = "Đã gửi Esc để thoát hộp thoại khác của FPT.";
                return true;
            }
            if (context != DialogContext.SaveSuccess && context != DialogContext.Recovery &&
                choices.Any(RecoveryRules.IsNo) && buttons.Any(b => RecoveryRules.IsYes(b.Value) && b.Key == Focus()))
                return false; // Let Enter activate the focused Yes.
            if (emptyVoucher)
            {
                // The operator chooses Yes for an empty draft regardless of FPT's wording.
                select = RecoveryRules.IsYes;
            }
            else if (context == DialogContext.SaveSuccess)
            {
                if (hasInput || labels.Count == 0 || !labels.All(SaveNoticeRules.Matches) ||
                    !RecoveryRules.CanAcknowledge(Title(window), labels, choices)) return false;
                select = RecoveryRules.IsOk;
            }
            else if (context == DialogContext.CloseVoucher && !hasInput && RecoveryRules.CanConfirmDiscard(labels, choices, Title(window)))
                select = RecoveryRules.IsYes;
            else if (context == DialogContext.CloseVoucher && !hasInput && RecoveryRules.CanDiscardChanges(labels, choices, Title(window)))
                select = RecoveryRules.IsNo;
            else if (context == DialogContext.CloseVoucher)
                return false; // Use the ordinary Ctrl+W → Enter sequence.
            else if (!choices.Any(RecoveryRules.IsCancel))
            {
                if (choices.Any(RecoveryRules.IsClose)) select = RecoveryRules.IsClose;
                else if (!hasInput && RecoveryRules.CanAcknowledge(Title(window), labels, choices)) select = RecoveryRules.IsOk;
                else return false;
            }
            var targets = buttons.Where(button => select(button.Value)).ToArray();
            if (targets.Length != 1) return false;
            IntPtr target = targets[0].Key;
            check();
            if (Root(GetForegroundWindow()) != window || !OwnedBy(window, main, pid) ||
                !IsWindowEnabled(window) || Root(target) != window || Pid(target) != pid ||
                !IsWindowVisible(target) || !IsWindowEnabled(target)) return false;
            UIntPtr answer;
            bool accepted = SendMessageTimeout(target, 0x00f5, UIntPtr.Zero, IntPtr.Zero, 2, 250, out answer) != IntPtr.Zero; // BM_CLICK
            operationCanceled = RecoveryRules.IsCancel(targets[0].Value) || RecoveryRules.IsClose(targets[0].Value) ||
                RecoveryRules.IsYes(targets[0].Value) || RecoveryRules.IsNo(targets[0].Value);
            detail = "Đã chọn " + RecoveryRules.Normalize(targets[0].Value) + " trên hộp thoại FPT.";
            if (!accepted) detail = "Đã yêu cầu đóng hộp thoại; FPT chưa phản hồi.";
            if (context == DialogContext.SaveSuccess)
            {
                var closing = Stopwatch.StartNew();
                while (OwnedBy(window, main, pid) && IsWindowVisible(window))
                {
                    check();
                    if (closing.ElapsedMilliseconds >= 1200)
                        throw new TimeoutException("Thông báo lưu vẫn còn mở; chưa ghi nhận xác nhận.");
                    System.Threading.Thread.Sleep(25);
                }
                if (!accepted) throw new TimeoutException("Chưa xác minh được thao tác đóng thông báo lưu.");
            }
            return true;
        }

        internal static bool OwnedBy(IntPtr window, IntPtr main, uint pid)
        {
            if (window == IntPtr.Zero || window == main || main == IntPtr.Zero || pid == 0) return false;
            for (int depth = 0; depth < 8 && window != IntPtr.Zero && Pid(window) == pid; depth++)
            {
                window = GetWindow(window, 4); // GW_OWNER
                if (window == main) return Pid(main) == pid;
            }
            return false;
        }

        internal static bool HasOwnedDialog(IntPtr main, uint pid, HashSet<IntPtr> oldReports)
        {
            bool found = false;
            bool scanned = EnumWindows(delegate(IntPtr window, IntPtr unused)
            {
                if (IsWindowVisible(window) && OwnedBy(window, main, pid) &&
                    (oldReports == null || !oldReports.Contains(window)))
                    found = true;
                return !found;
            }, IntPtr.Zero);
            return found || !scanned;
        }

        internal static bool TryAcknowledgeSaveSuccess(IntPtr window, uint pid, IntPtr main, Action check, out string detail)
        {
            bool network;
            bool canceled;
            return TryDismissDialog(window, pid, main, check, DialogContext.SaveSuccess, out network, out canceled, out detail);
        }
        internal static IntPtr Focus()
        {
            GUITHREADINFO g = new GUITHREADINFO(); g.cbSize = Marshal.SizeOf(typeof(GUITHREADINFO));
            return GetGUIThreadInfo(0, ref g) ? g.focus : IntPtr.Zero;
        }
        private static INPUT Key(ushort key, bool up, bool unicode)
        {
            INPUT i = new INPUT(); i.type = 1;
            i.value.key.vk = unicode ? (ushort)0 : key; i.value.key.scan = unicode ? key : (ushort)0;
            i.value.key.flags = (up ? 2u : 0u) | (unicode ? 4u : 0u); return i;
        }
        private static void Input(INPUT[] events)
        {
            if (SendInput((uint)events.Length, events, Marshal.SizeOf(typeof(INPUT))) != events.Length)
                throw new WorkflowException("Windows không nhận đủ thao tác. Kiểm tra quyền chạy của FPT và công cụ; chưa tiếp tục lượt này.");
        }
        internal static void CheckModifiers()
        {
            foreach (int key in new int[] { 16, 17, 18, 91, 92 })
                if ((GetAsyncKeyState(key) & 0x8000) != 0)
                    throw new WorkflowException("Đang giữ Ctrl / Alt / Shift / Windows. Hãy thả phím rồi chạy lại từ trạng thái đã kiểm tra.");
        }
        internal static void Press(ushort key, bool ctrl)
        { PressWithModifier(key, ctrl ? (ushort)17 : (ushort)0); }
        internal static void PressAlt(ushort key)
        { PressWithModifier(key, 18); }
        private static void PressWithModifier(ushort key, ushort modifier)
        {
            CheckModifiers();
            if (modifier == 0)
                Input(new INPUT[] { Key(key, false, false), Key(key, true, false) });
            else
                Input(new INPUT[] { Key(modifier, false, false), Key(key, false, false), Key(key, true, false), Key(modifier, true, false) });
        }
        internal static void Unicode(string text)
        {
            CheckModifiers(); List<INPUT> events = new List<INPUT>();
            foreach (char c in text) { events.Add(Key(c, false, true)); events.Add(Key(c, true, true)); }
            if (events.Count > 0) Input(events.ToArray());
        }
        internal static void LeftClick(int holdMs = 0)
        {
            CheckModifiers();
            INPUT down = new INPUT(); down.type = 0; down.value.mouse.flags = 2;
            INPUT up = new INPUT(); up.type = 0; up.value.mouse.flags = 4;
            if (holdMs <= 0) { Input(new INPUT[] { down, up }); return; }
            Input(new INPUT[] { down });
            try { System.Threading.Thread.Sleep(holdMs); }
            finally { Input(new INPUT[] { up }); }
        }
    }
}
