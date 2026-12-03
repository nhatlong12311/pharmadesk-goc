using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;

namespace PharmaAutoPhieu
{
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
        internal static string ProcessName(IntPtr h) { return Process.GetProcessById((int)Pid(h)).ProcessName; }
        internal static string Title(IntPtr h) { StringBuilder b = new StringBuilder(1024); GetWindowText(h, b, b.Capacity); return b.ToString(); }
        internal static string Class(IntPtr h) { StringBuilder b = new StringBuilder(256); GetClassName(h, b, b.Capacity); return b.ToString(); }
        internal static string Text(IntPtr h)
        {
            string text; return TryText(h, out text) ? text : "";
        }
        internal static bool TryText(IntPtr h, out string text)
        {
            StringBuilder b = new StringBuilder(4096); UIntPtr result;
            bool ok = SendMessageTimeout(h, 13, new UIntPtr((uint)b.Capacity), b, 2, 400, out result) != IntPtr.Zero;
            text = ok ? b.ToString() : ""; return ok;
        }
        internal static int Dpi(IntPtr h)
        {
            try { return (int)GetDpiForWindow(h); }
            catch (EntryPointNotFoundException) { using (Graphics g = Graphics.FromHwnd(h)) return (int)Math.Round(g.DpiX); }
        }
        internal static List<IntPtr> Children(IntPtr h)
        {
            List<IntPtr> result = new List<IntPtr>();
            EnumChildWindows(h, delegate(IntPtr c, IntPtr d) { if (result.Count < 1500) result.Add(c); return result.Count < 1500; }, IntPtr.Zero);
            return result;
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
                throw new WorkflowException("Windows không nhận đủ thao tác. Kiểm tra quyền chạy của FPT và công cụ; lượt này đã dừng.");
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
