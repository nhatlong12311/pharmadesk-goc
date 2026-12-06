using System;
using System.Collections.Generic;

namespace PharmaAutoPhieu
{
    internal static class SaveNotice
    {
        internal static bool Matches(string text)
        {
            return SaveNoticeRules.Matches(text);
        }

        internal static HashSet<IntPtr> ReadStatus(IntPtr main, Action check)
        {
            var matched = new HashSet<IntPtr>();
            foreach (var child in Native.Children(main))
            {
                check();
                if (!Native.IsWindowVisible(child) || Native.Root(child) != main) continue;
                string kind = Native.Class(child);
                if (!IsLabel(kind) && kind.IndexOf("statusbar", StringComparison.OrdinalIgnoreCase) < 0) continue;
                string value;
                if (Native.TryText(child, out value) && Matches(value)) matched.Add(child);
            }
            return matched;
        }

        internal static bool IsSuccessDialog(IntPtr window, uint pid)
        {
            bool recognized = false;
            int buttons = 0;
            foreach (var child in Native.Children(window))
            {
                if (Native.Root(child) != window || Native.Pid(child) != pid || !Native.IsWindowVisible(child)) continue;
                string kind = Native.Class(child);
                string value;
                if (kind.IndexOf("button", StringComparison.OrdinalIgnoreCase) >= 0 && Native.IsWindowEnabled(child))
                {
                    if (!Native.TryText(child, out value) || !String.Equals(value.Replace("&", "").Trim(), "OK", StringComparison.OrdinalIgnoreCase)) return false;
                    buttons++;
                }
                else if (IsLabel(kind))
                {
                    if (!Native.TryText(child, out value)) return false;
                    if (String.IsNullOrWhiteSpace(value)) continue;
                    if (!Matches(value)) return false;
                    recognized = true;
                }
            }
            return recognized && buttons == 1;
        }

        internal static bool IsLabel(string kind)
        {
            return String.Equals(kind, "Static", StringComparison.OrdinalIgnoreCase) ||
                kind.StartsWith("WindowsForms10.STATIC.", StringComparison.OrdinalIgnoreCase) ||
                kind.IndexOf("Label", StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
