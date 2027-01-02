using System;
using System.Windows.Automation;

namespace PharmaAutoPhieu
{
    internal static class VoucherField
    {
        internal static MacroPoint Resolve(IntPtr main, MacroSettings settings)
        {
            if (settings.VoucherField != null && settings.VoucherField.Captured) return settings.VoucherField;
            var lookup = settings.Lookup;
            var screen = new Native.POINT(lookup.X, lookup.Y);
            if (!Native.ClientToScreen(main, ref screen)) throw Missing();
            IntPtr button = Native.WindowFromPoint(screen);
            Native.RECT bounds;
            if (button == main || Native.Root(button) != main || !Native.GetWindowRect(button, out bounds) ||
                bounds.R - bounds.L > 60 * Math.Max(96, lookup.Dpi) / 96) throw Missing();
            // The value control in the lookup is immediately left of its ellipsis button.
            var point = new Native.POINT(bounds.L - Math.Max(4, 8 * lookup.Dpi / 96), screen.Y);
            if (!Native.ScreenToClient(main, ref point)) throw Missing();
            return new MacroPoint { Captured = true, X = point.X, Y = point.Y, Width = lookup.Width,
                Height = lookup.Height, Dpi = lookup.Dpi };
        }

        internal static string Read(IntPtr main, MacroPoint point, Action check)
        {
            var pos = new Native.POINT(point.X, point.Y);
            Native.RECT client;
            if (!Native.GetClientRect(main, out client) || client.R != point.Width || client.B != point.Height ||
                (point.Dpi > 0 && Native.Dpi(main) != point.Dpi) || !Native.ClientToScreen(main, ref pos)) throw Missing();
            IntPtr field = Native.WindowFromPoint(pos);
            if (Native.Root(field) != main || Native.Pid(field) != Native.Pid(main)) throw Missing();
            string kind = Native.Class(field);
            string text;
            if (field != main && (kind.IndexOf("edit", StringComparison.OrdinalIgnoreCase) >= 0 ||
                kind.IndexOf("textbox", StringComparison.OrdinalIgnoreCase) >= 0 ||
                kind.IndexOf("combobox", StringComparison.OrdinalIgnoreCase) >= 0) && Native.TryText(field, out text))
                return text.Trim();
            return VoucherReader.Read("field", main, pos.X, pos.Y, check);
        }

        internal static string ReadAccessible(IntPtr main, int x, int y)
        {
            if (Native.Root(Native.WindowFromPoint(new Native.POINT(x, y))) != main) throw Missing();
            var element = AutomationElement.FromPoint(new System.Windows.Point(x, y));
            object pattern;
            if (element != null && element.Current.ProcessId == Native.Pid(main) &&
                (element.Current.ControlType == ControlType.Edit || element.Current.ControlType == ControlType.ComboBox) &&
                element.TryGetCurrentPattern(ValuePattern.Pattern, out pattern))
                return ((ValuePattern)pattern).Current.Value.Trim();
            throw Missing();
        }

        private static WorkflowException Missing()
        {
            return new WorkflowException("Chưa đọc được ô Số phiếu lĩnh. Bấm Ô SỐ PHIẾU LĨNH rồi chọn chính ô chứa giá trị trong ứng dụng.");
        }
    }
}
