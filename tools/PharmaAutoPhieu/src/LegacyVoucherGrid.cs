using System;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Accessibility;

namespace PharmaAutoPhieu
{
    // Older grids expose the focused row and cell values through MSAA instead of UI Automation.
    internal static class LegacyVoucherGrid
    {
        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid,
            [MarshalAs(UnmanagedType.Interface)] out IAccessible result);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleChildren(IAccessible parent, int start, int count,
            [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 2)] object[] children, out int obtained);

        [DllImport("oleacc.dll")]
        private static extern int WindowFromAccessibleObject(IAccessible obj, out IntPtr window);

        internal static VoucherRow Read(IntPtr dialog)
        {
            IntPtr focus = Native.Focus();
            if (focus == IntPtr.Zero || Native.Root(focus) != dialog) throw VoucherRow.Unreadable();
            try
            {
                var iid = typeof(IAccessible).GUID;
                IAccessible node;
                if (AccessibleObjectFromWindow(focus, 0xFFFFFFFC, ref iid, out node) < 0 || node == null)
                    throw VoucherRow.Unreadable(); // OBJID_CLIENT
                bool hasFocus = false;
                for (int depth = 0; depth < 20; depth++)
                {
                    object child = node.accFocus;
                    if (child == null) break;
                    hasFocus = true;
                    if (child is int && (int)child == 0) break; // CHILDID_SELF
                    var next = child as IAccessible;
                    if (next == null && child is int) next = node.get_accChild(child) as IAccessible;
                    if (next == null || Object.ReferenceEquals(next, node)) break;
                    node = next;
                }
                if (!hasFocus && (Convert.ToInt32(node.get_accState(0)) & 4) == 0) throw VoucherRow.Unreadable();
                for (int depth = 0; node != null && depth < 20; depth++, node = node.accParent as IAccessible)
                {
                    IntPtr window;
                    if (WindowFromAccessibleObject(node, out window) < 0 || Native.Root(window) != dialog) break;
                    if (Convert.ToInt32(node.get_accRole(0)) == 0x1C) return ReadRow(node); // ROLE_SYSTEM_ROW
                }
            }
            catch (COMException) { }
            catch (NotImplementedException) { }
            catch (ArgumentException) { }
            throw VoucherRow.Unreadable();
        }

        private static VoucherRow ReadRow(IAccessible row)
        {
            int count = row.accChildCount, obtained;
            if (count < 2 || count > 256) throw VoucherRow.Unreadable();
            var children = new object[count];
            if (AccessibleChildren(row, 0, count, children, out obtained) < 0 || obtained != count)
                throw VoucherRow.Unreadable();
            string number = null, department = null;
            for (int i = 0; i < obtained; i++)
            {
                var child = children[i] as IAccessible;
                object id = child == null ? children[i] : 0;
                if (id == null) continue;
                var owner = child ?? row;
                if (Convert.ToInt32(owner.get_accRole(id)) != 0x1D) continue; // ROLE_SYSTEM_CELL
                string header = Regex.Replace(owner.get_accName(id) ?? "", @"\s+(?:row|dòng|hàng)\s+\d+$", "",
                    RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);
                if (VoucherRow.Same(header, "Số chứng từ"))
                {
                    if (number != null) throw VoucherRow.Unreadable();
                    number = owner.get_accValue(id) ?? "";
                }
                if (VoucherRow.Same(header, "Nơi lĩnh"))
                {
                    if (department != null) throw VoucherRow.Unreadable();
                    department = owner.get_accValue(id) ?? "";
                }
            }
            return new VoucherRow(number, department);
        }
    }
}
