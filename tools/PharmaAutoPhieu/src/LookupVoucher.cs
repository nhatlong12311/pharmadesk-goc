using System;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Accessibility;

namespace PharmaAutoPhieu
{
    // Older grids expose the focused row and cell values through MSAA instead of UI Automation.
    internal static class LookupVoucher
    {
        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid,
            [MarshalAs(UnmanagedType.Interface)] out IAccessible result);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleChildren(IAccessible parent, int start, int count,
            [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 2)] object[] children, out int obtained);

        [DllImport("oleacc.dll")]
        private static extern int WindowFromAccessibleObject(IAccessible obj, out IntPtr window);

        internal static string Read(IntPtr dialog, IntPtr focus)
        {
            if (focus == IntPtr.Zero || Native.Focus() != focus || Native.Root(focus) != dialog ||
                Native.Root(Native.GetForegroundWindow()) != dialog) throw Unreadable();
            try
            {
                var iid = typeof(IAccessible).GUID;
                IAccessible node;
                if (AccessibleObjectFromWindow(focus, 0xFFFFFFFC, ref iid, out node) < 0 || node == null)
                    throw Unreadable(); // OBJID_CLIENT
                int role = Convert.ToInt32(node.get_accRole(0));
                if (role != 0x18 && role != 0x21) throw Unreadable(); // TABLE or LIST, never an active editor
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
                if (!hasFocus && (Convert.ToInt32(node.get_accState(0)) & 4) == 0) throw Unreadable();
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
            throw Unreadable();
        }

        private static string ReadRow(IAccessible row)
        {
            int count = row.accChildCount, obtained;
            if (count < 1 || count > 256) throw Unreadable();
            var children = new object[count];
            if (AccessibleChildren(row, 0, count, children, out obtained) < 0 || obtained != count)
                throw Unreadable();
            string number = null;
            for (int i = 0; i < obtained; i++)
            {
                var child = children[i] as IAccessible;
                object id = child == null ? children[i] : 0;
                if (id == null) continue;
                var owner = child ?? row;
                if (Convert.ToInt32(owner.get_accRole(id)) != 0x1D) continue; // ROLE_SYSTEM_CELL
                string header = Regex.Replace(owner.get_accName(id) ?? "", @"\s+(?:row|dòng|hàng)\s+\d+$", "",
                    RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);
                if (String.Equals(header.Trim(), "Số chứng từ", StringComparison.OrdinalIgnoreCase) ||
                    String.Equals(header.Trim(), "Số phiếu lĩnh", StringComparison.OrdinalIgnoreCase))
                {
                    if (number != null) throw Unreadable();
                    number = (owner.get_accValue(id) ?? "").Trim();
                }
            }
            if (String.IsNullOrEmpty(number) || number.EndsWith("…") || number.EndsWith("...")) throw Unreadable();
            return number;
        }

        private static WorkflowException Unreadable()
        {
            return new WorkflowException("Chưa đọc chắc chắn mã dòng đang chọn để bỏ qua phiếu đã thử lưu. Chờ kiểm tra lại danh sách.");
        }
    }
}
