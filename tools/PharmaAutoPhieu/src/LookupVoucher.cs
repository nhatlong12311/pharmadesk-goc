using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Accessibility;

namespace PharmaAutoPhieu
{
    // Older grids expose rows and cells through MSAA instead of UI Automation.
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

        private static void RequireGrid(IntPtr dialog, IntPtr focus)
        {
            if (focus == IntPtr.Zero || focus == dialog || Native.Focus() != focus || Native.Root(focus) != dialog ||
                Native.Root(Native.GetForegroundWindow()) != dialog || Native.Pid(focus) != Native.Pid(dialog)) throw Unreadable();
        }

        private static IAccessible Grid(IntPtr focus)
        {
            var iid = typeof(IAccessible).GUID;
            IAccessible node;
            if (AccessibleObjectFromWindow(focus, 0xFFFFFFFC, ref iid, out node) < 0 || node == null)
                throw Unreadable(); // OBJID_CLIENT
            int role = Convert.ToInt32(node.get_accRole(0));
            if (role != 0x18 && role != 0x21) throw Unreadable(); // TABLE or LIST, never an active editor
            return node;
        }

        internal static string Read(IntPtr dialog, IntPtr focus, string kind)
        {
            RequireGrid(dialog, focus);
            string answer;
            try
            {
                var grid = Grid(focus);
                answer = kind == "rows" ? EncodeRows(Rows(grid)) :
                    EncodeFocused(Focused(dialog, grid), kind);
            }
            catch (Exception)
            {
                if (kind == "grid") throw; // Preserve the original code-only path for filtered runs.
                RequireGrid(dialog, focus);
                answer = kind == "rows" ? EncodeRows(AutomationGrid.Rows(focus)) :
                    EncodeFocused(AutomationGrid.Focused(focus), kind);
            }
            RequireGrid(dialog, focus);
            return answer;
        }

        private static string EncodeFocused(VoucherRow row, string kind)
        {
            if (row == null || String.IsNullOrEmpty(row.Code)) throw Unreadable();
            if (kind == "grid") return row.Code;
            if (String.IsNullOrEmpty(row.Department)) throw Unreadable();
            return row.Encode();
        }

        private static string EncodeRows(IEnumerable<VoucherRow> source)
        {
            var lines = new List<string>();
            foreach (var row in source)
            {
                if (row == null || lines.Count >= VoucherRow.MaxRows || row.Encode().Length > 512) throw Unreadable();
                lines.Add(row.Encode());
            }
            return String.Join("\n", lines);
        }

        private static IEnumerable<VoucherRow> Rows(IAccessible grid)
        {
            int count = grid.accChildCount;
            if (count < 0 || count > VoucherRow.MaxRows + 8) throw Unreadable();
            bool recognized = false;
            for (int start = 0; start < count; start += 32)
            {
                int obtained, size = Math.Min(32, count - start);
                var children = new object[size];
                if (AccessibleChildren(grid, start, size, children, out obtained) < 0 || obtained != size) throw Unreadable();
                foreach (object child in children)
                {
                    var node = child as IAccessible ?? grid.get_accChild(child) as IAccessible;
                    if (node == null) throw Unreadable();
                    int role = Convert.ToInt32(node.get_accRole(0));
                    if (role == 0x03 || role == 0x19) continue; // scrollbar / column header
                    if (role != 0x1C) throw Unreadable();
                    var row = ReadRow(node, true);
                    recognized = true;
                    if (row != null) yield return row; // WinForms exposes its header as a row.
                }
            }
            if (!recognized || grid.accChildCount != count) throw Unreadable();
        }

        private static VoucherRow Focused(IntPtr dialog, IAccessible node)
        {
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
                if (Convert.ToInt32(node.get_accRole(0)) == 0x1C) return ReadRow(node, false);
            }
            throw Unreadable();
        }

        private static VoucherRow ReadRow(IAccessible row, bool requireDepartment)
        {
            int count = row.accChildCount, obtained;
            if (count < 1 || count > 256) throw Unreadable();
            var children = new object[count];
            if (AccessibleChildren(row, 0, count, children, out obtained) < 0 || obtained != count)
                throw Unreadable();
            string number = null, department = null;
            bool headerRow = false, data = false;
            for (int i = 0; i < obtained; i++)
            {
                var child = children[i] as IAccessible;
                object id = child == null ? children[i] : 0;
                if (id == null) continue;
                var owner = child ?? row;
                int role = Convert.ToInt32(owner.get_accRole(id));
                if (role == 0x19) headerRow = true;
                if (role != 0x1D) continue; // ROLE_SYSTEM_CELL
                data = true;
                string header = Regex.Replace(owner.get_accName(id) ?? "", @"\s+(?:row|dòng|hàng)\s+\d+$", "",
                    RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);
                if (VoucherRow.IsCode(header))
                {
                    if (number != null) throw Unreadable();
                    number = owner.get_accValue(id) ?? "";
                }
                if (VoucherRow.IsDepartment(header))
                {
                    if (department != null) throw Unreadable();
                    department = owner.get_accValue(id) ?? "";
                }
            }
            if (headerRow && !data) return null;
            if (number == null || (requireDepartment && department == null)) throw Unreadable();
            return new VoucherRow(number, department);
        }

        private static WorkflowException Unreadable()
        { return new WorkflowException("Chưa đọc được đúng dòng trong bảng phiếu."); }
    }
}
