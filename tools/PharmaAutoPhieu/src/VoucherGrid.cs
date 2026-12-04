using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Automation;

namespace PharmaAutoPhieu
{
    internal static class VoucherGrid
    {
        private static T Pattern<T>(AutomationElement element, AutomationPattern pattern) where T : class
        {
            object value;
            return element != null && element.TryGetCurrentPattern(pattern, out value) ? value as T : null;
        }

        // Some legacy providers expose a row with named value cells instead of GridPattern.
        private static VoucherRow NamedCells(AutomationElement row)
        {
            var cells = row.FindAll(TreeScope.Children, Condition.TrueCondition).Cast<AutomationElement>().ToArray();
            var number = cells.Where(c => VoucherRow.Same(c.Current.Name, "Số chứng từ")).ToArray();
            var department = cells.Where(c => VoucherRow.Same(c.Current.Name, "Nơi lĩnh")).ToArray();
            if (number.Length != 1 || department.Length != 1) return null;
            return new VoucherRow(CellText(number[0]), CellText(department[0]));
        }

        private static string CellText(AutomationElement cell)
        {
            if (cell == null) throw VoucherRow.Unreadable();
            var value = Pattern<ValuePattern>(cell, ValuePattern.Pattern);
            if (value != null) return value.Current.Value;
            if (cell.Current.ControlType == ControlType.Text) return cell.Current.Name;
            var texts = cell.FindAll(TreeScope.Children,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Text));
            if (texts.Count == 1) return texts[0].Current.Name;
            throw VoucherRow.Unreadable();
        }

        private static VoucherRow IndexedRow(AutomationElement cell)
        {
            var item = Pattern<GridItemPattern>(cell, GridItemPattern.Pattern);
            if (item == null) return null;
            var position = item.Current;
            var table = Pattern<TablePattern>(position.ContainingGrid, TablePattern.Pattern);
            if (table == null) return null;
            var headers = table.Current.GetColumnHeaders();
            if (headers.Length != table.Current.ColumnCount) return null;
            int number = -1, department = -1;
            for (int i = 0; i < headers.Length; i++)
            {
                string name = headers[i].Current.Name;
                if (VoucherRow.Same(name, "Số chứng từ")) { if (number >= 0) throw VoucherRow.Unreadable(); number = i; }
                if (VoucherRow.Same(name, "Nơi lĩnh")) { if (department >= 0) throw VoucherRow.Unreadable(); department = i; }
            }
            if (number < 0 || department < 0) return null;
            return new VoucherRow(CellText(table.GetItem(position.Row, number)), CellText(table.GetItem(position.Row, department)));
        }

        private static VoucherRow ReadRowOrCell(AutomationElement element)
        {
            var indexed = IndexedRow(element);
            if (indexed != null) return indexed;
            if (element.Current.ControlType == ControlType.DataItem || element.Current.ControlType == ControlType.ListItem)
            {
                var named = NamedCells(element);
                if (named != null) return named;
                var cell = element.FindFirst(TreeScope.Children,
                    new PropertyCondition(AutomationElement.IsGridItemPatternAvailableProperty, true));
                if (cell != null) return IndexedRow(cell);
            }
            return null;
        }

        // Start at the keyboard focus, never at the first visible row or at the pointer.
        internal static VoucherRow Read(IntPtr dialog)
        {
            if (Native.Root(Native.Focus()) != dialog) throw VoucherRow.Unreadable();
            try { return ReadAutomation(dialog); }
            catch (WorkflowException) { }
            catch (ElementNotAvailableException) { }
            catch (InvalidOperationException) { }
            catch (NotSupportedException) { }
            catch (COMException) { }
            return LegacyVoucherGrid.Read(dialog);
        }

        private static VoucherRow ReadAutomation(IntPtr dialog)
        {
            var root = AutomationElement.FromHandle(dialog);
            var walker = TreeWalker.RawViewWalker;
            var element = AutomationElement.FocusedElement;
            VoucherRow row = null;
            bool empty = false;
            for (int depth = 0; element != null && depth < 40; depth++, element = walker.GetParent(element))
            {
                if (Automation.Compare(element, root))
                {
                    if (row != null || empty) return row;
                    break;
                }
                if (element.Current.ProcessId != Native.Pid(dialog)) break;
                if (row != null || empty) continue;
                row = ReadRowOrCell(element);
                if (row != null) continue;
                var grid = Pattern<GridPattern>(element, GridPattern.Pattern);
                if (grid != null && grid.Current.RowCount == 0) { empty = true; continue; }
                var kind = element.Current.ControlType;
                if (grid == null && kind != ControlType.DataGrid && kind != ControlType.Table && kind != ControlType.List) continue;
                var selection = Pattern<SelectionPattern>(element, SelectionPattern.Pattern);
                var selected = selection == null ? null : selection.Current.GetSelection();
                if (selected != null && selected.Length == 1) row = ReadRowOrCell(selected[0]);
            }
            throw VoucherRow.Unreadable();
        }
    }
}
