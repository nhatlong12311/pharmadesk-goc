using System;
using System.Collections.Generic;
using System.Windows.Automation;

namespace PharmaAutoPhieu
{
    // Read only the provider's display indices. Never focus, scroll or realize a row.
    internal static class AutomationGrid
    {
        internal static IEnumerable<VoucherRow> Rows(IntPtr grid)
        {
            var table = Read(() => new Table(grid));
            for (int row = 0; row < table.Count; row++)
                yield return Read(() => table.Row(row));
        }

        internal static VoucherRow Focused(IntPtr grid)
        {
            return Read(() =>
            {
                var table = new Table(grid);
                var cell = AutomationElement.FocusedElement;
                var row = table.Row(table.Item(cell).Row);
                if (!cell.Equals(AutomationElement.FocusedElement)) throw Unreadable();
                return row;
            });
        }

        private sealed class Table
        {
            private readonly AutomationElement root;
            private readonly TablePattern pattern;
            private readonly int code = -1, department = -1;
            internal readonly int Count;

            internal Table(IntPtr grid)
            {
                if (grid == IntPtr.Zero) throw Unreadable();
                root = AutomationElement.FromHandle(grid);
                if (root.Current.ProcessId != Native.Pid(grid)) throw Unreadable();
                pattern = (TablePattern)root.GetCurrentPattern(TablePattern.Pattern);
                Count = pattern.Current.RowCount;
                int columns = pattern.Current.ColumnCount;
                if (Count < 0 || Count > VoucherRow.MaxRows || columns < 1 || columns > 256) throw Unreadable();
                var headers = pattern.Current.GetColumnHeaders();
                if (headers == null || headers.Length != columns) throw Unreadable();
                for (int i = 0; i < columns; i++)
                {
                    string name = headers[i].Current.Name;
                    if (VoucherRow.IsCode(name))
                    {
                        if (code >= 0) throw Unreadable();
                        code = i;
                    }
                    if (VoucherRow.IsDepartment(name))
                    {
                        department = department == -1 ? i : -2; // Ambiguous name: use the code only.
                    }
                }
                if (code < 0 || code == department) throw Unreadable();
            }

            internal GridItemPattern.GridItemPatternInformation Item(AutomationElement cell)
            {
                var item = ((GridItemPattern)cell.GetCurrentPattern(GridItemPattern.Pattern)).Current;
                if (!root.Equals(item.ContainingGrid) || item.RowSpan != 1 || item.ColumnSpan != 1)
                    throw Unreadable();
                return item;
            }

            private string Value(int row, int column)
            {
                var cell = pattern.GetItem(row, column);
                var item = Item(cell);
                if (item.Row != row || item.Column != column) throw Unreadable();
                object value;
                if (cell.TryGetCurrentPattern(ValuePattern.Pattern, out value))
                    return ((ValuePattern)value).Current.Value;
                if (cell.Current.ControlType == ControlType.Text) return cell.Current.Name;
                throw Unreadable();
            }

            internal VoucherRow Row(int row)
            {
                if (row < 0 || row >= Count || pattern.Current.RowCount != Count) throw Unreadable();
                return new VoucherRow(Value(row, code), department >= 0 ? Value(row, department) : null);
            }
        }

        private static T Read<T>(Func<T> read)
        {
            try { return read(); }
            catch (WorkflowException) { throw; }
            catch (Exception) { throw Unreadable(); }
        }

        private static WorkflowException Unreadable()
        {
            return new WorkflowException("Không đọc được mã phiếu và khoa từ bảng chọn phiếu FPT.");
        }
    }
}
