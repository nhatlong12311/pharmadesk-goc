using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace PharmaAutoPhieu
{
    internal sealed class VoucherRow
    {
        internal readonly string Number, Department;
        internal const string OperatingRoom = "Kho Phòng mổ (PT GMHS)";

        internal VoucherRow(string number, string department)
        {
            Number = Clean(number);
            Department = Clean(department);
            if (Number.Length == 0 || Department.Length == 0 ||
                Department.EndsWith("…") || Department.EndsWith("...") ||
                Same(Department, "Nơi lĩnh") || Same(Number, "Số chứng từ"))
                throw Unreadable();
        }

        internal bool IsOperatingRoom { get { return Same(Department, OperatingRoom) || Same(Department, "Kho Phòng mổ") || Same(Department, "Phòng mổ"); } }

        internal static WorkflowException Unreadable()
        {
            return new WorkflowException("FPT chưa cung cấp được Nơi lĩnh và Số chứng từ của dòng đang chọn. Đã dừng trước Enter và Ctrl+S.");
        }

        internal static VoucherRow FindEligible(Func<VoucherRow> read, Action first, Action next)
        {
            var row = read();
            if (row == null || !row.IsOperatingRoom) return row;
            // F5 may restore a row in the middle of the list.
            first();
            var skipped = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            row = read();
            while (row != null && row.IsOperatingRoom)
            {
                if (!skipped.Add(row.Number)) return null; // End of list or wraparound.
                next();
                row = read();
            }
            return row;
        }

        private static string Clean(string value)
        {
            return Regex.Replace((value ?? "").Normalize(NormalizationForm.FormC).Trim(), @"\s+", " ");
        }

        internal static bool Same(string left, string right)
        {
            return String.Equals(Clean(left), Clean(right), StringComparison.OrdinalIgnoreCase);
        }
    }
}
