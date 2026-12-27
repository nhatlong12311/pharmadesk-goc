using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace PharmaAutoPhieu
{
    // Only the two columns needed for selection leave the read-only worker.
    internal sealed class VoucherRow
    {
        internal const int MaxRows = 4096;
        internal readonly string Code, Department;

        internal VoucherRow(string code, string department)
        {
            Code = (code ?? "").Trim();
            if (Code.IndexOfAny(new[] { '\r', '\n', '\t' }) >= 0) Code = "";
            Department = Normalize(department);
        }

        private static string Normalize(string value)
        { return Regex.Replace((value ?? "").Normalize(NormalizationForm.FormC).Trim(), @"\s+", " "); }

        private static bool Complete(string value)
        {
            // WinForms accessibility can expose an empty cell as a localized
            // DataGridView_AccNullValue rather than an empty string.
            return value.Length != 0 && !value.EndsWith("…") && !value.EndsWith("...") &&
                !String.Equals(value, "(null)", StringComparison.OrdinalIgnoreCase) &&
                !String.Equals(value, "(nulo)", StringComparison.OrdinalIgnoreCase) &&
                value != "(なし)";
        }

        internal static bool IsCode(string header)
        {
            string name = Normalize(header);
            return String.Equals(name, "Số chứng từ", StringComparison.OrdinalIgnoreCase) ||
                String.Equals(name, "Số phiếu lĩnh", StringComparison.OrdinalIgnoreCase);
        }

        internal static bool IsDepartment(string header)
        {
            string name = Normalize(header);
            return String.Equals(name, "Nơi lĩnh", StringComparison.OrdinalIgnoreCase) ||
                String.Equals(name, "Tên khoa", StringComparison.OrdinalIgnoreCase);
        }

        internal bool Matches(VoucherRow other)
        {
            return other != null && Complete(Code) && Complete(Department) &&
                String.Equals(Code, other.Code, StringComparison.OrdinalIgnoreCase) &&
                String.Equals(Department, other.Department, StringComparison.OrdinalIgnoreCase);
        }

        internal string Encode() { return Code + "\t" + Department; }

        internal static VoucherRow Decode(string line)
        {
            string[] fields = line.Split('\t');
            if (fields.Length != 2) throw new FormatException("Thiếu cột trong bảng phiếu.");
            return new VoucherRow(fields[0], fields[1]);
        }

        // Keep the display order for the first unsent voucher. A different
        // department is eligible only after checking the entire current list.
        internal static int Choose(IList<VoucherRow> rows, string active, HashSet<string> sent)
        {
            int first = -1;
            string preferred = Normalize(active);
            bool incomplete = false;
            for (int i = 0; i < rows.Count; i++)
            {
                VoucherRow row = rows[i];
                if (sent.Contains(row.Code)) continue;
                bool hasDepartment = Complete(row.Department);
                if (!hasDepartment && preferred.Length == 0) return -1;
                if (!Complete(row.Code) || !hasDepartment)
                {
                    if (preferred.Length > 0 && (!hasDepartment ||
                        String.Equals(preferred, row.Department, StringComparison.OrdinalIgnoreCase))) incomplete = true;
                    continue;
                }
                if (preferred.Length == 0 || String.Equals(preferred, row.Department, StringComparison.OrdinalIgnoreCase))
                    return i;
                if (first < 0) first = i;
            }
            return incomplete ? -1 : first;
        }
    }
}
