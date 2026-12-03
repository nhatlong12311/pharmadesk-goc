using System;
using System.Globalization;
using System.Text;

namespace PharmaAutoPhieu
{
    internal static class DepartmentSearch
    {
        private static readonly string[] Names = {
            "Bệnh nhiệt đới",
            "Cấp cứu",
            "Ngoại Khoa",
            "Nội Khoa",
            "Ngoại lồng ngực",
            "Tim mạch can thiệp",
            "Tiêu hóa (HP)",
            "Tiêu hóa (TP)",
            "Hậu phẩu",
            "Niệu",
            "Hô hấp",
            "Nội thần kinh",
            "Chấn thương",
            "Nội tim mạch",
            "Nội tổng hợp",
            "Nội tiết",
            "Ung bướu - Y học hạt nhân",
            "Ung bướu"
        };

        internal static string[] Find(string query)
        {
            string term;
            try { term = SearchText(query.Trim()); }
            catch (ArgumentException) { return new string[0]; }
            return Array.FindAll(Names, name => SearchText(name).IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private static string SearchText(string value)
        {
            StringBuilder result = new StringBuilder();
            foreach (char character in value.Normalize(NormalizationForm.FormD))
            {
                if (CharUnicodeInfo.GetUnicodeCategory(character) == UnicodeCategory.NonSpacingMark) continue;
                if (character == 'đ') result.Append('d');
                else if (character == 'Đ') result.Append('D');
                else result.Append(character);
            }
            return result.ToString();
        }
    }
}
