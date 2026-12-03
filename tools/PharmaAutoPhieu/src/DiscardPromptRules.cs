using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace PharmaAutoPhieu
{
    public static class DiscardPromptRules
    {
        public static bool IsDiscardConfirmation(string message)
        {
            if (String.IsNullOrWhiteSpace(message) || message.Length > 6000) return false;
            string text = Normalize(message);
            // Errors and stock/medication warnings are not confirmations to discard a draft.
            if (Has(text, @"\b(?:loi|that bai|khong thanh cong|khong the|khong du|khong hop le|thieu|am kho|het han|het thuoc|tuong tac|di ung|bo qua kiem tra|huy (?:bo )?don thuoc|error|failed|failure|invalid|insufficient|unable|cannot|could not|out of stock|stock shortage|expired)\b")) return false;
            if (Has(text, @"\b(?:da huy|da bo qua|da xoa|da luu|successfully|already discarded|has been discarded|was discarded)\b")) return false;
            // A question asking to save, including save-or-discard alternatives, must not get Enter.
            if (Has(text, @"\b(?:co muon|muon|dong y|xac nhan|co can|ban muon|do you want to|would you like to|want to|wish to|like to|please)\s+(?:thuc hien\s+)?(?:luu|save)\b") ||
                Has(text, @"(?:^|[.!?]\s*)(?:luu|save)\b") || Has(text, @"\b(?:va|roi|hay|hoac|truoc khi|or|and)\s+(?:luu|save)\b")) return false;
            if (Has(text, @"\b(?:khong(?: duoc)?|chua)\s+(?:muon\s+)?(?:bo qua|bo thay doi|huy bo|huy thao tac)\b") ||
                Has(text, @"\b(?:do not|don't|cannot|can't|not)\s+(?:want to\s+)?(?:discard|abandon|cancel)\b")) return false;

            // Accept a complete, affirmative discard question with an explicit object.
            // Ignore ordinary dialog captions, but keep every line of the message.
            bool knownContext = Has(text, @"^(?:du lieu chua luu|nhung thay doi se khong duoc luu)\.\s*ban co muon bo qua khong[?？]$");
            if (knownContext) return true;
            const string intro = @"(?:(?:ban (?:co )?)?(?:chac(?: chan)? (?:muon )?|muon |dong y )|xac nhan )?";
            const string data = @"(?:du lieu(?: dang nhap| nay)?|(?:cac )?thay doi(?: nay)?|phieu linh thuoc nay)";
            const string action = @"(?:(?:bo qua |huy bo |bo |huy )" + data +
                @"|huy thao tac nay|bo qua viec luu du lieu|(?:thoat ma )?khong luu " + data + @")";
            bool question = text.EndsWith("?") || text.EndsWith("？");
            if (!question && !text.StartsWith("xac nhan ") && !text.StartsWith("confirm ") && !text.StartsWith("please confirm ")) return false;
            return Has(text, "^" + intro + action + @"(?: khong)?[.?？]?$") ||
                Has(text, @"^(?:(?:are you sure you want to|do you want to|please confirm|confirm) )?(?:(?:discard|cancel|abandoning|cancellation of) (?:the |your )?changes|leave without saving)[.?？]?$");
        }

        private static bool Has(string text, string pattern)
        { return Regex.IsMatch(text, pattern, RegexOptions.CultureInvariant); }

        private static string Normalize(string value)
        {
            StringBuilder text = new StringBuilder();
            foreach (char c in value.Trim().Normalize(NormalizationForm.FormD))
            {
                if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark) continue;
                char lower = Char.ToLowerInvariant(c); text.Append(lower == 'đ' ? 'd' : lower);
            }
            return Regex.Replace(text.ToString(), @"\s+", " ");
        }
    }
}
