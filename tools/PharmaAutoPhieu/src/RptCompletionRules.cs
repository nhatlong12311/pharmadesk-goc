using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace PharmaAutoPhieu
{
    internal static class RptCompletionRules
    {
        private static readonly Regex Completed = new Regex(@"^Export completed(?: successfully)?[.!]?$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool MatchesTitle(string title)
        {
            return String.Equals((title ?? "").Trim(), "Export Report", StringComparison.OrdinalIgnoreCase);
        }

        internal static bool IsAcknowledgement(string title, IEnumerable<string> labels,
            IEnumerable<string> enabledButtons)
        {
            if (!MatchesTitle(title)) return false;
            var buttons = enabledButtons.Select(text => (text ?? "").Replace("&", "").Trim()).ToArray();
            return buttons.Length == 1 && String.Equals(buttons[0], "OK", StringComparison.OrdinalIgnoreCase) &&
                labels.Any(label => Completed.IsMatch((label ?? "").Trim()));
        }
    }
}
