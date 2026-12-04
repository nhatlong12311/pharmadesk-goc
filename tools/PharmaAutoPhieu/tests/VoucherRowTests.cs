using System;
using PharmaAutoPhieu;

internal static class VoucherRowTests
{
    private static void Require(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void Reject(string number, string department)
    {
        try { new VoucherRow(number, department); }
        catch (WorkflowException) { return; }
        throw new Exception("Unreadable row accepted");
    }

    public static int Main()
    {
        try
        {
            var room1 = new VoucherRow("P01", "  Kho  Phòng mổ (PT GMHS) ");
            var room2 = new VoucherRow("P02", "KHO PHÒNG MỔ (PT GMHS)".Normalize(System.Text.NormalizationForm.FormD));
            var other = new VoucherRow("P03", "Kho Phòng Hồi sức Hậu phẫu");
            Require(room1.IsOperatingRoom && room2.IsOperatingRoom && !other.IsOperatingRoom, "Wrong department classification");
            Reject("", other.Department); Reject("P01", ""); Reject("P01", "Kho Phòng mổ…"); Reject("Số chứng từ", "Nơi lĩnh");

            var rows = new[] { room1, room2, other };
            int i = 1, moves = 0;
            var chosen = VoucherRow.FindEligible(() => rows[i], () => i = 0, () => { moves++; i++; });
            Require(chosen == other && moves == 2, "Did not skip both operating-room vouchers");

            rows = new[] { other, room1 };
            i = 1;
            chosen = VoucherRow.FindEligible(() => rows[i], () => i = 0, () => { throw new Exception("Unexpected move"); });
            Require(chosen == other, "Earlier eligible voucher was missed");

            i = 0; moves = 0;
            rows = new[] { room1, room2 };
            chosen = VoucherRow.FindEligible(() => rows[i], () => i = 0, () => { moves++; i = Math.Min(i + 1, rows.Length - 1); });
            Require(chosen == null && moves == 2, "Last excluded row should not be selected");
            moves = 0;
            chosen = VoucherRow.FindEligible(() => null, () => moves++, () => moves++);
            Require(chosen == null && moves == 0, "Empty grid should send no keys");
            chosen = VoucherRow.FindEligible(() => other, () => moves++, () => moves++);
            Require(chosen == other && moves == 0, "Initial eligible row should not move");

            try { VoucherRow.FindEligible(() => room1, () => { }, () => { throw new OperationCanceledException(); }); }
            catch (OperationCanceledException) { Console.WriteLine("PASS operating-room exclusion and cancellation."); return 0; }
            throw new Exception("Cancellation was suppressed");
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
