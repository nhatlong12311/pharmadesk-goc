using System;
using System.IO;
using OpenMcdf;
using PharmaAutoPhieu;

internal static class RptFileTests
{
    public sealed class Reader : IDisposable
    {
        public static bool Fail, Disposed;
        public void Load(string path) { if (Fail) throw new InvalidDataException("Damaged report"); }
        public void Dispose() { Disposed = true; }
    }

    private static void Require(bool ok, string message)
    {
        if (!ok) throw new Exception(message);
    }

    public static int Main()
    {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".rpt");
        try
        {
            byte[] fake = new byte[512];
            new byte[] { 208, 207, 17, 224, 161, 177, 26, 225 }.CopyTo(fake, 0);
            File.WriteAllBytes(path, fake);
            Require(!RptFile.IsReadableReport(path), "Header-only file accepted");
            using (var doc = new CompoundFile())
            {
                doc.RootStorage.AddStream("Workbook").SetData(new byte[64]);
                doc.SaveAs(path);
            }
            Require(!RptFile.IsReadableReport(path), "Spreadsheet accepted");
            using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Require(!RptFile.IsReadableReport(path), "Locked file accepted");
            Require(!RptFile.OpenWithCrystal(path, null), "Absent Crystal runtime");
            Require(RptFile.OpenWithCrystal(path, typeof(Reader)) && Reader.Disposed, "Reader was not disposed");
            Reader.Fail = true;
            Reader.Disposed = false;
            try { RptFile.OpenWithCrystal(path, typeof(Reader)); }
            catch (WorkflowException) { Require(Reader.Disposed, "Failed reader was not disposed"); Console.WriteLine("PASS RPT validation and reader lifecycle."); return 0; }
            throw new Exception("Reader error ignored");
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
        finally { if (File.Exists(path)) File.Delete(path); }
    }
}
