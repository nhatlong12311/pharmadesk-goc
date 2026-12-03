using System;
using System.IO;
using System.Reflection;
using OpenMcdf;

namespace PharmaAutoPhieu
{
    internal static class RptFile
    {
        private const string StandaloneFolder = @"C:\Users\C025\Downloads\GỘP KHÔNG CẦN CHIA KHOA\RPT";

        internal static readonly string DeskFolder = Environment.GetEnvironmentVariable("PHARMADESK_RPT_FOLDER");
        internal static string OutputFolder { get { return String.IsNullOrEmpty(DeskFolder) ? StandaloneFolder : DeskFolder; } }

        private static readonly Lazy<Type> CrystalEngine = new Lazy<Type>(() =>
        {
            foreach (string version in new[] { "13.0.4000.0", "13.0.3500.0", "13.0.2000.0", "12.0.2000.0", "10.5.3700.0" })
            {
                string name = "CrystalDecisions.CrystalReports.Engine.ReportDocument, CrystalDecisions.CrystalReports.Engine, Version=" +
                    version + ", Culture=neutral, PublicKeyToken=692fbea5521e1304";
                try
                {
                    var type = Type.GetType(name, false);
                    if (type != null) return type;
                }
                catch (FileNotFoundException) { }
                catch (FileLoadException) { }
                catch (BadImageFormatException) { }
            }
            return null;
        });

        internal static bool OpenWithCrystalIfAvailable(string path)
        {
            return OpenWithCrystal(path, CrystalEngine.Value);
        }

        internal static bool OpenWithCrystal(string path, Type type)
        {
            if (type == null) return false;
            try
            {
                using (var doc = (IDisposable)Activator.CreateInstance(type))
                {
                    type.GetMethod("Load", new[] { typeof(string) }).Invoke(doc, new object[] { path });
                }
                return true;
            }
            catch (TargetInvocationException error)
            {
                throw new WorkflowException("Crystal Reports chưa mở được file xuất. " + error.GetBaseException().Message);
            }
        }

        internal static void CheckDestination(long estimatedBytes = 0)
        {
            if (!String.IsNullOrEmpty(DeskFolder) && (!Path.IsPathRooted(DeskFolder) || !Directory.Exists(DeskFolder)))
                throw new DirectoryNotFoundException("Thư mục nguồn của PharmaDesk đã thay đổi. Chọn lại thư mục rồi mở lại macro.");
            Directory.CreateDirectory(OutputFolder);
            string probe = Path.Combine(OutputFolder, ".pharma-" + Guid.NewGuid().ToString("N") + ".tmp");
            using (var stream = new FileStream(probe, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None,
                4096, FileOptions.DeleteOnClose))
            {
                stream.WriteByte(1);
                stream.Flush(true);
            }
            string root = Path.GetPathRoot(Path.GetFullPath(probe));
            if (!String.IsNullOrEmpty(root) && !root.StartsWith(@"\\") &&
                new DriveInfo(root).AvailableFreeSpace < Math.Max(4096, estimatedBytes))
                throw new IOException("Dung lượng trống không đủ cho kích thước RPT dự kiến.");
        }

        internal static bool IsReadableReport(string path)
        {
            if (String.IsNullOrEmpty(path)) return false;
            try
            {
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    long length = stream.Length;
                    if (length < 1536 || length % 512 != 0) return false;
                    using (var compound = new CompoundFile(stream, CFSUpdateMode.ReadOnly, CFSConfiguration.Default))
                    {
                        byte[] buffer = new byte[64 * 1024];
                        CFStream info, contents;
                        return compound.RootStorage.TryGetStream("ReportInfo", out info) &&
                            compound.RootStorage.TryGetStream("Contents", out contents) &&
                            CanRead(info, length, buffer) && CanRead(contents, length, buffer);
                    }
                }
            }
            catch (IOException) { return false; }
            catch (UnauthorizedAccessException) { return false; }
            catch (CFException) { return false; }
            catch (ArgumentException) { return false; }
            catch (OverflowException) { return false; }
        }

        private static bool CanRead(CFStream stream, long containerLength, byte[] buffer)
        {
            if (stream == null || stream.Size <= 0 || stream.Size > containerLength) return false;
            for (long offset = 0; offset < stream.Size;)
            {
                int count = (int)Math.Min(stream.Size - offset, buffer.Length);
                if (stream.Read(buffer, offset, count) != count) return false;
                offset += count;
            }
            return true;
        }
    }
}
