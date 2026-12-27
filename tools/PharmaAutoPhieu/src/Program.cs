using System;
using System.Threading;
using System.Windows.Forms;

namespace PharmaAutoPhieu
{
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            // A read-only worker never opens a window or enters the macro loop.
            if (args.Length > 0 && args[0] == VoucherReader.Switch)
            {
                Environment.ExitCode = VoucherReader.ReadChild(args);
                return;
            }
            bool created;
            using (Mutex mutex = new Mutex(true, "Local\\PharmaAutoPhieu.Desktop.v1", out created))
            {
                if (!created)
                {
                    MessageBox.Show("Hãy đóng bản PharmaAutoPhiếu đang mở trước khi chạy bản Macro.", "PharmaAutoPhiếu Macro", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new MacroForm());
            }
        }
    }
}
