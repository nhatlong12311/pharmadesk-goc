using System;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;
using PharmaAutoPhieu;

internal static class VoucherGridTests
{
    // Read the packaged macro from a worker thread, just as a running FPT session does.
    private static readonly MethodInfo Read = typeof(MacroSettings).Assembly.GetType("PharmaAutoPhieu.VoucherGrid", true)
        .GetMethod("Read", BindingFlags.Static | BindingFlags.NonPublic);

    private static void CheckRow(IntPtr dialog, string document, string department)
    {
        object row = Read.Invoke(null, new object[] { dialog });
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = row.GetType();
        if ((string)type.GetField("Number", flags).GetValue(row) != document ||
            (string)type.GetField("Department", flags).GetValue(row) != department)
            throw new Exception("Reader did not return the focused row's document and department.");
    }

    [STAThread]
    public static int Main()
    {
        Application.EnableVisualStyles();
        int result = 1;
        using (var window = new Form { Text = "List of Values", Width = 700, Height = 400 })
        using (var grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false })
        using (var timeout = new Timer { Interval = 15000 })
        {
            grid.Columns.Add("department", "Nơi lĩnh");
            grid.Columns.Add("document", "Số chứng từ");
            grid.Rows.Add("Kho Phòng mổ (PT GMHS)", "P01");
            grid.Rows.Add("Kho Nội Hô hấp", "P02");
            window.Controls.Add(grid);
            timeout.Tick += delegate { Console.Error.WriteLine("Timed out reading the grid."); window.Close(); };
            window.Shown += async delegate {
                timeout.Start();
                try
                {
                    window.Activate(); grid.Focus();
                    IntPtr dialog = window.Handle;
                    grid.CurrentCell = grid.Rows[1].Cells[1];
                    await Task.Run(() => CheckRow(dialog, "P02", "Kho Nội Hô hấp"));
                    grid.CurrentCell = grid.Rows[0].Cells[0];
                    await Task.Run(() => CheckRow(dialog, "P01", "Kho Phòng mổ (PT GMHS)"));
                    Console.WriteLine("PASS current document and department on two rows of a WinForms grid.");
                    result = 0;
                }
                catch (Exception error) { Console.Error.WriteLine(error); }
                finally { timeout.Stop(); window.Close(); }
            };
            Application.Run(window);
        }
        return result;
    }
}
