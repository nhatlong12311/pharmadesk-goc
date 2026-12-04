using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PharmaAutoPhieu;

internal static class MacroFormUiTests
{
    [DllImport("user32.dll")]
    private static extern bool SetProcessDPIAware();

    private const BindingFlags Members = BindingFlags.Instance | BindingFlags.NonPublic;

    private static T Field<T>(Form form, string name)
    {
        return (T)form.GetType().GetField(name, Members).GetValue(form);
    }

    private static void Require(bool ok, string message)
    {
        if (!ok) throw new Exception(message);
    }

    private static void RefreshState(Form form)
    {
        form.GetType().GetMethod("UpdateControls", Members).Invoke(form, null);
        form.GetType().GetMethod("ShowReadiness", Members).Invoke(form, null);
        Application.DoEvents();
    }

    private static Control Find(Control parent, string text)
    {
        if (parent.Text == text) return parent;
        foreach (Control child in parent.Controls)
        {
            Control result = Find(child, text);
            if (result != null) return result;
        }
        return null;
    }

    private static void CheckLayout(Form form, Size size)
    {
        form.Size = size;
        Application.DoEvents();
        Control title = Find(form, "Ngủ xuất phiếu");
        Control card = Find(form, "Thiết lập phiên").Parent;
        Rectangle titleBounds = title.RectangleToScreen(title.ClientRectangle);
        Size measured = TextRenderer.MeasureText(title.Text, title.Font);
        Rectangle header = title.Parent.RectangleToScreen(title.Parent.ClientRectangle);
        Require(titleBounds.Height >= measured.Height && titleBounds.Width >= measured.Width,
            "Clipped title at " + size + ": " + titleBounds + ", text " + measured);
        Require(header.Contains(titleBounds) && titleBounds.Bottom <= card.PointToScreen(Point.Empty).Y,
            "Header overlaps settings at " + size);
        Panel viewport = (Panel)form.Controls[0];
        if (viewport.AutoScrollMinSize.Width > form.ClientSize.Width)
            Require(viewport.HorizontalScroll.Visible, "Settings must be reachable at minimum width");
        if (viewport.AutoScrollMinSize.Width <= form.ClientSize.Width && viewport.AutoScrollMinSize.Height <= form.ClientSize.Height)
            Require(!viewport.HorizontalScroll.Visible && !viewport.VerticalScroll.Visible, "Unnecessary scrollbars at " + size);
    }

    private static double Channel(byte value)
    {
        double s = value / 255.0;
        return s <= 0.04045 ? s / 12.92 : Math.Pow((s + 0.055) / 1.055, 2.4);
    }

    private static double Luminance(Color c)
    {
        return 0.2126 * Channel(c.R) + 0.7152 * Channel(c.G) + 0.0722 * Channel(c.B);
    }

    private static void CheckButton(Button button, bool enabled, Color? expectedFill = null)
    {
        Require(button.Enabled == enabled, "Incorrect state: " + button.Text);
        using (Bitmap pixels = new Bitmap(button.Width, button.Height))
        {
            button.DrawToBitmap(pixels, button.ClientRectangle);
            Color fill = pixels.GetPixel(5, 5);
            if (expectedFill.HasValue && !SystemInformation.HighContrast)
            {
                Color normal = expectedFill.Value;
                bool hovered = enabled && fill.ToArgb() == button.FlatAppearance.MouseOverBackColor.ToArgb();
                Require(fill.ToArgb() == normal.ToArgb() || hovered, "Unexpected painted color: " + button.Text);
                if (enabled)
                {
                    Require(button.BackColor.ToArgb() == normal.ToArgb() && button.ForeColor.ToArgb() == Color.White.ToArgb(),
                        "Unexpected action colors: " + button.Text);
                    foreach (Color state in new[] { button.FlatAppearance.MouseOverBackColor, button.FlatAppearance.MouseDownBackColor })
                    {
                        bool matches = normal.ToArgb() == Color.Black.ToArgb()
                            ? state.R == state.G && state.G == state.B : state.G > state.R && state.G > state.B;
                        Require(matches && 1.05 / (Luminance(state) + .05) >= 4.5, "Unreadable interaction color: " + button.Text);
                    }
                }
            }
            double background = Luminance(fill);
            double best = 1;
            for (int y = pixels.Height / 4; y < pixels.Height * 3 / 4; y++)
                for (int x = pixels.Width / 8; x < pixels.Width * 7 / 8; x++)
                {
                    double glyph = Luminance(pixels.GetPixel(x, y));
                    best = Math.Max(best, (Math.Max(glyph, background) + .05) / (Math.Min(glyph, background) + .05));
                }
            Console.WriteLine("{0} enabled={1} contrast={2:F2}:1", button.Text, enabled, best);
            Require(best >= 4.5, "Text contrast below 4.5:1: " + button.Text);
        }
    }

    private static void Snapshot(Form form, string[] args, string name)
    {
        if (args.Length == 0) return;
        Directory.CreateDirectory(args[0]);
        Console.WriteLine("Capture at {0}, client {1}", form.PointToScreen(Point.Empty), form.ClientSize);
        form.Refresh();
        Application.DoEvents();
        using (Bitmap bmp = new Bitmap(form.ClientSize.Width, form.ClientSize.Height))
        {
            using (Graphics capture = Graphics.FromImage(bmp))
                capture.CopyFromScreen(form.PointToScreen(Point.Empty), Point.Empty, bmp.Size);
            bmp.Save(Path.Combine(args[0], name + ".png"));
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            SetProcessDPIAware();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Type type = typeof(MacroSettings).Assembly.GetType("PharmaAutoPhieu.MacroForm", true);
            using (Form form = (Form)Activator.CreateInstance(type, true))
            {
                form.Show();
                form.Location = Screen.FromControl(form).WorkingArea.Location;
                using (Graphics g = form.CreateGraphics()) Console.WriteLine("Display DPI: " + g.DpiX);
                CheckLayout(form, new Size(620, 460));
                CheckLayout(form, new Size(1024, 768));
                CheckLayout(form, new Size(849, 684));
                MacroSettings settings = Field<MacroSettings>(form, "settings");
                settings.ProcessName = "TEST";
                settings.Lookup = new MacroPoint();
                CheckBox filter = Field<CheckBox>(form, "filterByDepartment");
                TextBox name = Field<TextBox>(form, "departmentName");
                CheckBox export = Field<CheckBox>(form, "exportRpt");
                Button modePoint = Field<Button>(form, "modePointButton");
                settings.Department = new MacroPoint();
                settings.ExportButtonPoint = new MacroPoint();
                export.Checked = false;
                Label summary = Field<Label>(form, "departmentSummary");
                Label status = Field<Label>(form, "status");
                Button run = Field<Button>(form, "runButton");
                Button preview = Field<Button>(form, "previewButton");
                Button stop = Field<Button>(form, "stopButton");
                name.Text = "Khoa thử";
                filter.Checked = false;
                RefreshState(form);
                CheckButton(run, false, Color.FromArgb(228, 239, 227));
                CheckButton(preview, false);
                CheckButton(stop, false, Color.FromArgb(64, 64, 64));
                Require(!name.Visible && summary.Visible && summary.Text.Contains("tất cả khoa")
                    && status.Text.Contains("Số phiếu lĩnh"), "Stale department or missing calibration hint");
                Snapshot(form, args, "chua-hieu-chinh");
                settings.Lookup.Captured = true;
                RefreshState(form);
                Require(!run.Enabled && !preview.Enabled && modePoint.Text.Contains("Nơi lĩnh") &&
                    status.Text.Contains("tiêu đề cột"), "Sorting requires the header point");
                export.Checked = true;
                Require(preview.Enabled && !run.Enabled && modePoint.Text.Contains("Export"), "Wrong RPT calibration");
                settings.ExportButtonPoint.Captured = true;
                RefreshState(form);
                Require(run.Enabled, "RPT must not require the sort point");
                export.Checked = false;
                Require(!run.Enabled, "Stale RPT readiness after switching modes");
                settings.Department.Captured = true;
                RefreshState(form);
                CheckButton(run, true, Color.FromArgb(51, 115, 68));
                CheckButton(preview, true);
                Require(status.Text.Contains("Tất cả khoa"), "Incorrect unfiltered status");
                filter.Checked = true;
                Require(name.Visible && !summary.Visible && status.Text.Contains(name.Text), "Typed department hidden");
                name.Text = "  ";
                Require(!run.Enabled && !preview.Enabled && status.Text.Contains("Nhập tên khoa"), "Blank department accepted");
                name.Text = "Khoa mới (A+B) – 02";
                Require(run.Enabled && status.Text.Contains(name.Text), "Arbitrary department rejected");
                export.Checked = true;
                Snapshot(form, args, "san-sang");
                type.GetField("running", Members).SetValue(form, true);
                type.GetMethod("UpdateControls", Members).Invoke(form, null);
                Require(!name.Visible && summary.Visible && summary.Text.Contains(name.Text), "Active filter not shown during run");
                CheckButton(run, false, Color.FromArgb(228, 239, 227));
                CheckButton(stop, true, Color.Black);
                Snapshot(form, args, "dang-chay");
                type.GetField("running", Members).SetValue(form, false);
            }
            Console.WriteLine("PASS macro form layout, readiness, filters and button rendering.");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
