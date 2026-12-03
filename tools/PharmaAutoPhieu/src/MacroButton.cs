using System.Drawing;
using System.Windows.Forms;

namespace PharmaAutoPhieu
{
    internal sealed class MacroButton : Button
    {
        private readonly Color disabledBackground, disabledForeground;

        public MacroButton() : this(Color.FromArgb(235, 232, 227), Color.FromArgb(80, 76, 70)) { }

        public MacroButton(Color disabledBackground, Color disabledForeground)
        {
            this.disabledBackground = disabledBackground;
            this.disabledForeground = disabledForeground;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (Enabled)
            {
                base.OnPaint(e);
                return;
            }

            // WinForms uses its own disabled text color even on a custom dark button.
            bool highContrast = SystemInformation.HighContrast;
            Color background = highContrast ? SystemColors.Control : disabledBackground;
            Color foreground = highContrast ? SystemColors.ControlText : disabledForeground;
            Color border = highContrast ? SystemColors.WindowFrame : Color.FromArgb(132, 124, 115);
            e.Graphics.Clear(background);
            ControlPaint.DrawBorder(e.Graphics, ClientRectangle, border, ButtonBorderStyle.Solid);
            TextRenderer.DrawText(e.Graphics, Text, Font, ClientRectangle, foreground,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }
    }
}
