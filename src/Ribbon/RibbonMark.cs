using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;

namespace AgentOffice.Ribbon
{
    internal static class RibbonMark
    {
        // Render the same LIG text mark at Office's native 32px icon size.
        // This replaces the old embedded A image without changing ribbon IDs.
        internal static Bitmap Create(bool dark)
        {
            var bitmap = new Bitmap(32, 32, PixelFormat.Format32bppArgb);
            using (var graphics = Graphics.FromImage(bitmap))
            using (var background = new SolidBrush(Color.FromArgb(0x16, 0x3f, 0x70)))
            using (var border = new Pen(dark ? Color.FromArgb(0x7f, 0xb4, 0xe1) : Color.FromArgb(0x16, 0x3f, 0x70)))
            using (var font = new Font("Segoe UI", 12, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var format = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            {
                graphics.Clear(Color.Transparent);
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                graphics.FillRectangle(background, 1, 3, 30, 26);
                graphics.DrawRectangle(border, 1, 3, 29, 25);
                graphics.DrawString("LIG", font, Brushes.White, new RectangleF(1, 3, 30, 26), format);
            }
            return bitmap;
        }
    }
}
