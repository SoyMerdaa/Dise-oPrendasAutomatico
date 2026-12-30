using System.Drawing;
using System.Windows.Forms;

namespace Plantillas
{
    // Cuentagotas: foto de todas las pantallas; clic toma el color, Esc o clic derecho cancela
    internal static class Gotero
    {
        public static Color? Tomar()
        {
            Rectangle area = SystemInformation.VirtualScreen;
            using (var foto = new Bitmap(area.Width, area.Height))
            {
                using (var g = Graphics.FromImage(foto)) g.CopyFromScreen(area.Location, Point.Empty, area.Size);
                Color? elegido = null;
                using (var f = new Form
                {
                    FormBorderStyle = FormBorderStyle.None, StartPosition = FormStartPosition.Manual, Bounds = area,
                    TopMost = true, ShowInTaskbar = false, Cursor = Cursors.Cross, KeyPreview = true,
                    BackgroundImage = foto, BackgroundImageLayout = ImageLayout.None, AutoScaleMode = AutoScaleMode.None
                })
                {
                    f.KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) f.Close(); };
                    f.MouseDown += (s, e) =>
                    {
                        if (e.Button == MouseButtons.Left) elegido = foto.GetPixel(e.X, e.Y);
                        f.Close();
                    };
                    f.ShowDialog();
                }
                return elegido;
            }
        }
    }
}
