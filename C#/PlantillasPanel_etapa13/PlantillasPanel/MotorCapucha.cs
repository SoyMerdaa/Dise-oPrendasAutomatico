using System.IO;
using System.Linq;

namespace Plantillas
{
    // = cboCapucha / PonerComponente del VBA
    internal partial class Motor
    {
        private const string Capucha = "Comp_Capucha";

        public static string[] Capuchas()
        {
            string dir = Ruta + "Capuchas";
            return Directory.Exists(dir)
                ? Directory.GetFiles(dir, "*.cdr").Select(f => Path.GetFileName(f)).Where(f => !f.StartsWith("Copia_de_seguridad")).ToArray()
                : new string[0];
        }

        public bool HayBase()
        {
            return HayDocumento() && app.ActivePage.FindShape(Base) != null;
        }

        public string CapuchaActual()
        {
            if (!HayDocumento()) return null;
            dynamic s = app.ActivePage.FindShape(Capucha);
            if (s == null) return null;
            try { return (string)s.ObjectData["Comments"].Value; }
            catch { return null; }
        }

        private void BorrarCapucha()
        {
            dynamic s = app.ActivePage.FindShape(Capucha);
            if (s != null) s.Delete();
        }

        // archivo null = sin capucha
        public void PonerCapucha(string archivo)
        {
            if (!HayBase()) throw new System.InvalidOperationException("Primero elegí una plantilla.");
            Comando("Cambiar capucha", () =>
            {
                BorrarCapucha();
                if (archivo == null) return;
                Importar(Ruta + @"Capuchas\" + archivo);
                dynamic sel = app.ActiveSelection.Shapes;
                dynamic pieza = sel.Count > 1 ? app.ActiveSelection.Group() : sel[1];
                pieza.Name = Capucha;
                try { pieza.ObjectData["Comments"].Value = archivo; }
                catch { }
            });
        }
    }
}
