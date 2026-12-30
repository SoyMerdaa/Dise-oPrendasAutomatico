using System;
using System.Collections.Generic;

namespace Plantillas
{
    // Etapa 16: en Buzo se elige Capucha o Cuello
    internal partial class Motor
    {
        // Busca en toda la página (la capucha está fuera de BaseActual)
        private List<KeyValuePair<object, List<object>>> EnPagina(string prefijo)
        {
            var res = new List<KeyValuePair<object, List<object>>>();
            if (!HayDocumento()) return res;
            foreach (object s in app.ActivePage.Shapes) Juntar(s, prefijo, new List<object>(), res);
            return res;
        }

        private List<KeyValuePair<object, List<object>>> PiezasCuello()
        {
            var res = EnPagina("ContCuello");
            res.AddRange(EnPagina("Cuello"));
            return res;
        }

        public bool EnCuello()
        {
            dynamic capucha = app.ActivePage.FindShape(Capucha);
            if (capucha != null && (bool)capucha.Visible) return false;
            foreach (var par in PiezasCuello())
                if ((bool)((dynamic)par.Key).Visible) return true;
            return false;
        }

        // false = la plantilla no tiene objetos de cuello
        public bool ElegirCuello(bool cuello)
        {
            if (!HayBase()) throw new InvalidOperationException("Primero elegí una plantilla.");
            var deCuello = PiezasCuello();
            if (cuello && deCuello.Count == 0) return false;
            Comando("Capucha / Cuello", () =>
            {
                foreach (var par in deCuello)
                    EnPowerClip(par.Key, par.Value, s => ((dynamic)s).Visible = cuello);
                // "Capucha" también trae "CapuchaInterior"
                var deCapucha = EnPagina("Capucha");
                deCapucha.AddRange(EnPagina(Capucha));
                foreach (var par in deCapucha)
                    EnPowerClip(par.Key, par.Value, s => ((dynamic)s).Visible = !cuello);
            });
            return true;
        }

        public int PintarCapucha(bool interior, int r, int g, int b)
        {
            int total = 0;
            Comando("Color de la capucha", () =>
            {
                foreach (var par in EnPagina(interior ? "CapuchaInterior" : "Capucha"))
                {
                    string nombre = ((string)((dynamic)par.Key).Name ?? "").Trim();
                    if (!interior && nombre.StartsWith("CapuchaInterior", StringComparison.OrdinalIgnoreCase)) continue;
                    EnPowerClip(par.Key, par.Value, s => Pintar(s, r, g, b));
                    total++;
                }
            });
            return total;
        }
    }
}
