using System;
using System.Collections.Generic;

namespace Plantillas
{
    // Etapa 15: buzo o campera, cierre o botones y sus colores
    internal partial class Motor
    {
        private List<KeyValuePair<object, List<object>>> Piezas(string nombre)
        {
            var res = new List<KeyValuePair<object, List<object>>>();
            if (!HayBase()) return res;
            Juntar((object)app.ActivePage.FindShape(Base), nombre, new List<object>(), res);
            return res;
        }

        private void Mostrar(string nombre, bool si, List<string> faltan)
        {
            var piezas = Piezas(nombre);
            if (piezas.Count == 0) faltan.Add(nombre);
            foreach (var par in piezas)
                EnPowerClip(par.Key, par.Value, s => ((dynamic)s).Visible = si);
        }

        private bool Visible(string nombre)
        {
            foreach (var par in Piezas(nombre))
                if ((bool)((dynamic)par.Key).Visible) return true;
            return false;
        }

        // El estado se lee del dibujo, así no se desincroniza con Ctrl+Z
        public bool EsCampera() { return Visible("BolsilloCampera"); }
        public bool UsaBotones() { return Visible("Botones"); }

        // Devuelve los nombres que no encontró en la plantilla
        public List<string> Modelo(bool campera, bool botones)
        {
            if (!HayBase()) throw new InvalidOperationException("Primero elegí una plantilla.");
            var faltan = new List<string>();
            Comando("Buzo / Campera", () =>
            {
                Mostrar("BolsilloBuzo", !campera, faltan);
                Mostrar("BolsilloCampera", campera, faltan);
                Mostrar("Cierre", campera && !botones, faltan);
                Mostrar("Botones", campera && botones, faltan);
                // Cintura y CinturaCampera (dentro de Chomba_F): apagadas en campera
                var cinturas = Piezas("Cintura").FindAll(p => !((string)((dynamic)p.Key).Name).Trim().StartsWith(LnCintura));
                foreach (var par in cinturas)
                    EnPowerClip(par.Key, par.Value, s => ((dynamic)s).Visible = !campera);
            });
            return faltan;
        }

        // Pinta "Fondo" o "Forma" dentro de Cierre o Botones
        public int PintarParte(string pieza, string parte, int r, int g, int b)
        {
            int total = 0;
            Comando("Color de " + pieza, () =>
            {
                foreach (var par in Piezas(pieza))
                {
                    var partes = new List<KeyValuePair<object, List<object>>>();
                    Juntar(par.Key, parte, new List<object>(par.Value), partes);
                    foreach (var p in partes)
                    {
                        EnPowerClip(p.Key, p.Value, s => Pintar(s, r, g, b));
                        total++;
                    }
                }
            });
            return total;
        }

        public int PintarPiezas(int r, int g, int b, params string[] nombres)
        {
            int total = 0;
            Comando("Cambiar color", () =>
            {
                foreach (string nombre in nombres)
                    foreach (var par in Piezas(nombre))
                    {
                        EnPowerClip(par.Key, par.Value, s => Pintar(s, r, g, b));
                        total++;
                    }
            });
            return total;
        }
    }
}
