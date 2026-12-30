using System;
using System.Globalization;
using System.Linq;

namespace Plantillas
{
    // Etapa 5: guardar y restaurar. Mismo formato "a|b|c" del VBA, en Comments de BaseActual
    internal partial class Motor
    {
        private string ultimoEstado = "";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        // = GuardarEstado
        public void GuardarEstado()
        {
            try
            {
                if (!HayDocumento()) return;
                dynamic cuerpo = app.ActivePage.FindShape(Base);
                if (cuerpo == null) return;
                var p = Enumerable.Repeat("-1", 38).ToArray();
                p[0] = tipoActual; p[1] = "" + nLineas; p[2] = "" + separacion;
                p[6] = ""; p[7] = patronActual; p[8] = "0";
                p[12] = "" + espaciado; p[13] = Texto(estManga);
                p[14] = Num(colPuno[0]); p[15] = Num(colManga[0]);
                Guardar(p, 16, estManga);
                p[22] = "" + nCuello; p[23] = "" + sepCuello; p[24] = "" + espCuello; p[25] = Texto(estCuello);
                p[26] = Num(colCuello);
                Guardar(p, 28, estCuello);
                p[34] = "" + (colPecho == null ? -1 : Largo(colPecho));
                p[35] = Num(colDetalle); p[36] = Num(colPuno[1]); p[37] = Num(colManga[1]);
                string texto = string.Join("|", p);
                ultimoEstado = texto;
                // Sin cambios no se escribe, para no sumar un paso de deshacer
                if ("" + (object)cuerpo.ObjectData["Comments"].Value == texto) return;
                cuerpo.ObjectData["Comments"].Value = texto;
            }
            catch (Exception) { /* igual que el VBA: si no se puede guardar, se sigue */ }
        }

        // = RestaurarEstado. True si cargó algo distinto de lo que había (otro documento o Ctrl+Z)
        public bool Restaurar()
        {
            if (!HayDocumento()) return false;
            dynamic cuerpo = app.ActivePage.FindShape(Base);
            if (cuerpo == null) return false;
            string texto = "" + (object)cuerpo.ObjectData["Comments"].Value;
            if (texto == ultimoEstado) return false;
            string[] p = texto.Split('|');
            if (p.Length < 13) return false;
            ultimoEstado = texto;

            tipoActual = p[0] == "Buzo" || p[0] == "Bandera" ? p[0] : "Chomba";
            nLineas = Entero(p, 1, 0, MaxLineas, 0);
            separacion = Entero(p, 2, -100, 100, 0);
            patronActual = p[7] == "" ? Ninguno : p[7];
            espaciado = Entero(p, 12, 0, 30, 10);
            Cargar(p, 13, 16, estManga);
            colPuno[0] = Leer(p, 14); colManga[0] = Leer(p, 15);
            colPuno[1] = p.Length > 37 ? Leer(p, 36) : colPuno[0];
            colManga[1] = p.Length > 37 ? Leer(p, 37) : colManga[0];
            nCuello = Entero(p, 22, 0, MaxLineas, 0);
            sepCuello = Entero(p, 23, -100, 100, 0);
            espCuello = Entero(p, 24, 0, 30, 10);
            Cargar(p, 25, 28, estCuello);
            colCuello = Leer(p, 26);
            colDetalle = Leer(p, 35);
            int pecho = Entero(p, 34, -1, 0xFFFFFF, -1);
            colPecho = pecho < 0 ? null : new[] { pecho & 255, (pecho >> 8) & 255, (pecho >> 16) & 255 };
            return true;
        }

        private static int Entero(string[] p, int i, int min, int max, int defecto)
        {
            double v;
            if (i >= p.Length || !double.TryParse(p[i], NumberStyles.Float, Inv, out v)) return defecto;
            return (int)Math.Max(min, Math.Min(max, v));
        }

        // Color como lo guarda el VBA: R + G*256 + B*65536; -1 sin elegir, -2 transparente
        private static int Largo(int[] c) { return c[0] + c[1] * 256 + c[2] * 65536; }

        private string Num(Tinta t)
        {
            if (t == null) return "-1";
            return t.Sin ? "-2" : "" + Largo(Rgb(t));
        }

        private Tinta Leer(string[] p, int i)
        {
            int v = Entero(p, i, -2, 0xFFFFFF, -1);
            if (v == -1) return null;
            if (v == -2) return new Tinta { Sin = true };
            return NuevaTinta(v & 255, (v >> 8) & 255, (v >> 16) & 255);
        }

        // contorno,grosor,forma;... una terna por línea
        private string Texto(Estilos e)
        {
            return string.Join(";", Enumerable.Range(0, MaxLineas).Select(i =>
                Num(e.Cont[i]) + "," + (e.Gros[i] > 0 ? e.Gros[i] : -1).ToString(Inv) + "," + Num(e.Forma[i])));
        }

        private void Guardar(string[] p, int i, Estilos e)
        {
            p[i] = e.HayOri ? "1" : "0";
            p[i + 1] = Num(e.OriCont);
            p[i + 2] = Num(e.OriForma);
            p[i + 3] = e.OriGros.ToString(Inv);
            p[i + 4] = Cmyk(e.OriCont);
            p[i + 5] = Cmyk(e.OriForma);
        }

        private string Cmyk(Tinta t)
        {
            if (t == null || t.Sin) return "";
            dynamic c = t.Color;
            if ((int)c.Type != 2) return ""; // 2 = cdrColorCMYK
            return (int)c.CMYKCyan + "," + (int)c.CMYKMagenta + "," + (int)c.CMYKYellow + "," + (int)c.CMYKBlack;
        }

        private Tinta Original(string[] p, int i, int iCmyk)
        {
            Tinta t = Leer(p, i);
            string[] k = iCmyk < p.Length ? p[iCmyk].Split(',') : new string[0];
            if (t != null && !t.Sin && k.Length == 4)
                t.Color = (object)app.CreateCMYKColor(int.Parse(k[0]), int.Parse(k[1]), int.Parse(k[2]), int.Parse(k[3]));
            return t;
        }

        private void Cargar(string[] p, int estilo, int ori, Estilos e)
        {
            bool hay = ori + 5 < p.Length;
            e.HayOri = hay && p[ori] == "1";
            e.OriCont = e.HayOri ? Original(p, ori + 1, ori + 4) : null;
            e.OriForma = e.HayOri ? Original(p, ori + 2, ori + 5) : null;
            e.OriGros = 0;
            if (e.HayOri) double.TryParse(p[ori + 3], NumberStyles.Float, Inv, out e.OriGros);

            string[] filas = estilo < p.Length ? p[estilo].Split(';') : new string[0];
            for (int i = 0; i < MaxLineas; i++)
            {
                string[] f = i < filas.Length ? filas[i].Split(',') : new string[0];
                bool ok = f.Length >= 3;
                // Un valor igual al original se deja en null, así se conserva el CMYK
                e.Cont[i] = ok && !(e.HayOri && f[0] == p[ori + 1]) ? Leer(f, 0) : null;
                e.Forma[i] = ok && !(e.HayOri && f[2] == p[ori + 2]) ? Leer(f, 2) : null;
                double g = 0;
                if (ok) double.TryParse(f[1], NumberStyles.Float, Inv, out g);
                e.Gros[i] = Math.Max(0, g);
            }
        }
    }
}
