using System;
using System.Collections.Generic;
using System.Linq;

namespace Plantillas
{
    internal class Objeto
    {
        public string Nombre;
        public bool Oculto, Marcado;
        public string Zona = "Pecho";
        public double PosX, PosY;                       // posición original en mm
        public readonly double[] Barra = new double[6]; // 0/1 separar H/V, 2/3 posición, 4/5 juntas
    }

    // Etapa 5: objetos que hay dentro de cada Patron_X
    internal partial class Motor
    {
        private const int MaxObjetos = 60;
        private const double PerfSube = 0.5, PerfLargo = 0.005;

        // La lista va de la capa de adelante a la de atrás
        public readonly List<Objeto> Objetos = new List<Objeto>();

        // Datos de la vista y de la operación en curso
        private double sepFactorX, ladoPerf, centroPerf, sepVal, sepBarra, pasoY;
        private bool sepPerfil, repartirY;
        private int sepAccion; // modo que se aplica; -1 = reiniciar todo

        private static bool Igual(string a, string b)
        {
            return string.Equals((a ?? "").Trim(), b, StringComparison.OrdinalIgnoreCase);
        }

        private static bool EsContenedor(object s)
        {
            return ((string)((dynamic)s).Name ?? "").Trim().StartsWith("contenedor_", StringComparison.OrdinalIgnoreCase);
        }

        private List<KeyValuePair<object, List<object>>> PatronesPuestos()
        {
            if (!HayDocumento() || app.ActivePage.FindShape(Base) == null)
                return new List<KeyValuePair<object, List<object>>>();
            return Todos(Cuerpo(), NombrePatron + "_").Where(p => EsPatron((string)((dynamic)p.Key).Name)).ToList();
        }

        // Hijos de un grupo o PowerClip sin entrar a editarlo, abriendo los Contenedor_x
        private static void Hijos(object forma, List<object> res)
        {
            dynamic s = forma;
            dynamic lista = null;
            if ((int)s.Type == TipoGrupo) lista = s.Shapes;
            else
            {
                try { if (s.PowerClip != null) lista = s.PowerClip.Shapes; }
                catch (Exception) { /* no admite PowerClip */ }
            }
            if (lista == null) return;
            foreach (object h in lista)
                if (EsContenedor(h)) Hijos(h, res);
                else res.Add(h);
        }

        // = RefrescarObjetosPatron
        public void LeerObjetos()
        {
            var marcados = Objetos.Where(o => o.Marcado).Select(o => o.Zona + "|" + o.Nombre).ToList();
            Objetos.Clear();
            // El frente (_F) primero: de ahí salen las posiciones originales
            foreach (var par in PatronesPuestos().OrderBy(p => ((string)((dynamic)p.Key).Name).Trim().EndsWith("_F") ? 0 : 1))
            {
                string zona = ZonaDe((string)((dynamic)par.Key).Name);
                var hijos = new List<object>();
                Hijos(par.Key, hijos);
                foreach (dynamic h in hijos)
                {
                    string nombre = ((string)h.Name ?? "").Trim();
                    if (nombre == "" || Objetos.Count >= MaxObjetos || Objetos.Any(o => o.Zona == zona && Igual(o.Nombre, nombre))) continue;
                    var obj = new Objeto { Nombre = nombre, Zona = zona, Marcado = marcados.Contains(zona + "|" + nombre), Oculto = !(bool)h.Visible };
                    for (int m = 0; m < 6; m++) obj.Barra[m] = LeerBarra((object)h, m);
                    obj.PosX = (double)h.CenterX * MmPorUnidad - LeerSep((object)h, 1);
                    obj.PosY = (double)h.CenterY * MmPorUnidad - LeerSep((object)h, 2);
                    Objetos.Add(obj);
                }
            }
            var ordenados = Objetos.OrderBy(o => o.Zona, StringComparer.Ordinal).ToList();
            Objetos.Clear();
            Objetos.AddRange(ordenados);
        }

        // MD = manga derecha, MI = manga izquierda (según el nombre del Patron_X)
        private static string ZonaDe(string patron)
        {
            return patron.Contains("_MD_") ? "Manga derecha" : patron.Contains("_MI_") ? "Manga izquierda" : "Pecho";
        }

        // ---------- Recorrer los patrones ----------

        // = AplicarObjetoPatron + AplicarEnPatron
        private void EnObjetos(Objeto objeto, Action<object, List<object>> accion, List<string> avisos)
        {
            foreach (var par in PatronesPuestos())
            {
                string patron = ((string)((dynamic)par.Key).Name).Trim();
                if (ZonaDe(patron) != objeto.Zona) continue;
                string nombre = objeto.Nombre;
                string vista = patron.Substring(NombrePatron.Length).ToUpperInvariant();
                sepFactorX = vista.EndsWith("_F") || vista.EndsWith("_PI") ? 1 : -1;
                sepPerfil = vista.EndsWith("_PI") || vista.EndsWith("_PD");
                ladoPerf = 0;
                bool hayCentro = par.Value.Count > 0;
                if (hayCentro) centroPerf = ((dynamic)par.Value[par.Value.Count - 1]).CenterX;
                try { EnPowerClip(par.Key, par.Value, d => EnHijos(d, nombre, accion, hayCentro)); }
                catch (Exception ex) { avisos.Add("No pude cambiar " + nombre + " en " + patron + ": " + ex.Message); }
            }
        }

        private void EnHijos(object cont, string nombre, Action<object, List<object>> accion, bool hayCentro)
        {
            dynamic c = cont;
            if ((int)c.Type == TipoGrupo) { EnLista((object)c.Shapes, nombre, accion, hayCentro); return; }
            if (c.PowerClip == null) return;
            c.PowerClip.EnterEditMode();
            try { EnLista((object)app.ActiveLayer.Shapes, nombre, accion, hayCentro); }
            finally { c.PowerClip.LeaveEditMode(); }
        }

        private void EnLista(object shapes, string nombre, Action<object, List<object>> accion, bool hayCentro)
        {
            var cola = new List<object>();
            foreach (object h in (dynamic)shapes) cola.Add(h);
            foreach (dynamic h in cola)
            {
                if (Igual((string)h.Name, nombre)) accion((object)h, cola);
                else if (EsContenedor((object)h))
                {
                    double antes = ladoPerf;
                    if (hayCentro) ladoPerf = (double)h.CenterX < centroPerf ? -1 : 1;
                    EnHijos((object)h, nombre, accion, hayCentro);
                    ladoPerf = antes;
                }
            }
        }

        private string CambiarMarcados(string titulo, Action<object> accion)
        {
            var avisos = new List<string>();
            Comando(titulo, () =>
            {
                foreach (var o in Objetos.Where(x => x.Marcado).ToList())
                    EnObjetos(o, (h, lista) => accion(h), avisos);
            });
            return Unir(avisos);
        }

        public string ColorObjetos(bool contorno, int r, int g, int b)
        {
            Tinta t = NuevaTinta(r, g, b);
            return CambiarMarcados("Color de objetos", h => Aplicar(h, t, contorno));
        }

        public string GrosorObjetos(double mm)
        {
            return CambiarMarcados("Grosor de objetos", h => Grosor(h, mm));
        }

        public string Visibilidad(Objeto tocado)
        {
            bool ocultar = !tocado.Oculto;
            foreach (var o in Objetos.Where(x => x.Marcado)) o.Oculto = ocultar;
            return CambiarMarcados("Mostrar u ocultar", h => ((dynamic)h).Visible = !ocultar);
        }

        // = ObjFilaMover. dir -1 = hacia adelante, 1 = hacia atrás
        public string Reordenar(int dir)
        {
            int n = Objetos.Count;
            if (n == 0) return "";
            var avisos = new List<string>();
            Comando("Cambiar capa de objetos", () =>
            {
                for (int k = dir < 0 ? 1 : n - 2; k >= 0 && k < n; k -= dir)
                {
                    if (!Objetos[k].Marcado) continue;
                    var yo = Objetos[k];
                    var vecino = Objetos[k + dir];
                    if (vecino.Zona != yo.Zona || vecino.Marcado) continue;
                    EnObjetos(yo, (h, lista) =>
                    {
                        dynamic s = h;
                        dynamic otro = lista.FirstOrDefault(x => Igual((string)((dynamic)x).Name, vecino.Nombre));
                        if (otro != null)
                        {
                            if (dir < 0) s.OrderFrontOf(otro); else s.OrderBackOf(otro);
                        }
                        else if (dir < 0) s.OrderForwardOne();
                        else s.OrderBackwardOne();
                    }, avisos);
                    Objetos[k] = vecino;
                    Objetos[k + dir] = yo;
                }
            });
            return Unir(avisos);
        }

        // ---------- Separación ----------

        // = AplicarSepUI. accion: 0 = mover, 1 = reiniciar el modo, 2 = reiniciar todo
        public string Separar(int modo, double mm, int accion)
        {
            var marcados = Objetos.Where(o => accion == 2 || o.Marcado).ToList();
            if (marcados.Count == 0) return "Marcá al menos un objeto.";
            if (accion != 0) mm = 0;
            sepAccion = accion == 2 ? -1 : modo;
            bool horizontal = modo % 2 == 0;
            bool reparte = accion == 0 && modo < 2 && marcados.Count > 1;
            repartirY = reparte && !horizontal;

            Func<Objeto, double> pos = o => horizontal ? o.PosX : o.PosY;
            var orden = marcados.OrderBy(pos).ToList();
            double paso = orden.Count > 1 ? (pos(orden[orden.Count - 1]) - pos(orden[0])) / (orden.Count - 1) : 0;
            double media = marcados.Average(pos);
            if (repartirY) pasoY = paso + mm;

            var avisos = new List<string>();
            Comando(accion == 0 ? "Mover objetos" : "Reiniciar objetos", () =>
            {
                foreach (var o in marcados)
                {
                    sepBarra = sepVal = mm;
                    // Separar parejo: misma distancia entre todos
                    if (reparte) sepVal = media + (orden.IndexOf(o) - (orden.Count - 1) / 2.0) * (paso + mm) - pos(o);
                    double valor = sepVal;
                    EnObjetos(o, (h, lista) =>
                    {
                        sepVal = sepPerfil && repartirY ? DestinoEnVista(o, lista, marcados, valor) : valor;
                        SepararObj(h);
                    }, avisos);
                    if (accion == 2) Array.Clear(o.Barra, 0, 6);
                    else o.Barra[modo] = mm;
                }
            });
            return Unir(avisos);
        }

        // En los perfiles el reparto vertical se calcula con lo que hay en esa vista
        private double DestinoEnVista(Objeto yo, List<object> lista, List<Objeto> marcados, double defecto)
        {
            var pos = new Dictionary<Objeto, double>();
            foreach (var o in marcados)
            {
                var ys = lista.Where(h => Igual((string)((dynamic)h).Name, o.Nombre))
                    .Select(h => (double)((dynamic)h).CenterY * MmPorUnidad - LeerSep(h, 2)).ToList();
                if (ys.Count > 0) pos[o] = ys.Average();
            }
            if (!pos.ContainsKey(yo) || pos.Count < 2) return defecto;
            int antes = pos.Keys.Count(o => pos[o] < pos[yo] || (pos[o] == pos[yo] && marcados.IndexOf(o) < marcados.IndexOf(yo)));
            return pos.Values.Average() + (antes - (pos.Count - 1) / 2.0) * pasoY - pos[yo];
        }

        private static double LeerSep(object h, int i)
        {
            try { return Convert.ToDouble((object)((dynamic)h).Properties["ChombasSep", i]); }
            catch (Exception) { return 0; }
        }

        private static void Anotar(object h, int i, double v) { ((dynamic)h).Properties["ChombasSep", i] = v; }

        // La marca 17 indica el formato actual; 18 y 19 son "mover juntas"
        private static double LeerComp(object h, int m)
        {
            if (m >= 4) return LeerSep(h, 14 + m);
            return LeerSep(h, 17) == 1 ? LeerSep(h, 11 + m) : 0;
        }

        private static double LeerBarra(object h, int m)
        {
            if (m >= 2) return LeerComp(h, m);
            return LeerSep(h, 17) == 1 ? LeerSep(h, 15 + m) : 0;
        }

        // = SepararObj: cambia solo el modo actual y mueve el objeto a la suma de todos
        private void SepararObj(object forma)
        {
            dynamic h = forma;
            var c = new double[6];
            for (int m = 0; m < 6; m++) c[m] = LeerComp(forma, m);
            var b = new[] { LeerBarra(forma, 0), LeerBarra(forma, 1) };
            if (sepAccion < 0) { c = new double[6]; b = new double[2]; }
            else
            {
                c[sepAccion] = sepVal;
                if (sepAccion < 2) b[sepAccion] = sepBarra;
            }

            double destX, destY = c[1] + c[3] + c[5];
            if (sepPerfil)
            {
                double abre = b[0] + c[4] + c[2]; // = PERFIL_POS_ABRE
                destX = ladoPerf != 0 ? abre * ladoPerf : -abre * sepFactorX;
                destY += abre * PerfSube;
                EscalarPerfil(forma, 1 + abre * PerfLargo, 1);
            }
            else destX = (c[0] + c[2] + c[4]) * sepFactorX;

            h.Move((destX - LeerSep(forma, 1)) / MmPorUnidad, (destY - LeerSep(forma, 2)) / MmPorUnidad);
            Anotar(forma, 1, destX);
            Anotar(forma, 2, destY);
            for (int m = 0; m < 4; m++) Anotar(forma, 11 + m, c[m]);
            Anotar(forma, 15, b[0]);
            Anotar(forma, 16, b[1]);
            Anotar(forma, 17, 1);
            Anotar(forma, 18, c[4]);
            Anotar(forma, 19, c[5]);
        }

        // Deja el objeto en la escala pedida respecto del original, sin moverle el centro
        private static void EscalarPerfil(object forma, double fx, double fy)
        {
            fx = Math.Max(0.5, fx);
            fy = Math.Max(0.5, fy);
            double antX = LeerSep(forma, 5), antY = LeerSep(forma, 6);
            if (antX <= 0) antX = 1;
            if (antY <= 0) antY = 1;
            if (Math.Abs(fx - antX) < 1e-6 && Math.Abs(fy - antY) < 1e-6) return;
            dynamic h = forma;
            double cx = h.CenterX, cy = h.CenterY;
            h.Stretch(fx / antX, fy / antY);
            h.CenterX = cx;
            h.CenterY = cy;
            Anotar(forma, 5, fx);
            Anotar(forma, 6, fy);
        }

        // = CorrerAjustes: quita (-1) o repone (1) la separación antes y después de voltear
        private void Correr(object cont, int signo)
        {
            dynamic c = cont;
            if ((int)c.Type == TipoGrupo)
            {
                foreach (object h in c.Shapes) CorrerUno(h, signo);
                return;
            }
            if (c.PowerClip == null) return;
            c.PowerClip.EnterEditMode();
            try
            {
                var lista = new List<object>();
                foreach (object h in app.ActiveLayer.Shapes) lista.Add(h);
                foreach (object h in lista) CorrerUno(h, signo);
            }
            finally { c.PowerClip.LeaveEditMode(); }
        }

        private void CorrerUno(object h, int signo)
        {
            if (EsContenedor(h)) { Correr(h, signo); return; }
            double dx = LeerSep(h, 1), dy = LeerSep(h, 2);
            if (dx != 0 || dy != 0) ((dynamic)h).Move(signo * dx / MmPorUnidad, signo * dy / MmPorUnidad);
        }
    }
}
