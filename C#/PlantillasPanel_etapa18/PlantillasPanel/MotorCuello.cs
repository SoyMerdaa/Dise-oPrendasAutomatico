using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Plantillas
{
    // Etapa 4: cuello (solo Chomba). LineaCuello_X va dentro de ContCuello_X.
    internal partial class Motor
    {
        private const string LineaCuello = "LineaCuello";
        private static readonly string[] VistasCuello = { "_Izq_F", "_Der_F", "_MID_F", "_MID_D", "_MID_PI", "_MID_PD" };
        // Por vista, en el orden de VistasCuello (= ANGULOS_SEP_CV, ESCALA_CV e INVERTIR_CV)
        private static readonly double[] AnguloC = { 13, 347, 90, 90, 72, 72 };
        private static readonly double[] EscalaC = { 5, 5, 5, 5, 5, 5 }; // % por mm recorrido
        private const string InvertirC = "_Der_F";

        private int nCuello, sepCuello, espCuello = 10;
        private Tinta colCuello, colDetalle; // null = sin elegir

        public int CantidadCuello { get { return nCuello; } }
        public int SeparacionCuello { get { return sepCuello; } }
        public int EspaciadoCuello { get { return espCuello; } }
        public bool UsaCuello { get { return tipoActual == "Chomba" || (tipoActual == "Buzo" && EnCuello()); } }
        public Tinta ColorDeCuello { get { return colCuello; } }
        public Tinta ColorDeDetalle { get { return colDetalle; } }

        public string PonerCantidadCuello(int n)
        {
            if (n < 0 || n > MaxLineas) throw new ArgumentException("El máximo es " + MaxLineas + " líneas.");
            Cuerpo2();
            nCuello = n;
            return PonerLineasCuello();
        }

        public string PonerSeparacionCuello(int valor)
        {
            int delta = valor - sepCuello;
            if (delta == 0 || !HayDocumento()) return "";
            var avisos = new List<string>();
            Comando("Mover líneas del cuello", () =>
            {
                foreach (string lado in VistasCuello) MoverCuello(lado, delta * PasoSep, avisos);
                sepCuello = valor;
            });
            return Unir(avisos);
        }

        public string PonerEspaciadoCuello(int valor)
        {
            if (valor == espCuello) return "";
            espCuello = valor;
            if (nCuello >= 2 && HayDocumento()) return PonerLineasCuello();
            GuardarEstado();
            return "";
        }

        private string PonerLineasCuello()
        {
            Cuerpo2();
            var avisos = new List<string>();
            Comando("Líneas de cuello", () =>
            {
                if (nCuello > 0 && VistasCuello.Any(FaltaBaseC)) ImportarCuello(avisos);
                foreach (string lado in VistasCuello) AjustarCuello(lado, avisos);
            });
            return Unir(avisos);
        }

        private KeyValuePair<object, List<object>> BuscarContC(string lado)
        {
            return BuscarConRuta(Cuerpo2(), "ContCuello" + lado);
        }

        private bool FaltaBaseC(string lado)
        {
            object cont = BuscarContC(lado).Key;
            return cont != null && Buscar(cont, LineaCuello + lado) == null;
        }

        // = ImportarLineasC
        private void ImportarCuello(List<string> avisos)
        {
            string archivo = Ruta + @"Cuellos\" + (tipoActual == "Buzo" ? "LineaCuelloCampera.cdr" : "LineaCuello.cdr");
            if (!File.Exists(archivo)) { avisos.Add("No encontré " + archivo); return; }

            estCuello.HayOri = false;
            Importar(archivo);
            dynamic sel = app.ActiveSelection.Shapes;
            if (sel.Count == 1)
            {
                dynamic unico = sel[1];
                string n = ((string)unico.Name).Trim().Replace("LineaCuelloCampera", LineaCuello);
                if ((int)unico.Type == TipoGrupo && !VistasCuello.Any(v => n == LineaCuello + v))
                    app.ActiveSelection.Ungroup();
            }

            var piezas = new List<object>();
            foreach (object s in app.ActiveSelection.Shapes) piezas.Add(s);

            foreach (dynamic s in piezas)
            {
                string nombre = ((string)s.Name).Trim().Replace("LineaCuelloCampera", LineaCuello);
                string lado = VistasCuello.FirstOrDefault(v => string.Equals(nombre, LineaCuello + v, StringComparison.OrdinalIgnoreCase));
                if (lado != null)
                {
                    s.Name = LineaCuello + lado;
                    var cont = BuscarContC(lado);
                    if (cont.Key == null)
                    {
                        avisos.Add("No encontré ContCuello" + lado + " en la plantilla.");
                        s.Delete();
                    }
                    else if (!FaltaBaseC(lado)) s.Delete();
                    else
                    {
                        if (!estCuello.HayOri) LeerOriginal((object)s, estCuello);
                        Colocar((object)s, cont, LineaCuello + lado, avisos);
                        MoverCuello(lado, sepCuello * PasoSep, avisos);
                    }
                }
                else if (nombre == "Ancla" || nombre == "Icono") s.Delete();
                else avisos.Add("Quedó en la hoja un objeto que no es una línea de cuello: " + nombre);
            }
        }

        // = AjustarLadoC
        private void AjustarCuello(string lado, List<string> avisos)
        {
            var cont = BuscarContC(lado);
            if (cont.Key == null) return;
            string nombre = LineaCuello + lado;
            Editar(cont, nombre, avisos, () =>
            {
                object base1 = null;
                foreach (object s in ListarLineas(nombre))
                {
                    if (base1 == null && (string)((dynamic)s).Name == nombre) base1 = s;
                    else ((dynamic)s).Delete();
                }
                if (base1 == null) return;

                dynamic linea = base1;
                if (!estCuello.HayOri) LeerOriginal(base1, estCuello);
                if (nCuello == 0) { linea.Delete(); return; }

                double dx, dy;
                double paso = Espaciar(lado, base1, EspaciadoMm(espCuello) / MmPorUnidad, out dx, out dy);
                for (int k = 2; k <= nCuello; k++)
                {
                    dynamic copia = linea.Duplicate(dx * (k - 1), dy * (k - 1));
                    copia.Name = nombre + "_" + k;
                    Escalar((object)copia, lado, paso * (k - 1));
                }
                EstiloLineas(nombre, estCuello);
            });
        }

        private void MoverCuello(string lado, double dist, List<string> avisos)
        {
            var cont = BuscarContC(lado);
            string nombre = LineaCuello + lado;
            if (dist == 0 || !TieneLinea(cont, nombre)) return;
            Editar(cont, nombre, avisos, () =>
            {
                double dx, dy;
                Direccion(lado, dist, out dx, out dy);
                foreach (object o in ListarLineas(nombre))
                {
                    ((dynamic)o).Move(dx, dy);
                    Escalar(o, lado, dist);
                }
            });
        }

        // = DireccionSepC
        private static void Direccion(string lado, double dist, out double dx, out double dy)
        {
            double rad = AnguloC[Array.IndexOf(VistasCuello, lado)] * Math.PI / 180;
            if (lado == InvertirC) dist = -dist;
            dx = Math.Cos(rad) * dist;
            dy = Math.Sin(rad) * dist;
        }

        private static double Factor(string lado, double dist)
        {
            return Math.Exp(EscalaC[Array.IndexOf(VistasCuello, lado)] / 100 * dist * MmPorUnidad);
        }

        // = EscalarLineaC: crece o se achica sin mover el centro
        private static void Escalar(object linea, string lado, double dist)
        {
            if (dist == 0) return;
            dynamic s = linea;
            double f = Factor(lado, dist), cx = s.CenterX, cy = s.CenterY;
            s.Stretch(f, f);
            s.CenterX = cx;
            s.CenterY = cy;
        }

        // = EspVectorC: corrige el desplazamiento para que, ya escalada la copia, la
        // distancia media entre curvas sea "gap". Devuelve el recorrido usado
        private static double Espaciar(string lado, object linea, double gap, out double dx, out double dy)
        {
            Direccion(lado, gap, out dx, out dy);
            if (gap <= 0) return gap;
            try
            {
                dynamic s = linea, h = linea;
                while ((int)h.Type == TipoGrupo && (int)h.Shapes.Count > 0) h = h.Shapes[1];
                dynamic sp = h.Curve.SubPaths[1];
                int total = sp.Nodes.Count;
                if (total < 2) return gap;
                int nn = (bool)sp.Closed ? total + 1 : total;

                double[] ax = new double[nn], ay = new double[nn], cum = new double[nn];
                for (int i = 0; i < nn; i++)
                {
                    dynamic nodo = sp.Nodes[i % total + 1];
                    ax[i] = nodo.PositionX;
                    ay[i] = nodo.PositionY;
                    if (i > 0) cum[i] = cum[i - 1] + Largo(ax[i] - ax[i - 1], ay[i] - ay[i - 1]);
                }
                if (cum[nn - 1] <= 0) return gap;

                // 60 puntos repartidos a lo largo de la línea
                const int NQ = 60;
                double[] qx = new double[NQ], qy = new double[NQ];
                for (int i = 0, j = 0; i < NQ; i++)
                {
                    double meta = cum[nn - 1] * i / (NQ - 1);
                    while (j < nn - 2 && cum[j + 1] < meta) j++;
                    double tramo = cum[j + 1] - cum[j];
                    double fr = tramo > 0 ? (meta - cum[j]) / tramo : 0;
                    qx[i] = ax[j] + fr * (ax[j + 1] - ax[j]);
                    qy[i] = ay[j] + fr * (ay[j + 1] - ay[j]);
                }

                double ux, uy;
                Direccion(lado, 1, out ux, out uy);
                // = ESPACIADO_PERPENDICULAR
                double vx = qx[NQ - 1] - qx[0], vy = qy[NQ - 1] - qy[0], d = Largo(vx, vy);
                if (d > 0)
                {
                    double nx = -vy / d, ny = vx / d;
                    if (nx * ux + ny * uy < 0) { nx = -nx; ny = -ny; }
                    ux = nx;
                    uy = ny;
                }

                double cx = s.CenterX, cy = s.CenterY, t = gap;
                for (int vuelta = 0; vuelta < 10; vuelta++)
                {
                    double f = Factor(lado, t), suma = 0;
                    int cuenta = 0;
                    // Solo el 60 % central (índices 12 a 48 del VBA, que cuenta desde 1)
                    for (int i = 11; i <= 47; i++, cuenta++)
                    {
                        double px = cx + t * ux + f * (qx[i] - cx), py = cy + t * uy + f * (qy[i] - cy);
                        double min = double.MaxValue;
                        for (int j = 0; j < nn - 1; j++)
                            min = Math.Min(min, Distancia(px, py, ax[j], ay[j], ax[j + 1], ay[j + 1]));
                        suma += min;
                    }
                    double media = suma / cuenta;
                    if (media < 1e-9) break;
                    t = t * gap / media;
                    if (t > gap * 8) { t = gap * 8; break; }
                }
                dx = t * ux;
                dy = t * uy;
                return t;
            }
            catch (Exception) { return gap; } // no es una curva: queda la dirección de la vista
        }

        private static double Largo(double x, double y) { return Math.Sqrt(x * x + y * y); }

        // Distancia de un punto a un segmento
        private static double Distancia(double px, double py, double x1, double y1, double x2, double y2)
        {
            double vx = x2 - x1, vy = y2 - y1, w = vx * vx + vy * vy;
            double u = w <= 0 ? 0 : Math.Max(0, Math.Min(1, ((px - x1) * vx + (py - y1) * vy) / w));
            return Largo(px - x1 - u * vx, py - y1 - u * vy);
        }

        // ---------- Colores ----------

        public string ColorCuello(int r, int g, int b)
        {
            colCuello = NuevaTinta(r, g, b);
            return PintarCuello();
        }

        public string ColorDetalle(int r, int g, int b)
        {
            colDetalle = NuevaTinta(r, g, b);
            return PintarDetalle();
        }

        // = AplicarFormasC + PintarPerfilDetrasC
        private string PintarCuello()
        {
            object cuerpo = Cuerpo2();
            var avisos = new List<string>();
            Comando("Color del cuello", () =>
            {
                var conts = VistasCuello.Select(BuscarContC).Where(p => p.Key != null).ToList();
                var detras = Todos(cuerpo, "").Where(p => Normal((string)((dynamic)p.Key).Name).StartsWith("perfildetr"));
                PintarTodos(conts.Concat(detras).ToList(), colCuello, avisos);
            });
            return Unir(avisos);
        }

        private string PintarDetalle()
        {
            object cuerpo = Cuerpo2();
            var avisos = new List<string>();
            Comando("Color de Detalle", () =>
            {
                var hallados = Todos(cuerpo, "Detalle");
                if (hallados.Count == 0) avisos.Add("No encontré ningún objeto llamado Detalle.");
                PintarTodos(hallados, colDetalle, avisos);
            });
            return Unir(avisos);
        }

        private void PintarTodos(List<KeyValuePair<object, List<object>>> formas, Tinta t, List<string> avisos)
        {
            foreach (var par in formas)
            {
                try { EnPowerClip(par.Key, par.Value, o => Aplicar(o, t, false)); }
                catch (Exception ex) { avisos.Add("No pude pintar el cuello: " + ex.Message); }
            }
        }

        private static string Normal(string nombre)
        {
            return (nombre ?? "").ToLowerInvariant().Replace(" ", "").Replace("_", "").Replace("-", "");
        }

        // = ReaplicarCuello
        private string ReaplicarCuello()
        {
            if (!UsaCuello) { nCuello = 0; return ""; }
            var avisos = new List<string>();
            try
            {
                if (nCuello > 0) avisos.Add(PonerLineasCuello());
                if (colCuello != null) avisos.Add(PintarCuello());
                if (colDetalle != null) avisos.Add(PintarDetalle());
            }
            catch (Exception ex) { avisos.Add("Error en el cuello: " + ex.Message); }
            return Unir(avisos.Where(a => a != "").ToList());
        }
    }
}
