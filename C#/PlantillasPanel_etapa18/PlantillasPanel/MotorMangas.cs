using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Plantillas
{
    // Color elegido o leído de Corel. Sin = transparente; si no, Color es un objeto Color de Corel
    internal class Tinta
    {
        public bool Sin;
        public object Color;
    }

    // Etapa 3: líneas y colores de las mangas.
    // MangX está en la plantilla, ContX dentro de su PowerClip y LineaX dentro de ContX.
    internal partial class Motor
    {
        public const int MaxLineas = 20;
        private const string NombreLinea = "Linea";
        private const double MmPorUnidad = 25.4;   // = MM_POR_UNIDAD
        private const double PasoSep = 0.002;      // = paso
        private const double PasoEspMm = 0.05;     // = PASO_ESP_MM
        private const double AnguloLineas = 48;    // = ANGULO y ANGULO_LINEAS
        private const double AnguloPerfil = 90;
        private const double GrosorDefMm = 0.2;
        private static readonly string[] VistasManga = { "Izq_F", "Der_F", "Izq_D", "Der_D", "Izq_PI", "Der_PD" };

        private int nLineas, separacion, espaciado = 10;

        private class Estilos
        {
            public readonly Tinta[] Cont = new Tinta[MaxLineas];   // elegido. null = original
            public readonly Tinta[] Forma = new Tinta[MaxLineas];
            public readonly double[] Gros = new double[MaxLineas]; // mm. 0 = original
            public Tinta OriCont, OriForma;
            public double OriGros;
            public bool HayOri;
        }
        private readonly Estilos estManga = new Estilos(), estCuello = new Estilos();
        private Estilos Est(bool cuello) { return cuello ? estCuello : estManga; }

        // [0] = izquierda, [1] = derecha. null = sin elegir
        private readonly Tinta[] colPuno = new Tinta[2];
        private readonly Tinta[] colManga = new Tinta[2];

        public int CantidadLineas { get { return nLineas; } }
        public int Separacion { get { return separacion; } }
        public int Espaciado { get { return espaciado; } }
        public static double EspaciadoMm(int valor) { return valor * PasoEspMm; }
        // = UsaCat("Mangas")
        public bool UsaMangas { get { return tipoActual != "Bandera"; } }

        // ---------- Cantidad, separación y espaciado ----------

        public string PonerCantidad(int n)
        {
            if (n < 0 || n > MaxLineas) throw new ArgumentException("El máximo es " + MaxLineas + " líneas.");
            Cuerpo2();
            nLineas = n;
            return PonerLineas();
        }

        public string PonerSeparacion(int valor)
        {
            int delta = valor - separacion;
            if (delta == 0 || !HayDocumento()) return "";
            var avisos = new List<string>();
            Comando("Mover líneas", () =>
            {
                foreach (string lado in Lados()) MoverLineas(lado, delta * PasoSep, avisos);
                separacion = valor;
            });
            return Unir(avisos);
        }

        public string PonerEspaciado(int valor)
        {
            if (valor == espaciado) return "";
            espaciado = valor;
            if (nLineas >= 2 && HayDocumento()) return PonerLineas();
            GuardarEstado();
            return "";
        }

        // = PonerLineas + Reconstruir
        private string PonerLineas()
        {
            Cuerpo2();
            var avisos = new List<string>();
            Comando("Líneas de manga", () =>
            {
                string[] lados = Lados();
                if (nLineas > 0 && lados.Any(FaltaBase)) ImportarLineas(avisos);
                foreach (string lado in lados)
                    if (nLineas > 0 || !FaltaBase(lado)) AjustarLado(lado, avisos);
            });
            return Unir(avisos);
        }

        // = ImportarLineas
        private void ImportarLineas(List<string> avisos)
        {
            string archivo = Ruta + @"Mangas\Linea.cdr";
            string buzo = Ruta + @"Mangas\LineaCampera.cdr";
            if (tipoActual == "Buzo" && File.Exists(buzo)) archivo = buzo;
            if (!File.Exists(archivo)) { avisos.Add("No encontré " + archivo); return; }

            estManga.HayOri = false;
            Importar(archivo);
            dynamic sel = app.ActiveSelection.Shapes;
            if (sel.Count == 1)
            {
                dynamic unico = sel[1];
                if ((int)unico.Type == TipoGrupo && !EsLinea((string)unico.Name))
                    app.ActiveSelection.Ungroup();
            }

            var piezas = new List<object>();
            foreach (object s in app.ActiveSelection.Shapes) piezas.Add(s);

            foreach (dynamic s in piezas)
            {
                string nombre = s.Name;
                if (EsLinea(nombre))
                {
                    string lado = nombre.Substring(NombreLinea.Length);
                    if (!FaltaBase(lado)) { s.Delete(); continue; }
                    if (!estManga.HayOri) LeerOriginal((object)s, estManga);
                    Colocar((object)s, BuscarCont(lado), NombreLinea + lado, avisos);
                    MoverLineas(lado, separacion * PasoSep, avisos);
                }
                else if (nombre == "Ancla" || nombre == "Icono") s.Delete();
                else avisos.Add("Quedó en la hoja un objeto que no es una línea: " + nombre);
            }
        }

        // = Colocar: baja la línea PowerClip por PowerClip hasta ContX
        private void Colocar(object linea, KeyValuePair<object, List<object>> cont, string nombre, List<string> avisos)
        {
            var cadena = new List<object>(cont.Value) { cont.Key };
            var abiertos = new Stack<object>();
            dynamic s = linea;
            try
            {
                foreach (dynamic nivel in cadena)
                {
                    // Al entrar a un PowerClip las referencias viejas pueden no servir: se buscan de nuevo
                    dynamic destino = abiertos.Count == 0 ? nivel : (EnCapa((string)nivel.Name) ?? nivel);
                    s.AddToPowerClip(destino);
                    destino.PowerClip.EnterEditMode();
                    abiertos.Push((object)destino);
                    s = EnCapa(nombre) ?? s;
                }
            }
            catch (Exception ex) { avisos.Add("Error al colocar " + nombre + ": " + ex.Message); }
            finally
            {
                while (abiertos.Count > 0) ((dynamic)abiertos.Pop()).PowerClip.LeaveEditMode();
            }
        }

        // = AjustarLado: deja la línea base, la repite según la cantidad y le pone el estilo
        private void AjustarLado(string lado, List<string> avisos)
        {
            EnCont(lado, avisos, () =>
            {
                string nombre = NombreLinea + lado;
                object base1 = null;
                foreach (object s in ListarLineas(nombre))
                {
                    if (base1 == null && (string)((dynamic)s).Name == nombre) base1 = s;
                    else ((dynamic)s).Delete();
                }
                if (base1 == null) return;

                dynamic linea = base1;
                if (!estManga.HayOri) LeerOriginal(base1, estManga);
                if (nLineas == 0) { linea.Delete(); return; }

                double dx, dy;
                VectorLinea(lado, EspaciadoMm(espaciado) / MmPorUnidad, base1, out dx, out dy);
                for (int k = 2; k <= nLineas; k++)
                {
                    dynamic copia = linea.Duplicate(dx * (k - 1), dy * (k - 1));
                    copia.Name = nombre + "_" + k;
                }
                EstiloLineas(nombre, estManga);
            });
        }

        private void MoverLineas(string lado, double dist, List<string> avisos)
        {
            if (dist == 0 || FaltaBase(lado) || BuscarCont(lado).Key == null) return;
            EnCont(lado, avisos, () =>
            {
                foreach (object o in ListarLineas(NombreLinea + lado))
                {
                    double dx, dy;
                    VectorLinea(lado, dist, o, out dx, out dy);
                    ((dynamic)o).Move(dx, dy);
                }
            });
        }

        // ---------- Estilo de cada línea ----------

        public string ColorLinea(bool cuello, int k, bool contorno, int r, int g, int b)
        {
            (contorno ? Est(cuello).Cont : Est(cuello).Forma)[k - 1] = NuevaTinta(r, g, b);
            return AplicarEstilo(cuello, "Color de la línea");
        }

        public string QuitarColorLinea(bool cuello, int k, bool contorno)
        {
            (contorno ? Est(cuello).Cont : Est(cuello).Forma)[k - 1] = new Tinta { Sin = true };
            return AplicarEstilo(cuello, "Quitar color de la línea");
        }

        public string GrosorLinea(bool cuello, int k, double mm)
        {
            if (mm <= 0 || mm == GrosorDe(cuello, k)) return "";
            Est(cuello).Gros[k - 1] = mm;
            return AplicarEstilo(cuello, "Grosor de la línea");
        }

        public double GrosorDe(bool cuello, int k) { var e = Est(cuello); return e.Gros[k - 1] > 0 ? e.Gros[k - 1] : e.OriGros; }

        // Para pintar los botones del panel. null = no se sabe
        public Tinta ColorDe(bool cuello, int k, bool contorno)
        {
            var e = Est(cuello);
            return contorno ? e.Cont[k - 1] ?? e.OriCont : e.Forma[k - 1] ?? e.OriForma;
        }

        private string AplicarEstilo(bool cuello, string titulo)
        {
            Cuerpo2();
            var avisos = new List<string>();
            Comando(titulo, () =>
            {
                if (cuello)
                    foreach (string lado in VistasCuello)
                    {
                        string nombre = LineaCuello + lado;
                        var cont = BuscarContC(lado);
                        if (TieneLinea(cont, nombre)) Editar(cont, nombre, avisos, () => EstiloLineas(nombre, estCuello));
                    }
                else
                    foreach (string lado in Lados())
                        if (TieneLinea(BuscarCont(lado), NombreLinea + lado))
                            EnCont(lado, avisos, () => EstiloLineas(NombreLinea + lado, estManga));
            });
            return Unir(avisos);
        }

        private bool TieneLinea(KeyValuePair<object, List<object>> cont, string nombre)
        {
            return cont.Key != null && Buscar(cont.Key, nombre) != null;
        }

        private void EstiloLineas(string nombre, Estilos e)
        {
            bool cuello = e == estCuello;
            foreach (object o in ListarLineas(nombre))
            {
                string n = ((dynamic)o).Name;
                int k = 1;
                if (n != nombre && !int.TryParse(n.Substring(nombre.Length).TrimStart('_'), out k)) continue;
                if (k < 1 || k > MaxLineas) continue;
                Aplicar(o, ColorDe(cuello, k, true), true);
                Aplicar(o, ColorDe(cuello, k, false), false);
                if (GrosorDe(cuello, k) > 0) Grosor(o, GrosorDe(cuello, k));
            }
        }

        // = LeerOriginal. Guarda copias del color, así se respeta CMYK o Pantone
        private void LeerOriginal(object forma, Estilos e)
        {
            dynamic h = forma;
            while ((int)h.Type == TipoGrupo && (int)h.Shapes.Count > 0) h = h.Shapes[1];
            e.OriCont = e.OriForma = null;
            e.OriGros = 0;
            try
            {
                if ((int)h.Outline.Type == 0) e.OriCont = new Tinta { Sin = true };
                else
                {
                    e.OriCont = new Tinta { Color = Copiar((object)h.Outline.Color) };
                    e.OriGros = Math.Round((double)h.Outline.Width * MmPorUnidad, 3);
                }
                int relleno = (int)h.Fill.Type;
                if (relleno == 0) e.OriForma = new Tinta { Sin = true };
                else if (relleno == 1) e.OriForma = new Tinta { Color = Copiar((object)h.Fill.UniformColor) };
            }
            catch (Exception) { /* objeto sin relleno ni contorno legibles */ }
            e.HayOri = true;
        }

        private object Copiar(object color)
        {
            dynamic c = app.CreateColor();
            c.CopyAssign((dynamic)color);
            return c;
        }

        private Tinta NuevaTinta(int r, int g, int b)
        {
            return new Tinta { Color = (object)app.CreateRGBColor(r, g, b) };
        }

        public int[] Rgb(Tinta t)
        {
            if (t == null || t.Sin) return null;
            dynamic c = Copiar(t.Color);
            c.ConvertToRGB();
            return new[] { (int)c.RGBRed, (int)c.RGBGreen, (int)c.RGBBlue };
        }

        // = AplicarColor / PintarRec / QuitarRec
        private void Aplicar(object forma, Tinta t, bool contorno)
        {
            if (t == null) return;
            dynamic s = forma;
            if ((int)s.Type == TipoGrupo)
            {
                foreach (object h in s.Shapes) Aplicar(h, t, contorno);
            }
            else if (contorno)
            {
                if (t.Sin) { s.Outline.SetNoOutline(); return; }
                if ((int)s.Outline.Type == 0) s.Outline.Width = GrosorDefMm / MmPorUnidad;
                s.Outline.Color.CopyAssign((dynamic)t.Color);
            }
            else if (t.Sin) s.Fill.ApplyNoFill();
            else s.Fill.ApplyUniformFill((dynamic)t.Color);
        }

        private void Grosor(object forma, double mm)
        {
            dynamic s = forma;
            if ((int)s.Type == TipoGrupo)
                foreach (object h in s.Shapes) Grosor(h, mm);
            else
            {
                try { if ((int)s.Outline.Type != 0) s.Outline.Width = mm / MmPorUnidad; }
                catch (Exception) { /* no admite contorno */ }
            }
        }

        // ---------- Color de puño (ContX) y manga (MangX) ----------

        public string ColorManga(bool puno, int lado, int r, int g, int b)
        {
            (puno ? colPuno : colManga)[lado] = NuevaTinta(r, g, b);
            return PintarMangas();
        }

        // Quitar color actúa sobre los dos lados
        public string QuitarColorManga(bool puno)
        {
            var destino = puno ? colPuno : colManga;
            destino[0] = destino[1] = new Tinta { Sin = true };
            return PintarMangas();
        }

        public Tinta ColorDeManga(bool puno, int lado) { return (puno ? colPuno : colManga)[lado]; }

        // = AplicarFormas
        private string PintarMangas()
        {
            Cuerpo2();
            var avisos = new List<string>();
            Comando("Color de la manga", () =>
            {
                foreach (string lado in Lados())
                {
                    int i = lado.StartsWith("Der") ? 1 : 0;
                    PintarPorNombre("Mang" + lado, colManga[i], avisos);
                    PintarPorNombre("Cont" + lado, colPuno[i], avisos);
                }
            });
            return Unir(avisos);
        }

        private void PintarPorNombre(string nombre, Tinta t, List<string> avisos)
        {
            if (t == null) return;
            var par = BuscarConRuta((object)Cuerpo2(), nombre);
            if (par.Key == null) { avisos.Add("No encontré el objeto " + nombre + " en la plantilla."); return; }
            try { EnPowerClip(par.Key, par.Value, o => Aplicar(o, t, false)); }
            catch (Exception ex) { avisos.Add("No pude pintar " + nombre + ": " + ex.Message); }
        }

        // ---------- Dirección (perpendicular a cada línea) ----------

        // = VectorLinea + Direccion + NormalDe
        private static void VectorLinea(string lado, double dist, object linea, out double dx, out double dy)
        {
            double grados = lado.EndsWith("_PI") || lado.EndsWith("_PD") ? AnguloPerfil : AnguloLineas;
            double rad = grados * Math.PI / 180;
            double rx = Math.Cos(rad), ry = Math.Sin(rad);
            if (lado == "Der" || lado == "Der_F" || lado == "Der_D") rx = -rx;

            double nx = rx, ny = ry; // si no se puede leer la curva, queda la referencia
            try
            {
                dynamic h = linea;
                while ((int)h.Type == TipoGrupo && (int)h.Shapes.Count > 0) h = h.Shapes[1];
                dynamic sp = h.Curve.SubPaths[1];
                int n = sp.Nodes.Count;
                double mejor = 0, vx = 0, vy = 0;
                for (int i = 1; i <= n; i++)
                {
                    int j = i + 1;
                    if (j > n) { if ((bool)sp.Closed) j = 1; else break; }
                    double ddx = (double)sp.Nodes[j].PositionX - (double)sp.Nodes[i].PositionX;
                    double ddy = (double)sp.Nodes[j].PositionY - (double)sp.Nodes[i].PositionY;
                    double l = Math.Sqrt(ddx * ddx + ddy * ddy);
                    if (l > mejor) { mejor = l; vx = ddx; vy = ddy; }
                }
                if (mejor > 0)
                {
                    nx = -vy / mejor;
                    ny = vx / mejor;
                    if (rx * nx + ry * ny < 0) { nx = -nx; ny = -ny; }
                }
            }
            catch (Exception) { /* no es una curva */ }
            dx = nx * dist;
            dy = ny * dist;
        }

        // ---------- Búsquedas ----------

        private object Cuerpo2()
        {
            if (!HayDocumento()) throw new InvalidOperationException("Abrí un documento primero.");
            return Cuerpo();
        }

        private KeyValuePair<object, List<object>> BuscarConRuta(object raiz, string nombre)
        {
            return Todos(raiz, nombre).FirstOrDefault(p => MismoNombre(p.Key, nombre));
        }

        // Vistas de la plantilla. Si no tiene nombres con vista (ej. buzo), usa Izq y Der
        private string[] Lados()
        {
            object cuerpo = Cuerpo2();
            return VistasManga.Any(v => Buscar(cuerpo, "Mang" + v) != null) ? VistasManga : new[] { "Izq", "Der" };
        }

        // ContX buscado dentro de MangX. La ruta empieza en la plantilla. Key null = no está
        private KeyValuePair<object, List<object>> BuscarCont(string lado)
        {
            var mang = BuscarConRuta(Cuerpo2(), "Mang" + lado);
            if (mang.Key == null) return mang;
            var cont = BuscarConRuta(mang.Key, "Cont" + lado);
            if (cont.Key == null) return cont;
            return new KeyValuePair<object, List<object>>(cont.Key, mang.Value.Concat(cont.Value).ToList());
        }

        // True = hay MangX y ContX pero todavía no tiene la línea base
        private bool FaltaBase(string lado)
        {
            object cont = BuscarCont(lado).Key;
            return cont != null && Buscar(cont, NombreLinea + lado) == null;
        }

        // = Entrar ... Salir: ejecuta la acción editando el contenido de ContX
        private void EnCont(string lado, List<string> avisos, Action accion)
        {
            var cont = BuscarCont(lado);
            if (cont.Key == null) avisos.Add("No encontré Mang" + lado + " / Cont" + lado + " en la plantilla.");
            else Editar(cont, lado, avisos, accion);
        }

        private void Editar(KeyValuePair<object, List<object>> cont, string cual, List<string> avisos, Action accion)
        {
            try
            {
                EnPowerClip(cont.Key, cont.Value, o =>
                {
                    dynamic c = o;
                    c.PowerClip.EnterEditMode();
                    try { accion(); }
                    finally { c.PowerClip.LeaveEditMode(); }
                });
            }
            catch (Exception ex) { avisos.Add("Error en las líneas (" + cual + "): " + ex.Message); }
        }

        private object EnCapa(string nombre)
        {
            return app.ActiveLayer.FindShape(Name: nombre, Recursive: true);
        }

        private List<object> ListarLineas(string prefijo)
        {
            var res = new List<object>();
            foreach (object s in app.ActiveLayer.Shapes)
                if (((string)((dynamic)s).Name).StartsWith(prefijo, StringComparison.Ordinal)) res.Add(s);
            return res;
        }

        private static bool EsLinea(string nombre)
        {
            return VistasManga.Concat(new[] { "Izq", "Der" }).Any(v => nombre == NombreLinea + v);
        }

        private static string Unir(List<string> avisos)
        {
            return string.Join(Environment.NewLine, avisos.Distinct());
        }

        // = la parte de mangas de ElegirTipo: repone líneas y colores en la plantilla nueva
        private string ReaplicarMangas()
        {
            if (!UsaMangas) { nLineas = 0; return ""; }
            var avisos = new List<string>();
            try
            {
                if (nLineas > 0) avisos.Add(PonerLineas());
                if (colPuno.Concat(colManga).Any(t => t != null)) avisos.Add(PintarMangas());
            }
            catch (Exception ex) { avisos.Add("Error en las mangas: " + ex.Message); }
            return Unir(avisos.Where(a => a != "").ToList());
        }
    }
}
