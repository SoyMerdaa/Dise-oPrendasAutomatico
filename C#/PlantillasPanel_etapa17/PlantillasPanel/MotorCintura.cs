using System;
using System.Collections.Generic;
using System.IO;

namespace Plantillas
{
    // Etapa 17: cintura (solo campera). Las líneas se rearman desde el archivo en cada cambio
    internal partial class Motor
    {
        private static readonly string[] VistasCintura = { "_MID_F", "_MID_D", "_MID_PI", "_MID_PD" };
        private const string LnCintura = "CinturaLn";
        private int nCintura, sepCintura, espCintura = 10;
        private Tinta colLineaCintura;

        public int SeparacionCintura { get { return sepCintura; } }
        public int EspaciadoCintura { get { return espCintura; } }

        public int CantidadCintura
        {
            get { return HayBase() ? Todos(Cuerpo2(), LnCintura + "_MID_F").Count : 0; }
        }

        private KeyValuePair<object, List<object>> ContCintura(string vista)
        {
            var cont = BuscarConRuta(Cuerpo2(), "ContCintura" + vista);
            return cont.Key != null ? cont : BuscarConRuta(Cuerpo2(), "LineaCintura" + vista);
        }

        public string PonerCantidadCintura(int n)
        {
            if (n < 0 || n > MaxLineas) throw new ArgumentException("El máximo es " + MaxLineas + " líneas.");
            nCintura = n;
            return ArmarCintura();
        }

        public string PonerSeparacionCintura(int v)
        {
            if (v == sepCintura) return "";
            sepCintura = v;
            nCintura = CantidadCintura;
            return nCintura > 0 ? ArmarCintura() : "";
        }

        public string PonerEspaciadoCintura(int v)
        {
            if (v == espCintura) return "";
            espCintura = v;
            nCintura = CantidadCintura;
            return nCintura > 1 ? ArmarCintura() : "";
        }

        private string ArmarCintura()
        {
            string archivo = Ruta + @"Cintura\LineaCinturaCampera.cdr";
            if (nCintura > 0 && !File.Exists(archivo)) return "No encontré " + archivo;
            var avisos = new List<string>();
            Comando("Líneas de cintura", () =>
            {
                foreach (var par in Todos(Cuerpo2(), LnCintura))
                    EnPowerClip(par.Key, par.Value, s => ((dynamic)s).Delete());
                if (nCintura == 0) return;

                Importar(archivo);
                dynamic sel = app.ActiveSelection.Shapes;
                // Si vino todo en un grupo, se separa
                if ((int)sel.Count == 1 && (int)sel[1].Type == TipoGrupo && !((string)sel[1].Name).Contains("_MID_"))
                    app.ActiveSelection.Ungroup();
                var piezas = new List<object>();
                foreach (object s in app.ActiveSelection.Shapes) piezas.Add(s);

                var puestas = new List<string>();
                foreach (dynamic s in piezas)
                {
                    string nombre = ((string)s.Name ?? "").Trim();
                    string vista = Array.Find(VistasCintura, v => nombre.EndsWith(v, StringComparison.OrdinalIgnoreCase));
                    var cont = vista == null ? default(KeyValuePair<object, List<object>>) : ContCintura(vista);
                    if (cont.Key == null || puestas.Contains(vista))
                    {
                        avisos.Add("No pude ubicar: " + nombre);
                        s.Delete();
                        continue;
                    }
                    puestas.Add(vista);
                    string linea = LnCintura + vista;
                    s.Name = linea;
                    s.Move(0, sepCintura * PasoSep);
                    Colocar((object)s, cont, linea, avisos);
                    double paso = EspaciadoMm(espCintura) / MmPorUnidad;
                    Editar(cont, linea, avisos, () =>
                    {
                        var hechas = ListarLineas(linea);
                        if (hechas.Count == 0) return;
                        dynamic primera = hechas[0];
                        for (int k = 2; k <= nCintura; k++)
                        {
                            dynamic copia = primera.Duplicate(0, paso * (k - 1));
                            copia.Name = linea + "_" + k;
                        }
                        foreach (object o in ListarLineas(linea)) TintarLinea(o);
                    });
                }
            });
            return Unir(avisos);
        }

        private void TintarLinea(object forma)
        {
            if (colLineaCintura == null) return;
            dynamic s = forma;
            if ((int)s.Type == TipoGrupo)
                foreach (object h in s.Shapes) TintarLinea(h);
            else
                Aplicar(forma, colLineaCintura, true);
        }

        public string ColorLineasCintura(int r, int g, int b)
        {
            colLineaCintura = NuevaTinta(r, g, b);
            nCintura = CantidadCintura;
            return nCintura > 0 ? ArmarCintura() : "";
        }

        public int PintarCintura(int r, int g, int b)
        {
            int total = 0;
            Comando("Color de la cintura", () =>
            {
                foreach (string vista in VistasCintura)
                {
                    var cont = ContCintura(vista);
                    if (cont.Key == null) continue;
                    EnPowerClip(cont.Key, cont.Value, s => Pintar(s, r, g, b));
                    total++;
                }
            });
            return total;
        }
    }
}
