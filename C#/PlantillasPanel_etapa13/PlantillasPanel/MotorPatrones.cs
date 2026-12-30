using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Plantillas
{
    // Etapa 2: patrones del pecho. Cada "Patron_X" va dentro del contenedor "Chomba_X".
    internal partial class Motor
    {
        public const string Ninguno = "(Ninguno)";
        public const string General = "General";
        private const string NombrePatron = "Patron";
        private static readonly string[] Vistas = { "_F", "_D", "_PI", "_PD", "_MD_F", "_MI_F", "_MD_D", "_MI_D", "_MD_PD", "_MI_PI" };
        private string patronActual = Ninguno; // ruta relativa a Patrones\

        public string PatronActual { get { return patronActual; } }
        public static string CarpetaPatrones { get { return Ruta + "Patrones"; } }

        // = UsaCat("Patrones"). Con "" (todavía no se eligió plantilla) el VBA también deja probar
        public bool UsaPatrones { get { return tipoActual != "Bandera"; } }

        // = LlenarCategorias
        public static List<string> Categorias()
        {
            var res = new List<string>();
            if (!Directory.Exists(CarpetaPatrones)) return res;
            if (Directory.GetFiles(CarpetaPatrones, "*.cdr").Length > 0) res.Add(General);
            res.AddRange(Directory.GetDirectories(CarpetaPatrones).Select(Path.GetFileName));
            return res;
        }

        // = CargarGaleria (solo la lista de archivos). Devuelve rutas relativas
        public static List<string> Patrones(string categoria)
        {
            string carpeta = categoria == General ? CarpetaPatrones : Path.Combine(CarpetaPatrones, categoria);
            if (!Directory.Exists(carpeta)) return new List<string>();
            return Directory.GetFiles(carpeta, "*.cdr")
                .Select(f => categoria == General ? Path.GetFileName(f) : categoria + @"\" + Path.GetFileName(f))
                .ToList();
        }

        // = ElegirManga (el nombre viene del VBA, pero elige el patrón)
        public string ElegirPatron(string relativo)
        {
            patronActual = relativo;
            return UsaPatrones ? PonerPatron() : "";
        }

        // Después de cambiar de plantilla: repone el patrón y el color del pecho
        public string Reaplicar()
        {
            // Mismo orden que ElegirTipo: cuello, mangas, patrón y pecho
            string avisos = (ReaplicarCuello() + Environment.NewLine + ReaplicarMangas()).Trim();
            if (!UsaPatrones)
            {
                patronActual = Ninguno;
                return avisos;
            }
            avisos = (avisos + Environment.NewLine + PonerPatron()).Trim();
            if (colPecho != null) PintarPecho(colPecho[0], colPecho[1], colPecho[2]);
            return avisos;
        }

        // = PonerPatron. Devuelve los avisos ("" = todo bien)
        public string PonerPatron()
        {
            if (!HayDocumento()) throw new InvalidOperationException("Abrí un documento primero.");
            object cuerpo = Cuerpo();

            string archivo = null;
            if (patronActual != Ninguno)
            {
                archivo = Path.Combine(CarpetaPatrones, patronActual);
                // Se revisa antes de borrar el patrón anterior
                if (!File.Exists(archivo)) throw new FileNotFoundException("No existe " + archivo);
            }

            var avisos = new List<string>();
            Comando("Cambiar patrón", () =>
            {
                bool hay = Vistas.Any(v => Buscar(cuerpo, "Chomba" + v) != null);
                BorrarPatronesViejos(avisos);
                if (!hay)
                    avisos.Add("No encontré contenedores Chomba_F, Chomba_D, Chomba_PI, Chomba_PD en la plantilla.");
                else if (archivo != null)
                {
                    InsertarPatron(archivo, cuerpo, avisos);
                    PintarContenedorI();
                }
            });
            return string.Join(Environment.NewLine, avisos);
        }

        // = VoltearPatron. horizontal: cdrFlipHorizontal (1), si no cdrFlipVertical (2)
        public string Voltear(bool horizontal)
        {
            if (!HayDocumento()) throw new InvalidOperationException("Abrí un documento primero.");
            var puestos = Todos(Cuerpo(), NombrePatron + "_")
                .Where(p => EsPatron((string)((dynamic)p.Key).Name)).ToList();
            if (puestos.Count == 0) return "No hay ningún patrón colocado.";

            int eje = horizontal ? 1 : 2;
            Comando("Voltear patrón", () =>
            {
                foreach (var par in puestos)
                    EnPowerClip(par.Key, par.Value, o =>
                    {
                        dynamic d = o;
                        Correr(o, -1);
                        double cx = d.CenterX, cy = d.CenterY;
                        d.Flip(eje);
                        d.CenterX = cx;
                        d.CenterY = cy;
                        Correr(o, 1);
                    });
            });
            return "";
        }

        private object Cuerpo()
        {
            object cuerpo = app.ActivePage.FindShape(Base);
            if (cuerpo == null) throw new InvalidOperationException("Primero elegí una plantilla.");
            return cuerpo;
        }

        private List<KeyValuePair<object, List<object>>> Todos(object raiz, string prefijo)
        {
            var res = new List<KeyValuePair<object, List<object>>>();
            Juntar(raiz, prefijo, new List<object>(), res);
            return res;
        }

        // = Buscar: nombre exacto, sin distinguir mayúsculas
        private object Buscar(object raiz, string nombre)
        {
            return Todos(raiz, nombre).Select(p => p.Key)
                .FirstOrDefault(o => MismoNombre(o, nombre));
        }

        private static bool MismoNombre(object forma, string nombre)
        {
            string n = ((dynamic)forma).Name;
            return string.Equals((n ?? "").Trim(), nombre, StringComparison.OrdinalIgnoreCase);
        }

        // = EsPatron (distingue mayúsculas, como el VBA)
        private static bool EsPatron(string nombre)
        {
            return Vistas.Any(v => nombre == NombrePatron + v);
        }

        // Borra de a uno y vuelve a buscar: las referencias quedan viejas al salir del PowerClip
        private void BorrarPatronesViejos(List<string> avisos)
        {
            for (int vuelta = 0; vuelta < 40; vuelta++)
            {
                var par = Todos(Cuerpo(), NombrePatron + "_")
                    .FirstOrDefault(p => EsPatron(((string)((dynamic)p.Key).Name).Trim()));
                if (par.Key == null) return;
                try { EnPowerClip(par.Key, par.Value, o => ((dynamic)o).Delete()); }
                catch (Exception ex)
                {
                    avisos.Add("No pude borrar el patrón anterior: " + ex.Message);
                    return;
                }
            }
        }

        // = InsertarPatron. Solo lee el .cdr del patrón (lo importa en el documento actual)
        private void InsertarPatron(string archivo, object cuerpo, List<string> avisos)
        {
            Importar(archivo);
            dynamic sel = app.ActiveSelection.Shapes;
            if (sel.Count == 1)
            {
                dynamic unico = sel[1];
                if ((int)unico.Type == TipoGrupo && !EsPatron((string)unico.Name))
                    app.ActiveSelection.Ungroup();
            }

            // Se copia a una lista porque la selección cambia al mover o borrar
            var piezas = new List<object>();
            foreach (object s in app.ActiveSelection.Shapes) piezas.Add(s);

            int puestos = 0;
            var nombres = new List<string>();
            foreach (dynamic s in piezas) nombres.Add((string)s.Name);
            avisos.Add("[v13] Piezas importadas (" + piezas.Count + "): " + string.Join(", ", nombres));
            foreach (dynamic s in piezas)
            {
                string nombre = s.Name;
                if (EsPatron(nombre))
                {
                    if (MeterPatron((object)s, nombre, cuerpo, avisos)) puestos++;
                }
                else if (nombre == "Ancla" || nombre == "Icono") s.Delete();
                else avisos.Add("Quedó en la hoja un objeto que no es un patrón: " + nombre);
            }
            foreach (string n in nombres)
                if (EsPatron(n)) Verificar(n, avisos);
            if (puestos == 0)
                avisos.Add("El archivo no tiene objetos Patron_F, Patron_D, Patron_PI ni Patron_PD.");
        }

        // Nombre del PowerClip donde quedó la pieza ("" = suelta o no está)
        private string Dueño(string nombre, out object pieza)
        {
            var par = Todos(Cuerpo(), nombre).FirstOrDefault(p => MismoNombre(p.Key, nombre));
            pieza = par.Key;
            return par.Key == null || par.Value.Count == 0 ? "" : (string)((dynamic)par.Value[par.Value.Count - 1]).Name;
        }

        // Si una pieza terminó en otro PowerClip (el bolsillo), se saca y se vuelve a meter
        private void Verificar(string nombre, List<string> avisos)
        {
            string destino = "Chomba" + nombre.Substring(NombrePatron.Length);
            object pieza;
            string dueño = Dueño(nombre, out pieza);
            if (string.Equals(dueño, destino, StringComparison.OrdinalIgnoreCase)) return;
            if (pieza == null) { avisos.Add(nombre + " no está dentro de la plantilla."); return; }
            try
            {
                dynamic s = pieza;
                s.RemoveFromContainer();
                dynamic chomba = Buscar(Cuerpo(), destino);
                s.AddToPowerClip(chomba);
                avisos.Add(nombre + " estaba en " + dueño + "; ahora en " + Dueño(nombre, out pieza));
            }
            catch (Exception ex) { avisos.Add(nombre + " quedó en " + dueño + " y no pude moverlo: " + ex.Message); }
        }

        // = MeterPatron + AlFondo
        private bool MeterPatron(object patron, string nombre, object cuerpo, List<string> avisos)
        {
            string vista = nombre.Substring(NombrePatron.Length);
            dynamic chomba = Buscar(cuerpo, "Chomba" + vista);
            dynamic s = patron;
            if (chomba == null)
            {
                avisos.Add("No encontré Chomba" + vista + " en la plantilla. " + nombre + " quedó suelto en la hoja.");
                return false;
            }
            // Fuera del contenedor el PowerClip lo recortaría entero y parecería borrado
            if (Math.Abs((double)s.CenterX - (double)chomba.CenterX) * 2 >= (double)s.SizeWidth + (double)chomba.SizeWidth
                || Math.Abs((double)s.CenterY - (double)chomba.CenterY) * 2 >= (double)s.SizeHeight + (double)chomba.SizeHeight)
            {
                avisos.Add(nombre + " no cae encima de Chomba" + vista + ": quedó suelto en la hoja.");
                return false;
            }
            try
            {
                // Si el contenedor está dentro de otro PowerClip, hay que entrar primero a ese
                var par = Todos(cuerpo, "Chomba" + vista).First(x => MismoNombre(x.Key, "Chomba" + vista));
                var ruta = par.Value;
                if (ruta.Count > 0)
                    avisos.Add("Chomba" + vista + " está dentro de: " + string.Join(" > ", ruta.Select(r => (string)((dynamic)r).Name)));
                if (ruta.Count > 1) { avisos.Add(nombre + ": demasiados PowerClips anidados, quedó suelto."); return false; }
                if (ruta.Count == 0) s.AddToPowerClip(chomba);
                else s.AddToPowerClip((dynamic)ruta[0]);
                EnPowerClip(par.Key, ruta, o =>
                {
                    dynamic destino = o;
                    if (ruta.Count > 0)
                    {
                        dynamic suelta = app.ActiveLayer.FindShape(Name: nombre, Recursive: true);
                        suelta.AddToPowerClip(destino);
                    }
                    destino.PowerClip.EnterEditMode();
                    try
                    {
                        dynamic p = app.ActiveLayer.FindShape(Name: nombre, Recursive: true);
                        if (p != null) p.OrderToBack();
                        avisos.Add(nombre + " -> Chomba" + vista + (p != null ? ": colocado" : ": NO quedó adentro"));
                    }
                    finally { destino.PowerClip.LeaveEditMode(); }
                });
                return true;
            }
            catch (Exception ex)
            {
                avisos.Add("Error al colocar el patrón en Chomba" + vista + ": " + ex.Message);
                return false;
            }
        }

        // = PintarContenedorIPatron: el fondo de cada Contenedor_I toma el color del pecho
        private void PintarContenedorI()
        {
            if (colPecho == null) return;
            foreach (var par in Todos(Cuerpo(), "Contenedor_I").Where(p => MismoNombre(p.Key, "Contenedor_I")))
                EnPowerClip(par.Key, par.Value, o => Pintar(o, colPecho[0], colPecho[1], colPecho[2]));
        }
    }
}
