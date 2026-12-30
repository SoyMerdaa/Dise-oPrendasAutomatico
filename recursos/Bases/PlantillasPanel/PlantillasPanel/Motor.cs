using System;
using System.Collections.Generic;

namespace Plantillas
{
    // Lógica portada del VBA. Usa "dynamic" para no depender de una versión de Corel.
    internal class Motor
    {
        private const string Ruta = @"C:\Bases\";
        private const string Base = "BaseActual";
        private const string Prefijo = "Chomba_";
        private const int TipoGrupo = 7; // cdrGroupShape
        private readonly dynamic app;

        public Motor(object corel) { app = corel; }

        private bool HayDocumento()
        {
            return app.Documents.Count > 0;
        }

        // = PonerBase
        public void PonerBase(string tipo)
        {
            if (!HayDocumento()) throw new InvalidOperationException("Abrí un documento primero.");
            string archivo = Ruta + @"Plantillas\" + tipo + ".cdr";
            if (!System.IO.File.Exists(archivo)) throw new System.IO.FileNotFoundException("No existe " + archivo);

            Comando("Cambiar plantilla", () =>
            {
                dynamic vieja = app.ActivePage.FindShape(Base);
                if (vieja != null) vieja.Delete();
                // ImportEx con los 3 argumentos: desde C#, Import(archivo) daba error en la 27
                dynamic opciones = app.CreateStructImportOptions();
                dynamic filtro = app.ActiveLayer.ImportEx(archivo, 0, opciones); // 0 = cdrAutoSense
                filtro.Finish();
                dynamic sel = app.ActiveSelection.Shapes;
                dynamic cuerpo = sel.Count > 1 ? app.ActiveSelection.Group() : sel[1];
                cuerpo.Name = Base;
            });
        }

        // = PintarPecho + PintarChomba. Devuelve cuántos objetos encontró.
        public int PintarPecho(int r, int g, int b)
        {
            if (!HayDocumento()) throw new InvalidOperationException("Abrí un documento primero.");
            dynamic cuerpo = app.ActivePage.FindShape(Base);
            if (cuerpo == null) throw new InvalidOperationException("Primero elegí una plantilla.");

            var hallados = new List<KeyValuePair<object, List<object>>>();
            Juntar((object)cuerpo, new List<object>(), hallados);

            Comando("Color del pecho", () =>
            {
                foreach (var par in hallados)
                    EnPowerClip((object)par.Key, par.Value, s => Pintar(s, r, g, b));
            });
            return hallados.Count;
        }

        // = JuntarPorPrefijo. "ruta" = PowerClips a abrir, de afuera hacia adentro
        private void Juntar(object forma, List<object> ruta, List<KeyValuePair<object, List<object>>> res)
        {
            dynamic s = forma;
            string nombre = ((string)s.Name ?? "").Trim();
            if (nombre.StartsWith(Prefijo, StringComparison.OrdinalIgnoreCase))
                res.Add(new KeyValuePair<object, List<object>>(forma, ruta));

            if ((int)s.Type == TipoGrupo)
                foreach (object h in s.Shapes) Juntar(h, ruta, res);

            dynamic pc = null;
            try { pc = s.PowerClip; } catch (Exception) { /* este objeto no admite PowerClip */ }
            if (pc != null)
            {
                var nueva = new List<object>(ruta) { forma };
                foreach (object h in pc.Shapes) Juntar(h, nueva, res);
            }
        }

        private void EnPowerClip(object forma, List<object> ruta, Action<object> accion)
        {
            var abiertos = new Stack<object>();
            try
            {
                foreach (dynamic o in ruta)
                {
                    o.PowerClip.EnterEditMode();
                    abiertos.Push((object)o);
                }
                dynamic destino = forma;
                if (ruta.Count > 0)
                {
                    string nombre = destino.Name;
                    dynamic d = app.ActiveLayer.FindShape(Name: nombre, Recursive: true);
                    if (d != null) destino = d;
                }
                accion((object)destino);
            }
            finally
            {
                while (abiertos.Count > 0)
                {
                    dynamic o = abiertos.Pop();
                    o.PowerClip.LeaveEditMode();
                }
            }
        }

        // = PintarRec (relleno)
        private void Pintar(object forma, int r, int g, int b)
        {
            dynamic s = forma;
            if ((int)s.Type == TipoGrupo)
                foreach (object h in s.Shapes) Pintar(h, r, g, b);
            else
                s.Fill.ApplyUniformFill(app.CreateRGBColor(r, g, b));
        }

        // Agrupa los cambios en un solo Ctrl+Z
        private void Comando(string nombre, Action accion)
        {
            app.ActiveDocument.BeginCommandGroup(nombre);
            try { accion(); }
            finally { app.ActiveDocument.EndCommandGroup(); }
        }
    }
}
