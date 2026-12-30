using System.Text;

namespace Plantillas
{
    // Diagnóstico: árbol de objetos de la plantilla, para ver cómo están armadas las mangas
    internal partial class Motor
    {
        public string Estructura()
        {
            if (!HayBase()) throw new System.InvalidOperationException("Primero elegí una plantilla.");
            var texto = new StringBuilder();
            Listar((object)app.ActivePage.FindShape(Base), 0, texto);
            return texto.ToString();
        }

        private void Listar(object forma, int nivel, StringBuilder texto)
        {
            dynamic s = forma;
            if (nivel > 8 || texto.Length > 40000) return;
            texto.Append(' ', nivel * 2).AppendFormat("{0} [tipo {1}] x={2:0.##} y={3:0.##} ancho={4:0.##}\r\n",
                (string)s.Name, (int)s.Type, (double)s.CenterX, (double)s.CenterY, (double)s.SizeWidth);
            if ((int)s.Type == TipoGrupo)
                foreach (object h in s.Shapes) Listar(h, nivel + 1, texto);
            dynamic clip = null;
            try { clip = s.PowerClip; } catch { }
            if (clip == null) return;
            texto.Append(' ', nivel * 2).Append("  (PowerClip)\r\n");
            foreach (object h in clip.Shapes) Listar(h, nivel + 1, texto);
        }
    }
}
