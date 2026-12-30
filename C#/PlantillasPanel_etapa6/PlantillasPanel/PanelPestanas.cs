using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

namespace Plantillas
{
    // Etapa 6: las cuatro pestañas del formulario VBA
    public partial class PanelPlantillas
    {
        private readonly WrapPanel plantillas = new WrapPanel();
        private readonly StackPanel zonaAjustes = new StackPanel();

        private void ArmarPestanas()
        {
            foreach (var t in new[] { "Chomba", "Buzo", "Bandera" })
            {
                string tipo = t;
                var cont = new StackPanel { Width = 84 };
                cont.Children.Add(new Image { Width = 80, Height = 80, Source = Cargar(@"C:\Bases\Plantillas\" + tipo + ".jpg") });
                cont.Children.Add(new TextBlock { Text = tipo == "Buzo" ? "BUZO / CAMPERA" : tipo.ToUpper(), FontWeight = FontWeights.Bold, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Center });
                var b = Boton("", () => { ElegirTipo(tipo); ResaltarPlantilla(); }, plantillas);
                b.Content = cont;
                b.Tag = tipo;
                b.Margin = new Thickness(3);
                b.VerticalAlignment = VerticalAlignment.Top;
            }

            var pecho = new StackPanel();
            pecho.Children.Add(zonaPatrones);
            var color = Boton("Color del pecho", ElegirPecho, pecho);
            color.HorizontalAlignment = HorizontalAlignment.Left;
            color.Padding = new Thickness(12, 8, 12, 8);
            pecho.Children.Add(zonaAjustes);

            var pestanas = new TabControl();
            Pestana(pestanas, "Plantilla", plantillas);
            Pestana(pestanas, "Pecho", pecho);
            Pestana(pestanas, "Mangas", zonaMangas);
            Pestana(pestanas, "Cuello", zonaCuello);
            Content = pestanas;
            ResaltarPlantilla();
        }

        private static void Pestana(TabControl destino, string titulo, UIElement contenido)
        {
            destino.Items.Add(new TabItem
            {
                Header = titulo,
                Content = new ScrollViewer { Content = contenido, Padding = new Thickness(4), VerticalScrollBarVisibility = ScrollBarVisibility.Auto }
            });
        }

        private void ResaltarPlantilla()
        {
            foreach (Button b in plantillas.Children)
            {
                bool si = (string)b.Tag == motor.TipoActual;
                b.BorderThickness = new Thickness(si ? 3 : 1);
                b.BorderBrush = si ? Brushes.DodgerBlue : Brushes.LightGray;
            }
        }

        private static UniformGrid Fila(Panel destino, int columnas)
        {
            var g = new UniformGrid { Columns = columnas, Margin = new Thickness(0, 4, 0, 0) };
            destino.Children.Add(g);
            return g;
        }
    }
}
