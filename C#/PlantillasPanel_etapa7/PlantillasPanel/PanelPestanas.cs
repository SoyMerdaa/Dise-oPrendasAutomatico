using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace Plantillas
{
    // Etapa 7: cada plantilla muestra solo sus pestañas
    public partial class PanelPlantillas
    {
        private readonly WrapPanel plantillas = new WrapPanel { HorizontalAlignment = HorizontalAlignment.Center };
        private readonly StackPanel zonaAjustes = new StackPanel();
        private readonly ListBox capuchas = new ListBox();
        private readonly TextBlock ayuda = new TextBlock { TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Center, Margin = new Thickness(8), Foreground = Brushes.Gray };
        private readonly CheckBox vivo = new CheckBox { Content = "Vista en vivo al arrastrar", Margin = new Thickness(8, 6, 8, 6) };
        private TabItem tabPlantilla, tabPecho, tabMangas, tabCuello, tabCapucha;

        private void ArmarPestanas()
        {
            Estilos();
            foreach (var t in new[] { "Chomba", "Buzo", "Bandera" })
            {
                string tipo = t;
                var cont = new StackPanel { Width = 84 };
                cont.Children.Add(new Image { Width = 80, Height = 80, Source = Cargar(@"C:\Bases\Plantillas\" + tipo + ".jpg") });
                cont.Children.Add(new TextBlock { Text = tipo == "Buzo" ? "Buzo / Campera" : tipo, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Center });
                var b = Boton("", () =>
                {
                    ElegirTipo(tipo);
                    ActualizarPestanas();
                    if (tabPecho.Visibility == Visibility.Visible) tabPecho.IsSelected = true;
                }, plantillas);
                b.Content = cont;
                b.Tag = tipo;
                b.VerticalAlignment = VerticalAlignment.Top;
            }

            var inicio = new StackPanel();
            inicio.Children.Add(plantillas);
            inicio.Children.Add(ayuda);

            var pecho = new StackPanel();
            pecho.Children.Add(zonaPatrones);
            Boton("Color del pecho", ElegirPecho, pecho);
            pecho.Children.Add(zonaAjustes);

            var zonaCapucha = new StackPanel();
            zonaCapucha.Children.Add(capuchas);
            capuchas.Items.Add("(Ninguna)");
            foreach (string c in Motor.Capuchas()) capuchas.Items.Add(c);
            capuchas.SelectionChanged += (s, e) => Seguro(() =>
            {
                if (cargando || capuchas.SelectedIndex < 0) return;
                motor.PonerCapucha(capuchas.SelectedIndex == 0 ? null : (string)capuchas.SelectedItem);
            });

            var pestanas = new TabControl();
            tabPlantilla = Pestana(pestanas, "Plantilla", inicio);
            tabPecho = Pestana(pestanas, "Pecho", pecho);
            tabMangas = Pestana(pestanas, "Mangas", zonaMangas);
            tabCuello = Pestana(pestanas, "Cuello", zonaCuello);
            tabCapucha = Pestana(pestanas, "Capucha", zonaCapucha);

            var todo = new DockPanel();
            DockPanel.SetDock(vivo, Dock.Bottom);
            todo.Children.Add(vivo);
            todo.Children.Add(pestanas);
            Content = todo;
            ActualizarPestanas();
        }

        private void Estilos()
        {
            var boton = new Style(typeof(Button));
            boton.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(8, 5, 8, 5)));
            boton.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(2)));
            boton.Setters.Add(new Setter(FrameworkElement.MinHeightProperty, 28.0));
            boton.Setters.Add(new Setter(FrameworkElement.CursorProperty, Cursors.Hand));
            Resources[typeof(Button)] = boton;
            var tab = new Style(typeof(TabItem));
            tab.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(10, 5, 10, 5)));
            Resources[typeof(TabItem)] = tab;
        }

        private static TabItem Pestana(TabControl destino, string titulo, UIElement contenido)
        {
            var tab = new TabItem
            {
                Header = titulo,
                Content = new ScrollViewer { Content = contenido, Padding = new Thickness(6), VerticalScrollBarVisibility = ScrollBarVisibility.Auto }
            };
            destino.Items.Add(tab);
            return tab;
        }

        private static void Ver(TabItem tab, bool si)
        {
            tab.Visibility = si ? Visibility.Visible : Visibility.Collapsed;
        }

        // Chomba: Pecho, Mangas, Cuello. Buzo: Pecho, Mangas, Capucha. Bandera: ninguna
        private void ActualizarPestanas()
        {
            string tipo = "";
            try { if (motor.HayBase()) tipo = motor.TipoActual; }
            catch (System.Exception) { /* sin documento */ }

            Ver(tabPecho, tipo == "Chomba" || tipo == "Buzo");
            Ver(tabMangas, tipo == "Chomba" || tipo == "Buzo");
            Ver(tabCuello, tipo == "Chomba");
            Ver(tabCapucha, tipo == "Buzo");
            foreach (var t in new[] { tabPecho, tabMangas, tabCuello, tabCapucha })
                if (t.IsSelected && t.Visibility != Visibility.Visible) tabPlantilla.IsSelected = true;

            ayuda.Text = tipo == "" ? "Elegí una plantilla para empezar." : tipo == "Bandera" ? "La bandera no tiene secciones por ahora." : "Plantilla actual: " + tipo;
            foreach (Button b in plantillas.Children)
            {
                bool si = (string)b.Tag == tipo;
                b.BorderThickness = new Thickness(si ? 3 : 1);
                b.BorderBrush = si ? Brushes.DodgerBlue : Brushes.LightGray;
            }

            if (tipo == "Buzo")
            {
                bool antes = cargando;
                cargando = true;
                string actual = motor.CapuchaActual();
                capuchas.SelectedItem = actual ?? "(Ninguna)";
                cargando = antes;
            }
        }

        private static System.Windows.Controls.Primitives.UniformGrid Fila(Panel destino, int columnas)
        {
            var g = new System.Windows.Controls.Primitives.UniformGrid { Columns = columnas, Margin = new Thickness(0, 4, 0, 0) };
            destino.Children.Add(g);
            return g;
        }
    }
}
