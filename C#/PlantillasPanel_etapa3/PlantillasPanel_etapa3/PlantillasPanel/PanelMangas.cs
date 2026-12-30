using System;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;

namespace Plantillas
{
    // Interfaz de la etapa 3: cantidad, separación, espaciado, estilo por línea y colores
    public partial class PanelPlantillas
    {
        private readonly StackPanel zonaMangas = new StackPanel();
        private readonly StackPanel filas = new StackPanel();
        private readonly ComboBox cantidad = new ComboBox { IsEditable = true };
        private readonly Button[] botonesManga = new Button[4]; // puño izq, puño der, manga izq, manga der
        private static readonly string[] Grosores = { "0.1", "0.15", "0.2", "0.25", "0.3", "0.4", "0.5", "0.75", "1" };
        private bool cargando;

        private void CrearMangas()
        {
            pila.Children.Add(zonaMangas);
            zonaMangas.Children.Add(new TextBlock { Text = "Mangas y líneas", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 8, 0, 4) });

            var colores = new UniformGrid { Columns = 2 };
            zonaMangas.Children.Add(colores);
            string[] textos = { "Puño izq", "Puño der", "Manga izq", "Manga der" };
            for (int i = 0; i < 4; i++)
            {
                bool puno = i < 2;
                int lado = i % 2;
                botonesManga[i] = Boton(textos[i], () => Elegir((r, g, b) =>
                {
                    Avisar(motor.ColorManga(puno, lado, r, g, b));
                    MostrarColoresManga();
                }), colores);
            }
            Boton("Quitar puños", () => { Avisar(motor.QuitarColorManga(true)); MostrarColoresManga(); }, colores);
            Boton("Quitar mangas", () => { Avisar(motor.QuitarColorManga(false)); MostrarColoresManga(); }, colores);

            zonaMangas.Children.Add(new TextBlock { Text = "Cantidad de líneas", Margin = new Thickness(0, 6, 0, 2) });
            for (int i = 0; i <= 5; i++) cantidad.Items.Add(i.ToString());
            cantidad.SelectedIndex = 0;
            zonaMangas.Children.Add(cantidad);
            cantidad.SelectionChanged += (s, e) => Seguro(() => AplicarCantidad(cantidad.SelectedItem as string));
            cantidad.KeyDown += (s, e) =>
            {
                if (e.Key != Key.Enter) return;
                e.Handled = true;
                Seguro(() => AplicarCantidad(cantidad.Text));
            };
            cantidad.LostKeyboardFocus += (s, e) =>
            {
                if (!cantidad.IsKeyboardFocusWithin) Seguro(() => AplicarCantidad(cantidad.Text));
            };

            Barra(-100, 100, motor.Separacion, v => "Separación: " + v, v => motor.PonerSeparacion(v));
            Barra(0, 30, motor.Espaciado, v => "Espaciado: " + Motor.EspaciadoMm(v).ToString("0.00") + " mm", v => motor.PonerEspaciado(v));
            zonaMangas.Children.Add(filas);
        }

        // Igual que las barras del VBA: mientras se arrastra solo cambia el texto; se aplica al soltar
        private void Barra(int min, int max, int valor, Func<int, string> texto, Func<int, string> aplicar)
        {
            var etiqueta = new TextBlock { Text = texto(valor), Margin = new Thickness(0, 6, 0, 2) };
            var barra = new Slider
            {
                Minimum = min, Maximum = max, Value = valor,
                SmallChange = 1, LargeChange = 3, TickFrequency = 1, IsSnapToTickEnabled = true
            };
            bool arrastrando = false;
            Action soltar = () => Seguro(() =>
            {
                Avisar(aplicar((int)Math.Round(barra.Value)));
                RefrescarFilas();
            });
            barra.ValueChanged += (s, e) =>
            {
                etiqueta.Text = texto((int)Math.Round(barra.Value));
                if (!arrastrando) soltar();
            };
            barra.AddHandler(Thumb.DragStartedEvent, new DragStartedEventHandler((s, e) => arrastrando = true));
            barra.AddHandler(Thumb.DragCompletedEvent, new DragCompletedEventHandler((s, e) => { arrastrando = false; soltar(); }));
            zonaMangas.Children.Add(etiqueta);
            zonaMangas.Children.Add(barra);
        }

        private void AplicarCantidad(string texto)
        {
            if (cargando || string.IsNullOrWhiteSpace(texto)) return;
            int n;
            if (!int.TryParse(texto.Trim(), out n) || n < 0 || n > Motor.MaxLineas)
            {
                MostrarCantidad();
                MessageBox.Show("La cantidad de líneas tiene que ser un entero entre 0 y " + Motor.MaxLineas + ".");
                return;
            }
            if (n == motor.CantidadLineas) return;
            try { Avisar(motor.PonerCantidad(n)); }
            finally { MostrarCantidad(); RefrescarFilas(); }
        }

        private void MostrarCantidad()
        {
            cargando = true;
            cantidad.Text = motor.CantidadLineas.ToString();
            cargando = false;
        }

        // Una fila por línea: contorno (con X), forma (con X) y grosor en mm
        private void RefrescarFilas()
        {
            filas.Children.Clear();
            for (int i = 1; i <= motor.CantidadLineas; i++)
            {
                int k = i;
                var fila = new StackPanel { Orientation = Orientation.Horizontal };
                fila.Children.Add(new TextBlock { Text = "Línea " + k, Width = 46, VerticalAlignment = VerticalAlignment.Center });
                foreach (bool c in new[] { true, false })
                {
                    bool contorno = c;
                    var color = Boton("", () => Elegir((r, g, b) =>
                    {
                        Avisar(motor.ColorLinea(k, contorno, r, g, b));
                        RefrescarFilas();
                    }), fila);
                    color.Width = 30;
                    color.ToolTip = contorno ? "Contorno" : "Forma";
                    Mostrar(color, motor.ColorDe(k, contorno), contorno ? "cont." : "forma");
                    var quitar = Boton("X", () => { Avisar(motor.QuitarColorLinea(k, contorno)); RefrescarFilas(); }, fila);
                    quitar.ToolTip = "Quitar color (transparente)";
                    quitar.Margin = new Thickness(0, 2, 6, 2);
                }

                var grosor = new ComboBox { Width = 58 };
                foreach (string g in Grosores) grosor.Items.Add(g);
                if (motor.GrosorDe(k) > 0)
                {
                    string actual = motor.GrosorDe(k).ToString(CultureInfo.InvariantCulture);
                    if (!grosor.Items.Contains(actual)) grosor.Items.Add(actual);
                    grosor.SelectedItem = actual;
                }
                grosor.SelectionChanged += (s, e) => Seguro(() =>
                    Avisar(motor.GrosorLinea(k, double.Parse((string)grosor.SelectedItem, CultureInfo.InvariantCulture))));
                fila.Children.Add(grosor);
                filas.Children.Add(fila);
            }
        }

        private void MostrarColoresManga()
        {
            string[] textos = { "Puño izq", "Puño der", "Manga izq", "Manga der" };
            for (int i = 0; i < 4; i++)
                Mostrar(botonesManga[i], motor.ColorDeManga(i < 2, i % 2), textos[i]);
        }

        // Fondo con el color; texto blanco si es oscuro
        private void Mostrar(Button boton, Tinta t, string texto)
        {
            int[] c = motor.Rgb(t);
            if (c == null)
            {
                boton.Content = t != null && t.Sin ? "sin" : texto;
                boton.ClearValue(Control.BackgroundProperty);
                boton.ClearValue(Control.ForegroundProperty);
                return;
            }
            boton.Content = texto.StartsWith("Puño") || texto.StartsWith("Manga") ? texto : "";
            boton.Background = new SolidColorBrush(Color.FromRgb((byte)c[0], (byte)c[1], (byte)c[2]));
            boton.Foreground = 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2] < 128 ? Brushes.White : Brushes.Black;
        }

        private static void Elegir(Action<int, int, int> usar)
        {
            using (var d = new System.Windows.Forms.ColorDialog { FullOpen = true })
                if (d.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                    usar(d.Color.R, d.Color.G, d.Color.B);
        }
    }
}
