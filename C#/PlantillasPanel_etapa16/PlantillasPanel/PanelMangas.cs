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
        private ComboBox cantidad;
        private readonly Button[] botonesManga = new Button[4]; // puño izq, puño der, manga izq, manga der
        private static readonly string[] Grosores = { "0.1", "0.15", "0.2", "0.25", "0.3", "0.4", "0.5", "0.75", "1" };
        private bool cargando;
        private readonly System.Collections.Generic.List<Action> barras = new System.Collections.Generic.List<Action>();

        private void CrearMangas()
        {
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

            cantidad = CrearCantidad(zonaMangas, () => motor.CantidadLineas, n => motor.PonerCantidad(n), () => RefrescarFilas());

            Barra(zonaMangas, -100, 100, () => motor.Separacion, v => "Separación: " + v, v => motor.PonerSeparacion(v), () => RefrescarFilas());
            Barra(zonaMangas, 0, 30, () => motor.Espaciado, v => "Espaciado: " + Motor.EspaciadoMm(v).ToString("0.00") + " mm", v => motor.PonerEspaciado(v), () => RefrescarFilas());
            zonaMangas.Children.Add(filas);
        }

        private ComboBox CrearCantidad(Panel destino, Func<int> actual, Func<int, string> poner, Action refrescar)
        {
            var combo = new ComboBox { IsEditable = true };
            destino.Children.Add(new TextBlock { Text = "Cantidad de líneas", Margin = new Thickness(0, 6, 0, 2) });
            Action<string> aplicar = t => Seguro(() => AplicarCantidad(combo, t, actual, poner, refrescar));
            for (int i = 0; i <= 5; i++) combo.Items.Add(i.ToString());
            combo.SelectedIndex = 0;
            destino.Children.Add(combo);
            combo.SelectionChanged += (s, e) => aplicar(combo.SelectedItem as string);
            combo.KeyDown += (s, e) =>
            {
                if (e.Key != Key.Enter) return;
                e.Handled = true;
                aplicar(combo.Text);
            };
            combo.LostKeyboardFocus += (s, e) =>
            {
                if (!combo.IsKeyboardFocusWithin) aplicar(combo.Text);
            };
            return combo;
        }

        // Igual que las barras del VBA: mientras se arrastra solo cambia el texto; se aplica al soltar
        private void Barra(Panel destino, int min, int max, Func<int> valor, Func<int, string> texto, Func<int, string> aplicar, Action refrescar)
        {
            var etiqueta = new TextBlock { Text = texto(valor()), Margin = new Thickness(0, 6, 0, 2) };
            var barra = new Slider
            {
                Minimum = min, Maximum = max, Value = valor(),
                SmallChange = 1, LargeChange = 3, TickFrequency = 1, IsSnapToTickEnabled = true
            };
            bool arrastrando = false;
            Action soltar = () => Seguro(() =>
            {
                Avisar(aplicar((int)Math.Round(barra.Value)));
                refrescar();
            });
            var reloj = System.Diagnostics.Stopwatch.StartNew();
            barra.PreviewMouseWheel += (s, e) => { barra.Value += e.Delta > 0 ? 1 : -1; e.Handled = true; };
            barra.ValueChanged += (s, e) =>
            {
                etiqueta.Text = texto((int)Math.Round(barra.Value));
                if (cargando) return;
                // En vivo: como mucho una actualización cada 150 ms
                if (!arrastrando) soltar();
                else if (vivo.IsChecked == true && reloj.ElapsedMilliseconds > 150) { soltar(); reloj.Restart(); }
            };
            barra.AddHandler(Thumb.DragStartedEvent, new DragStartedEventHandler((s, e) => arrastrando = true));
            barra.AddHandler(Thumb.DragCompletedEvent, new DragCompletedEventHandler((s, e) => { arrastrando = false; soltar(); }));
            destino.Children.Add(etiqueta);
            destino.Children.Add(barra);
            barras.Add(() => { barra.Value = valor(); etiqueta.Text = texto(valor()); });
        }

        private void AplicarCantidad(ComboBox combo, string texto, Func<int> actual, Func<int, string> poner, Action refrescar)
        {
            if (cargando || string.IsNullOrWhiteSpace(texto)) return;
            int n;
            if (!int.TryParse(texto.Trim(), out n) || n < 0 || n > Motor.MaxLineas)
            {
                MostrarCantidad(combo, actual());
                MessageBox.Show("La cantidad de líneas tiene que ser un entero entre 0 y " + Motor.MaxLineas + ".");
                return;
            }
            if (n == actual()) return;
            try { Avisar(poner(n)); }
            finally { MostrarCantidad(combo, actual()); refrescar(); }
        }

        private void MostrarCantidad(ComboBox combo, int n)
        {
            cargando = true;
            combo.Text = n.ToString();
            cargando = false;
        }

        private void RefrescarFilas() { Filas(filas, false, motor.CantidadLineas); }

        // Una fila por línea: contorno (con X), forma (con X) y grosor en mm
        private void Filas(StackPanel destino, bool cuello, int total)
        {
            destino.Children.Clear();
            for (int i = 1; i <= total; i++)
            {
                int k = i;
                var fila = new StackPanel { Orientation = Orientation.Horizontal };
                fila.Children.Add(new TextBlock { Text = "Línea " + k, Width = 46, VerticalAlignment = VerticalAlignment.Center });
                foreach (bool c in new[] { true, false })
                {
                    bool contorno = c;
                    var color = Boton("", () => Elegir((r, g, b) =>
                    {
                        Avisar(motor.ColorLinea(cuello, k, contorno, r, g, b));
                        Filas(destino, cuello, total);
                    }), fila);
                    color.Width = 30;
                    color.ToolTip = contorno ? "Contorno" : "Forma";
                    Mostrar(color, motor.ColorDe(cuello, k, contorno), contorno ? "cont." : "forma");
                    var quitar = Boton("X", () => { Avisar(motor.QuitarColorLinea(cuello, k, contorno)); Filas(destino, cuello, total); }, fila);
                    quitar.ToolTip = "Quitar color (transparente)";
                    quitar.Margin = new Thickness(0, 2, 6, 2);
                }

                var grosor = new ComboBox { Width = 58 };
                foreach (string g in Grosores) grosor.Items.Add(g);
                if (motor.GrosorDe(cuello, k) > 0)
                {
                    string actual = motor.GrosorDe(cuello, k).ToString(CultureInfo.InvariantCulture);
                    if (!grosor.Items.Contains(actual)) grosor.Items.Add(actual);
                    grosor.SelectedItem = actual;
                }
                grosor.SelectionChanged += (s, e) => Seguro(() =>
                    Avisar(motor.GrosorLinea(cuello, k, double.Parse((string)grosor.SelectedItem, CultureInfo.InvariantCulture))));
                fila.Children.Add(grosor);
                destino.Children.Add(fila);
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
            boton.Content = texto == "cont." || texto == "forma" ? "" : texto;
            boton.Background = new SolidColorBrush(Color.FromRgb((byte)c[0], (byte)c[1], (byte)c[2]));
            boton.Foreground = 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2] < 128 ? Brushes.White : Brushes.Black;
        }

        // Menú en cada botón de color: paleta o cuentagotas
        private static void Elegir(Action<int, int, int> usar)
        {
            var menu = new ContextMenu();
            Opcion(menu, "Paleta de colores...", () =>
            {
                using (var d = new System.Windows.Forms.ColorDialog { FullOpen = true })
                    if (d.ShowDialog() == System.Windows.Forms.DialogResult.OK) usar(d.Color.R, d.Color.G, d.Color.B);
            });
            Opcion(menu, "Cuentagotas", () =>
            {
                var c = Gotero.Tomar();
                if (c != null) usar(c.Value.R, c.Value.G, c.Value.B);
            });
            menu.IsOpen = true;
        }

        private static void Opcion(ContextMenu menu, string texto, Action accion)
        {
            var item = new MenuItem { Header = texto };
            item.Click += (s, e) => Seguro(accion);
            menu.Items.Add(item);
        }
    }
}
