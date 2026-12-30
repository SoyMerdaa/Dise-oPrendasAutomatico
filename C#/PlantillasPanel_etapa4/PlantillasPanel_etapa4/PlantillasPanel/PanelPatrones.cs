using System;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace Plantillas
{
    // Interfaz de la etapa 2: categorías, galería de miniaturas y voltear
    public partial class PanelPlantillas
    {
        private readonly StackPanel zonaPatrones = new StackPanel();
        private readonly ComboBox categorias = new ComboBox();
        private readonly WrapPanel galeria = new WrapPanel();

        private void CrearPatrones()
        {
            pila.Children.Add(zonaPatrones);
            zonaPatrones.Children.Add(new TextBlock { Text = "Patrones", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 8, 0, 4) });
            zonaPatrones.Children.Add(categorias);
            zonaPatrones.Children.Add(new ScrollViewer
            {
                Content = galeria,
                Height = 270,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled
            });
            Boton("Voltear horizontal", () => Avisar(motor.Voltear(true)), zonaPatrones);
            Boton("Voltear vertical", () => Avisar(motor.Voltear(false)), zonaPatrones);

            categorias.SelectionChanged += (s, e) => Seguro(CargarGaleria);
            Seguro(() =>
            {
                foreach (string c in Motor.Categorias()) categorias.Items.Add(c);
                if (categorias.Items.Count > 0) categorias.SelectedIndex = 0;
                else CargarGaleria();
            });
        }

        private void ElegirTipo(string tipo)
        {
            if (!motor.PonerBase(tipo)) return;
            zonaPatrones.Visibility = motor.UsaPatrones ? Visibility.Visible : Visibility.Collapsed;
            zonaMangas.Visibility = motor.UsaMangas ? Visibility.Visible : Visibility.Collapsed;
            zonaCuello.Visibility = motor.UsaCuello ? Visibility.Visible : Visibility.Collapsed;
            Avisar(motor.Reaplicar());
            MostrarCantidad(cantidad, motor.CantidadLineas);
            RefrescarFilas();
            MostrarCantidad(cantidadC, motor.CantidadCuello);
            RefrescarFilasC();
            Resaltar();
        }

        private void CargarGaleria()
        {
            galeria.Children.Clear();
            Miniatura(Motor.Ninguno, Motor.Ninguno);
            string cat = categorias.SelectedItem as string;
            if (cat != null)
                foreach (string rel in Motor.Patrones(cat))
                    Miniatura(rel, Path.GetFileNameWithoutExtension(rel));
            Resaltar();
        }

        private void Miniatura(string rel, string texto)
        {
            var contenido = new StackPanel { Width = 64 };
            var imagen = new Image { Width = 56, Height = 56 };
            if (rel != Motor.Ninguno)
                imagen.Source = Cargar(Path.ChangeExtension(Path.Combine(Motor.CarpetaPatrones, rel), ".jpg"));
            contenido.Children.Add(imagen);
            contenido.Children.Add(new TextBlock { Text = texto, FontSize = 9, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Center });

            var boton = Boton("", () =>
            {
                Avisar(motor.ElegirPatron(rel));
                Resaltar();
            }, galeria);
            boton.Content = contenido;
            boton.Tag = rel;
            boton.Margin = new Thickness(2);
            boton.Padding = new Thickness(2);
        }

        // OnLoad: lee el jpg completo y no deja el archivo bloqueado
        private static ImageSource Cargar(string jpg)
        {
            if (!File.Exists(jpg)) return null;
            try
            {
                var bmp = new BitmapImage();
                bmp.BeginInit();
                bmp.CacheOption = BitmapCacheOption.OnLoad;
                bmp.DecodePixelWidth = 112;
                bmp.UriSource = new Uri(jpg);
                bmp.EndInit();
                return bmp;
            }
            catch (Exception) { return null; } // jpg dañado: queda sin miniatura
        }

        private void Resaltar()
        {
            foreach (Button b in galeria.Children)
            {
                bool si = (string)b.Tag == motor.PatronActual;
                b.BorderThickness = new Thickness(si ? 3 : 1);
                b.BorderBrush = si ? Brushes.DodgerBlue : Brushes.LightGray;
            }
        }

        private static void Avisar(string texto)
        {
            if (!string.IsNullOrEmpty(texto)) MessageBox.Show(texto);
        }
    }
}
