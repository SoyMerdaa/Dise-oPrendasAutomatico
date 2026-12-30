using System;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Plantillas
{
    // Lista de objetos del patrón y separación, con el diseño del VBA
    public partial class PanelPlantillas
    {
        private readonly StackPanel listaObjetos = new StackPanel();
        private readonly CheckBox varios = new CheckBox { Content = "Seleccionar varios", Margin = new Thickness(0, 6, 0, 0) };
        private bool horizontal = true, posicion, juntas;
        private Button botonEje, botonTipo, botonSentido;
        private Slider barraObjetos;
        private TextBlock textoObjetos;

        private int Modo { get { return (posicion ? 2 : juntas ? 4 : 0) + (horizontal ? 0 : 1); } }

        private void CrearObjetos()
        {
            var voltear = Fila(zonaAjustes, 2);
            Boton("Voltear horizontal", () => Avisar(motor.Voltear(true)), voltear);
            Boton("Voltear vertical", () => Avisar(motor.Voltear(false)), voltear);

            var dentro = new StackPanel();
            zonaAjustes.Children.Add(new GroupBox { Header = "Objetos del patrón", Content = dentro, Margin = new Thickness(0, 8, 0, 0) });
            dentro.Children.Add(new ScrollViewer { Content = listaObjetos, Height = 240, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });

            var titulos = Fila(dentro, 3);
            foreach (string t in new[] { "Forma", "Contorno", "Grosor mm" })
                titulos.Children.Add(new TextBlock { Text = t, FontWeight = FontWeights.Bold, TextAlignment = TextAlignment.Center });
            var colores = Fila(dentro, 3);
            Muestra(colores, false);
            Muestra(colores, true);
            var grosor = new ComboBox { Margin = new Thickness(2) };
            foreach (string g in Grosores) grosor.Items.Add(g);
            grosor.SelectionChanged += (s, e) => Seguro(() =>
            {
                if (grosor.SelectedItem != null)
                    Avisar(motor.GrosorObjetos(double.Parse((string)grosor.SelectedItem, CultureInfo.InvariantCulture)));
            });
            colores.Children.Add(grosor);

            var iconos = Fila(dentro, 4);
            botonEje = Boton("", () => { horizontal = !horizontal; MostrarModo(); }, iconos);
            Boton("↺", () => { Avisar(motor.Separar(Modo, 0, 1)); MostrarModo(); }, iconos).ToolTip = "Reiniciar este modo";
            Boton("⏮", () => { Avisar(motor.Separar(Modo, 0, 2)); MostrarModo(); }, iconos).ToolTip = "Reiniciar todo";
            botonTipo = Boton("", () => { posicion = !posicion; MostrarModo(); }, iconos);
            botonTipo.ToolTip = "S: separación / P: posición";

            var zonaBarra = new StackPanel();
            dentro.Children.Add(zonaBarra);
            Barra(zonaBarra, -50, 50, ValorBarra, v => TextoModo(v), v => motor.Separar(Modo, v, 0), () => { });
            textoObjetos = (TextBlock)zonaBarra.Children[0];
            barraObjetos = (Slider)zonaBarra.Children[1];
            botonSentido = Boton("", () => { juntas = !juntas; MostrarModo(); }, dentro);
            dentro.Children.Add(varios);
            MostrarModo();
        }

        // Botón de color: queda pintado con el último color elegido
        private void Muestra(Panel destino, bool contorno)
        {
            Button b = null;
            b = Boton(" ", () => Elegir((r, g, bl) =>
            {
                Avisar(motor.ColorObjetos(contorno, r, g, bl));
                b.Background = new SolidColorBrush(Color.FromRgb((byte)r, (byte)g, (byte)bl));
            }), destino);
            b.Margin = new Thickness(2);
        }

        private int ValorBarra()
        {
            var o = motor.Objetos.FirstOrDefault(x => x.Marcado);
            return o == null ? 0 : (int)Math.Round(Math.Max(-50, Math.Min(50, o.Barra[Modo])));
        }

        private string TextoModo(int mm)
        {
            string que = posicion ? "Posición " : juntas ? "Juntas " : "Separación ";
            return que + (horizontal ? "horizontal: " : "vertical: ") + mm + " mm";
        }

        private void MostrarModo()
        {
            botonEje.Content = horizontal ? "↔" : "↕";
            botonTipo.Content = posicion ? "P" : "S";
            botonSentido.Content = juntas ? "Mover juntas" : "Separar parejo";
            botonSentido.IsEnabled = !posicion;
            cargando = true;
            barraObjetos.Value = ValorBarra();
            textoObjetos.Text = TextoModo(ValorBarra());
            cargando = false;
        }

        private void RefrescarObjetos()
        {
            motor.LeerObjetos();
            DibujarObjetos();
        }

        private void DibujarObjetos()
        {
            listaObjetos.Children.Clear();
            bool campera = motor.TipoActual == "Buzo";
            if (campera && motor.Objetos.Count == 0)
                listaObjetos.Children.Add(new TextBlock { Text = "Las piezas no tienen objetos con nombre (Elem_1, Elem_2...).", TextWrapping = TextWrapping.Wrap });
            string zona = null;
            var orden = new[] { "Pecho", "Manga derecha", "Manga izquierda" };
            if (campera)
                foreach (string z in orden.Where(z => motor.Objetos.All(x => x.Zona != z)))
                    listaObjetos.Children.Add(new TextBlock { Text = z + ": sin objetos", Foreground = Brushes.Gray, Margin = new Thickness(4) });
            foreach (var objeto in motor.Objetos.OrderBy(x => Array.IndexOf(orden, x.Zona)))
            {
                if (campera && objeto.Zona != zona)
                {
                    zona = objeto.Zona;
                    listaObjetos.Children.Add(new TextBlock { Text = zona, FontWeight = FontWeights.Bold, Margin = new Thickness(4, 8, 4, 2) });
                }
                var o = objeto;
                var fila = new DockPanel { LastChildFill = true };
                // Se agregan de derecha a izquierda
                Chico(fila, "▼", () => { Marcar(o); Avisar(motor.Reordenar(1)); });
                Chico(fila, "▲", () => { Marcar(o); Avisar(motor.Reordenar(-1)); });
                Chico(fila, o.Oculto ? "○" : "◉", () => { Marcar(o); Avisar(motor.Visibilidad(o)); });
                var nombre = Boton((o.Marcado ? "✓ " : "   ") + o.Nombre, () =>
                {
                    if (varios.IsChecked == true) o.Marcado = !o.Marcado;
                    else foreach (var x in motor.Objetos) x.Marcado = x == o;
                    DibujarObjetos();
                }, fila);
                nombre.HorizontalContentAlignment = HorizontalAlignment.Left;
                if (o.Marcado) nombre.Background = Brushes.LightSkyBlue;
                listaObjetos.Children.Add(fila);
            }
            MostrarModo();
        }

        private void Chico(DockPanel fila, string texto, Action accion)
        {
            var b = Boton(texto, () => { accion(); DibujarObjetos(); }, fila);
            b.Width = 28;
            DockPanel.SetDock(b, Dock.Right);
        }

        // Si la fila no está marcada, pasa a ser la única marcada
        private void Marcar(Objeto tocado)
        {
            if (tocado.Marcado) return;
            foreach (var o in motor.Objetos) o.Marcado = o == tocado;
        }

        // Al entrar al panel: si cambió el documento o se deshizo algo, se vuelve a leer
        private void Sincronizar()
        {
            try { if (motor.Restaurar()) MostrarTodo(); }
            catch (Exception) { /* sin documento o a mitad de una edición */ }
            ActualizarPestanas();
        }

        private void MostrarTodo()
        {
            zonaCuello.Visibility = motor.UsaCuello ? Visibility.Visible : Visibility.Collapsed;
            zonaMangas.Visibility = motor.UsaMangas ? Visibility.Visible : Visibility.Collapsed;
            zonaPatrones.Visibility = zonaAjustes.Visibility = motor.UsaPatrones ? Visibility.Visible : Visibility.Collapsed;
            ActualizarPestanas();
            MostrarCantidad(cantidad, motor.CantidadLineas);
            MostrarCantidad(cantidadC, motor.CantidadCuello);
            cargando = true;
            foreach (var refrescar in barras) refrescar();
            cargando = false;
            RefrescarFilas();
            RefrescarFilasC();
            MostrarColoresManga();
            Mostrar(botonCuello, motor.ColorDeCuello, "Color del cuello...");
            Mostrar(botonDetalle, motor.ColorDeDetalle, "Color de Detalle...");
            int barra = motor.PatronActual.IndexOf('\\');
            string categoria = barra < 0 ? Motor.General : motor.PatronActual.Substring(0, barra);
            if (motor.PatronActual != Motor.Ninguno && categorias.Items.Contains(categoria)) categorias.SelectedItem = categoria;
            Resaltar();
            RefrescarObjetos();
        }
    }
}
