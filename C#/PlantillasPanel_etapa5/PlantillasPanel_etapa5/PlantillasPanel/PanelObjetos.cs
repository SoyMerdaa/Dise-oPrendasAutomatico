using System;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace Plantillas
{
    // Interfaz de la etapa 5: lista de objetos del patrón y separación
    public partial class PanelPlantillas
    {
        private readonly StackPanel listaObjetos = new StackPanel();
        private bool horizontal = true, posicion, juntas;
        private Button botonEje, botonTipo, botonSentido;
        private Slider barraObjetos;
        private TextBlock textoObjetos;

        private int Modo { get { return (posicion ? 2 : juntas ? 4 : 0) + (horizontal ? 0 : 1); } }

        private void CrearObjetos()
        {
            zonaPatrones.Children.Add(new TextBlock { Text = "Objetos del patrón", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 8, 0, 4) });
            zonaPatrones.Children.Add(new ScrollViewer { Content = listaObjetos, Height = 150, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
            Boton("Color de forma...", () => Elegir((r, g, b) => Avisar(motor.ColorObjetos(false, r, g, b))), zonaPatrones);
            Boton("Color de contorno...", () => Elegir((r, g, b) => Avisar(motor.ColorObjetos(true, r, g, b))), zonaPatrones);

            var grosor = new ComboBox();
            foreach (string g in Grosores) grosor.Items.Add(g);
            grosor.SelectionChanged += (s, e) => Seguro(() =>
            {
                if (grosor.SelectedItem != null)
                    Avisar(motor.GrosorObjetos(double.Parse((string)grosor.SelectedItem, CultureInfo.InvariantCulture)));
            });
            zonaPatrones.Children.Add(new TextBlock { Text = "Grosor (mm)" });
            zonaPatrones.Children.Add(grosor);

            botonEje = Boton("", () => { horizontal = !horizontal; MostrarModo(); }, zonaPatrones);
            botonTipo = Boton("", () => { posicion = !posicion; MostrarModo(); }, zonaPatrones);
            botonSentido = Boton("", () => { juntas = !juntas; MostrarModo(); }, zonaPatrones);
            Barra(zonaPatrones, -50, 50, ValorBarra, v => TextoModo(v), v => motor.Separar(Modo, v, 0), () => { });
            barraObjetos = (Slider)zonaPatrones.Children[zonaPatrones.Children.Count - 1];
            textoObjetos = (TextBlock)zonaPatrones.Children[zonaPatrones.Children.Count - 2];
            Boton("Reiniciar este modo", () => { Avisar(motor.Separar(Modo, 0, 1)); MostrarModo(); }, zonaPatrones);
            Boton("Reiniciar todo", () => { Avisar(motor.Separar(Modo, 0, 2)); MostrarModo(); }, zonaPatrones);
            MostrarModo();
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
            botonEje.Content = horizontal ? "Eje: horizontal ↔" : "Eje: vertical ↕";
            botonTipo.Content = posicion ? "Tipo: posición" : "Tipo: separación";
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
            foreach (var objeto in motor.Objetos)
            {
                var o = objeto;
                var fila = new StackPanel { Orientation = Orientation.Horizontal };
                var marca = new CheckBox { Content = o.Nombre, IsChecked = o.Marcado, Width = 110, VerticalAlignment = VerticalAlignment.Center };
                marca.Click += (s, e) => Seguro(() => { o.Marcado = marca.IsChecked == true; MostrarModo(); });
                fila.Children.Add(marca);
                Boton(o.Oculto ? "oculto" : "visible", () => { Marcar(o); Avisar(motor.Visibilidad(o)); DibujarObjetos(); }, fila);
                Boton("▲", () => { Marcar(o); Avisar(motor.Reordenar(-1)); DibujarObjetos(); }, fila);
                Boton("▼", () => { Marcar(o); Avisar(motor.Reordenar(1)); DibujarObjetos(); }, fila);
                listaObjetos.Children.Add(fila);
            }
            MostrarModo();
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
        }

        private void MostrarTodo()
        {
            zonaCuello.Visibility = motor.UsaCuello ? Visibility.Visible : Visibility.Collapsed;
            zonaMangas.Visibility = motor.UsaMangas ? Visibility.Visible : Visibility.Collapsed;
            zonaPatrones.Visibility = motor.UsaPatrones ? Visibility.Visible : Visibility.Collapsed;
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
