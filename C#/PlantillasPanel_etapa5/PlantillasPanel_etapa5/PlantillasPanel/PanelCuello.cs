using System.Windows;
using System.Windows.Controls;

namespace Plantillas
{
    // Interfaz de la etapa 4: cuello
    public partial class PanelPlantillas
    {
        private readonly StackPanel zonaCuello = new StackPanel();
        private readonly StackPanel filasC = new StackPanel();
        private ComboBox cantidadC;
        private Button botonCuello, botonDetalle;

        private void CrearCuello()
        {
            pila.Children.Add(zonaCuello);
            zonaCuello.Children.Add(new TextBlock { Text = "Cuello", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 8, 0, 4) });

            Button cuello = null, detalle = null;
            cuello = Boton("Color del cuello...", () => Elegir((r, g, b) =>
            {
                Avisar(motor.ColorCuello(r, g, b));
                Mostrar(cuello, motor.ColorDeCuello, "Color del cuello...");
            }), zonaCuello);
            detalle = Boton("Color de Detalle...", () => Elegir((r, g, b) =>
            {
                Avisar(motor.ColorDetalle(r, g, b));
                Mostrar(detalle, motor.ColorDeDetalle, "Color de Detalle...");
            }), zonaCuello);

            botonCuello = cuello;
            botonDetalle = detalle;
            cantidadC = CrearCantidad(zonaCuello, () => motor.CantidadCuello, n => motor.PonerCantidadCuello(n), () => RefrescarFilasC());
            Barra(zonaCuello, -100, 100, () => motor.SeparacionCuello, v => "Separación: " + v, v => motor.PonerSeparacionCuello(v), () => RefrescarFilasC());
            Barra(zonaCuello, 0, 30, () => motor.EspaciadoCuello, v => "Espaciado: " + Motor.EspaciadoMm(v).ToString("0.00") + " mm", v => motor.PonerEspaciadoCuello(v), () => RefrescarFilasC());
            zonaCuello.Children.Add(filasC);
        }

        private void RefrescarFilasC() { Filas(filasC, true, motor.CantidadCuello); }
    }
}
