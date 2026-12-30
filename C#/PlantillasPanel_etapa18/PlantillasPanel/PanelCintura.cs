using System.Windows;
using System.Windows.Controls;

namespace Plantillas
{
    public partial class PanelPlantillas
    {
        private readonly StackPanel zonaCintura = new StackPanel();
        private ComboBox cantidadCintura;
        private TabItem tabCintura;

        private void CrearCintura()
        {
            Boton("Color principal", () => Elegir((r, g, b) =>
            {
                if (motor.PintarCintura(r, g, b) == 0) MessageBox.Show("No encontré ContCintura_x en la plantilla.");
            }), zonaCintura);
            Boton("Color de las líneas", () => Elegir((r, g, b) => Avisar(motor.ColorLineasCintura(r, g, b))), zonaCintura);
            cantidadCintura = CrearCantidad(zonaCintura, () => motor.CantidadCintura, n => motor.PonerCantidadCintura(n), () => { });
            Barra(zonaCintura, -100, 100, () => motor.SeparacionCintura, v => "Separación: " + v, v => motor.PonerSeparacionCintura(v), () => { });
            Barra(zonaCintura, 0, 30, () => motor.EspaciadoCintura, v => "Espaciado: " + Motor.EspaciadoMm(v).ToString("0.00") + " mm", v => motor.PonerEspaciadoCintura(v), () => { });
        }

        private void ActualizarCintura(string tipo)
        {
            bool si = tipo == "Buzo" && motor.EsCampera();
            Ver(tabCintura, si);
            if (!si && tabCintura.IsSelected) tabPlantilla.IsSelected = true;
            if (si) MostrarCantidad(cantidadCintura, motor.CantidadCintura);
        }
    }
}
