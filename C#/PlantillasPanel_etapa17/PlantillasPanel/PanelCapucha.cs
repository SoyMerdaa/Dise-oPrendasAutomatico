using System.Windows;
using System.Windows.Controls;

namespace Plantillas
{
    public partial class PanelPlantillas
    {
        private readonly StackPanel zonaCapucha = new StackPanel();
        private readonly StackPanel soloCapucha = new StackPanel();
        private Button btnModoCapucha, btnModoCuello;

        private void CrearCapucha()
        {
            var modos = Fila(zonaCapucha, 2);
            btnModoCapucha = Boton("Capucha", () => CambiarCuello(false), modos);
            btnModoCuello = Boton("Cuello", () => CambiarCuello(true), modos);
            soloCapucha.Children.Add(capuchas);
            Boton("Color de la capucha", () => ColorCapucha(false), soloCapucha);
            Boton("Color del interior", () => ColorCapucha(true), soloCapucha);
            zonaCapucha.Children.Add(soloCapucha);
        }

        private void ColorCapucha(bool interior)
        {
            Elegir((r, g, b) =>
            {
                if (motor.PintarCapucha(interior, r, g, b) == 0)
                    MessageBox.Show("No encontré el objeto " + (interior ? "CapuchaInterior." : "Capucha."));
            });
        }

        private void CambiarCuello(bool cuello)
        {
            if (!motor.ElegirCuello(cuello)) MessageBox.Show("No encontré ContCuello_x ni Cuello en la plantilla.");
            ActualizarCapucha(motor.TipoActual);
            if (cuello) RefrescarFilasC();
        }

        // Los controles del cuello se comparten: en Buzo se mudan a la pestaña Capucha
        private void ActualizarCapucha(string tipo)
        {
            bool buzo = tipo == "Buzo";
            var propia = (ScrollViewer)tabCuello.Content;
            if (buzo && propia.Content == zonaCuello)
            {
                propia.Content = null;
                zonaCapucha.Children.Add(zonaCuello);
            }
            else if (!buzo && zonaCapucha.Children.Contains(zonaCuello))
            {
                zonaCapucha.Children.Remove(zonaCuello);
                propia.Content = zonaCuello;
            }
            if (!buzo) { if (tipo == "Chomba") zonaCuello.Visibility = Visibility.Visible; return; }

            bool cuello = motor.EnCuello();
            Marcado(btnModoCapucha, !cuello);
            Marcado(btnModoCuello, cuello);
            soloCapucha.Visibility = cuello ? Visibility.Collapsed : Visibility.Visible;
            zonaCuello.Visibility = cuello ? Visibility.Visible : Visibility.Collapsed;
        }
    }
}
