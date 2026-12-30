using System.Windows;
using System.Windows.Controls;

namespace Plantillas
{
    public partial class PanelPlantillas
    {
        private readonly StackPanel zonaModelo = new StackPanel();
        private readonly StackPanel zonaFrente = new StackPanel();
        private Button colorPrincipal, btnBuzo, btnCampera, btnCierre, btnBotones, colorFondo, colorForma;

        private void CrearPecho(Panel pecho)
        {
            colorPrincipal = Boton("Color del pecho", ElegirColorPrincipal, pecho);

            zonaModelo.Children.Add(new TextBlock { Text = "Modelo", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 8, 0, 0) });
            var modelos = Fila(zonaModelo, 2);
            btnBuzo = Boton("Buzo", () => CambiarModelo(false, false), modelos);
            btnCampera = Boton("Campera", () => CambiarModelo(true, motor.UsaBotones()), modelos);

            zonaFrente.Children.Add(new TextBlock { Text = "Frente", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 8, 0, 0) });
            var frentes = Fila(zonaFrente, 2);
            btnCierre = Boton("Cierre", () => CambiarModelo(true, false), frentes);
            btnBotones = Boton("Botones", () => CambiarModelo(true, true), frentes);
            colorFondo = Boton("", () => ColorFrente("Fondo"), zonaFrente);
            colorForma = Boton("", () => ColorFrente("Forma"), zonaFrente);

            zonaModelo.Children.Add(zonaFrente);
            pecho.Children.Add(zonaModelo);
        }

        private void ColorFrente(string parte)
        {
            string pieza = motor.UsaBotones() ? "Botones" : "Cierre";
            Elegir((r, g, b) =>
            {
                if (motor.PintarParte(pieza, parte, r, g, b) == 0)
                    MessageBox.Show("No encontré " + parte + " dentro de " + pieza + ".");
            });
        }

        private void ElegirColorPrincipal()
        {
            if (motor.TipoActual != "Buzo") { ElegirPecho(); return; }
            Elegir((r, g, b) =>
            {
                motor.PintarPecho(r, g, b);
                motor.PintarPiezas(r, g, b, "BolsilloBuzo", "BolsilloCampera");
            });
        }

        private void CambiarModelo(bool campera, bool botones)
        {
            var faltan = motor.Modelo(campera, botones);
            ActualizarPestanas();
            if (faltan.Count > 0) MessageBox.Show("No encontré en la plantilla: " + string.Join(", ", faltan));
        }

        private void ActualizarPecho(string tipo)
        {
            bool buzo = tipo == "Buzo";
            colorPrincipal.Content = buzo ? "Color del buzo" : "Color del pecho";
            zonaModelo.Visibility = buzo ? Visibility.Visible : Visibility.Collapsed;
            if (!buzo) return;

            bool campera = motor.EsCampera(), botones = motor.UsaBotones();
            Marcado(btnBuzo, !campera);
            Marcado(btnCampera, campera);
            Marcado(btnCierre, !botones);
            Marcado(btnBotones, botones);
            zonaFrente.Visibility = campera ? Visibility.Visible : Visibility.Collapsed;
            string de = botones ? " de los botones" : " del cierre";
            colorFondo.Content = "Color de fondo" + de;
            colorForma.Content = "Color de forma" + de;
        }

        private static void Marcado(Button b, bool si)
        {
            b.BorderThickness = new Thickness(si ? 3 : 1);
            b.BorderBrush = si ? System.Windows.Media.Brushes.DodgerBlue : System.Windows.Media.Brushes.LightGray;
        }
    }
}
