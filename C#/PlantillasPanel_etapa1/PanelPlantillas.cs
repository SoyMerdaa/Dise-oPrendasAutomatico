using System;
using System.Windows;
using System.Windows.Controls;

namespace Plantillas
{
    // Solo interfaz. Todo lo que toca Corel va en Motor.cs
    public class PanelPlantillas : UserControl
    {
        private readonly Motor motor;
        private readonly StackPanel pila = new StackPanel { Margin = new Thickness(8) };

        // Corel llama a este constructor y le pasa la Application
        public PanelPlantillas(object app)
        {
            motor = new Motor(app);
            Content = new ScrollViewer { Content = pila };

            Titulo("Plantilla");
            foreach (var t in new[] { "Chomba", "Buzo", "Bandera" })
            {
                string tipo = t;
                Boton(tipo, () => motor.PonerBase(tipo));
            }

            Titulo("Pecho");
            Boton("Color del pecho...", ElegirPecho);
        }

        private void ElegirPecho()
        {
            using (var d = new System.Windows.Forms.ColorDialog { FullOpen = true })
            {
                if (d.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;
                if (motor.PintarPecho(d.Color.R, d.Color.G, d.Color.B) == 0)
                    MessageBox.Show("No encontré objetos Chomba_x en la plantilla.");
            }
        }

        private void Titulo(string texto)
        {
            pila.Children.Add(new TextBlock { Text = texto, FontWeight = FontWeights.Bold, Margin = new Thickness(0, 8, 0, 4) });
        }

        private void Boton(string texto, Action accion)
        {
            var b = new Button { Content = texto, Margin = new Thickness(0, 2, 0, 2), Padding = new Thickness(4) };
            b.Click += (s, e) =>
            {
                try { accion(); }
                catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
            };
            pila.Children.Add(b);
        }
    }
}
