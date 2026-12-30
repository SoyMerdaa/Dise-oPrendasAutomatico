using System.Windows;
using System.Windows.Markup;

namespace Plantillas
{
    // Apariencia: botones planos redondeados, pestañas con subrayado y tarjetas
    internal static class Estilos
    {
        public static ResourceDictionary Crear()
        {
            return (ResourceDictionary)XamlReader.Parse(@"
<ResourceDictionary xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation' xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml'>
 <Style TargetType='Button'>
  <Setter Property='Background' Value='White'/><Setter Property='BorderBrush' Value='#D5DAE3'/><Setter Property='BorderThickness' Value='1'/>
  <Setter Property='Padding' Value='10,6'/><Setter Property='Margin' Value='3'/><Setter Property='MinHeight' Value='32'/><Setter Property='Cursor' Value='Hand'/>
  <Setter Property='Template'><Setter.Value><ControlTemplate TargetType='Button'>
   <Border x:Name='b' CornerRadius='6' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' Padding='{TemplateBinding Padding}'>
    <ContentPresenter HorizontalAlignment='{TemplateBinding HorizontalContentAlignment}' VerticalAlignment='Center'/></Border>
   <ControlTemplate.Triggers>
    <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='b' Property='BorderBrush' Value='#2563EB'/><Setter TargetName='b' Property='Opacity' Value='0.85'/></Trigger>
    <Trigger Property='IsEnabled' Value='False'><Setter TargetName='b' Property='Opacity' Value='0.4'/></Trigger>
   </ControlTemplate.Triggers>
  </ControlTemplate></Setter.Value></Setter>
 </Style>
 <Style TargetType='TabItem'>
  <Setter Property='Cursor' Value='Hand'/><Setter Property='Foreground' Value='#6B7280'/>
  <Setter Property='Template'><Setter.Value><ControlTemplate TargetType='TabItem'>
   <Border x:Name='b' Padding='12,8' BorderThickness='0,0,0,3' BorderBrush='Transparent' Background='Transparent'>
    <ContentPresenter ContentSource='Header'/></Border>
   <ControlTemplate.Triggers>
    <Trigger Property='IsSelected' Value='True'><Setter TargetName='b' Property='BorderBrush' Value='#2563EB'/><Setter Property='Foreground' Value='#111827'/></Trigger>
   </ControlTemplate.Triggers>
  </ControlTemplate></Setter.Value></Setter>
 </Style>
 <Style TargetType='TabControl'><Setter Property='Background' Value='#F3F5F9'/><Setter Property='BorderThickness' Value='0'/></Style>
 <Style TargetType='GroupBox'>
  <Setter Property='Template'><Setter.Value><ControlTemplate TargetType='GroupBox'>
   <Border Background='White' CornerRadius='8' BorderBrush='#D5DAE3' BorderThickness='1' Padding='8'>
    <StackPanel><ContentPresenter ContentSource='Header' TextBlock.FontWeight='SemiBold' Margin='0,0,0,6'/><ContentPresenter/></StackPanel></Border>
  </ControlTemplate></Setter.Value></Setter>
 </Style>
</ResourceDictionary>");
        }
    }
}
