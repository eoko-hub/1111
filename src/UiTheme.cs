using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Markup;
using System.Windows.Media;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        static readonly Brush Canvas = BrushOf("#F6F7F9");
        static readonly Brush Ink = BrushOf("#222D3C");
        static readonly Brush Muted = BrushOf("#566378");
        static readonly Brush Line = BrushOf("#D9DFE8");
        static readonly Brush Quiet = BrushOf("#EDF1F6");
        static readonly Brush Rail = BrushOf("#202F44");
        static readonly Brush RailText = BrushOf("#E1E8F2");
        static readonly Brush RailMuted = BrushOf("#ABB9CD");
        static readonly Brush RailSelection = BrushOf("#374D69");
        static readonly FontFamily DocumentHeadingFont = new FontFamily("Noto Serif SC, SimSun, Microsoft YaHei UI");
        static Brush BrushOf(string value) {
            var brush = new SolidColorBrush(ColorOf(value));
            brush.Freeze();
            return brush;
        }

        void InitializeTheme() {
            Resources["ControlLine"] = Line;
            Resources["TextMuted"] = Muted;
            Resources["TextInk"] = Ink;
            Resources["FocusRing"] = BrushOf("#648AB9");
            var buttons = new Style(typeof(Button));
            buttons.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(11, 5, 11, 5)));
            buttons.Setters.Add(new Setter(FrameworkElement.MinHeightProperty, 30.0));
            buttons.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(3)));
            buttons.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.White));
            buttons.Setters.Add(new Setter(Control.ForegroundProperty, Ink));
            buttons.Setters.Add(new Setter(Control.BorderBrushProperty, Line));
            buttons.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
            buttons.Setters.Add(new Setter(Control.TemplateProperty, (ControlTemplate)XamlReader.Parse(@"
                <ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
                                 xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' TargetType='Button'>
                    <Border x:Name='Surface' Background='{TemplateBinding Background}'
                            BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}'
                            CornerRadius='5' Padding='{TemplateBinding Padding}'>
                        <ContentPresenter HorizontalAlignment='{TemplateBinding HorizontalContentAlignment}'
                                          VerticalAlignment='Center' RecognizesAccessKey='True'/>
                    </Border>
                    <ControlTemplate.Triggers>
                        <Trigger Property='IsMouseOver' Value='True'>
                            <Setter TargetName='Surface' Property='BorderBrush' Value='{DynamicResource FocusRing}'/>
                        </Trigger>
                        <Trigger Property='IsKeyboardFocused' Value='True'>
                            <Setter TargetName='Surface' Property='BorderBrush' Value='{DynamicResource FocusRing}'/>
                        </Trigger>
                        <Trigger Property='IsPressed' Value='True'>
                            <Setter TargetName='Surface' Property='Opacity' Value='0.78'/>
                        </Trigger>
                        <Trigger Property='IsEnabled' Value='False'>
                            <Setter TargetName='Surface' Property='Opacity' Value='0.47'/>
                        </Trigger>
                    </ControlTemplate.Triggers>
                </ControlTemplate>")));
            buttons.Setters.Add(new Setter(Control.HorizontalContentAlignmentProperty, HorizontalAlignment.Center));
            Resources[typeof(Button)] = buttons;

            var inputs = new Style(typeof(TextBox));
            inputs.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(10, 7, 10, 7)));
            inputs.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(3)));
            inputs.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.White));
            inputs.Setters.Add(new Setter(Control.ForegroundProperty, Ink));
            inputs.Setters.Add(new Setter(Control.BorderBrushProperty, Line));
            inputs.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
            inputs.Setters.Add(new Setter(TextBoxBase.SelectionBrushProperty, new DynamicResourceExtension("Brand")));
            inputs.Setters.Add(new Setter(Control.TemplateProperty, (ControlTemplate)XamlReader.Parse(@"
                <ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
                                 xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' TargetType='TextBox'>
                    <Border x:Name='Surface' Background='{TemplateBinding Background}'
                            BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}'
                            CornerRadius='5'>
                        <ScrollViewer x:Name='PART_ContentHost' Focusable='False'/>
                    </Border>
                    <ControlTemplate.Triggers>
                        <Trigger Property='IsKeyboardFocusWithin' Value='True'>
                            <Setter TargetName='Surface' Property='BorderBrush' Value='{DynamicResource Brand}'/>
                        </Trigger>
                        <Trigger Property='IsEnabled' Value='False'>
                            <Setter TargetName='Surface' Property='Opacity' Value='0.55'/>
                        </Trigger>
                    </ControlTemplate.Triggers>
                </ControlTemplate>")));
            Resources[typeof(TextBox)] = inputs;

            var choices = new Style(typeof(ComboBox));
            choices.Setters.Add(new Setter(FrameworkElement.MinHeightProperty, 30.0));
            choices.Setters.Add(new Setter(Control.ForegroundProperty, Ink));
            choices.Setters.Add(new Setter(Control.BorderBrushProperty, Line));
            choices.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.White));
            choices.Setters.Add(new Setter(Control.TemplateProperty, (ControlTemplate)XamlReader.Parse(@"
                <ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
                                 xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' TargetType='ComboBox'>
                    <Grid>
                        <Border x:Name='Field' CornerRadius='5' BorderThickness='1'
                                BorderBrush='{TemplateBinding BorderBrush}' Background='{TemplateBinding Background}'/>
                        <ToggleButton Focusable='False' ClickMode='Press' Background='Transparent' BorderThickness='0'
                                      IsChecked='{Binding Path=IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}'>
                            <ToggleButton.Template>
                                <ControlTemplate TargetType='ToggleButton'>
                                    <Border Background='Transparent'>
                                        <Path Data='M0,0 L4,4 L8,0' Stroke='{DynamicResource TextMuted}' StrokeThickness='1.2'
                                              HorizontalAlignment='Right' VerticalAlignment='Center' Margin='0,0,10,0'/>
                                    </Border>
                                </ControlTemplate>
                            </ToggleButton.Template>
                        </ToggleButton>
                        <ContentPresenter Margin='10,3,25,3' VerticalAlignment='Center' IsHitTestVisible='False'
                                          Content='{TemplateBinding SelectionBoxItem}' ContentTemplate='{TemplateBinding SelectionBoxItemTemplate}'/>
                        <Popup x:Name='PART_Popup' AllowsTransparency='True' Placement='Bottom' Focusable='False'
                               IsOpen='{TemplateBinding IsDropDownOpen}'>
                            <Border Background='White' BorderBrush='{DynamicResource ControlLine}' BorderThickness='1' CornerRadius='5' Padding='3'
                                    MinWidth='{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}'>
                                <ScrollViewer MaxHeight='{TemplateBinding MaxDropDownHeight}' CanContentScroll='True'>
                                    <ItemsPresenter KeyboardNavigation.DirectionalNavigation='Contained'/>
                                </ScrollViewer>
                            </Border>
                        </Popup>
                    </Grid>
                    <ControlTemplate.Triggers>
                        <Trigger Property='IsKeyboardFocusWithin' Value='True'>
                            <Setter TargetName='Field' Property='BorderBrush' Value='{DynamicResource Brand}'/>
                        </Trigger>
                        <Trigger Property='IsEnabled' Value='False'>
                            <Setter Property='Opacity' Value='0.50'/>
                        </Trigger>
                    </ControlTemplate.Triggers>
                </ControlTemplate>")));
            Resources[typeof(ComboBox)] = choices;

            var tabs = new Style(typeof(TabItem));
            tabs.Setters.Add(new Setter(Control.ForegroundProperty, Muted));
            tabs.Setters.Add(new Setter(Control.TemplateProperty, (ControlTemplate)XamlReader.Parse(@"
                <ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
                                 xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' TargetType='TabItem'>
                    <Border x:Name='TabLine' BorderThickness='0,0,0,2' BorderBrush='Transparent'
                            Background='Transparent' Padding='9,6'>
                        <ContentPresenter ContentSource='Header'/>
                    </Border>
                    <ControlTemplate.Triggers>
                        <Trigger Property='IsSelected' Value='True'>
                            <Setter TargetName='TabLine' Property='BorderBrush' Value='{DynamicResource Brand}'/>
                            <Setter Property='Foreground' Value='{DynamicResource TextInk}'/>
                            <Setter Property='FontWeight' Value='SemiBold'/>
                        </Trigger>
                    </ControlTemplate.Triggers>
                </ControlTemplate>")));
            Resources[typeof(TabItem)] = tabs;
        }

        static Border Rule() {
            return new Border { Height = 1, Background = Line, SnapsToDevicePixels = true };
        }

        internal static void StyleRows(DataGrid grid) {
            grid.RowBackground = Brushes.White;
            grid.Background = Brushes.White;
            grid.BorderThickness = new Thickness(0);
            grid.GridLinesVisibility = DataGridGridLinesVisibility.Horizontal;
            grid.HorizontalGridLinesBrush = Line;
            grid.HeadersVisibility = DataGridHeadersVisibility.Column;
            grid.EnableRowVirtualization = true;
            grid.CanUserResizeRows = false;
            var header = new Style(typeof(DataGridColumnHeader));
            header.Setters.Add(new Setter(Control.ForegroundProperty, Muted));
            header.Setters.Add(new Setter(Control.BackgroundProperty, Quiet));
            header.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(10, 3, 7, 3)));
            header.Setters.Add(new Setter(Control.BorderBrushProperty, Line));
            header.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0, 0, 0, 1)));
            grid.ColumnHeaderStyle = header;
            var cell = new Style(typeof(DataGridCell));
            cell.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0)));
            var selected = new Trigger { Property = DataGridCell.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(Control.BackgroundProperty, new DynamicResourceExtension("SelectedSurface")));
            selected.Setters.Add(new Setter(Control.ForegroundProperty, Ink));
            cell.Triggers.Add(selected);
            grid.CellStyle = cell;
        }

        internal static Style RowText(double left = 10) {
            var text = new Style(typeof(TextBlock));
            text.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(left, 0, 6, 0)));
            text.Setters.Add(new Setter(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center));
            text.Setters.Add(new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis));
            text.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, new System.Windows.Data.Binding("Text") {
                RelativeSource = new System.Windows.Data.RelativeSource(System.Windows.Data.RelativeSourceMode.Self)
            }));
            return text;
        }

        Button PrimaryButton(string text, System.Action action) {
            var button = MakeButton(text, action);
            button.SetResourceReference(Control.BackgroundProperty, "Brand");
            button.SetResourceReference(Control.ForegroundProperty, "OnBrand");
            button.SetResourceReference(Control.BorderBrushProperty, "Brand");
            button.FontWeight = FontWeights.SemiBold;
            return button;
        }

        TextBlock Heading(string text) {
            return new TextBlock { Text = text, FontSize = FontSize + 3, FontWeight = FontWeights.SemiBold,
                Foreground = Ink, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        }
    }
}
