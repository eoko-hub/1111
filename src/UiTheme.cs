using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Media.Effects;

namespace OfficeAssistant.Four.Desktop {
    /// <summary>窗口与对话框共用的视觉语言：配色、控件模板与卡片样式。</summary>
    public static class UiTheme {
        public static readonly Color Ink = Color.FromRgb(23, 43, 58);
        public static readonly Color Muted = Color.FromRgb(97, 118, 135);
        public static readonly Color Line = Color.FromRgb(217, 224, 230);
        public static readonly Color Canvas = Color.FromRgb(245, 247, 250);
        public static readonly Color SidebarTop = Color.FromRgb(14, 29, 44);
        public static readonly Color SidebarBottom = Color.FromRgb(27, 51, 71);

        static Color lastAccent = Color.FromRgb(39, 105, 165);
        public static Color Accent { get { return lastAccent; } }

        public static Color Parse(string value) {
            try { return (Color)ColorConverter.ConvertFromString(value); }
            catch { return Color.FromRgb(39, 105, 165); }
        }
        public static SolidColorBrush Brush(Color color) { return new SolidColorBrush(color); }
        public static SolidColorBrush Tint(Color color, double white) {
            return Brush(Color.FromRgb((byte)(color.R * (1 - white) + 255 * white), (byte)(color.G * (1 - white) + 255 * white), (byte)(color.B * (1 - white) + 255 * white)));
        }
        public static SolidColorBrush Dim(Color color, double black) {
            return Brush(Color.FromRgb((byte)(color.R * (1 - black)), (byte)(color.G * (1 - black)), (byte)(color.B * (1 - black))));
        }
        public static LinearGradientBrush Sidebar() {
            return new LinearGradientBrush(SidebarTop, SidebarBottom, new Point(0, 0), new Point(0.35, 1));
        }

        static Setter Set(object property, object value, string target = null) {
            return target == null ? new Setter((DependencyProperty)property, value) : new Setter((DependencyProperty)property, value, target);
        }
        static Binding Tpl(DependencyProperty property) {
            return new Binding { RelativeSource = new RelativeSource(RelativeSourceMode.TemplatedParent), Path = new PropertyPath(property) };
        }
        static ControlTemplate ButtonTemplate(Color hover, Color pressed, double radius, HorizontalAlignment align) {
            var template = new ControlTemplate(typeof(Button));
            var shell = new FrameworkElementFactory(typeof(Border), "Bd");
            shell.SetBinding(Border.BackgroundProperty, Tpl(Control.BackgroundProperty));
            shell.SetBinding(Border.BorderBrushProperty, Tpl(Control.BorderBrushProperty));
            shell.SetBinding(Border.BorderThicknessProperty, Tpl(Control.BorderThicknessProperty));
            shell.SetValue(Border.CornerRadiusProperty, new CornerRadius(radius));
            shell.SetValue(Border.SnapsToDevicePixelsProperty, true);
            var content = new FrameworkElementFactory(typeof(ContentPresenter));
            content.SetValue(ContentPresenter.HorizontalAlignmentProperty, align);
            content.SetValue(ContentPresenter.VerticalAlignmentProperty, VerticalAlignment.Center);
            content.SetBinding(ContentPresenter.ContentProperty, Tpl(ContentControl.ContentProperty));
            content.SetBinding(ContentPresenter.MarginProperty, Tpl(Control.PaddingProperty));
            shell.AppendChild(content);
            template.VisualTree = shell;
            var over = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
            over.Setters.Add(Set(Border.BackgroundProperty, Brush(hover), "Bd"));
            var down = new Trigger { Property = Button.IsPressedProperty, Value = true };
            down.Setters.Add(Set(Border.BackgroundProperty, Brush(pressed), "Bd"));
            var disabled = new Trigger { Property = UIElement.IsEnabledProperty, Value = false };
            disabled.Setters.Add(Set(Border.BackgroundProperty, Brush(Color.FromRgb(228, 233, 238)), "Bd"));
            disabled.Setters.Add(Set(Control.ForegroundProperty, Brush(Muted)));
            template.Triggers.Add(over);
            template.Triggers.Add(down);
            template.Triggers.Add(disabled);
            return template;
        }
        static Style ButtonStyle(Color background, Color hover, Color pressed, Color border, Color foreground, double radius, HorizontalAlignment align, Thickness padding) {
            var style = new Style(typeof(Button));
            style.Setters.Add(Set(Control.BackgroundProperty, Brush(background)));
            style.Setters.Add(Set(Control.BorderBrushProperty, Brush(border)));
            style.Setters.Add(Set(Control.BorderThicknessProperty, new Thickness(1)));
            style.Setters.Add(Set(Control.ForegroundProperty, Brush(foreground)));
            style.Setters.Add(Set(Control.PaddingProperty, padding));
            style.Setters.Add(Set(Control.MarginProperty, new Thickness(3)));
            style.Setters.Add(Set(Control.FontSizeProperty, 13.0));
            style.Setters.Add(Set(FrameworkElement.CursorProperty, System.Windows.Input.Cursors.Hand));
            style.Setters.Add(Set(Control.TemplateProperty, ButtonTemplate(hover, pressed, radius, align)));
            return style;
        }
        public static Style PrimaryButton(Color accent) {
            var style = ButtonStyle(accent, Color.FromRgb((byte)(accent.R * 0.88), (byte)(accent.G * 0.88), (byte)(accent.B * 0.88)), Color.FromRgb((byte)(accent.R * 0.76), (byte)(accent.G * 0.76), (byte)(accent.B * 0.76)), accent, Colors.White, 6, HorizontalAlignment.Center, new Thickness(13, 8, 13, 8));
            style.Setters.Add(Set(Control.FontWeightProperty, FontWeights.SemiBold));
            return style;
        }
        public static Style SoftButton(Color accent) {
            return ButtonStyle(Colors.White, Color.FromRgb(237, 244, 250), Color.FromRgb(223, 235, 246), Line, Ink, 6, HorizontalAlignment.Center, new Thickness(11, 7, 11, 7));
        }
        public static Style NavButton(Color accent) {
            var style = ButtonStyle(Color.FromRgb(26, 48, 68), Color.FromRgb(37, 66, 92), Color.FromRgb(45, 79, 110), Colors.Transparent, Color.FromRgb(207, 219, 230), 5, HorizontalAlignment.Left, new Thickness(16, 11, 10, 11));
            style.Setters.Add(Set(Control.MarginProperty, new Thickness(0, 2, 0, 2)));
            style.Setters.Add(Set(Control.FontSizeProperty, 14.0));
            return style;
        }
        public static Style TextBoxStyle(Color accent) {
            var style = new Style(typeof(TextBox));
            style.Setters.Add(Set(Control.BackgroundProperty, Brushes.White));
            style.Setters.Add(Set(Control.BorderBrushProperty, Brush(Line)));
            style.Setters.Add(Set(Control.BorderThicknessProperty, new Thickness(1)));
            style.Setters.Add(Set(Control.PaddingProperty, new Thickness(10, 8, 10, 8)));
            style.Setters.Add(Set(Control.MarginProperty, new Thickness(4)));
            style.Setters.Add(Set(Control.FontSizeProperty, 13.0));
            style.Setters.Add(Set(TextBoxBase.SelectionBrushProperty, Tint(accent, 0.25)));
            var focus = new Trigger { Property = UIElement.IsKeyboardFocusWithinProperty, Value = true };
            focus.Setters.Add(Set(Control.BorderBrushProperty, Brush(accent)));
            focus.Setters.Add(Set(Control.BorderThicknessProperty, new Thickness(1.5)));
            style.Triggers.Add(focus);
            return style;
        }
        public static Style ComboBoxStyle(Color accent) {
            var style = new Style(typeof(ComboBox));
            style.Setters.Add(Set(Control.BackgroundProperty, Brushes.White));
            style.Setters.Add(Set(Control.BorderBrushProperty, Brush(Line)));
            style.Setters.Add(Set(Control.BorderThicknessProperty, new Thickness(1)));
            style.Setters.Add(Set(Control.PaddingProperty, new Thickness(8, 6, 8, 6)));
            style.Setters.Add(Set(Control.MarginProperty, new Thickness(4)));
            style.Setters.Add(Set(Control.VerticalContentAlignmentProperty, VerticalAlignment.Center));
            style.Setters.Add(Set(Control.FontSizeProperty, 13.0));
            return style;
        }
        public static Style DataGridStyle(Color accent) {
            var header = new Style(typeof(System.Windows.Controls.Primitives.DataGridColumnHeader));
            header.Setters.Add(Set(Control.BackgroundProperty, Tint(accent, 0.90)));
            header.Setters.Add(Set(Control.ForegroundProperty, Brush(Ink)));
            header.Setters.Add(Set(Control.FontWeightProperty, FontWeights.SemiBold));
            header.Setters.Add(Set(Control.PaddingProperty, new Thickness(10, 8, 10, 8)));
            header.Setters.Add(Set(Control.BorderBrushProperty, Brush(Line)));
            header.Setters.Add(Set(Control.BorderThicknessProperty, new Thickness(0, 0, 0, 1)));
            var style = new Style(typeof(DataGrid));
            style.Setters.Add(Set(Control.BackgroundProperty, Brushes.White));
            style.Setters.Add(Set(Control.BorderBrushProperty, Brush(Line)));
            style.Setters.Add(Set(Control.BorderThicknessProperty, new Thickness(1)));
            style.Setters.Add(Set(DataGrid.GridLinesVisibilityProperty, DataGridGridLinesVisibility.Horizontal));
            style.Setters.Add(Set(DataGrid.HorizontalGridLinesBrushProperty, Brush(Line)));
            style.Setters.Add(Set(DataGrid.RowBackgroundProperty, Brushes.White));
            style.Setters.Add(Set(DataGrid.AlternatingRowBackgroundProperty, Brush(Color.FromRgb(248, 250, 252))));
            style.Setters.Add(Set(DataGrid.ColumnHeaderStyleProperty, header));
            style.Setters.Add(Set(Control.FontSizeProperty, 13.0));
            return style;
        }
        public static Style TabItemStyle(Color accent) {
            var style = new Style(typeof(TabItem));
            var shell = new FrameworkElementFactory(typeof(Border), "Bd");
            shell.SetBinding(Border.BackgroundProperty, Tpl(Control.BackgroundProperty));
            shell.SetValue(Border.BorderBrushProperty, Brush(Line));
            shell.SetValue(Border.BorderThicknessProperty, new Thickness(0, 0, 0, 2));
            shell.SetValue(Border.PaddingProperty, new Thickness(13, 8, 13, 8));
            var content = new FrameworkElementFactory(typeof(ContentPresenter));
            content.SetValue(ContentPresenter.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            content.SetBinding(ContentPresenter.ContentProperty, Tpl(ContentControl.ContentProperty));
            shell.AppendChild(content);
            var template = new ControlTemplate(typeof(TabItem)) { VisualTree = shell };
            var selected = new Trigger { Property = System.Windows.Controls.Primitives.Selector.IsSelectedProperty, Value = true };
            selected.Setters.Add(Set(Border.BorderBrushProperty, Brush(accent), "Bd"));
            selected.Setters.Add(Set(Control.ForegroundProperty, Brush(accent)));
            selected.Setters.Add(Set(Control.FontWeightProperty, FontWeights.SemiBold));
            template.Triggers.Add(selected);
            style.Setters.Add(Set(Control.BackgroundProperty, Brushes.Transparent));
            style.Setters.Add(Set(Control.ForegroundProperty, Brush(Muted)));
            style.Setters.Add(Set(Control.TemplateProperty, template));
            return style;
        }
        public static Style Card(Color accent) {
            var style = new Style(typeof(Border));
            style.Setters.Add(Set(Border.BackgroundProperty, Brushes.White));
            style.Setters.Add(Set(Border.BorderBrushProperty, Tint(accent, 0.87)));
            style.Setters.Add(Set(Border.BorderThicknessProperty, new Thickness(1)));
            style.Setters.Add(Set(Border.CornerRadiusProperty, new CornerRadius(12)));
            style.Setters.Add(Set(Border.PaddingProperty, new Thickness(16)));
            style.Setters.Add(Set(Border.MarginProperty, new Thickness(8)));
            style.Setters.Add(Set(UIElement.EffectProperty, new DropShadowEffect { BlurRadius = 14, ShadowDepth = 2, Direction = 270, Opacity = 0.10, Color = Ink }));
            return style;
        }
        public static void Apply(ResourceDictionary resources, Color accent) {
            lastAccent = accent;
            resources[typeof(Button)] = SoftButton(accent);
            resources[typeof(TextBox)] = TextBoxStyle(accent);
            resources[typeof(ComboBox)] = ComboBoxStyle(accent);
            resources[typeof(DataGrid)] = DataGridStyle(accent);
            resources[typeof(TabItem)] = TabItemStyle(accent);
        }
    }
}
