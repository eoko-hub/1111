using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace OfficeAssistant.Four.Desktop {
    public sealed class ReferenceScopeConverter : IValueConverter {
        public object Convert(object value,Type target,object parameter,CultureInfo culture) {
            var file=value as Attachment;
            if(file==null||!file.UseAsReference)return "—";
            return String.IsNullOrWhiteSpace(file.ReferenceExcerpt)?"全文":"已选范围";
        }
        public object ConvertBack(object value,Type target,object parameter,CultureInfo culture) { throw new NotSupportedException(); }
    }
    public sealed class ReferenceWindow : Window {
        readonly TextBox excerpt,notes;readonly ComboBox mode,role;readonly Dictionary<WorkbookSheet,DataGrid> grids=new Dictionary<WorkbookSheet,DataGrid>();
        public string Excerpt { get { return Convert.ToString(mode.SelectedItem)=="全文"?"":TextRules.Newlines(excerpt.Text).Trim(); } }
        public string Role { get { return Convert.ToString(role.SelectedItem); } }
        public string Notes { get { return notes.Text.Trim(); } }
        Button Button(string label,Action action) {
            var button=new Button { Content=label,Padding=new Thickness(10,7,10,7),Margin=new Thickness(4) };
            button.Click+=(s,e)=>{try { action(); }catch(Exception error) { MessageBox.Show(this,error.Message,"参考设置",MessageBoxButton.OK,MessageBoxImage.Information); }};return button;
        }
        static TextBlock Label(string value) { return new TextBlock { Text=value,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(4,6,4,6) }; }
        public ReferenceWindow(Attachment attachment) {
            Title="参考设置 · "+attachment.Name;Width=1000;Height=740;MinWidth=720;MinHeight=590;WindowStartupLocation=WindowStartupLocation.CenterOwner;
            var root=new Grid { Margin=new Thickness(14) };root.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });root.RowDefinitions.Add(new RowDefinition());root.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });Content=root;
            var top=new StackPanel();root.Children.Add(top);
            var heading=Label("选择参考范围");heading.FontSize=20;heading.FontWeight=FontWeights.SemiBold;top.Children.Add(heading);
            top.Children.Add(Label("可以使用全文，也可以只参考选中的文字或单元格。"));
            var options=new WrapPanel();mode=new ComboBox { MinWidth=110,Margin=new Thickness(4),Padding=new Thickness(8) };mode.Items.Add("全文");mode.Items.Add("选区");mode.SelectedItem=String.IsNullOrWhiteSpace(attachment.ReferenceExcerpt)?"全文":"选区";
            role=new ComboBox { MinWidth=140,Margin=new Thickness(4),Padding=new Thickness(8) };foreach(string item in new[]{"事实依据","检查标准","格式范本"})role.Items.Add(item);role.SelectedItem=attachment.ReferenceRole??"事实依据";if(role.SelectedIndex<0)role.SelectedIndex=0;
            options.Children.Add(Label("范围"));options.Children.Add(mode);options.Children.Add(Label("用途"));options.Children.Add(role);top.Children.Add(options);
            notes=new TextBox { Text=attachment.ReferenceNotes??"",AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,Height=55,Margin=new Thickness(4),VerticalScrollBarVisibility=ScrollBarVisibility.Auto };top.Children.Add(Label("参考说明，例如“以金额和币种为准”或“只参考结构，不参考示例事实”"));top.Children.Add(notes);
            var bottom=new StackPanel();Grid.SetRow(bottom,2);root.Children.Add(bottom);bottom.Children.Add(Label("已加入的选区，可编辑。选择全文时不会使用下方选区。"));
            excerpt=new TextBox { Text=attachment.ReferenceExcerpt??"",AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,Height=108,Margin=new Thickness(4),VerticalScrollBarVisibility=ScrollBarVisibility.Auto };bottom.Children.Add(excerpt);
            Action adapt=()=>excerpt.IsEnabled=Convert.ToString(mode.SelectedItem)=="选区";mode.SelectionChanged+=(s,e)=>adapt();adapt();
            var actions=new WrapPanel();actions.Children.Add(Button("清空选区",()=>{excerpt.Clear();mode.SelectedItem="选区";}));actions.Children.Add(Button("保存参考设置",()=>{if(Notes.Length>500)throw new ArgumentException("参考说明请控制在500字内。");if(Convert.ToString(mode.SelectedItem)=="选区"&&String.IsNullOrWhiteSpace(excerpt.Text))throw new ArgumentException("请先加入选区，或把范围改为全文。");if(excerpt.Text.Length>200000)throw new ArgumentException("参考选区超过20万字，请缩小范围。");DialogResult=true;}));actions.Children.Add(Button("取消",()=>DialogResult=false));bottom.Children.Add(actions);
            var center=new DockPanel();Grid.SetRow(center,1);root.Children.Add(center);
            Action<string> append=value=>{excerpt.Text=ReferenceTools.Append(excerpt.Text,value);mode.SelectedItem="选区";excerpt.CaretIndex=excerpt.Text.Length;excerpt.ScrollToEnd();};
            if(attachment.Sheets.Count==0) {
                var document=new TextBox { Text=attachment.PlainText,IsReadOnly=true,AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Margin=new Thickness(4) };
                var add=Button("加入选中文字",()=>{if(String.IsNullOrWhiteSpace(document.SelectedText))throw new ArgumentException("请先在上方原文中选择需要参考的文字。");int start=document.SelectionStart;int line=document.GetLineIndexFromCharacterIndex(start)+1;append("原文选区（起始行"+line+"）：\n"+document.SelectedText);});DockPanel.SetDock(add,Dock.Bottom);center.Children.Add(add);center.Children.Add(document);return;
            }
            var rangePanel=new WrapPanel();DockPanel.SetDock(rangePanel,Dock.Top);center.Children.Add(rangePanel);
            var sheetChoice=new ComboBox { MinWidth=140,Margin=new Thickness(4),Padding=new Thickness(7) };foreach(var sheet in attachment.Sheets)sheetChoice.Items.Add(sheet.Title);sheetChoice.SelectedIndex=0;
            var range=new TextBox { Width=130,Margin=new Thickness(4),Padding=new Thickness(8),ToolTip="例如A1:D20，支持预览5000行以外的真实范围" };
            rangePanel.Children.Add(sheetChoice);rangePanel.Children.Add(range);rangePanel.Children.Add(Button("加入单元格范围",()=>append(ReferenceTools.Range(attachment.Sheets[sheetChoice.SelectedIndex],range.Text))));
            rangePanel.Children.Add(Button("加入各表所选单元格",()=>{var values=new List<string>();foreach(var pair in grids) { var grid=pair.Value;var displayed=(List<List<string>>)grid.ItemsSource;var selected=grid.SelectedCells.Where(cell=>cell.Item is List<string>).Select(cell=>Tuple.Create(displayed.IndexOf((List<string>)cell.Item),grid.Columns.IndexOf(cell.Column)));string value=ReferenceTools.Cells(pair.Key,selected);if(value.Length>0)values.Add(value); }if(values.Count==0)throw new ArgumentException("请先选择单元格，可按Ctrl多选并切换工作表。");foreach(string value in values)append(value);}));
            var tabs=new TabControl { Margin=new Thickness(4) };center.Children.Add(tabs);
            foreach(var sheet in attachment.Sheets) {
                var displayed=sheet.Cells.Take(5000).ToList();var grid=new DataGrid { AutoGenerateColumns=false,IsReadOnly=true,CanUserAddRows=false,SelectionUnit=DataGridSelectionUnit.Cell,SelectionMode=DataGridSelectionMode.Extended,ItemsSource=displayed,EnableRowVirtualization=true,EnableColumnVirtualization=true };
                int columns=displayed.Count==0?0:displayed.Max(row=>row.Count);for(int c=0;c<columns;c++)grid.Columns.Add(new DataGridTextColumn { Header=DocumentInput.ColumnName(c),Binding=new Binding("["+c+"]"),MinWidth=90 });
                grids.Add(sheet,grid);tabs.Items.Add(new TabItem { Header=sheet.Title+(sheet.Cells.Count>5000?"（预览前5000行，范围输入可选全部）":""),Content=grid });
            }
            tabs.SelectionChanged+=(s,e)=>{if(e.Source==tabs&&tabs.SelectedIndex>=0&&sheetChoice.SelectedIndex!=tabs.SelectedIndex)sheetChoice.SelectedIndex=tabs.SelectedIndex;};
            sheetChoice.SelectionChanged+=(s,e)=>{if(sheetChoice.SelectedIndex>=0&&tabs.SelectedIndex!=sheetChoice.SelectedIndex)tabs.SelectedIndex=sheetChoice.SelectedIndex;};
        }
    }
}
