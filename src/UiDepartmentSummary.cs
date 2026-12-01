using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using Microsoft.Win32;
using OfficeAssistant.Four;

namespace OfficeAssistant.Four.Desktop {
    public sealed class DepartmentSummaryWindow : Window {
        readonly OfficeTask task;readonly Installation installation;readonly Repository repository;
        ComboBox files,departmentColumns,amountColumns;
        TextBlock message,scope;DataGrid totals,anomalies;
        public DepartmentSummaryResult Result { get; private set; }

        public DepartmentSummaryWindow(Window owner,OfficeTask task,Installation installation,Repository repository) {
            this.task=task;this.installation=installation;this.repository=repository;
            Owner=owner;Title="按部门汇总";Width=920;Height=800;MinWidth=720;MinHeight=580;
            WindowStartupLocation=WindowStartupLocation.CenterOwner;Background=Brushes.White;
            FontFamily=owner.FontFamily;FontSize=owner.FontSize;
            Resources.MergedDictionaries.Add(owner.Resources);
            Content=Build();
            RefreshFiles();
        }

        UIElement Build() {
            var root=new DockPanel { Margin=new Thickness(20) };
            var body=new Grid();
            for(int index=0;index<6;index++)body.RowDefinitions.Add(new RowDefinition { Height=index==5?new GridLength(1,GridUnitType.Star):GridLength.Auto });

            message=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(0,2,0,8) };
            AutomationProperties.SetName(message,"汇总提示");
            AutomationProperties.SetLiveSetting(message,AutomationLiveSetting.Polite);

            files=new ComboBox { MinWidth=300,Margin=new Thickness(8,0,8,0),VerticalContentAlignment=VerticalAlignment.Center };
            var fileName=new FrameworkElementFactory(typeof(TextBlock));
            fileName.SetBinding(TextBlock.TextProperty,new Binding("Name"));
            fileName.SetValue(TextBlock.TextTrimmingProperty,TextTrimming.CharacterEllipsis);
            files.ItemTemplate=new DataTemplate { VisualTree=fileName };
            AutomationProperties.SetName(files,"汇总文件");
            var import=new Button { Content="导入文件",Padding=new Thickness(13,6,13,6) };
            AutomationProperties.SetName(import,"导入部门汇总文件");
            import.ToolTip="导入一份只有一张工作表的 .xlsx 付款表，首行为列名；再次导入同一路径会重新读取磁盘上的最新内容。";
            import.Click+=(s,e)=>{
                try {
                    var picker=new OpenFileDialog { Filter="Excel 工作簿|*.xlsx",Multiselect=false };
                    if(picker.ShowDialog(this)!=true)return;
                    LoadWorkbook(picker.FileName);
                } catch(Exception error) { Tell(error.Message); }
            };
            var fileRow=new DockPanel { Margin=new Thickness(0,0,0,10) };
            fileRow.Children.Add(new TextBlock { Text="文件",VerticalAlignment=VerticalAlignment.Center });
            DockPanel.SetDock(import,Dock.Right);fileRow.Children.Add(import);
            fileRow.Children.Add(files);

            departmentColumns=new ComboBox { MinWidth=200,Margin=new Thickness(8,0,16,0),VerticalContentAlignment=VerticalAlignment.Center };
            AutomationProperties.SetName(departmentColumns,"部门所在列");
            amountColumns=new ComboBox { MinWidth=200,Margin=new Thickness(8,0,16,0),VerticalContentAlignment=VerticalAlignment.Center };
            AutomationProperties.SetName(amountColumns,"实付金额所在列");
            var run=new Button { Content="汇总",Padding=new Thickness(16,6,16,6),Margin=new Thickness(0) };
            AutomationProperties.SetName(run,"执行部门汇总");
            run.ToolTip="按当前所选的部门列和实付金额列重新计算。";
            run.Click+=(s,e)=>Summarize();
            var columnRow=new WrapPanel { Margin=new Thickness(0,0,0,6) };
            columnRow.Children.Add(new TextBlock { Text="部门所在列",VerticalAlignment=VerticalAlignment.Center });
            columnRow.Children.Add(departmentColumns);
            columnRow.Children.Add(new TextBlock { Text="实付金额所在列",VerticalAlignment=VerticalAlignment.Center });
            columnRow.Children.Add(amountColumns);
            columnRow.Children.Add(run);

            scope=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.Black,Margin=new Thickness(0,0,0,8),LineHeight=Math.Max(21,FontSize*1.5) };
            AutomationProperties.SetName(scope,"汇总范围");

            totals=new DataGrid { AutoGenerateColumns=false,CanUserAddRows=false,CanUserDeleteRows=false,CanUserSortColumns=false,
                IsReadOnly=true,SelectionMode=DataGridSelectionMode.Single,MaxHeight=260,
                RowHeight=Math.Max(30,FontSize*1.85),ColumnHeaderHeight=Math.Max(28,FontSize*1.8) };
            WorkspaceWindow.StyleRows(totals);
            AutomationProperties.SetName(totals,"部门汇总表");
            var text=WorkspaceWindow.RowText();
            totals.Columns.Add(new DataGridTextColumn { Header="部门",Binding=new Binding("Department"),IsReadOnly=true,ElementStyle=text,Width=new DataGridLength(2,DataGridLengthUnitType.Star),MinWidth=80 });
            totals.Columns.Add(new DataGridTextColumn { Header="付款笔数",Binding=new Binding("Payments"),IsReadOnly=true,ElementStyle=text,Width=new DataGridLength(1,DataGridLengthUnitType.Star),MinWidth=70 });
            totals.Columns.Add(new DataGridTextColumn { Header="金额合计",Binding=new Binding("AmountText"),IsReadOnly=true,ElementStyle=text,Width=new DataGridLength(1.3,DataGridLengthUnitType.Star),MinWidth=90 });
            var totalsBox=new StackPanel { Margin=new Thickness(0,0,0,10) };
            totalsBox.Children.Add(new TextBlock { Text="部门汇总",FontWeight=FontWeights.SemiBold,Foreground=Brushes.Black,Margin=new Thickness(0,0,0,5) });
            totalsBox.Children.Add(totals);

            anomalies=new DataGrid { AutoGenerateColumns=false,CanUserAddRows=false,CanUserDeleteRows=false,CanUserSortColumns=false,
                IsReadOnly=true,SelectionMode=DataGridSelectionMode.Single,
                RowHeight=Math.Max(30,FontSize*1.85),ColumnHeaderHeight=Math.Max(28,FontSize*1.8) };
            WorkspaceWindow.StyleRows(anomalies);
            AutomationProperties.SetName(anomalies,"汇总异常表");
            var detail=WorkspaceWindow.RowText();
            anomalies.Columns.Add(new DataGridTextColumn { Header="原表行号",Binding=new Binding("SheetRow"),IsReadOnly=true,ElementStyle=detail,Width=new DataGridLength(0.7,DataGridLengthUnitType.Star),MinWidth=64 });
            anomalies.Columns.Add(new DataGridTextColumn { Header="单元格",Binding=new Binding("Cell"),IsReadOnly=true,ElementStyle=detail,Width=new DataGridLength(0.7,DataGridLengthUnitType.Star),MinWidth=64 });
            anomalies.Columns.Add(new DataGridTextColumn { Header="原值",Binding=new Binding("ValueText"),IsReadOnly=true,ElementStyle=detail,Width=new DataGridLength(1,DataGridLengthUnitType.Star),MinWidth=70 });
            anomalies.Columns.Add(new DataGridTextColumn { Header="原因",Binding=new Binding("Reason"),IsReadOnly=true,ElementStyle=detail,Width=new DataGridLength(3.2,DataGridLengthUnitType.Star),MinWidth=150 });
            var anomalyBox=new Grid();
            anomalyBox.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            anomalyBox.RowDefinitions.Add(new RowDefinition { Height=new GridLength(1,GridUnitType.Star) });
            anomalyBox.Children.Add(new TextBlock { Text="需要人工检查的行",FontWeight=FontWeights.SemiBold,Foreground=Brushes.Black,Margin=new Thickness(0,0,0,5) });
            Grid.SetRow(anomalies,1);anomalyBox.Children.Add(anomalies);

            var footer=new WrapPanel { HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(0,12,0,0) };
            var close=new Button { Content="关闭",Padding=new Thickness(14,6,14,6) };
            AutomationProperties.SetName(close,"关闭按部门汇总");
            close.Click+=(s,e)=>Close();
            footer.Children.Add(close);

            Grid.SetRow(fileRow,0);body.Children.Add(fileRow);
            Grid.SetRow(columnRow,1);body.Children.Add(columnRow);
            Grid.SetRow(message,2);body.Children.Add(message);
            Grid.SetRow(scope,3);body.Children.Add(scope);
            Grid.SetRow(totalsBox,4);body.Children.Add(totalsBox);
            Grid.SetRow(anomalyBox,5);body.Children.Add(anomalyBox);
            DockPanel.SetDock(footer,Dock.Bottom);root.Children.Add(footer);
            root.Children.Add(body);
            return root;
        }

        void Tell(string notice) { message.Text=notice; }

        /// <summary>读取磁盘上的工作簿并替换同一路径的旧附件；再次导入同一路径会得到最新内容。</summary>
        public void LoadWorkbook(string path) {
            string full=Path.GetFullPath(path);
            if(!String.Equals(Path.GetExtension(full),".xlsx",StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("按部门汇总需要 .xlsx 工作簿。");
            var reloaded=new DocumentInput(installation,repository).Read(full,CancellationToken.None);
            if(task.Attachments==null)task.Attachments=new List<Attachment>();
            int index=task.Attachments.FindIndex(item=>String.Equals(item.OriginalPath,full,StringComparison.OrdinalIgnoreCase));
            if(index>=0)task.Attachments[index]=reloaded;else task.Attachments.Add(reloaded);
            repository.Record(task,index>=0?"重新导入部门汇总文件":"导入部门汇总文件",full,reloaded.Name,"完成");
            RefreshFiles();
            files.SelectedItem=reloaded;
            Tell("已从磁盘重新读取 "+reloaded.Name+"，点“汇总”按当前所选两列重新计算。");
        }

        public void Summarize() {
            var file=files.SelectedItem as Attachment;
            var departmentColumn=departmentColumns.SelectedItem as DepartmentColumnInfo;
            var amountColumn=amountColumns.SelectedItem as DepartmentColumnInfo;
            if(file==null) { Tell("缺少文件：请先导入一份只有一张工作表的 .xlsx 付款表。");return; }
            if(departmentColumn==null||amountColumn==null) { Tell("请选择部门所在列和实付金额所在列。");return; }
            try {
                Result=DepartmentSummary.Run(file,departmentColumn.Index,amountColumn.Index,CancellationToken.None);
                task.DepartmentSummary=Result;
                Render();
                string summary=Result.Totals.Count==0?"没有可汇总的部门。"
                    :String.Join("；",Result.Totals.Select(total=>total.Department+" "+total.Payments+" 笔 "+(total.HasAmount?total.AmountText+" 元":"无有效金额")));
                Tell("汇总完成："+summary+"。需要人工检查的行："+Result.Anomalies.Count+" 行。");
                repository.Record(task,"按部门汇总",Result.DepartmentColumnLabel+"、"+Result.AmountColumnLabel,DepartmentSummary.Report(Result),"完成");
            } catch(Exception error) { Result=null;Render();Tell(error.Message); }
        }

        void Render() {
            totals.ItemsSource=Result==null?null:Result.Totals;
            anomalies.ItemsSource=Result==null?null:Result.Anomalies;
            if(Result==null) {
                var file=files.SelectedItem as Attachment;
                string sheet=file==null?"—":(file.Sheets!=null&&file.Sheets.Count==1?file.Sheets[0].Title:"—");
                scope.Text="文件："+(file==null?"—":file.Name)+"　工作表："+sheet;
                return;
            }
            scope.Text="文件："+Result.FileName+"　工作表："+Result.SheetTitle
                +"　部门所在列："+Result.DepartmentColumnLabel+"　实付金额所在列："+Result.AmountColumnLabel
                +"\n金额取值："+Result.AmountBasis
                +(Result.FormulaAmounts>0?"　其中 "+Result.FormulaAmounts+" 行金额来自公式，采用文件已保存的计算结果。":"");
        }

        void RefreshFiles() {
            var workbooks=(task.Attachments??new List<Attachment>())
                .Where(item=>String.Equals(Path.GetExtension(item.Name??""),".xlsx",StringComparison.OrdinalIgnoreCase)).ToList();
            var previous=files.SelectedItem as Attachment;
            files.ItemsSource=workbooks;
            files.SelectedItem=previous==null?null:workbooks.FirstOrDefault(item=>item.Id==previous.Id);
            if(files.SelectedItem==null&&workbooks.Count>0)files.SelectedIndex=0;
            RefreshColumns();
        }

        void RefreshColumns() {
            var previousDepartment=departmentColumns.SelectedItem as DepartmentColumnInfo;
            var previousAmount=amountColumns.SelectedItem as DepartmentColumnInfo;
            var file=files.SelectedItem as Attachment;
            bool single=file!=null&&file.Sheets!=null&&file.Sheets.Count==1;
            var columns=single?DepartmentSummary.Columns(file.Sheets[0]):new List<DepartmentColumnInfo>();
            departmentColumns.ItemsSource=columns;amountColumns.ItemsSource=columns;
            departmentColumns.SelectedItem=previousDepartment==null?null:columns.FirstOrDefault(column=>column.Index==previousDepartment.Index&&column.Header==previousDepartment.Header);
            amountColumns.SelectedItem=previousAmount==null?null:columns.FirstOrDefault(column=>column.Index==previousAmount.Index&&column.Header==previousAmount.Header);
            departmentColumns.IsEnabled=columns.Count>0;amountColumns.IsEnabled=columns.Count>0;
            Result=null;Render();
            if(file==null)Tell("缺少文件：请先导入一份只有一张工作表的 .xlsx 付款表。");
            else if(!single)Tell("工作表数量为 "+(file.Sheets==null?0:file.Sheets.Count)+"；按部门汇总要求工作簿只有一张工作表。");
            else if(columns.Count==0)Tell("首行没有列名，无法选择部门所在列和实付金额所在列。");
            else if(departmentColumns.SelectedItem!=null&&amountColumns.SelectedItem!=null)Tell("点“汇总”按当前所选两列重新计算。");
            else Tell("请选择部门所在列和实付金额所在列，再点“汇总”。");
        }
    }

    public sealed partial class WorkspaceWindow {
        void ShowDepartmentSummary(OfficeTask task) {
            new DepartmentSummaryWindow(this,task,installation,repository).ShowDialog();
        }
    }
}
