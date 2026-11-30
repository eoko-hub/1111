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
    /// <summary>检查必填项：一次检查一份 .docx，按用户清单逐项判断填没填，并给出行内原文与段落号。</summary>
    public sealed class RequiredFieldsWindow : Window {
        readonly OfficeTask task;readonly Installation installation;readonly Repository repository;
        ComboBox files;TextBox labelBox;TextBlock scope,message,basis;DataGrid grid;
        public RequiredFieldsResult Result { get; private set; }

        public RequiredFieldsWindow(Window owner,OfficeTask task,Installation installation,Repository repository) {
            this.task=task;this.installation=installation;this.repository=repository;
            Owner=owner;Title="检查必填项";Width=940;Height=780;MinWidth=720;MinHeight=560;
            WindowStartupLocation=WindowStartupLocation.CenterOwner;Background=Brushes.White;
            FontFamily=owner.FontFamily;FontSize=owner.FontSize;
            Resources.MergedDictionaries.Add(owner.Resources);
            Content=Build();
            RefreshFiles();
        }

        UIElement Build() {
            var root=new DockPanel { Margin=new Thickness(20) };
            var body=new Grid();
            for(int index=0;index<6;index++)body.RowDefinitions.Add(new RowDefinition { Height=index==4?new GridLength(1,GridUnitType.Star):GridLength.Auto });

            files=new ComboBox { MinWidth=300,Margin=new Thickness(8,0,8,0),VerticalContentAlignment=VerticalAlignment.Center };
            var fileName=new FrameworkElementFactory(typeof(TextBlock));
            fileName.SetBinding(TextBlock.TextProperty,new Binding("Name"));
            fileName.SetValue(TextBlock.TextTrimmingProperty,TextTrimming.CharacterEllipsis);
            files.ItemTemplate=new DataTemplate { VisualTree=fileName };
            AutomationProperties.SetName(files,"必填检查文件");
            files.ToolTip="只列出当前任务里的 .docx 文件；切换文件后需要重新检查。";
            files.SelectionChanged+=(s,e)=>OnFileChanged();

            var import=new Button { Content="导入文件",Padding=new Thickness(13,6,13,6) };
            AutomationProperties.SetName(import,"导入必填检查文件");
            import.ToolTip="导入一份 .docx：正文里每个段落写一个“字段名：内容”。再次导入同一路径会重新读取磁盘上的最新内容。";
            import.Click+=(s,e)=>{
                try {
                    var picker=new OpenFileDialog { Filter="Word 文档|*.docx",Multiselect=false };
                    if(picker.ShowDialog(this)!=true)return;
                    LoadFile(picker.FileName);
                } catch(Exception error) { Tell(error.Message); }
            };
            var fileRow=new DockPanel { Margin=new Thickness(0,0,0,8) };
            fileRow.Children.Add(new TextBlock { Text="文件",VerticalAlignment=VerticalAlignment.Center });
            DockPanel.SetDock(import,Dock.Right);fileRow.Children.Add(import);
            fileRow.Children.Add(files);

            scope=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.Black,FontWeight=FontWeights.SemiBold,Margin=new Thickness(0,0,0,9) };
            AutomationProperties.SetName(scope,"本次检查文件");

            labelBox=new TextBox { AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,MinHeight=96,Height=96,VerticalScrollBarVisibility=ScrollBarVisibility.Auto };
            labelBox.Text=String.Join(Environment.NewLine,RequiredFields.Default.ToArray());
            AutomationProperties.SetName(labelBox,"必填字段清单");
            var run=new Button { Content="开始检查",Padding=new Thickness(16,6,16,6) };
            AutomationProperties.SetName(run,"执行必填检查");
            run.ToolTip="按清单逐项检查当前文件；改动清单后再点一次会按新清单重算，不会叠加旧结果。";
            run.Click+=(s,e)=>Inspect();
            var labelHeading=new DockPanel { Margin=new Thickness(0,0,0,3) };
            DockPanel.SetDock(run,Dock.Right);labelHeading.Children.Add(run);
            labelHeading.Children.Add(new TextBlock {
                Text="必填字段清单（每行一个字段）",FontWeight=FontWeights.SemiBold,Foreground=Brushes.Black,
                VerticalAlignment=VerticalAlignment.Center
            });
            var labelBox2=new StackPanel { Margin=new Thickness(0,0,0,8) };
            labelBox2.Children.Add(labelHeading);
            labelBox2.Children.Add(labelBox);

            message=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(0,4,0,6) };
            AutomationProperties.SetName(message,"必填项提示");
            AutomationProperties.SetLiveSetting(message,AutomationLiveSetting.Polite);

            grid=new DataGrid {
                AutoGenerateColumns=false,CanUserAddRows=false,CanUserDeleteRows=false,CanUserSortColumns=false,
                IsReadOnly=true,SelectionMode=DataGridSelectionMode.Single,
                RowHeight=Math.Max(30,FontSize*1.85),ColumnHeaderHeight=Math.Max(28,FontSize*1.8)
            };
            WorkspaceWindow.StyleRows(grid);
            AutomationProperties.SetName(grid,"必填项结果表");
            var text=WorkspaceWindow.RowText();
            grid.Columns.Add(new DataGridTextColumn { Header="字段",Binding=new Binding("Label"),IsReadOnly=true,ElementStyle=text,Width=new DataGridLength(1.2,DataGridLengthUnitType.Star),MinWidth=80 });
            grid.Columns.Add(new DataGridTextColumn { Header="状态",Binding=new Binding("Status"),IsReadOnly=true,ElementStyle=text,Width=new DataGridLength(0.8,DataGridLengthUnitType.Star),MinWidth=70 });
            grid.Columns.Add(new DataGridTextColumn { Header="原值",Binding=new Binding("Value"),IsReadOnly=true,ElementStyle=text,Width=new DataGridLength(1.7,DataGridLengthUnitType.Star),MinWidth=90 });
            grid.Columns.Add(new DataGridTextColumn { Header="位置",Binding=new Binding("Location"),IsReadOnly=true,ElementStyle=text,Width=new DataGridLength(2.6,DataGridLengthUnitType.Star),MinWidth=140 });

            basis=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(0,8,0,0),LineHeight=Math.Max(20,FontSize*1.45) };
            AutomationProperties.SetName(basis,"必填项说明");
            basis.Text=RequiredFields.Basis;

            var footer=new WrapPanel { HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(0,12,0,0) };
            var close=new Button { Content="关闭",Padding=new Thickness(14,6,14,6) };
            AutomationProperties.SetName(close,"关闭必填检查");
            close.Click+=(s,e)=>Close();
            footer.Children.Add(close);

            Grid.SetRow(fileRow,0);body.Children.Add(fileRow);
            Grid.SetRow(scope,1);body.Children.Add(scope);
            Grid.SetRow(labelBox2,2);body.Children.Add(labelBox2);
            Grid.SetRow(message,3);body.Children.Add(message);
            Grid.SetRow(grid,4);body.Children.Add(grid);
            Grid.SetRow(basis,5);body.Children.Add(basis);
            DockPanel.SetDock(footer,Dock.Bottom);root.Children.Add(footer);
            root.Children.Add(body);
            return root;
        }

        void Tell(string notice) { message.Text=notice; }

        /// <summary>读取磁盘上的 .docx 并原位替换同一路径的旧附件；再次导入同一路径会得到最新内容。</summary>
        public void LoadFile(string path) {
            string full=Path.GetFullPath(path);
            if(!String.Equals(Path.GetExtension(full),".docx",StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("检查必填项需要 .docx 文档。");
            var reloaded=new DocumentInput(installation,repository).Read(full,CancellationToken.None);
            if(task.Attachments==null)task.Attachments=new List<Attachment>();
            int index=task.Attachments.FindIndex(item=>String.Equals(item.OriginalPath,full,StringComparison.OrdinalIgnoreCase));
            if(index>=0) {
                var previous=task.Attachments[index];
                reloaded.IncludeInCheck=previous.IncludeInCheck;
                reloaded.UseAsReference=previous.UseAsReference;
                reloaded.ReferenceRole=previous.ReferenceRole;
                reloaded.ReferenceExcerpt=previous.ReferenceExcerpt;
                reloaded.ReferenceNotes=previous.ReferenceNotes;
                task.Attachments[index]=reloaded;
            } else task.Attachments.Add(reloaded);
            Result=null;
            task.RequiredFields=null;
            repository.Record(task,index>=0?"重新导入必填检查文件":"导入必填检查文件",full,reloaded.Name,"完成");
            RefreshFiles();
            files.SelectedItem=reloaded;
            OnFileChanged();
            Tell("已从磁盘读取 "+reloaded.Name+"，点“开始检查”按当前清单检查。");
        }

        /// <summary>按当前文件与当前清单重新检查；每次都用新结果覆盖旧结果。</summary>
        public void Inspect() {
            var file=files.SelectedItem as Attachment;
            if(file==null) { Result=null;Render();Tell("请先导入一份 .docx 文件。");return; }
            var labels=RequiredFields.Parse(labelBox.Text);
            if(labels.Count==0) { Result=null;Render();Tell("请至少填写一个字段名。");return; }
            try {
                Result=RequiredFields.Run(file,labels);
                task.RequiredFields=Result;
                Render();
                var items=Result.Items;
                string summary=String.Join("，",new[]{RequiredFields.Filled,RequiredFields.Blank,RequiredFields.Missing,RequiredFields.Ambiguous}
                    .Select(status=>status+" "+items.Count(item=>String.Equals(item.Status,status,StringComparison.Ordinal))).ToArray());
                Tell("检查完成："+Result.FileName+"，共 "+items.Count+" 项（"+summary+"）。");
                repository.Record(task,"检查必填项",file.Name+"；"+String.Join("、",labels.ToArray()),RequiredFields.Report(Result),"完成");
            } catch(Exception error) { Result=null;Render();Tell(error.Message); }
        }

        void Render() {
            grid.ItemsSource=Result==null?null:Result.Items;
            basis.Text=Result==null?RequiredFields.Basis:Result.Basis;
        }

        void OnFileChanged() {
            var file=files.SelectedItem as Attachment;
            bool switched=false;
            if(Result!=null&&(file==null||!String.Equals(Result.FileName,file.Name,StringComparison.Ordinal))) { Result=null;switched=true; }
            Render();
            scope.Text="本次检查："+(file==null?"（未选择文件）":file.Name);
            if(file==null)Tell("请先导入一份 .docx 文件。");
            else if(switched)Tell("已切换为 "+file.Name+"，旧结果已清空，请重新检查。");
            else if(Result==null)Tell("已选择 "+file.Name+"，请确认字段清单后点“开始检查”。");
        }

        void RefreshFiles() {
            var words=(task.Attachments??new List<Attachment>())
                .Where(item=>String.Equals(Path.GetExtension(item.Name??""),".docx",StringComparison.OrdinalIgnoreCase)).ToList();
            var previous=files.SelectedItem as Attachment;
            files.ItemsSource=words;
            files.SelectedItem=previous==null?null:words.FirstOrDefault(item=>item.Id==previous.Id);
            if(files.SelectedItem==null&&words.Count>0)files.SelectedIndex=0;
            OnFileChanged();
        }
    }

    public sealed partial class WorkspaceWindow {
        void ShowRequiredFields(OfficeTask task) {
            new RequiredFieldsWindow(this,task,installation,repository).ShowDialog();
        }
    }
}
