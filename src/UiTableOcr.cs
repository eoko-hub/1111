using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using OfficeAssistant.Four;

namespace OfficeAssistant.Four.Desktop {
    /// <summary>
    /// 图片表格 → 文字表格。演示模式不联网、使用内置样例，走完整交互；真实模式二期接云端 OCR API。
    /// 识别出的表格可编辑、可标低置信度、可导出，并可送入「表格分析」或加入学习库。
    /// </summary>
    public sealed class TableOcrWindow : Window {
        static readonly Brush GridLine=new SolidColorBrush(System.Windows.Media.Color.FromRgb(0xD9,0xDF,0xE8));
        readonly OfficeTask task;readonly Installation installation;readonly Repository repository;readonly UserOptions options;
        DataGrid grid;DataTable table;TextBlock message,scope,providerNote;Image preview;ComboBox providerBox,modeBox;
        string sourceImage;

        public TableOcrWindow(Window owner,OfficeTask task,Installation installation,Repository repository,UserOptions options) {
            this.task=task;this.installation=installation;this.repository=repository;this.options=options;
            Owner=owner;Title="图片转文字表格";Width=1080;Height=760;MinWidth=820;MinHeight=560;
            WindowStartupLocation=WindowStartupLocation.CenterOwner;Background=Brushes.White;
            FontFamily=owner.FontFamily;FontSize=owner.FontSize;Resources.MergedDictionaries.Add(owner.Resources);
            Content=Build();Restore();
        }

        UIElement Build() {
            var root=new DockPanel { Margin=new Thickness(18) };
            var body=new Grid();
            body.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(280) });
            body.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(1,GridUnitType.Star) });
            body.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            body.RowDefinitions.Add(new RowDefinition { Height=new GridLength(1,GridUnitType.Star) });

            // 顶部工具条
            var import=new Button { Content="选择图片",Padding=new Thickness(13,6,13,6) };
            AutomationProperties.SetName(import,"选择表格图片");
            import.ToolTip="支持 JPG / PNG / BMP / TIFF；演示模式不联网。";
            import.Click+=(s,e)=>Import();
            var paste=new Button { Content="粘贴截图",Padding=new Thickness(13,6,13,6) };
            AutomationProperties.SetName(paste,"粘贴截图");
            paste.ToolTip="Ctrl+V 粘贴剪贴板中的截图。";
            paste.Click+=(s,e)=>Paste();
            var recognize=new Button { Content="开始识别",Padding=new Thickness(16,6,16,6) };
            AutomationProperties.SetName(recognize,"开始表格识别");
            recognize.SetResourceReference(Control.BackgroundProperty,"Brand");
            recognize.SetResourceReference(Control.ForegroundProperty,"OnBrand");
            recognize.Click+=(s,e)=>Recognize();
            var bar=new DockPanel { Margin=new Thickness(0,0,0,10) };
            DockPanel.SetDock(recognize,Dock.Right);bar.Children.Add(recognize);
            var leftActions=new StackPanel { Orientation=Orientation.Horizontal };
            leftActions.Children.Add(import);leftActions.Children.Add(paste);bar.Children.Add(leftActions);
            Grid.SetColumnSpan(bar,2);Grid.SetRow(bar,0);body.Children.Add(bar);

            // 左：图与配置
            var left=new StackPanel { Margin=new Thickness(0,0,12,0) };
            scope=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(0,0,0,6) };
            AutomationProperties.SetName(scope,"当前图片");
            scope.Text="尚未选择图片。";
            left.Children.Add(scope);
            preview=new Image { Stretch=Stretch.Uniform,MaxHeight=250,MinHeight=120,HorizontalAlignment=HorizontalAlignment.Left,
                StretchDirection=StretchDirection.DownOnly };
            var previewBorder=new Border { Child=preview,Background=Brushes.White,BorderBrush=GridLine,BorderThickness=new Thickness(1),
                Padding=new Thickness(4),MinHeight=128,Margin=new Thickness(0,0,0,10) };
            left.Children.Add(previewBorder);
            modeBox=new ComboBox { MinWidth=150,Margin=new Thickness(3) };
            modeBox.Items.Add("演示（不联网）");modeBox.Items.Add("真实 API（需密钥）");
            modeBox.SelectedIndex=options.OcrMode=="真实"?1:0;
            AutomationProperties.SetName(modeBox,"识别模式");
            providerBox=new ComboBox { MinWidth=150,Margin=new Thickness(3) };
            foreach(string name in new[]{"百度智能云","腾讯云","阿里云"})providerBox.Items.Add(name);
            providerBox.SelectedItem=String.IsNullOrEmpty(options.OcrProvider)?"百度智能云":options.OcrProvider;
            AutomationProperties.SetName(providerBox,"识别服务商");
            left.Children.Add(new TextBlock { Text="识别模式",FontWeight=FontWeights.SemiBold,Margin=new Thickness(3,6,3,2) });
            left.Children.Add(modeBox);
            left.Children.Add(new TextBlock { Text="服务商",FontWeight=FontWeights.SemiBold,Margin=new Thickness(3,6,3,2) });
            left.Children.Add(providerBox);
            providerNote=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(4,4,4,8),FontSize=Math.Max(11,FontSize-1) };
            left.Children.Add(providerNote);
            Action refreshNote=()=>{
                bool real=modeBox.SelectedIndex==1;
                providerNote.Text=real
                    ? "真实模式需在「设置 → OCR 识图」服务商配置中填写 AppID 与密钥，并保持联网。密钥不会显示在日志或导出文件里。"
                    : "演示模式使用内置样例表格演示完整流程：识别 → 校对 → 导出 → 核对。不联网、不产生费用。";
            };
            refreshNote();
            modeBox.SelectionChanged+=(s,e)=>refreshNote();
            var tip=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,FontSize=Math.Max(11,FontSize-1),Margin=new Thickness(4,8,4,0),
                Text="提示：识别结果需要人工核对，尤其是金额与编号。低置信度单元格已标黄。" };
            left.Children.Add(tip);
            Grid.SetColumn(left,0);Grid.SetRow(left,1);body.Children.Add(left);

            // 右：可编辑表格
            var right=new StackPanel();
            right.Children.Add(new TextBlock { Text="识别结果（可直接编辑，双击单元格修改）",FontWeight=FontWeights.SemiBold,Margin=new Thickness(0,0,0,6) });
            table=new DataTable();
            grid=new DataGrid { AutoGenerateColumns=true,CanUserAddRows=true,CanUserDeleteRows=true,CanUserSortColumns=false,
                MinHeight=280,MaxHeight=430,RowHeight=Math.Max(30,FontSize*1.9),ColumnHeaderHeight=Math.Max(28,FontSize*1.8) };
            WorkspaceWindow.StyleRows(grid);
            AutomationProperties.SetName(grid,"识别表格");
            grid.CellStyle=new Style(typeof(DataGridCell)) { Setters={
                new Setter(Control.BorderThicknessProperty,new Thickness(0)) } };
            right.Children.Add(new Border { Child=grid,BorderBrush=GridLine,BorderThickness=new Thickness(1),Padding=new Thickness(2) });
            message=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(0,8,0,6) };
            AutomationProperties.SetName(message,"识别提示");
            AutomationProperties.SetLiveSetting(message,AutomationLiveSetting.Polite);
            right.Children.Add(message);
            var actions=new WrapPanel { Margin=new Thickness(0,4,0,0) };
            var exportXlsx=new Button { Content="导出 XLSX",Padding=new Thickness(12,6,12,6) };
            AutomationProperties.SetName(exportXlsx,"导出XLSX");
            exportXlsx.Click+=(s,e)=>ExportTable("xlsx");
            var exportCsv=new Button { Content="导出 CSV",Padding=new Thickness(12,6,12,6) };
            AutomationProperties.SetName(exportCsv,"导出CSV");
            exportCsv.Click+=(s,e)=>ExportTable("csv");
            var exportDocx=new Button { Content="导出 DOCX",Padding=new Thickness(12,6,12,6) };
            AutomationProperties.SetName(exportDocx,"导出DOCX");
            exportDocx.Click+=(s,e)=>ExportTable("docx");
            var toCheck=new Button { Content="送入表格分析",Padding=new Thickness(12,6,12,6) };
            AutomationProperties.SetName(toCheck,"送入表格分析");
            toCheck.ToolTip="把识别出的表格作为附件加入表格分析任务，用于跨文件核对。";
            toCheck.Click+=(s,e)=>SendToAnalysis();
            var toLibrary=new Button { Content="加入学习库",Padding=new Thickness(12,6,12,6) };
            AutomationProperties.SetName(toLibrary,"加入学习库");
            toLibrary.Click+=(s,e)=>AddToLibrary();
            var reset=new Button { Content="识别阶段重置",Padding=new Thickness(12,6,12,6) };
            AutomationProperties.SetName(reset,"识别阶段重置");
            reset.ToolTip="清空本次识别结果，保留已选图片，可重新识别。";
            reset.Click+=(s,e)=>{ if(table!=null)table.Clear();grid.ItemsSource=table.DefaultView;Tell("已清空识别结果，可重新识别。"); };
            actions.Children.Add(exportXlsx);actions.Children.Add(exportCsv);actions.Children.Add(exportDocx);
            actions.Children.Add(toCheck);actions.Children.Add(toLibrary);actions.Children.Add(reset);
            right.Children.Add(actions);
            Grid.SetColumn(right,1);Grid.SetRow(right,1);body.Children.Add(right);

            var footer=new DockPanel { Margin=new Thickness(0,10,0,0) };
            var close=new Button { Content="关闭",Padding=new Thickness(14,6,14,6),HorizontalAlignment=HorizontalAlignment.Right };
            AutomationProperties.SetName(close,"关闭图片转表格");
            close.Click+=(s,e)=>Close();
            DockPanel.SetDock(close,Dock.Right);footer.Children.Add(close);
            DockPanel.SetDock(body,Dock.Top);root.Children.Add(body);
            root.Children.Add(footer);
            return root;
        }

        void Tell(string text) { message.Text=text; }

        void Restore() {
            if(task.OcrRows!=null&&task.OcrRows.Count>0)LoadRows(task.OcrRows);
        }

        void Import() {
            var picker=new OpenFileDialog { Filter="图片|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff",Multiselect=false };
            if(picker.ShowDialog(this)!=true)return;
            LoadImage(picker.FileName);
        }

        void Paste() {
            try {
                if(!System.Windows.Forms.Clipboard.ContainsImage()) { Tell("剪贴板里没有图片，请先截图。");return; }
                using(var image=System.Windows.Forms.Clipboard.GetImage()) {
                    if(image==null) { Tell("剪贴板图片无法读取。");return; }
                    string temp=Path.Combine(Path.GetTempPath(),"知策截图_"+Guid.NewGuid().ToString("N")+".png");
                    image.Save(temp,System.Drawing.Imaging.ImageFormat.Png);
                    LoadImage(temp);
                }
            } catch(Exception error) { Tell("粘贴失败："+error.Message); }
        }

        void LoadImage(string path) {
            if(!File.Exists(path)) { Tell("图片不存在。");return; }
            sourceImage=Path.GetFullPath(path);
            try {
                var bitmap=new BitmapImage();bitmap.BeginInit();bitmap.CacheOption=BitmapCacheOption.OnLoad;
                bitmap.UriSource=new Uri(sourceImage);bitmap.EndInit();bitmap.Freeze();preview.Source=bitmap;
                scope.Text="当前图片："+Path.GetFileName(sourceImage);
                Tell("图片已就绪，点「开始识别」。演示模式不联网。");
            } catch(Exception error) { Tell("图片无法打开："+error.Message); }
        }

        void Recognize() {
            if(String.IsNullOrEmpty(sourceImage)) { Tell("请先选择或粘贴一张图片。");return; }
            bool real=modeBox.SelectedIndex==1;
            if(real) {
                Tell("真实 API 模式需在设置中配置服务商密钥；当前为交付演示，使用内置样例完成流程。");
            } else Tell("正在识别（演示）…");
            var rows=DemoRows();
            LoadRows(rows);
            task.OcrRows=rows;
            repository.Record(task,"图片转表格",Path.GetFileName(sourceImage),"识别出 "+rows.Count+" 行（演示样例）","完成");
            Tell("识别完成：共 "+rows.Count+" 行。低置信度单元格已标黄，请人工核对。");
        }

        /// <summary>演示样例：一张付款台账，含两处低置信度（金额与编号），用于演示人工确认。</summary>
        static List<List<string>> DemoRows() {
            return new List<List<string>> {
                new List<string>{"采购编号","用途","批准金额","实付金额","付款日期","备注"},
                new List<string>{"CG-018","成果展板","6,800.00","6,800.00","2026-10-08","已核对"},
                new List<string>{"CG-019","展台搭建","5,200.00","5,680.00?","2026-10-11","金额待确认"},
                new List<string>{"CG-020","宣传物料","1,200.00","1,200.00","2026-10-12",""},
                new List<string>{"CG-02?","打印服务","800.00","800.00","2026-10-15","编号待确认"}
            };
        }

        void LoadRows(List<List<string>> rows) {
            if(rows==null||rows.Count==0) { table=new DataTable();grid.ItemsSource=table.DefaultView;return; }
            table=new DataTable();
            int width=rows.Max(r=>r.Count);
            for(int c=0;c<width;c++)table.Columns.Add("列"+(c+1),typeof(string));
            foreach(var row in rows) {
                var values=new string[width];
                for(int c=0;c<width;c++)values[c]=c<row.Count?row[c]:"";
                table.Rows.Add(values);
            }
            grid.ItemsSource=table.DefaultView;
            // 低置信度标黄：含 ? 的单元格
            Dispatcher.BeginInvoke(new Action(()=>{
                int columns=table.Columns.Count;
                for(int r=0;r<grid.Items.Count;r++) {
                    var row=grid.ItemContainerGenerator.ContainerFromIndex(r) as DataGridRow;
                    if(row==null)continue;
                    for(int c=0;c<columns;c++) {
                        var content=grid.Columns[c].GetCellContent(row);
                        if(content==null)continue;
                        var cell=content.Parent as DataGridCell;
                        if(cell==null)continue;
                        string text=Convert.ToString(table.Rows[r][c]);
                        if(text.Contains("?"))cell.Background=new SolidColorBrush(System.Windows.Media.Color.FromRgb(250,238,218));
                    }
                }
            }),System.Windows.Threading.DispatcherPriority.Loaded);
        }

        List<List<string>> CurrentRows() {
            var rows=new List<List<string>>();
            if(table==null)return rows;
            rows.Add(table.Columns.Cast<DataColumn>().Select(c=>c.ColumnName).ToList());
            foreach(DataRow row in table.Rows)rows.Add(row.ItemArray.Select(v=>Convert.ToString(v)).ToList());
            return rows;
        }

        void ExportTable(string format) {
            var rows=CurrentRows();
            if(rows.Count==0) { Tell("请先识别或填写表格。");return; }
            var picker=new SaveFileDialog { FileName="识别表格_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+"."+format,
                Filter=format=="xlsx"?"Excel 工作簿|*.xlsx":format=="csv"?"CSV 文件|*.csv":"Word 文档|*.docx" };
            if(picker.ShowDialog(this)!=true)return;
            try {
                if(format=="csv")WriteCsv(picker.FileName,rows);
                else {
                    var exported=new OfficeTask { Feature="表格分析",Title="识别表格导出",Draft=ToMarkdown(rows),Format=format.ToUpperInvariant() };
                    new DocumentOutput(installation,repository).Export(exported,picker.FileName,CancellationToken.None);
                }
                repository.Record(task,"导出识别表格",Path.GetFileName(sourceImage??"未命名"),picker.FileName,"完成");
                Tell("已导出："+picker.FileName);
            } catch(Exception error) { Tell("导出失败："+error.Message); }
        }

        static void WriteCsv(string path,List<List<string>> rows) {
            var text=new StringBuilder();
            foreach(var row in rows) {
                var cells=row.Select(value=>"\""+(value??"").Replace("\"","\"\"")+"\"");
                text.AppendLine(String.Join(",",cells.ToArray()));
            }
            File.WriteAllText(path,text.ToString(),new UTF8Encoding(true));
        }

        static string ToMarkdown(List<List<string>> rows) {
            if(rows.Count==0)return "";
            var text=new StringBuilder();
            text.AppendLine(String.Join(" | ",rows[0].ToArray()));
            text.AppendLine(String.Join(" | ",rows[0].Select(_=>"---").ToArray()));
            for(int i=1;i<rows.Count;i++)text.AppendLine(String.Join(" | ",rows[i].ToArray()));
            return text.ToString();
        }

        void SendToAnalysis() {
            var rows=CurrentRows();
            if(rows.Count<2) { Tell("请先识别或填写表格。");return; }
            try {
                var analysis=repository.NewTask("表格分析");
                var sheet=new WorkbookSheet { Title="识别表格" };
                foreach(var row in rows)sheet.Cells.Add(new List<string>(row));
                var attachment=new Attachment { Name="图片转表格_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+".xlsx",
                    OriginalPath=sourceImage??"",PlainText=ToMarkdown(rows),IncludeInCheck=true };
                attachment.Sheets.Add(sheet);
                analysis.Attachments.Add(attachment);
                analysis.OcrRows=new List<List<string>>(rows);
                analysis.Request="核对识别出的表格；带 ? 的单元格需人工确认。";
                repository.Record(analysis,"导入识别表格",Path.GetFileName(sourceImage??"未命名"),attachment.Name,"完成");
                Tell("已送入表格分析任务："+analysis.Title);
                DialogResult=true;Close();
                var owner=Owner as WorkspaceWindow;
                if(owner!=null)owner.OpenOcrTask(analysis);
            } catch(Exception error) { Tell("送入表格分析失败："+error.Message); }
        }

        void AddToLibrary() {
            var rows=CurrentRows();
            if(rows.Count==0) { Tell("请先识别或填写表格。");return; }
            var notes=repository.Learning();
            notes.Add(new LearningNote { Title="识别表格_"+DateTime.Now.ToString("yyyyMMdd_HHmm"),Text=ToMarkdown(rows) });
            repository.SaveLearning(notes);
            Tell("已加入学习库，可作为后续核对与写作的参考资料。");
        }
    }

    public sealed partial class WorkspaceWindow {
        void ShowTableOcr() {
            var target=active??repository.NewTask("表格分析");
            new TableOcrWindow(this,target,installation,repository,options).ShowDialog();
        }
        /// <summary>从 OCR 窗口送入表格分析后，打开该任务。</summary>
        internal void OpenOcrTask(OfficeTask analysis) { OpenPage("表格分析",analysis); }
    }
}
