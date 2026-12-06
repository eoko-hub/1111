using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using OfficeAssistant.Four;

namespace OfficeAssistant.Four.Desktop {
    /// <summary>
    /// 图片表格 → 文字表格（嵌入式页面，与主界面其他功能一致，不弹独立窗口）。
    /// 识别用本机 Windows OCR：自动放大 + 双倍率交叉核对，全部本地运行，不联网、不产生费用。
    /// 功能对应《OCR识图功能清单》：图片输入（多选/粘贴/旋转/增强）、识别、校对（可编辑/标黄/
    /// 增删行列/撤销重做/原图对照）、输出（XLSX/CSV/DOCX/Markdown/送入表格分析/学习库）。
    /// </summary>
    public sealed class TableOcrPage {
        static readonly Brush GridLine=new SolidColorBrush(System.Windows.Media.Color.FromRgb(0xD9,0xDF,0xE8));
        static readonly Brush WarnSurface=new SolidColorBrush(System.Windows.Media.Color.FromRgb(0xFF,0xF6,0xDF));
        const string FlagColumn="核对";

        readonly WorkspaceWindow host;readonly OfficeTask task;readonly Installation installation;
        readonly Repository repository;readonly UserOptions options;

        DataGrid grid;DataTable table;TextBlock message,scope,providerNote,progress,winner,classifier;Image preview;
        ListBox queue;Button rotateButton,enhanceButton,undoButton,redoButton;
        string originalImage,currentImage,tempImage;int rotation;bool enhance;
        CheckBox headerCheck;
        List<List<string>> rawRows=new List<List<string>>();HashSet<string> rawSuspect=new HashSet<string>();
        readonly List<string> sources=new List<string>();
        readonly List<List<List<string>>> undoStack=new List<List<List<string>>>();
        readonly List<List<List<string>>> redoStack=new List<List<List<string>>>();
        bool busy;

        public TableOcrPage(WorkspaceWindow host,OfficeTask task,Installation installation,Repository repository,UserOptions options) {
            this.host=host;this.task=task;this.installation=installation;this.repository=repository;this.options=options;
        }

        public UIElement Build() {
            var root=new DockPanel { Margin=new Thickness(10) };
            var body=new Grid();
            body.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(300) });
            body.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(1,GridUnitType.Star) });
            body.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            body.RowDefinitions.Add(new RowDefinition { Height=new GridLength(1,GridUnitType.Star) });

            // ---------------- 顶部工具条 ----------------
            var import=new Button { Content="选择图片",Padding=new Thickness(13,6,13,6) };
            AutomationProperties.SetName(import,"选择表格图片");
            import.ToolTip="支持 JPG / PNG / BMP / TIFF，可一次多选，按队列逐张识别。";
            import.Click+=(s,e)=>Import();
            var paste=new Button { Content="粘贴截图",Padding=new Thickness(13,6,13,6),Margin=new Thickness(8,0,0,0) };
            AutomationProperties.SetName(paste,"粘贴截图");
            paste.ToolTip="Ctrl+V 粘贴剪贴板里的截图。";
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

            // ---------------- 左栏：图片与预处理 ----------------
            var left=new StackPanel { Margin=new Thickness(0,0,14,0) };
            scope=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(0,0,0,6) };
            AutomationProperties.SetName(scope,"当前图片");
            scope.Text="尚未选择图片。";
            left.Children.Add(scope);

            preview=new Image { Stretch=Stretch.Uniform,MaxHeight=230,MinHeight=110,HorizontalAlignment=HorizontalAlignment.Left,
                StretchDirection=StretchDirection.DownOnly };
            var previewBorder=new Border { Child=preview,Background=Brushes.White,BorderBrush=GridLine,BorderThickness=new Thickness(1),
                Padding=new Thickness(4),MinHeight=118,Margin=new Thickness(0,0,0,6) };
            previewBorder.MouseLeftButtonDown+=(s,e)=>{ if(e.ClickCount>=2)ShowLargeImage(); };
            previewBorder.ToolTip="双击查看原图（左边原图、右边表格，边看边改）。";
            left.Children.Add(previewBorder);

            var fixRow=new WrapPanel { Margin=new Thickness(0,0,0,8) };
            rotateButton=new Button { Content="旋转 90°",Padding=new Thickness(9,4,9,4) };
            AutomationProperties.SetName(rotateButton,"旋转图片90度");
            rotateButton.Click+=(s,e)=>Rotate();
            enhanceButton=new Button { Content="增强对比度",Padding=new Thickness(9,4,9,4),Margin=new Thickness(6,0,0,0) };
            AutomationProperties.SetName(enhanceButton,"增强对比度");
            enhanceButton.ToolTip="灰阶+对比度增强，截图发灰、字迹偏淡时更容易识别。";
            enhanceButton.Click+=(s,e)=>ToggleEnhance();
            var restore=new Button { Content="还原原图",Padding=new Thickness(9,4,9,4),Margin=new Thickness(6,0,0,0) };
            AutomationProperties.SetName(restore,"还原原图");
            restore.Click+=(s,e)=>ResetImage();
            fixRow.Children.Add(rotateButton);fixRow.Children.Add(enhanceButton);fixRow.Children.Add(restore);
            left.Children.Add(fixRow);

            queue=new ListBox { MaxHeight=120,Visibility=Visibility.Collapsed,Margin=new Thickness(0,0,0,8),FontSize=Math.Max(11,host.FontSize-1) };
            AutomationProperties.SetName(queue,"待识别图片队列");
            queue.SelectionChanged+=(s,e)=>{ if(queue.SelectedIndex>=0&&queue.SelectedIndex<sources.Count)LoadImage(sources[queue.SelectedIndex]); };
            left.Children.Add(queue);

            left.Children.Add(new TextBlock { Text="识别引擎",FontWeight=FontWeights.SemiBold,Margin=new Thickness(3,4,3,2) });
            providerNote=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(4,4,4,8),FontSize=Math.Max(11,host.FontSize-1) };
            bool hasZh=TableOcrEngine.ChineseAvailable();
            providerNote.Text=hasZh
                ? "Windows 系统 OCR（中文），本地运行，不联网、不产生费用。\n"
                  +"小字图会自动放大 2~4 倍再识别，并用两个倍率交叉核对，认不准的单元格标黄。\n"
                  +"识别出的文字按位置还原成表格；竖线分隔的内容会按竖线切成独立列。"
                : "未检测到中文 OCR 语言包。请在 Windows 设置 → 时间和语言 → 语言 → 中文里安装 OCR 后重试。\n可用语言："+TableOcrEngine.AvailableLanguages();
            left.Children.Add(providerNote);

            var tip=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,FontSize=Math.Max(11,host.FontSize-1),Margin=new Thickness(4,8,4,0),
                Text="说明：\n· 浅黄行 = 该行有认不准的格子（两倍率结果不一致、切列不齐），请对照左侧原图核对。\n· 符号能力受本机引擎限制：竖线、括号、加减号、箭头能识别；emoji 不在系统 OCR 词表里，会丢失。\n· 金额、编号请人工复核后再用。" };
            left.Children.Add(tip);
            Grid.SetColumn(left,0);Grid.SetRow(left,1);body.Children.Add(left);

            // ---------------- 右栏：表格与输出 ----------------
            var right=new StackPanel();
            var titleBar=new DockPanel { Margin=new Thickness(0,0,0,6) };
            titleBar.Children.Add(new TextBlock { Text="识别结果（可直接编辑，双击单元格修改）",FontWeight=FontWeights.SemiBold });
            progress=new TextBlock { Text="",Foreground=Brushes.DimGray,HorizontalAlignment=HorizontalAlignment.Right,VerticalAlignment=VerticalAlignment.Center,
                FontSize=Math.Max(11,host.FontSize-1) };
            DockPanel.SetDock(progress,Dock.Right);titleBar.Children.Add(progress);
            right.Children.Add(titleBar);

            // 图片标题（表格框线之外的文字）单独提示，不塞进表头
            winner=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,FontSize=Math.Max(11,host.FontSize-1),
                Margin=new Thickness(0,0,0,6),Visibility=Visibility.Collapsed };
            right.Children.Add(winner);
            classifier=new TextBlock { Text="",Visibility=Visibility.Collapsed };

            var editBar=new WrapPanel { Margin=new Thickness(0,0,0,6) };
            editBar.Children.Add(ToolButton("加行",()=>AddRow(),"在末尾新增一行"));
            editBar.Children.Add(ToolButton("删行",()=>DeleteRows(),"删除当前选中的行"));
            editBar.Children.Add(ToolButton("加列",()=>AddColumn(),"在末尾新增一列"));
            editBar.Children.Add(ToolButton("删列",()=>DeleteColumn(),"删除当前选中的列"));
            undoButton=ToolButton("撤销",()=>Undo(),"撤销上一次修改（Ctrl+Z）");
            redoButton=ToolButton("重做",()=>Redo(),"恢复被撤销的修改（Ctrl+Y）");
            editBar.Children.Add(undoButton);
            editBar.Children.Add(redoButton);
            editBar.Children.Add(ToolButton("复制 Markdown",()=>CopyMarkdown(),"把表格复制成 Markdown 表格，可直接贴到文档或聊天"));
            headerCheck=new CheckBox { Content="首行为表头",IsChecked=true,VerticalAlignment=VerticalAlignment.Center,
                Margin=new Thickness(4,0,6,4),ToolTip="图片里本来没有表头时，取消勾选，第一行就会当成数据行。" };
            AutomationProperties.SetName(headerCheck,"首行为表头");
            headerCheck.Checked+=(s,e)=>{ if(!busy)RenderRows(); };
            headerCheck.Unchecked+=(s,e)=>{ if(!busy)RenderRows(); };
            editBar.Children.Add(headerCheck);
            right.Children.Add(editBar);

            table=new DataTable();
            grid=new DataGrid { AutoGenerateColumns=true,CanUserAddRows=false,CanUserDeleteRows=false,CanUserSortColumns=false,
                MinHeight=260,MaxHeight=410,RowHeight=Math.Max(30,host.FontSize*1.9),ColumnHeaderHeight=Math.Max(28,host.FontSize*1.8) };
            WorkspaceWindow.StyleRows(grid);
            AutomationProperties.SetName(grid,"识别表格");
            grid.CellStyle=new Style(typeof(DataGridCell)) { Setters={
                new Setter(Control.BorderThicknessProperty,new Thickness(0)) } };
            var rowStyle=new Style(typeof(DataGridRow));
            var warn=new DataTrigger { Binding=new Binding("["+FlagColumn+"]"),Value="1" };
            warn.Setters.Add(new Setter(Control.BackgroundProperty,WarnSurface));
            rowStyle.Triggers.Add(warn);
            grid.RowStyle=rowStyle;
            grid.LoadingRow+=(s,e)=>{
                var view=e.Row.Item as DataRowView;
                if(view!=null&&Convert.ToString(view[FlagColumn])=="1")e.Row.Background=WarnSurface;
                else e.Row.ClearValue(Control.BackgroundProperty);
            };
            grid.BeginningEdit+=(s,e)=>PushUndo();
            grid.PreviewKeyDown+=(s,e)=>{
                if((Keyboard.Modifiers&ModifierKeys.Control)==ModifierKeys.Control) {
                    if(e.Key==Key.Z) { Undo();e.Handled=true; }
                    else if(e.Key==Key.Y) { Redo();e.Handled=true; }
                }
            };
            right.Children.Add(new Border { Child=grid,BorderBrush=GridLine,BorderThickness=new Thickness(1),Padding=new Thickness(2) });

            message=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DimGray,Margin=new Thickness(0,8,0,6) };
            AutomationProperties.SetName(message,"识别提示");
            AutomationProperties.SetLiveSetting(message,AutomationLiveSetting.Polite);
            right.Children.Add(message);

            var actions=new WrapPanel { Margin=new Thickness(0,2,0,0) };
            actions.Children.Add(ToolButton("导出 XLSX",()=>ExportTable("xlsx"),"导出可编辑 Excel"));
            actions.Children.Add(ToolButton("导出 CSV",()=>ExportTable("csv"),"导出 CSV"));
            actions.Children.Add(ToolButton("导出 DOCX",()=>ExportTable("docx"),"导出 Word 表格"));
            actions.Children.Add(ToolButton("送入表格分析",()=>SendToAnalysis(),"把识别结果作为附件，和真实电子表做跨文件核对"));
            actions.Children.Add(ToolButton("加入学习库",()=>AddToLibrary(),"存进学习库，供后续检索与写作引用"));
            actions.Children.Add(ToolButton("清空结果",()=>ClearTable(),"清空识别结果，保留已选图片"));
            right.Children.Add(actions);
            Grid.SetColumn(right,1);Grid.SetRow(right,1);body.Children.Add(right);

            root.Children.Add(body);
            if(task.OcrRows!=null&&task.OcrRows.Count>0) {
                rawRows=new List<List<string>>(task.OcrRows);
                RenderRows();
            }
            RefreshButtons();
            return root;
        }

        Button ToolButton(string text,Action action,string tip) {
            var button=new Button { Content=text,Padding=new Thickness(10,5,10,5),Margin=new Thickness(0,0,6,4) };
            if(!String.IsNullOrEmpty(tip))button.ToolTip=tip;
            button.Click+=(s,e)=>{ if(busy)return;action(); };
            AutomationProperties.SetName(button,text);
            return button;
        }

        public void Capture() { task.OcrRows=CurrentRows(); }

        void Tell(string text) { if(message!=null)message.Text=text; }

        void RefreshButtons() {
            if(undoButton!=null)undoButton.IsEnabled=undoStack.Count>0&&!busy;
            if(redoButton!=null)redoButton.IsEnabled=redoStack.Count>0&&!busy;
        }

        // ---------------------------------------------------------------- 图片输入

        void Import() {
            var picker=new OpenFileDialog { Filter="图片|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff",Multiselect=true };
            if(picker.ShowDialog(host)!=true)return;
            sources.Clear();
            sources.AddRange(picker.FileNames);
            ShowQueue();
            LoadImage(sources[0]);
            Tell(sources.Count>1
                ? "已选 "+sources.Count+" 张图片，点「开始识别」会按顺序逐张识别并接成一张表。"
                : "图片已就绪，点「开始识别」。本地识别，不联网。");
        }

        void Paste() {
            try {
                if(!System.Windows.Forms.Clipboard.ContainsImage()) { Tell("剪贴板里没有图片，请先截图。");return; }
                using(var image=System.Windows.Forms.Clipboard.GetImage()) {
                    if(image==null) { Tell("剪贴板图片无法读取。");return; }
                    string temp=Path.Combine(Path.GetTempPath(),"知策截图_"+Guid.NewGuid().ToString("N")+".png");
                    image.Save(temp,System.Drawing.Imaging.ImageFormat.Png);
                    sources.Clear();sources.Add(temp);ShowQueue();
                    LoadImage(temp);
                }
            } catch(Exception error) { Tell("粘贴失败："+error.Message); }
        }

        void ShowQueue() {
            queue.Items.Clear();
            foreach(string source in sources)queue.Items.Add(Path.GetFileName(source));
            bool multi=sources.Count>1;
            queue.Visibility=multi?Visibility.Visible:Visibility.Collapsed;
            if(multi)queue.SelectedIndex=0;
        }

        void LoadImage(string path) {
            if(!File.Exists(path)) { Tell("图片不存在。");return; }
            originalImage=Path.GetFullPath(path);
            rotation=0;enhance=false;
            ApplyProcessing();
            scope.Text="当前图片："+Path.GetFileName(originalImage);
        }

        void Rotate() {
            if(originalImage==null) { Tell("请先选择图片。");return; }
            rotation=(rotation+90)%360;
            ApplyProcessing();
            Tell("已旋转 "+rotation+"°，点「开始识别」按旋转后的方向识别。");
        }

        void ToggleEnhance() {
            if(originalImage==null) { Tell("请先选择图片。");return; }
            enhance=!enhance;
            ApplyProcessing();
            Tell(enhance?"已开启对比度增强。":"已关闭对比度增强。");
        }

        void ResetImage() {
            if(originalImage==null) { Tell("请先选择图片。");return; }
            rotation=0;enhance=false;
            ApplyProcessing();
            Tell("已还原为原始图片。");
        }

        /// <summary>按当前的旋转角度/增强开关，从原图重新生成一张给识别用的临时图。</summary>
        void ApplyProcessing() {
            if(originalImage==null)return;
            try {
                if(rotation==0&&!enhance) {
                    currentImage=originalImage;
                    LoadPreview(originalImage);
                    rotateButton.Content="旋转 90°";
                    enhanceButton.Content="增强对比度";
                    return;
                }
                using(var source=new System.Drawing.Bitmap(originalImage)) {
                    using(var work=new System.Drawing.Bitmap(source.Width,source.Height)) {
                        using(var graphics=System.Drawing.Graphics.FromImage(work)) {
                            graphics.DrawImage(source,0,0);
                        }
                        if(rotation==90)work.RotateFlip(System.Drawing.RotateFlipType.Rotate90FlipNone);
                        else if(rotation==180)work.RotateFlip(System.Drawing.RotateFlipType.Rotate180FlipNone);
                        else if(rotation==270)work.RotateFlip(System.Drawing.RotateFlipType.Rotate270FlipNone);
                        if(enhance)ApplyContrast(work);
                        string temp=Path.Combine(Path.GetTempPath(),"知策OCR_"+Guid.NewGuid().ToString("N")+".png");
                        work.Save(temp,System.Drawing.Imaging.ImageFormat.Png);
                        if(tempImage!=null&&File.Exists(tempImage)) { try { File.Delete(tempImage); } catch { } }
                        tempImage=temp;currentImage=temp;
                        LoadPreview(temp);
                    }
                }
                rotateButton.Content=rotation==0?"旋转 90°":"已旋转 "+rotation+"°";
                enhanceButton.Content=enhance?"关闭增强":"增强对比度";
            } catch(Exception error) { Tell("图片处理失败："+error.Message); }
        }

        static void ApplyContrast(System.Drawing.Bitmap bitmap) {
            float c=1.45f,t=(1f-c)/2f;
            var matrix=new System.Drawing.Imaging.ColorMatrix(new float[][] {
                new float[] { c,0,0,0,0 },new float[] { 0,c,0,0,0 },new float[] { 0,0,c,0,0 },
                new float[] { 0,0,0,1,0 },new float[] { t,t,t,0,1 }
            });
            using(var attributes=new System.Drawing.Imaging.ImageAttributes()) {
                attributes.SetColorMatrix(matrix);
                using(var graphics=System.Drawing.Graphics.FromImage(bitmap)) {
                    var rect=new System.Drawing.Rectangle(0,0,bitmap.Width,bitmap.Height);
                    graphics.DrawImage(bitmap,rect,0,0,bitmap.Width,bitmap.Height,System.Drawing.GraphicsUnit.Pixel,attributes);
                }
            }
        }

        void LoadPreview(string path) {
            try {
                var bitmap=new BitmapImage();bitmap.BeginInit();bitmap.CacheOption=BitmapCacheOption.OnLoad;
                bitmap.UriSource=new Uri(path);bitmap.EndInit();bitmap.Freeze();preview.Source=bitmap;
            } catch(Exception error) { Tell("图片无法预览："+error.Message); }
        }

        void ShowLargeImage() {
            if(String.IsNullOrEmpty(currentImage)) { Tell("请先选择图片。");return; }
            try {
                var bitmap=new BitmapImage();bitmap.BeginInit();bitmap.CacheOption=BitmapCacheOption.OnLoad;
                bitmap.UriSource=new Uri(currentImage);bitmap.EndInit();bitmap.Freeze();
                var viewer=new Window { Title="原图对照 · "+Path.GetFileName(originalImage),Width=Math.Min(1100,bitmap.PixelWidth+80),
                    Height=Math.Min(820,bitmap.PixelHeight+90),Owner=host,WindowStartupLocation=WindowStartupLocation.CenterOwner };
                viewer.Content=new ScrollViewer { Content=new Image { Source=bitmap,Stretch=Stretch.None,HorizontalAlignment=HorizontalAlignment.Left,
                    VerticalAlignment=VerticalAlignment.Top } };
                viewer.ShowDialog();
            } catch(Exception error) { Tell("打开原图失败："+error.Message); }
        }

        // ---------------------------------------------------------------- 识别

        async void Recognize() {
            if(sources.Count==0) { Tell("请先选择或粘贴一张图片。");return; }
            if(!TableOcrEngine.ChineseAvailable()) {
                Tell("系统缺少中文 OCR 语言包。可用语言："+TableOcrEngine.AvailableLanguages()+"。请在 Windows 设置中安装「中文（简体）」OCR 语言包后重试。");
                return;
            }
            if(busy)return;
            busy=true;grid.IsEnabled=false;RefreshButtons();
            PushUndo();
            try {
                int total=sources.Count,success=0,rowCount=0;
                var summary=new StringBuilder();
                bool autoHeaderOff=false;
                rawRows=new List<List<string>>();
                rawSuspect=new HashSet<string>();
                string caption="";
                bool grided=false;
                for(int i=0;i<total;i++) {
                    string path=sources[i];
                    progress.Text="识别中 "+(i+1)+"/"+total;
                    Tell("正在识别第 "+(i+1)+"/"+total+" 张："+Path.GetFileName(path)+"（本地引擎，小字会自动放大）");
                    var result=await TableOcrEngine.RecognizeTable(path,0);
                    if(result.Rows.Count==0) { summary.Append(Path.GetFileName(path)+"：未识别到文字；");continue; }
                    if(rawRows.Count==0) {
                        rawRows=new List<List<string>>(result.Rows);
                        foreach(string key in result.Suspect)rawSuspect.Add(key);
                        if(!String.IsNullOrEmpty(result.Caption))caption=result.Caption;
                        grided=grided||result.Grided;
                        // 图片本身没有表头时（首行就是 Ctrl+A 这类数据），自动把「首行为表头」关掉
                        if(rawRows.Count>1&&headerCheck.IsChecked==true&&TableOcrEngine.LooksLikeShortcut(rawRows[0].Count>0?rawRows[0][0]:"")) {
                            headerCheck.IsChecked=false;
                            autoHeaderOff=true;
                        }
                    } else {
                        int offset=rawRows.Count;
                        for(int r=1;r<result.Rows.Count;r++)rawRows.Add(new List<string>(result.Rows[r]));
                        foreach(string key in result.Suspect) {
                            var parts=key.Split(',');
                            int r,c;
                            if(parts.Length!=2||!Int32.TryParse(parts[0],out r)||!Int32.TryParse(parts[1],out c))continue;
                            if(r<=0)continue;
                            rawSuspect.Add((r-1+offset)+","+c);
                        }
                    }
                    RenderRows();
                    success++;rowCount+=result.Rows.Count;
                    string scaleNote=result.Scale>1.01?("放大 "+result.Scale.ToString("0.#")+" 倍识别"):"原尺寸识别";
                    summary.Append(Path.GetFileName(path)+"："+result.Rows.Count+" 行 / "+result.ColumnCount+" 列（"+scaleNote+"）；");
                    task.OcrRows=CurrentRows();
                    repository.Record(task,"图片转表格",Path.GetFileName(path),"识别出 "+result.Rows.Count+" 行（本地 OCR）","完成");
                }
                if(success==0) { Tell("没有识别到文字。请换一张更清晰、字更大的图片，或开启对比度增强再试。");return; }
                winner.Visibility=String.IsNullOrEmpty(caption)?Visibility.Collapsed:Visibility.Visible;
                if(!String.IsNullOrEmpty(caption))winner.Text="图片标题（框线外文字）："+caption+"　—— 大字号标题最容易被系统 OCR 读错，请对照原图核对，标题未放进表格。";
                Tell("识别完成，共 "+success+" 张、"+rowCount+" 行"+(grided?"（按表格框线切格，列按原图对齐）":"")
                    +(autoHeaderOff?"；图片里没有表头，首行已当数据行处理（要改回来就勾选「首行为表头」）":"")
                    +"。浅黄行请对照原图核对，尤其金额与编号。\n"+summary.ToString());
            } catch(Exception error) {
                Tell("识别失败："+error.Message);
            } finally {
                busy=false;grid.IsEnabled=true;progress.Text="";RefreshButtons();
                task.OcrRows=CurrentRows();
            }
        }

        // ---------------------------------------------------------------- 表格数据

        void PushUndo() {
            undoStack.Add(CurrentRows());
            if(undoStack.Count>40)undoStack.RemoveAt(0);
            redoStack.Clear();
            RefreshButtons();
        }

        void Undo() {
            if(busy||undoStack.Count==0) { Tell("没有可撤销的操作。");return; }
            redoStack.Add(CurrentRows());
            var rows=undoStack[undoStack.Count-1];undoStack.RemoveAt(undoStack.Count-1);
            rawRows=new List<List<string>>(rows);rawSuspect=new HashSet<string>();
            RenderRows();
            Tell("已撤销。");
            RefreshButtons();
        }

        void Redo() {
            if(busy||redoStack.Count==0) { Tell("没有可重做的操作。");return; }
            undoStack.Add(CurrentRows());
            var rows=redoStack[redoStack.Count-1];redoStack.RemoveAt(redoStack.Count-1);
            rawRows=new List<List<string>>(rows);rawSuspect=new HashSet<string>();
            RenderRows();
            Tell("已重做。");
            RefreshButtons();
        }

        void AddRow() {
            if(table==null||table.Columns.Count==0) { Tell("还没有表格可编辑，请先识别一张图片，或先加一列。");return; }
            PushUndo();
            var values=new object[table.Columns.Count];
            for(int i=0;i<values.Length;i++)values[i]="";
            table.Rows.Add(values);
            Tell("已在末尾新增一行。");
        }

        void DeleteRows() {
            if(table==null||table.Rows.Count==0) { Tell("没有可删除的行。");return; }
            if(grid.SelectedItems.Count==0) { Tell("请先在表格里选中要删除的行。");return; }
            PushUndo();
            var targets=grid.SelectedItems.Cast<DataRowView>().Select(view=>view.Row).ToList();
            foreach(var row in targets)table.Rows.Remove(row);
            Tell("已删除 "+targets.Count+" 行。");
        }

        void AddColumn() {
            if(table==null) { Tell("还没有表格可编辑。");return; }
            PushUndo();
            table.Columns.Add("列"+(table.Columns.Count+1),typeof(string));
            RebindGrid();
            Tell("已在末尾新增一列。");
        }

        void DeleteColumn() {
            if(table==null||table.Columns.Count==0) { Tell("没有可删除的列。");return; }
            int index=grid.CurrentColumn==null?-1:grid.CurrentColumn.DisplayIndex;
            if(index<0||index>=table.Columns.Count) { Tell("请先把光标放到要删除的列上。");return; }
            if(table.Columns[index].ColumnName==FlagColumn) { Tell("提示列不能删除。");return; }
            if(table.Columns.Count<=1) { Tell("至少要保留一列。");return; }
            PushUndo();
            string name=table.Columns[index].ColumnName;
            table.Columns.RemoveAt(index);
            RebindGrid();
            Tell("已删除列「"+name+"」。");
        }

        void ClearTable() {
            if(table==null)return;
            PushUndo();
            rawRows=new List<List<string>>();rawSuspect=new HashSet<string>();
            RenderRows();
            Tell("已清空识别结果，可重新识别或手动录入。");
        }

        /// <summary>按"首行为表头"开关把原始识别结果重新铺到表格里。</summary>
        void RenderRows() {
            LoadRows(rawRows,headerCheck!=null&&headerCheck.IsChecked==true&&rawRows.Count>1,rawSuspect);
        }

        void RebindGrid() {
            grid.ItemsSource=table.DefaultView;
            HideFlagColumn();
        }

        void HideFlagColumn() {
            foreach(var column in grid.Columns)if(Convert.ToString(column.Header)==FlagColumn)column.Visibility=Visibility.Collapsed;
        }

        /// <summary>把识别结果填入表格。firstRowAsHeader=true 时首行作为列标题。</summary>
        void LoadRows(List<List<string>> rows,bool firstRowAsHeader,HashSet<string> suspect) {
            if(rows==null||rows.Count==0) { table=new DataTable();RebindGrid();return; }
            table=new DataTable();
            int width=rows.Max(r=>r.Count);
            if(firstRowAsHeader) {
                for(int c=0;c<width;c++) {
                    string name=c<rows[0].Count&&!String.IsNullOrWhiteSpace(rows[0][c])?rows[0][c].Trim():("列"+(c+1));
                    int suffix=2;string baseName=name;
                    while(table.Columns.Contains(name)) { name=baseName+"("+suffix+")";suffix++; }
                    table.Columns.Add(name,typeof(string));
                }
            } else {
                for(int c=0;c<width;c++)table.Columns.Add("列"+(c+1),typeof(string));
            }
            table.Columns.Add(FlagColumn,typeof(string));
            int start=firstRowAsHeader?1:0;
            for(int i=start;i<rows.Count;i++) {
                var values=new object[width+1];
                for(int c=0;c<width;c++)values[c]=c<rows[i].Count?rows[i][c]:"";
                values[width]="";
                table.Rows.Add(values);
            }
            ApplySuspect(suspect,firstRowAsHeader?1:0);
            RebindGrid();
            RefreshButtons();
        }

        /// <summary>把识别时需要核对的格子映射到行标记上（整行浅黄提示）。</summary>
        void ApplySuspect(HashSet<string> suspect,int offset) {
            if(suspect==null||suspect.Count==0)return;
            foreach(string key in suspect) {
                string[] parts=key.Split(',');
                int r,c;
                if(parts.Length!=2||!Int32.TryParse(parts[0],out r)||!Int32.TryParse(parts[1],out c))continue;
                int index=r-offset;
                if(index<0||index>=table.Rows.Count)continue;
                table.Rows[index][FlagColumn]="1";
            }
        }

        List<List<string>> CurrentRows() {
            var rows=new List<List<string>>();
            if(table==null||table.Columns.Count==0)return rows;
            var columns=table.Columns.Cast<DataColumn>().Where(c=>c.ColumnName!=FlagColumn).ToList();
            rows.Add(columns.Select(c=>c.ColumnName).ToList());
            foreach(DataRow row in table.Rows)rows.Add(columns.Select(c=>Convert.ToString(row[c])).ToList());
            return rows;
        }

        // ---------------------------------------------------------------- 输出

        void CopyMarkdown() {
            var rows=CurrentRows();
            if(rows.Count==0) { Tell("请先识别或填写表格。");return; }
            try {
                System.Windows.Forms.Clipboard.SetText(ToMarkdown(rows));
                Tell("已复制 Markdown 表格到剪贴板，可以直接贴到文档或聊天里。");
            } catch(Exception error) { Tell("复制失败："+error.Message); }
        }

        void ExportTable(string format) {
            var rows=CurrentRows();
            if(rows.Count==0) { Tell("请先识别或填写表格。");return; }
            var picker=new SaveFileDialog { FileName="识别表格_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+"."+format,
                Filter=format=="xlsx"?"Excel 工作簿|*.xlsx":format=="csv"?"CSV 文件|*.csv":"Word 文档|*.docx" };
            if(picker.ShowDialog(host)!=true)return;
            try {
                if(format=="csv")WriteCsv(picker.FileName,rows);
                else {
                    var exported=new OfficeTask { Feature="表格分析",Title="识别表格导出",Draft=ToMarkdown(rows),Format=format.ToUpperInvariant() };
                    new DocumentOutput(installation,repository).Export(exported,picker.FileName,CancellationToken.None);
                }
                repository.Record(task,"导出识别表格",Path.GetFileName(originalImage!=null?originalImage:"未命名"),picker.FileName,"完成");
                Tell("已导出："+picker.FileName);
            } catch(Exception error) { Tell("导出失败："+error.Message); }
        }

        static void WriteCsv(string path,List<List<string>> rows) {
            var text=new StringBuilder();
            foreach(var row in rows) {
                var cells=row.Select(value=>"\""+(value!=null?value.Replace("\"","\"\""):"")+"\"");
                text.AppendLine(String.Join(",",cells.ToArray()));
            }
            File.WriteAllText(path,text.ToString(),new UTF8Encoding(true));
        }

        static string ToMarkdown(List<List<string>> rows) {
            if(rows.Count==0)return "";
            var text=new StringBuilder();
            text.AppendLine("| "+String.Join(" | ",rows[0].ToArray())+" |");
            text.AppendLine("| "+String.Join(" | ",rows[0].Select(_=>"---").ToArray())+" |");
            for(int i=1;i<rows.Count;i++)text.AppendLine("| "+String.Join(" | ",rows[i].ToArray())+" |");
            return text.ToString();
        }

        void SendToAnalysis() {
            Capture();
            var rows=CurrentRows();
            if(rows.Count<2) { Tell("请先识别或填写表格。");return; }
            try {
                var analysis=repository.NewTask("表格分析");
                var sheet=new WorkbookSheet { Title="识别表格" };
                foreach(var row in rows)sheet.Cells.Add(new List<string>(row));
                var attachment=new Attachment { Name="图片转表格_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+".xlsx",
                    OriginalPath=originalImage!=null?originalImage:"",PlainText=ToMarkdown(rows),IncludeInCheck=true };
                attachment.Sheets.Add(sheet);
                analysis.Attachments.Add(attachment);
                analysis.OcrRows=new List<List<string>>(rows);
                analysis.Request="核对识别出的表格；标黄行需人工确认。";
                repository.Record(analysis,"导入识别表格",Path.GetFileName(originalImage!=null?originalImage:"未命名"),attachment.Name,"完成");
                host.OpenOcrTask(analysis);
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
            var page=new TableOcrPage(this,active,installation,repository,options);
            capture=page.Capture;
            Show(page.Build());
        }
        /// <summary>从 OCR 页面送入表格分析后，打开该任务。</summary>
        internal void OpenOcrTask(OfficeTask analysis) { OpenPage("表格分析",analysis); }
    }
}
