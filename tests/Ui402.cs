using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using OfficeAssistant.Four;
using OfficeAssistant.Four.Desktop;

static class Ui402 {
    static int count;static void Check(bool value,string title) { if(!value)throw new Exception("FAIL "+title);count++;Console.WriteLine("PASS "+title); }
    static IEnumerable<DependencyObject> Tree(DependencyObject node) { yield return node;for(int i=0;i<VisualTreeHelper.GetChildrenCount(node);i++)foreach(var child in Tree(VisualTreeHelper.GetChild(node,i)))yield return child; }
    static void Pump() { var frame=new DispatcherFrame();Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>frame.Continue=false));Dispatcher.PushFrame(frame); }
    static object Field(object value,string name) { return value.GetType().GetField(name,BindingFlags.Instance|BindingFlags.NonPublic).GetValue(value); }
    static void Call(object value,string name,params object[] arguments) { value.GetType().GetMethod(name,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(value,arguments); }
    static void Click(Window window,string name) { Tree(window).OfType<Button>().First(b=>Convert.ToString(b.Content)==name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static void Save(Window window,string path) { window.UpdateLayout();var content=(FrameworkElement)window.Content;var bitmap=new RenderTargetBitmap((int)content.ActualWidth,(int)content.ActualHeight,96,96,PixelFormats.Pbgra32);bitmap.Render(window);var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bitmap));using(var stream=File.Create(path))png.Save(stream); }
    sealed class PolishModel : ITextModel {
        public string Reply;
        public string Prompt;
        public string Complete(string prompt,int outputTokens,CancellationToken cancel) {
            cancel.ThrowIfCancellationRequested();
            Prompt=prompt;
            return Reply;
        }
    }
    static void CheckTableOcr(Window window,string root) {
        Call(window,"OpenPage","图片转表格",null);Pump();
        var grid=Tree(window).OfType<DataGrid>().Single(g=>AutomationProperties.GetName(g)=="识别表格");
        var page=((Delegate)Field(window,"capture")).Target;
        var rows=new List<List<string>>();
        rows.Add(new List<string>(new string[] { "快捷键","功能","另一个功能","备注" }));
        rows.Add(new List<string>(new string[] { "Ctrl+A","全选","隐藏行","" }));
        rows.Add(new List<string>(new string[] { "Ctrl+C","复制","隐藏列","" }));
        var suspect=new HashSet<string>();suspect.Add("1,1");
        Call(page,"LoadRows",rows,true,suspect);Pump();
        Check(grid.Items.Count==2,"ocr page shows recognized rows with header");
        var flag=grid.Columns.FirstOrDefault(column=>Convert.ToString(column.Header)=="核对");
        Check(flag!=null&&flag.Visibility==Visibility.Collapsed,"ocr review flag column stays hidden");
        window.UpdateLayout();Pump();
        var container=grid.ItemContainerGenerator.ContainerFromIndex(0) as DataGridRow;
        var plain=grid.ItemContainerGenerator.ContainerFromIndex(1) as DataGridRow;
        var warning=container!=null?container.Background as SolidColorBrush:null;
        var normal=plain!=null?plain.Background as SolidColorBrush:null;
        Check(warning!=null&&warning.Color.R>0xF4&&warning.Color.B<0xF0,"ocr suspect row is highlighted");
        Check(normal==null||normal.Color.R>0xF8,"ocr normal row stays white");
        Check(Tree(window).OfType<Button>().Any(b=>Equals(b.Content,"复制 Markdown"))&&
              Tree(window).OfType<Button>().Any(b=>Equals(b.Content,"加行"))&&
              Tree(window).OfType<Button>().Any(b=>Equals(b.Content,"删列")),
            "ocr page exposes markdown copy and row/column editing");
        Click(window,"加行");
        Check(grid.Items.Count==3,"ocr add row works");
        Click(window,"撤销");
        Check(grid.Items.Count==2,"ocr undo restores the previous table");
        Click(window,"重做");
        Check(grid.Items.Count==3,"ocr redo restores the removed change");
        Click(window,"清空结果");
        Check(grid.Items.Count==0,"ocr clear resets the table");
        Save(window,Path.Combine(root,"图片转表格.png"));
    }

    static void CheckSettings(Window window,Repository repo,string root) {
        var old=JsonText.Read<UserOptions>("{\"Notify\":false}");
        Check(old.InferenceMode==LocalInferenceMode.Automatic&&old.DefaultTextFormat=="DOCX"&&!old.Notify,
            "older preference files retain implicit defaults");
        var existing=repo.NewTask("文本撰写");
        existing.Format="PPTX";repo.Save(existing);
        Call(window,"OpenPage","设置",null);Pump();
        var mode=Tree(window).OfType<ComboBox>().Single(box=>AutomationProperties.GetName(box)=="推理方式");
        var format=Tree(window).OfType<ComboBox>().Single(box=>AutomationProperties.GetName(box)=="默认文档格式");
        mode.SelectedItem="仅 CPU";format.SelectedItem="PDF";
        window.Width=820;window.Height=620;Pump();window.UpdateLayout();
        var save=Tree(window).OfType<Button>().Single(button=>Equals(button.Content,"保存并应用设置"));
        var position=save.TranslatePoint(new Point(0,0),window);
        Check(save.IsVisible&&position.Y>=0&&position.Y+save.ActualHeight<window.ActualHeight,
            "settings save stays visible in the minimum window size");
        Click(window,"保存并应用设置");
        var saved=repo.Options();
        Check(saved.InferenceMode==LocalInferenceMode.CpuOnly&&saved.DefaultTextFormat=="PDF",
            "inference mode and default export format persist");
        Call(window,"OpenPage","文本撰写",existing);Pump();
        Check(((OfficeTask)Field(window,"active")).Format=="PPTX","saved format applies only to new tasks");
        Call(window,"ResetTask");Pump();
        Check(((OfficeTask)Field(window,"active")).Format=="PDF","new writing task uses the saved default format");
        Call(window,"OpenPage","连续润色",null);Pump();
        Call(window,"ResetTask");Pump();
        Check(((OfficeTask)Field(window,"active")).Format=="PDF","new polish task uses the saved default format");
        window.Width=1320;window.Height=860;
        Call(window,"OpenPage","设置",null);Pump();
        Save(window,Path.Combine(root,"设置.png"));
    }
    static void CheckPolishing(Window window,Repository repo,Installation app,string root) {
        var changes=PolishDiff.Compare("请尽快提交材料。\r\n抄送办公室。","请及时提交资料。\n抄送办公室。");
        Check(changes.Any(c=>c.Kind==PolishChangeKind.Removed&&c.Text=="尽快")
            &&changes.Any(c=>c.Kind==PolishChangeKind.Added&&c.Text=="及时")
            &&changes.Any(c=>c.Kind==PolishChangeKind.Same&&c.Text.Contains("提交"))
            &&changes.Any(c=>c.Kind==PolishChangeKind.Same&&c.Text.Contains("抄送办公室。")),
            "polish comparison highlights separate Chinese edits and keeps unchanged text");
        var fallback=PolishDiff.Compare("前"+new string('甲',400)+"后","前"+new string('乙',400)+"后");
        Check(String.Concat(fallback.Where(c=>c.Kind!=PolishChangeKind.Added).Select(c=>c.Text))=="前"+new string('甲',400)+"后"
            &&String.Concat(fallback.Where(c=>c.Kind!=PolishChangeKind.Removed).Select(c=>c.Text))=="前"+new string('乙',400)+"后",
            "bounded comparison preserves both sides of a fully rewritten passage");
        Check(PolishDiff.Compare("第一段\r\n第二段","第一段\n第二段").All(c=>c.Kind==PolishChangeKind.Same)
            &&PolishDiff.Compare("甲😀乙","甲😁乙").Any(c=>c.Kind==PolishChangeKind.Removed&&c.Text=="😀"),
            "line-ending normalization and supplementary characters are preserved");
        const string deadline="报送截止时间为周五下午五点。";
        var rows=PolishDiff.CompareParagraphs("标题\n\n纸质版送交办公室。\n\n"+deadline,
            "标题\n\n"+deadline+"\n\n提交电子版。");
        Check(rows.Count==4&&rows[1].After==null&&rows[2].IsUnchanged&&rows[2].Before==deadline
            &&rows[2].BeforeNumber==3&&rows[2].AfterNumber==2&&rows[3].Before==null,
            "the unchanged last paragraph stays aligned across a deletion and an insertion");
        string manyRemoved=String.Join("\n",Enumerable.Range(0,140).Select(i=>"旧段落"+i));
        string manyAdded=String.Join("\n",Enumerable.Range(0,140).Select(i=>"新段落"+i));
        rows=PolishDiff.CompareParagraphs(manyRemoved+"\n"+deadline+"\n旧结尾",
            "新开头\n"+deadline+"\n"+manyAdded);
        Check(rows.Any(row=>row.IsUnchanged&&row.Before==deadline&&row.BeforeNumber==141&&row.AfterNumber==2)
            &&rows.Where(row=>row.Before!=null).Select(row=>row.BeforeNumber).SequenceEqual(Enumerable.Range(1,142))
            &&rows.Where(row=>row.After!=null).Select(row=>row.AfterNumber).SequenceEqual(Enumerable.Range(1,142)),
            "large rewrites keep unique unchanged anchors without dropping or reordering content on either side");

        var task=repo.NewTask("连续润色");
        task.Original="据要求，请尽快提交材料。\n抄送办公室。";
        task.Request="让语气更平实";
        repo.Save(task);
        Call(window,"OpenPage","连续润色",task);Pump();
        var tabs=Tree(window).OfType<TabControl>().Single();
        Check(!((TabItem)tabs.Items[1]).IsEnabled,"older tasks without a captured revision open normally");

        var model=new PolishModel { Reply="请尽快提交材料。\n抄送办公室。" };
        var logic=new TaskLogic(repo,app,model,message=>{});
        task.Draft=logic.Polish(task,CancellationToken.None);
        Check(task.LastPolish.Before==task.Original&&task.LastPolish.After==task.Draft,
            "first polish compares against the imported original");
        task.Draft="请尽快提交材料。\n抄送办公室，便于存档。";
        string handEdit=task.Draft;
        model.Reply="请及时提交资料。\n抄送办公室，便于存档。";
        task.Draft=logic.Polish(task,CancellationToken.None);
        Check(task.LastPolish.Before==handEdit&&task.LastPolish.After==task.Draft&&model.Prompt.Contains(handEdit),
            "continued polish captures the edited draft actually sent to the model");
        var last=task.LastPolish;
        model.Reply="请在2099年前提交资料。";
        try { logic.Polish(task,CancellationToken.None);throw new Exception("Expected rejected model output"); }
        catch(InvalidDataException) { }
        using(var cancel=new CancellationTokenSource()) {
            cancel.Cancel();
            try { logic.Polish(task,cancel.Token);throw new Exception("Expected cancellation"); }
            catch(OperationCanceledException) { }
        }
        Check(ReferenceEquals(last,task.LastPolish),"failed and cancelled runs keep the last completed comparison");

        var saved=JsonText.Copy(task);
        saved.Draft+="\n手动补记。";
        repo.Save(saved);
        Call(window,"OpenPage","连续润色",repo.Load(saved.Id));Pump();
        tabs=Tree(window).OfType<TabControl>().Single();
        tabs.SelectedIndex=1;Pump();
        var comparison=Tree(window).OfType<ScrollViewer>().Single(v=>AutomationProperties.GetName(v)=="润色并排对照");
        var passages=Tree(comparison).OfType<TextBlock>().ToList();
        var deletion=passages.Single(p=>p.Inlines.OfType<Run>().Any(r=>r.Text=="尽快"&&r.TextDecorations==TextDecorations.Strikethrough));
        var addition=passages.Single(p=>p.Inlines.OfType<Run>().Any(r=>r.Text=="及时"&&r.TextDecorations==TextDecorations.Underline));
        Check(deletion.TranslatePoint(new Point(0,0),comparison).X<addition.TranslatePoint(new Point(0,0),comparison).X,
            "small deletions and additions are highlighted in their own columns");
        var unchanged=Tree(comparison).OfType<Expander>().Single();
        Check(!unchanged.IsExpanded&&Convert.ToString(unchanged.Header)=="展开 1 段未修改内容",
            "unchanged paragraphs are collapsed by default");
        unchanged.IsExpanded=true;Pump();
        Check(Tree(unchanged).OfType<TextBlock>().Count(p=>p.Text=="抄送办公室，便于存档。")==2,
            "expanding unchanged context shows both aligned columns");
        var selector=Tree(window).OfType<ComboBox>().Single(c=>AutomationProperties.GetName(c)=="修改对照方式");
        selector.SelectedItem="修改前";Pump();
        var viewer=Tree(window).OfType<FlowDocumentScrollViewer>().Single();
        string displayed=TextRules.Newlines(new TextRange(viewer.Document.ContentStart,viewer.Document.ContentEnd).Text).TrimEnd('\n');
        Check(displayed==handEdit,"before view shows the complete previous draft");
        selector.SelectedItem="修改后";Pump();
        viewer=Tree(window).OfType<FlowDocumentScrollViewer>().Single();
        displayed=TextRules.Newlines(new TextRange(viewer.Document.ContentStart,viewer.Document.ContentEnd).Text).TrimEnd('\n');
        Check(displayed==last.After,"after view shows the captured result without later manual edits");
        tabs.SelectedIndex=0;Pump();
        Call(window,"SaveCurrent");
        Check(repo.Load(saved.Id).Draft==saved.Draft&&repo.Load(saved.Id).LastPolish.After==last.After,
            "switching comparison views leaves the editable draft and saved snapshot intact");
        selector.SelectedItem="并排对照";tabs.SelectedIndex=1;Pump();
        Save(window,Path.Combine(root,"连续润色增删对照.png"));
    }
    [STAThread] static void Main(string[] args) { try { Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);var app=new Installation(Path.GetFullPath(args[1]));var repo=new Repository(Path.Combine(root,"data"));repo.SaveOptions(new UserOptions { Notify=false });System.Windows.Media.RenderOptions.ProcessRenderMode=System.Windows.Interop.RenderMode.SoftwareOnly;var application=new Application { ShutdownMode=ShutdownMode.OnExplicitShutdown };
        var task=repo.NewTask("表格分析");var attachment=new Attachment { Name="参考样例.csv",PlainText="001,1200",Sheets=new List<WorkbookSheet>{new WorkbookSheet { Title="表一",Cells=new List<List<string>>{new List<string>{"编号","金额"},new List<string>{"001","1200"}} },new WorkbookSheet { Title="表二",Cells=new List<List<string>>{new List<string>{"编号","金额"},new List<string>{"002","800"}} }} };task.Attachments.Add(attachment);repo.Save(task);
        var window=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };window.Show();Call(window,"OpenPage","表格分析",task);Pump();
        var grid=Tree(window).OfType<DataGrid>().First();var replacement=JsonText.Copy(task);window.GetType().GetField("active",BindingFlags.Instance|BindingFlags.NonPublic).SetValue(window,replacement);
        var old=(Attachment)grid.Items[0];old.UseAsReference=true;old.ReferenceExcerpt="选定金额1200";Call(window,"SaveCurrent");Check(repo.Load(task.Id).Attachments[0].UseAsReference&&repo.Load(task.Id).Attachments[0].ReferenceExcerpt=="选定金额1200","reference edits persist after task snapshot replacement");grid.Items.Refresh();Save(window,Path.Combine(root,"参考列表.png"));
        var dialog=new ReferenceWindow(attachment) { Left=-1800,Top=0,ShowInTaskbar=false };dialog.Show();Pump();var grids=Tree(dialog).OfType<DataGrid>().ToList();
        // Tab content is virtualized; inspect the public content objects explicitly.
        var tabs=Tree(dialog).OfType<TabControl>().First();var first=(DataGrid)((TabItem)tabs.Items[0]).Content;var second=(DataGrid)((TabItem)tabs.Items[1]).Content;
        first.SelectedCells.Add(new DataGridCellInfo(first.Items[1],first.Columns[0]));first.SelectedCells.Add(new DataGridCellInfo(first.Items[1],first.Columns[1]));tabs.SelectedIndex=1;Pump();second.SelectedCells.Add(new DataGridCellInfo(second.Items[1],second.Columns[0]));second.SelectedCells.Add(new DataGridCellInfo(second.Items[1],second.Columns[1]));Click(dialog,"加入各表所选单元格");
        Check(dialog.Excerpt.Contains("表一!B2=1200")&&dialog.Excerpt.Contains("表二!B2=800")&&dialog.Excerpt.Contains("金额"),"cross-sheet reference selection accumulates with headers");string once=dialog.Excerpt;Click(dialog,"加入各表所选单元格");Check(dialog.Excerpt==once,"repeated add keeps selection stable");Check(Convert.ToString(Tree(dialog).OfType<ComboBox>().First(b=>b.Items.Contains("表一")).SelectedItem)=="表二","active sheet and range selector stay synchronized");Save(dialog,Path.Combine(root,"多表参考设置.png"));Click(dialog,"清空选区");first.Columns[1].DisplayIndex=0;Click(dialog,"加入各表所选单元格");Check(dialog.Excerpt.Contains("表一!B2=1200")&&!dialog.Excerpt.Contains("表一!A2=1200"),"column reordering preserves original cell coordinates");dialog.Close();
        var document=new ReferenceWindow(new Attachment { Name="参考文档.txt",PlainText="不选的内容甲。\n需要引用的批准金额1200元。\n不选的内容乙。" }) { Left=-1800,Top=0,ShowInTaskbar=false };document.Show();Pump();var source=Tree(document).OfType<TextBox>().First(t=>t.IsReadOnly);int position=source.Text.IndexOf("需要引用",StringComparison.Ordinal);source.Select(position,"需要引用的批准金额1200元。".Length);Click(document,"加入选中文字");Check(document.Excerpt.Contains("1200")&&!document.Excerpt.Contains("不选的内容"),"document text selection excludes unselected paragraphs");Save(document,Path.Combine(root,"文档参考设置.png"));document.Close();
        Call(window,"OpenPage","文本撰写",null);Pump();var formats=Tree(window).OfType<ComboBox>().First(b=>b.Items.Contains("PPTX"));formats.SelectedItem="PPTX";Pump();var boxes=Tree(window).OfType<TextBox>().ToList();var words=boxes.First(b=>b.Width==100);var pages=boxes.First(b=>b.Width==90);Check(!words.IsEnabled&&pages.IsEnabled,"format change immediately enables slide page count only");Check(Tree(window).OfType<TextBlock>().Any(t=>t.Text.Contains("由模型根据主题和资料自主规划"))&&!Tree(window).OfType<TextBlock>().Any(t=>t.Text.Contains("自动生成6页")),"model-planned page guidance replaces fixed default");Save(window,Path.Combine(root,"PPT撰写.png"));
        Call(window,"OpenPage","文件检查",null);Pump();
        var start=Tree(window).OfType<Button>().First(b=>Equals(b.Content,"开始检查"));
        Check(!start.IsEnabled&&Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"添加文件")),"empty review makes import available and waits for required inputs");
        Save(window,Path.Combine(root,"跨文件检查.png"));
        window.Width=1024;window.Height=720;Pump();
        var startPoint=start.TranslatePoint(new Point(0,0),window);
        Check(start.IsVisible&&startPoint.Y>=0&&startPoint.Y+start.ActualHeight<window.ActualHeight,"start stays within the compact window without scrolling");
        Save(window,Path.Combine(root,"窄窗口.png"));
        window.Width=1320;window.Height=860;Pump();
        var ready=repo.NewTask("文件检查");
        string approval=Path.Combine(root,"A批准.csv"),payment=Path.Combine(root,"B执行.csv");
        File.WriteAllText(approval,"订单编号,批准金额\n001,1200",Encoding.UTF8);
        File.WriteAllText(payment,"订单编号,实付金额\n001,1500",Encoding.UTF8);
        var reader=new DocumentInput(app,repo);
        ready.Attachments.Add(reader.Read(approval,System.Threading.CancellationToken.None));
        ready.Attachments.Add(reader.Read(payment,System.Threading.CancellationToken.None));
        ready.Attachments[0].IncludeInCheck=false;
        ready.Attachments[0].UseAsReference=true;
        ready.Request="按订单编号核对批准金额与实付金额。";
        Call(window,"OpenPage","文件检查",ready);Pump();
        Check(Tree(window).OfType<TextBlock>().Any(t=>t.IsVisible&&t.Text.Contains("多个检查文件可联合核对")),"file-check page explains cross-file matching");
        var scopes=Tree(window).OfType<TextBlock>().Where(t=>t.IsVisible).Select(t=>t.Text).ToList();
        Check(scopes.Contains("全文")&&scopes.Contains("—"),"reference scope only applies to files used as an authority");
        Save(window,Path.Combine(root,"待检查.png"));
        var reviewGrid=Tree(window).OfType<DataGrid>().First();
        reviewGrid.SelectAll();Pump();
        ((MenuItem)reviewGrid.ContextMenu.Items[0]).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Check(ready.Attachments.All(file=>file.UseAsReference),"selected files can still be assigned a reference role in bulk");
        ready.Attachments[1].UseAsReference=false;
        reviewGrid.Items.Refresh();Pump();
        var checks=Tree(window).OfType<CheckBox>().Where(b=>AutomationProperties.GetName(b)=="待检查").ToList();
        var targetCheck=checks.Single(b=>((Attachment)b.DataContext).Name=="B执行.csv");
        Call(targetCheck,"OnClick");Pump();
        start=Tree(window).OfType<Button>().First(b=>Equals(b.Content,"开始检查"));
        Check(!start.IsEnabled&&!ready.Attachments[1].IncludeInCheck,"turning off the last target disables the review action");
        targetCheck=Tree(window).OfType<CheckBox>().Single(b=>AutomationProperties.GetName(b)=="待检查"&&((Attachment)b.DataContext).Name=="B执行.csv");
        Call(targetCheck,"OnClick");Pump();Call(window,"SaveCurrent");
        Check(start.IsEnabled&&repo.Load(ready.Id).Attachments[1].IncludeInCheck,"turning the target back on enables review and persists through save");
        if(!File.Exists(app.ModelPath(repo.Options()))) {
            System.Threading.SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(window.Dispatcher));
            Click(window,"开始检查");
            var timeout=DateTime.UtcNow.AddSeconds(8);
            while((bool)Field(window,"busy")&&DateTime.UtcNow<timeout) { System.Threading.Thread.Sleep(15);Pump(); }
            Check(!(bool)Field(window,"busy")&&start.IsEnabled&&Tree(window).OfType<TextBlock>().Any(t=>t.IsVisible&&t.Text.Contains("本地模型缺失")),"missing model is reported inline and the user can retry");
        }
        var hints=Tree(window).OfType<Expander>().First(e=>Equals(e.Header,"常用检查要求"));
        hints.IsExpanded=true;Pump();
        Check(Tree(window).OfType<Button>().Any(b=>Equals(b.Content,"跨文件核对"))&&Tree(window).OfType<Button>().Any(b=>Equals(b.Content,"按相同编号匹配")),"common requests still offer cross-file matching prompts");
        ready=repo.Load(ready.Id);
        ready.Draft="# 采购付款核对\n\n## 订单 001 · 实付超出 300 元\n批准 1200 元，实付 1500 元。\n依据：A批准.csv B2；B执行.csv B3。";
        Call(window,"OpenPage","文件检查",ready);Pump();
        Check(((TextBlock)Field(window,"status")).Text=="就绪","opening another task clears status from the last operation");
        var reportView=Tree(window).OfType<FlowDocumentScrollViewer>().Single(v=>v.IsVisible);
        var reportText=new TextRange(reportView.Document.ContentStart,reportView.Document.ContentEnd).Text;
        Check(reportText.Contains("订单 001")&&!reportText.Contains("##")&&Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"导出报告")),"report opens as a readable document with export available");
        Save(window,Path.Combine(root,"检查报告.png"));
        Click(window,"编辑报告");
        var reportEditor=Tree(window).OfType<TextBox>().Single(t=>AutomationProperties.GetName(t)=="编辑检查报告");
        reportEditor.AppendText("\n已人工复核。");Click(window,"查看报告");Call(window,"SaveCurrent");
        Check(repo.Load(ready.Id).Draft.Contains("已人工复核。")&&new TextRange(reportView.Document.ContentStart,reportView.Document.ContentEnd).Text.Contains("已人工复核。"),"manual report edits persist and update the reading view");

        var paymentTask=repo.NewTask("文件检查");
        var paymentReader=new DocumentInput(app,repo);
        paymentTask.Attachments.Add(paymentReader.Read(Path.Combine(root,"examples","批准单.docx"),System.Threading.CancellationToken.None));
        paymentTask.Attachments.Add(paymentReader.Read(Path.Combine(root,"examples","付款明细.xlsx"),System.Threading.CancellationToken.None));
        Call(window,"OpenPage","文件检查",paymentTask);Pump();
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"核对付款")),"file-check page exposes deterministic payment action");
        System.Threading.SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(window.Dispatcher));
        Click(window,"核对付款");
        var paymentTimeout=DateTime.UtcNow.AddSeconds(8);
        while((bool)Field(window,"busy")&&DateTime.UtcNow<paymentTimeout) { System.Threading.Thread.Sleep(15);Pump(); }
        var savedPayment=repo.Load(paymentTask.Id);
        Check(!(bool)Field(window,"busy")&&savedPayment.PaymentCheck!=null&&!savedPayment.PaymentCheck.Passed&&savedPayment.PaymentCheck.Judgments.Single(j=>j.Rule=="金额一致性").Difference==300m&&savedPayment.ModelStartedAt=="","payment click works without request text or model runtime and saves structured result");
        Check(savedPayment.Events.Last().Action=="付款核对"&&savedPayment.Draft.Contains("300")&&savedPayment.Draft.Contains("付款日期早于批准日期"),"payment report and action appear in task history");
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"导出报告")),"payment report uses the existing export controls");
        var paymentReportBefore=repo.Load(paymentTask.Id).Draft;
        Action<Window,string> modalClick=(targetWindow,name)=>Tree(targetWindow).OfType<Button>().Single(b=>AutomationProperties.GetName(b)==name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        var lifecycleTimer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(80) };bool lifecycleDone=false;string lifecycleError="";
        lifecycleTimer.Tick+=(s,e)=>{if(lifecycleDone)return;var statementDialog=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.IsVisible&&w.Title=="生成情况说明");if(statementDialog==null)return;lifecycleDone=true;lifecycleTimer.Stop();try{
            var statementChecks=Tree(statementDialog).OfType<CheckBox>().ToList();var amountBox=statementChecks.Single(b=>AutomationProperties.GetName(b)=="选择发现：金额一致性");var dateBox=statementChecks.Single(b=>AutomationProperties.GetName(b)=="选择发现：付款日期");var statementEditor=Tree(statementDialog).OfType<TextBox>().Single(b=>AutomationProperties.GetName(b)=="情况说明正文");
            amountBox.IsChecked=true;modalClick(statementDialog,"生成情况说明草稿");
            Check(statementEditor.Text.Contains("1200.00")&&statementEditor.Text.Contains("1500")&&statementEditor.Text.Contains("300")&&statementEditor.Text.Contains("段落2")&&statementEditor.Text.Contains("C2")&&!statementEditor.Text.Contains("2026-10-14"),"statement UI generates amount-only draft with exact evidence");
            statementEditor.AppendText("\n人工编辑版本一。");modalClick(statementDialog,"保存为新版本");
            dateBox.IsChecked=true;modalClick(statementDialog,"生成情况说明草稿");Check(statementEditor.Text.Contains("2026-10-14")&&statementEditor.Text.Contains("2026-10-15")&&statementEditor.Text.Contains("A2")&&statementEditor.Text.Contains("段落3"),"statement UI keeps date and amount evidence when both are selected");modalClick(statementDialog,"保存为新版本");
            dateBox.IsChecked=false;modalClick(statementDialog,"整理成三点");Check(statementEditor.Text.Contains("一、核对对象")&&statementEditor.Text.Contains("二、核对发现")&&statementEditor.Text.Contains("三、原文出处")&&statementEditor.Text.Contains("2026-10-14"),"three-point UI revision uses saved selection even after checkboxes change");modalClick(statementDialog,"保存为新版本");
            modalClick(statementDialog,"关闭");
        }catch(Exception ex){lifecycleError=ex.ToString();statementDialog.Hide();}};
        lifecycleTimer.Start();Click(window,"生成情况说明");lifecycleTimer.Stop();
        if(lifecycleError.Length>0)throw new Exception("statement lifecycle failed: "+lifecycleError);
        var statementHistory=repo.Load(paymentTask.Id);
        Check(statementHistory.PaymentStatements.Count==3&&statementHistory.PaymentStatements[0].Text.Contains("人工编辑版本一")&&statementHistory.PaymentStatements[0].Findings.Count==1&&statementHistory.PaymentStatements[1].Findings.Count==2&&statementHistory.PaymentStatements[2].Text.Contains("三、原文出处"),"statement UI saves edited versions independently with source snapshots");
        Check(statementHistory.Draft==paymentReportBefore,"statement UI does not change the original payment report");
        Call(window,"OpenPage","文件检查",repo.Load(paymentTask.Id));Pump();
        var reopenTimer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(80) };bool reopenDone=false;string reopenError="";
        reopenTimer.Tick+=(s,e)=>{if(reopenDone)return;var statementDialog=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.IsVisible&&w.Title=="生成情况说明");if(statementDialog==null)return;reopenDone=true;reopenTimer.Stop();try{var selector=Tree(statementDialog).OfType<ComboBox>().Single(b=>AutomationProperties.GetName(b)=="已保存版本");var initialVersion=selector.Items.Cast<PaymentStatementVersion>().First();selector.SelectedItem=initialVersion;Pump();var statementEditor=Tree(statementDialog).OfType<TextBox>().Single(b=>AutomationProperties.GetName(b)=="情况说明正文");Check(statementEditor.Text.Contains("人工编辑版本一")&&!statementEditor.Text.Contains("2026-10-14"),"statement version selector reopens its original saved text and facts");Tree(statementDialog).OfType<Button>().Single(b=>AutomationProperties.GetName(b)=="关闭").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));}catch(Exception ex){reopenError=ex.ToString();statementDialog.Hide();}};
        reopenTimer.Start();Click(window,"生成情况说明");reopenTimer.Stop();if(reopenError.Length>0)throw new Exception("statement reopen failed: "+reopenError);

        var handoff=new OfficeTask { Title="11 月采购付款核对",Feature="文件检查",Request="带上历史要求继续处理。",Draft="# 本月付款\n核对订单001。" };
        repo.Save(handoff);
        string[] sampleTitles={"部门支出汇总","采购例会纪要","报销明细复核","月度工作简报","物料出入库统计","供应商沟通记录","项目费用核对","阶段汇报提纲"};
        for(int i=0;i<32;i++) {
            var sample=new OfficeTask { Title=sampleTitles[i%sampleTitles.Length]+" · 第 "+(i/sampleTitles.Length+1)+" 期",
                Feature=i%2==0?"表格分析":"文本撰写",CreatedAt=DateTime.Now.AddMinutes(-12*(i+1)).ToString("yyyy-MM-dd HH:mm:ss") };
            if(i%3==0)repo.Record(sample,"处理任务","","样例记录","完成");else repo.Save(sample);
        }
        var tasksButton=Tree(window).OfType<Button>().Single(b=>AutomationProperties.GetName(b)=="全部任务");
        tasksButton.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump();
        var tasks=Tree(window).OfType<DataGrid>().Single(g=>AutomationProperties.GetName(g)=="任务列表");
        Check(tasks.Items.Count>=33&&ScrollViewer.GetVerticalScrollBarVisibility(tasks)!=ScrollBarVisibility.Disabled,"task list supports scrolling through many local tasks");
        tasks.SelectedItem=tasks.Items.Cast<HistoryRow>().Single(row=>row.Id==handoff.Id);tasks.ScrollIntoView(tasks.SelectedItem);Pump();
        Save(window,Path.Combine(root,"全部任务.png"));
        window.Width=820;window.Height=620;Pump();
        var narrowResume=Tree(window).OfType<Button>().Single(b=>Equals(b.Content,"继续任务"));
        var resumePoint=narrowResume.TranslatePoint(new Point(0,0),window);
        Check(tasks.ActualHeight>100&&resumePoint.Y>0&&resumePoint.Y+narrowResume.ActualHeight<window.ActualHeight,"compact task view keeps a visible list and task continuation");
        Save(window,Path.Combine(root,"全部任务窄窗.png"));
        window.Width=1320;window.Height=860;Pump();
        var taskType=Tree(window).OfType<ComboBox>().Single(b=>AutomationProperties.GetName(b)=="筛选任务类型");
        taskType.IsDropDownOpen=true;Pump();
        var popup=(System.Windows.Controls.Primitives.Popup)taskType.Template.FindName("PART_Popup",taskType);
        Check(popup!=null&&popup.IsOpen,"task type filter opens its drop-down");
        taskType.IsDropDownOpen=false;taskType.SelectedItem="文本撰写";Pump();
        Check(tasks.Items.Count>=16&&tasks.Items.Cast<HistoryRow>().All(row=>row.Feature=="文本撰写"),"task type filter shows only matching tasks");
        var taskSearch=Tree(window).OfType<TextBox>().Single(b=>AutomationProperties.GetName(b)=="搜索任务");
        taskSearch.Text="采购付款";Pump();
        Check(tasks.Items.Count==0,"search and type filtering combine");
        taskType.SelectedItem="所有类型";Pump();
        tasks.SelectedItem=tasks.Items[0];Pump();
        var taskDetails=Tree(window).OfType<FlowDocumentScrollViewer>().Single(viewer=>viewer.IsVisible).Document;
        var taskDetailsText=new TextRange(taskDetails.ContentStart,taskDetails.ContentEnd).Text;
        Check(tasks.Items.Count==1&&taskDetailsText.Contains(handoff.Request)&&taskDetailsText.Contains("本月付款")&&!taskDetailsText.Contains("# 本月付款"),"search finds the saved task and exposes its formatted details");
        Click(window,"继续任务");
        Check(((OfficeTask)Field(window,"active")).Id==handoff.Id,"continue reopens the original task with its saved data");
        CheckPolishing(window,repo,app,root);
        CheckSettings(window,repo,root);
        CheckTableOcr(window,root);
        window.Close();application.Shutdown();File.WriteAllText(Path.Combine(root,"ui-result.txt"),"PASS "+count+" UI regressions",Encoding.UTF8);Console.WriteLine("PASS ALL "+count);
    }
}
