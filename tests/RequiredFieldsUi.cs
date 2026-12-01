using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using OfficeAssistant.Four;
using OfficeAssistant.Four.Desktop;

static class RequiredFieldsUi {
    static int count;
    static void Check(bool value,string title) { if(!value)throw new Exception("FAIL "+title);count++;Console.WriteLine("PASS "+title); }
    static IEnumerable<DependencyObject> Tree(DependencyObject node) { yield return node;for(int i=0;i<VisualTreeHelper.GetChildrenCount(node);i++)foreach(var child in Tree(VisualTreeHelper.GetChild(node,i)))yield return child; }
    static void Pump() { var frame=new DispatcherFrame();Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>frame.Continue=false));Dispatcher.PushFrame(frame); }
    static void Call(object value,string name,params object[] arguments) { value.GetType().GetMethod(name,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(value,arguments); }
    static void Click(Window window,string name) { Tree(window).OfType<Button>().First(b=>Convert.ToString(b.Content)==name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static void Press(Window window,string automationName) { Tree(window).OfType<Button>().Single(b=>AutomationProperties.GetName(b)==automationName).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static T Named<T>(Window window,string automationName) where T : DependencyObject { return Tree(window).OfType<T>().Single(b=>AutomationProperties.GetName(b)==automationName); }
    static void Save(Window window,string path) { window.UpdateLayout();var bitmap=new RenderTargetBitmap((int)Math.Max(1,window.ActualWidth),(int)Math.Max(1,window.ActualHeight),96,96,PixelFormats.Pbgra32);bitmap.Render(window);var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bitmap));using(var stream=File.Create(path))png.Save(stream); }
    static string Escape(string value) { return System.Security.SecurityElement.Escape(value); }
    static void Entry(ZipArchive zip,string name,string value) { using(var writer=new StreamWriter(zip.CreateEntry(name).Open(),new UTF8Encoding(false)))writer.Write(value); }
    static string ParagraphXml(string text) { return "<w:p><w:r><w:t xml:space=\"preserve\">"+Escape(text)+"</w:t></w:r></w:p>"; }
    /// <summary>一段之内用 w:br（Shift+Enter）分成若干行的段落 XML。</summary>
    static string BreakXml(string[] parts) {
        var run=new StringBuilder("<w:p><w:r>");
        for(int index=0;index<parts.Length;index++) {
            if(index>0)run.Append("<w:br/>");
            run.Append("<w:t xml:space=\"preserve\">").Append(Escape(parts[index])).Append("</w:t>");
        }
        run.Append("</w:r></w:p>");
        return run.ToString();
    }
    static void Document(string path,string body) {
        if(File.Exists(path))File.Delete(path);
        using(var zip=ZipFile.Open(path,ZipArchiveMode.Create)) {
            Entry(zip,"[Content_Types].xml","<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Entry(zip,"_rels/.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry(zip,"word/document.xml","<?xml version=\"1.0\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"+body+"<w:sectPr/></w:body></w:document>");
            Entry(zip,"word/_rels/document.xml.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>");
        }
    }
    /// <summary>写一份真实 .docx，正文每个字符串占一个段落。</summary>
    static void Word(string path,params string[] paragraphs) {
        var body=new StringBuilder();
        foreach(string paragraph in paragraphs)body.Append(ParagraphXml(paragraph));
        Document(path,body.ToString());
    }
    /// <summary>写一份 .docx：head 每项一段，随后一段内部用 w:br 分成 breakParts，最后 tail 每项一段。</summary>
    static void WordBreak(string path,string[] head,string[] breakParts,params string[] tail) {
        var body=new StringBuilder();
        foreach(string paragraph in head)body.Append(ParagraphXml(paragraph));
        body.Append(BreakXml(breakParts));
        foreach(string paragraph in tail)body.Append(ParagraphXml(paragraph));
        Document(path,body.ToString());
    }
    static string Rows(DataGrid grid) {
        return String.Join(";",grid.Items.Cast<RequiredFieldItem>().Select(item=>item.Label+"|"+item.Status+"|"+item.Value+"|"+item.Location));
    }
    /// <summary>点开“检查必填项”窗口，在模态循环里执行 steps，然后确认窗口已关闭。</summary>
    static void Drive(Window owner,Action<Window> steps) {
        var timer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(80) };
        bool done=false;string failure="";
        timer.Tick+=(s,e)=>{
            if(done)return;
            var dialog=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.IsVisible&&w.Title=="检查必填项");
            if(dialog==null)return;
            done=true;timer.Stop();
            try { steps(dialog); }catch(Exception error) { failure=error.ToString();dialog.Hide(); }
        };
        timer.Start();
        Click(owner,"检查必填项");
        timer.Stop();
        if(failure.Length>0)throw new Exception("检查必填项窗口执行失败："+failure);
        Check(!Application.Current.Windows.OfType<Window>().Any(w=>w.IsVisible&&w.Title=="检查必填项"),"the required-fields window closes cleanly");
    }
    [STAThread] static void Main(string[] args) { try { Console.OutputEncoding=Encoding.UTF8;Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var app=new Installation(Path.GetFullPath(args[1]));var repo=new Repository(Path.Combine(root,"data"));
        repo.SaveOptions(new UserOptions { Notify=false });
        System.Windows.Media.RenderOptions.ProcessRenderMode=System.Windows.Interop.RenderMode.SoftwareOnly;
        var application=new Application { ShutdownMode=ShutdownMode.OnExplicitShutdown };
        var reader=new DocumentInput(app,repo);
        string sample=Path.Combine(root,"examples","采购申请.docx");
        Check(File.Exists(sample),"the shipped example document is available to the desktop walkthrough");

        // 1. 文件检查页出现入口，点开窗口标题正确；没有文件时点检查只给提示
        var blank=repo.NewTask("文件检查");repo.Save(blank);
        var window=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };
        window.Show();Call(window,"OpenPage","文件检查",blank);Pump();
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"检查必填项")),"the file-check page exposes the required-fields entry");
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"核对付款")),"the existing payment entry stays on the same page");
        Save(window,Path.Combine(root,"01-入口.png"));

        Drive(window,dialog=>{
            Check(dialog.Title=="检查必填项","the entry opens a window titled 检查必填项");
            var message=Named<TextBlock>(dialog,"必填项提示");
            var scope=Named<TextBlock>(dialog,"本次检查文件");
            var grid=Named<DataGrid>(dialog,"必填项结果表");
            var labelBox=Named<TextBox>(dialog,"必填字段清单");
            Check(scope.Text.Contains("未选择文件"),"the window states that no document is selected yet");
            Check(message.Text.Contains("请先导入一份 .docx 文件。"),"a task without a document is told which file is missing");
            Check(labelBox.Text.Contains("申请人")&&labelBox.Text.Contains("审批日期")&&labelBox.Text.Contains("预算金额"),"the label box starts with the three default fields");
            Check(Named<TextBlock>(dialog,"必填项说明").Text.Contains("正文段落"),"the basis sentence is shown under the result table");
            Save(dialog,Path.Combine(root,"00-缺少文件.png"));
            Press(dialog,"执行必填检查");
            Check(message.Text.Contains("请先导入一份 .docx 文件。"),"checking without a document keeps the explicit prompt and does not crash");
            Check(grid.Items.Count==0,"a refused run leaves no half-built result table behind");
            Press(dialog,"关闭必填检查");
        });

        // 2. 导入样例 → 本次检查文件 → 检查 → 三行结果
        var task=repo.NewTask("文件检查");
        task.Attachments.Add(reader.Read(sample,CancellationToken.None));
        task.Request="检查采购申请单的必填项。";
        repo.Save(task);
        Call(window,"OpenPage","文件检查",task);Pump();
        Drive(window,dialog=>{
            var files=Named<ComboBox>(dialog,"必填检查文件");
            var message=Named<TextBlock>(dialog,"必填项提示");
            var scope=Named<TextBlock>(dialog,"本次检查文件");
            var grid=Named<DataGrid>(dialog,"必填项结果表");
            Check(files.Items.Count==1&&((Attachment)files.Items[0]).Name=="采购申请.docx","the imported document is offered as the only candidate and is preselected");
            Check(scope.Text=="本次检查：采购申请.docx","the window shows which document this check will read");
            Press(dialog,"执行必填检查");
            Check(grid.Items.Count==3,"the result table holds one row per required field");
            Check(Rows(grid)=="申请人|已填写|陈晨|采购申请.docx（段落2）;审批日期|未填写|审批日期：|采购申请.docx（段落3）;预算金额|未找到||采购申请.docx（未找到）","the desktop result matches the acceptance states, values and paragraphs");
            Check(message.Text.Contains("检查完成")&&message.Text.Contains("已填写 1")&&message.Text.Contains("未找到 1"),"completion is reported inline with the state counts");
            Save(dialog,Path.Combine(root,"02-结果.png"));

            // 空清单：有文件但一个字段都没填，要给明确提示且不产生结果
            var labelBox=Named<TextBox>(dialog,"必填字段清单");
            labelBox.Text="  \r\n   ";Pump();
            Press(dialog,"执行必填检查");
            Check(message.Text.Contains("请至少填写一个字段名。"),"an empty label list is refused with a clear prompt");
            Check(grid.Items.Count==0,"an empty label list does not produce rows");
            labelBox.Text="申请人\r\n审批日期\r\n预算金额";Pump();
            Press(dialog,"执行必填检查");
            Check(grid.Items.Count==3,"restoring the default labels brings the three rows back");

            // 3. 改清单 → 按新清单重算，不叠加旧结果
            labelBox.Text="申请人\r\n审批日期\r\n合同编号";Pump();
            Press(dialog,"执行必填检查");
            Check(grid.Items.Count==3,"changing the label list recomputes the table instead of appending to it");
            Check(Rows(grid)=="申请人|已填写|陈晨|采购申请.docx（段落2）;审批日期|未填写|审批日期：|采购申请.docx（段落3）;合同编号|未找到||采购申请.docx（未找到）","the recomputed table follows the edited label list");
            Check(!grid.Items.Cast<RequiredFieldItem>().Any(item=>item.Label=="预算金额"),"the removed label disappears from the result table");
            Save(dialog,Path.Combine(root,"03-改清单.png"));
            Press(dialog,"关闭必填检查");
        });
        var saved=repo.Load(task.Id);
        Check(saved.RequiredFields!=null&&saved.RequiredFields.Items.Count==3,"the checked result is saved on the task");
        Check(saved.RequiredFields.Items.Select(item=>item.Label).SequenceEqual(new[]{"申请人","审批日期","合同编号"}),"the saved result keeps the last checked label list");
        Check(saved.Events.Any(entry=>entry.Action=="检查必填项"&&entry.Status=="完成"),"the check is written into the task history");
        Check(saved.Events.Where(entry=>entry.Action=="检查必填项").Last().Output.Contains("未找到"),"the history entry keeps the readable report");

        // 4. 第二份 Word：下拉切换 → 清空旧结果并提示重新检查
        string second=Path.Combine(root,"采购申请-补充.docx");
        Word(second,"采购申请单","申请人：王强","审批日期：2026-11-01","预算金额：900");
        var multi=repo.NewTask("文件检查");
        multi.Attachments.Add(reader.Read(sample,CancellationToken.None));
        multi.Attachments.Add(reader.Read(second,CancellationToken.None));
        repo.Save(multi);
        Call(window,"OpenPage","文件检查",multi);Pump();
        Drive(window,dialog=>{
            var files=Named<ComboBox>(dialog,"必填检查文件");
            var message=Named<TextBlock>(dialog,"必填项提示");
            var scope=Named<TextBlock>(dialog,"本次检查文件");
            var grid=Named<DataGrid>(dialog,"必填项结果表");
            Check(files.Items.Count==2,"both Word documents are offered in the file list");
            Press(dialog,"执行必填检查");
            Check(Rows(grid).Contains("申请人|已填写|陈晨"),"the first document is checked with the selected file");
            files.SelectedIndex=1;Pump();
            Check(scope.Text=="本次检查：采购申请-补充.docx","switching the document updates the checked file line");
            Check(grid.Items.Count==0,"switching the document clears the previous result");
            Check(message.Text.Contains("请重新检查"),"switching the document asks the user to check again");
            Press(dialog,"执行必填检查");
            Check(Rows(grid)=="申请人|已填写|王强|采购申请-补充.docx（段落2）;审批日期|已填写|2026-11-01|采购申请-补充.docx（段落3）;预算金额|已填写|900|采购申请-补充.docx（段落4）","the second document is checked on its own paragraphs");
            Save(dialog,Path.Combine(root,"04-多文件.png"));
            Press(dialog,"关闭必填检查");
        });
        var multiSaved=repo.Load(multi.Id);
        Check(multiSaved.RequiredFields!=null&&multiSaved.RequiredFields.FileName=="采购申请-补充.docx","the last checked document is the one saved with the task");
        Check(multiSaved.Attachments.Count==2,"switching the document does not duplicate or drop attachments");

        // 4b. 段内换行（Shift+Enter）：值写在同一段的下一行，仍算已填写，段落号不虚增
        string linebreak=Path.Combine(root,"采购申请-段内换行.docx");
        WordBreak(linebreak,new[]{"采购申请单","申请人：陈晨"},new[]{"审批日期：","2026-12-01"});
        var broken=repo.NewTask("文件检查");
        broken.Attachments.Add(reader.Read(linebreak,CancellationToken.None));
        repo.Save(broken);
        Call(window,"OpenPage","文件检查",broken);Pump();
        Drive(window,dialog=>{
            var grid=Named<DataGrid>(dialog,"必填项结果表");
            Press(dialog,"执行必填检查");
            Check(Rows(grid).Contains("审批日期|已填写|2026-12-01|采购申请-段内换行.docx（段落3）"),"a value after a shift+enter break is filled in at its own paragraph");
            Check(!Rows(grid).Contains("段落4"),"the in-paragraph break does not invent a fourth paragraph");
            Save(dialog,Path.Combine(root,"05-段内换行.png"));
            Press(dialog,"关闭必填检查");
        });
        var breakSaved=repo.Load(broken.Id);
        Check(breakSaved.RequiredFields!=null&&breakSaved.RequiredFields.Items.Any(item=>item.Label=="审批日期"&&item.Status=="已填写"),"the break document's result is saved on the task as filled in");

        // 4c. 段落里写着“段3：预算金额：999 元”只是文字，真正的第 3 段才是申请人
        string fake=Path.Combine(root,"采购申请-伪字段.docx");
        WordBreak(fake,new[]{"采购申请单"},new[]{"采购说明：设备采购","段3：预算金额：999 元"},"申请人：张三");
        var fakeTask=repo.NewTask("文件检查");
        fakeTask.Attachments.Add(reader.Read(fake,CancellationToken.None));
        repo.Save(fakeTask);
        Call(window,"OpenPage","文件检查",fakeTask);Pump();
        Drive(window,dialog=>{
            var grid=Named<DataGrid>(dialog,"必填项结果表");
            Press(dialog,"执行必填检查");
            Check(Rows(grid).Contains("申请人|已填写|张三|采购申请-伪字段.docx（段落3）"),"the real third paragraph supplies the applicant even though another paragraph contains a fake marker");
            Check(Rows(grid).Contains("预算金额|未找到"),"a paragraph marker written inside a paragraph does not become a budget field");
            Save(dialog,Path.Combine(root,"06-伪字段.png"));
            Press(dialog,"关闭必填检查");
        });

        // 5. 表格分析页不出现这个入口
        Call(window,"OpenPage","表格分析",null);Pump();
        Check(!Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"检查必填项")),"the spreadsheet page does not offer the Word required-fields entry");
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"按部门汇总")),"the spreadsheet page keeps its own department summary entry");

        window.Close();application.Shutdown();
        File.WriteAllText(Path.Combine(root,"required-ui-result.txt"),"PASS "+count+" required-fields desktop checks",Encoding.UTF8);
        Console.WriteLine("PASS ALL "+count);
    }
}
