using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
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
    static void Save(Window window,string path) { window.UpdateLayout();var bitmap=new RenderTargetBitmap((int)window.ActualWidth,(int)window.ActualHeight,96,96,PixelFormats.Pbgra32);bitmap.Render(window);var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bitmap));using(var stream=File.Create(path))png.Save(stream); }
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
        Call(window,"OpenPage","文件检查",null);Pump();Check(Tree(window).OfType<TextBlock>().Any(t=>t.Text.Contains("多个检查文件可联合核对")),"file-check page explains cross-file matching");Check(Tree(window).OfType<Button>().Any(b=>Convert.ToString(b.Content)=="跨文件核对")&&Tree(window).OfType<Button>().Any(b=>Convert.ToString(b.Content)=="按相同编号匹配"),"file-check keywords expose matching and cross-file requirements");Save(window,Path.Combine(root,"跨文件检查.png"));
        window.Close();application.Shutdown();File.WriteAllText(Path.Combine(root,"ui-result.txt"),"PASS "+count+" UI regressions",Encoding.UTF8);Console.WriteLine("PASS ALL "+count);
    }
}
