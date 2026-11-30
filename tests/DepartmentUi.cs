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

static class DepartmentUi {
    static int count;
    static void Check(bool value,string title) { if(!value)throw new Exception("FAIL "+title);count++;Console.WriteLine("PASS "+title); }
    static IEnumerable<DependencyObject> Tree(DependencyObject node) { yield return node;for(int i=0;i<VisualTreeHelper.GetChildrenCount(node);i++)foreach(var child in Tree(VisualTreeHelper.GetChild(node,i)))yield return child; }
    static void Pump() { var frame=new DispatcherFrame();Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>frame.Continue=false));Dispatcher.PushFrame(frame); }
    static object Field(object value,string name) { return value.GetType().GetField(name,BindingFlags.Instance|BindingFlags.NonPublic).GetValue(value); }
    static void Call(object value,string name,params object[] arguments) { value.GetType().GetMethod(name,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(value,arguments); }
    static void Click(Window window,string name) { Tree(window).OfType<Button>().First(b=>Convert.ToString(b.Content)==name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static void Press(Window window,string automationName) { Tree(window).OfType<Button>().Single(b=>AutomationProperties.GetName(b)==automationName).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static T Named<T>(Window window,string automationName) where T : DependencyObject { return Tree(window).OfType<T>().Single(b=>AutomationProperties.GetName(b)==automationName); }
    static void Save(Window window,string path) { window.UpdateLayout();var bitmap=new RenderTargetBitmap((int)Math.Max(1,window.ActualWidth),(int)Math.Max(1,window.ActualHeight),96,96,PixelFormats.Pbgra32);bitmap.Render(window);var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bitmap));using(var stream=File.Create(path))png.Save(stream); }
    static string Cell(int row,int column) { return DocumentInput.ColumnName(column-1)+row; }
    static string Text(int row,int column,string value) { return "<c r=\""+Cell(row,column)+"\" t=\"inlineStr\"><is><t xml:space=\"preserve\">"+System.Security.SecurityElement.Escape(value)+"</t></is></c>"; }
    static string Number(int row,int column,string value) { return "<c r=\""+Cell(row,column)+"\"><v>"+value+"</v></c>"; }
    static string Row(int row,params string[] cells) { return "<row r=\""+row+"\">"+String.Concat(cells)+"</row>"; }
    static void Workbook(string path,string sheetName,IEnumerable<string> rows) {
        if(File.Exists(path))File.Delete(path);
        using(var zip=ZipFile.Open(path,ZipArchiveMode.Create)) {
            Entry(zip,"[Content_Types].xml","<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
            Entry(zip,"_rels/.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Entry(zip,"xl/workbook.xml","<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\""+System.Security.SecurityElement.Escape(sheetName)+"\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Entry(zip,"xl/_rels/workbook.xml.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            Entry(zip,"xl/worksheets/sheet1.xml","<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"+String.Concat(rows)+"</sheetData></worksheet>");
        }
    }
    static void Entry(ZipArchive zip,string name,string value) { using(var writer=new StreamWriter(zip.CreateEntry(name).Open(),new UTF8Encoding(false)))writer.Write(value); }
    static void SwappedWorkbook(string path) {
        var rows=new List<string> {
            Row(1,Text(1,1,"流水号"),Text(1,2,"部门"),Text(1,3,"实付金额")),
            Row(2,Text(2,1,"P001"),Text(2,2,"财务部"),Number(2,3,"1200.5")),
            Row(3,Text(3,1,"P002"),Text(3,2,"财务部"),Number(3,3,"800")),
            Row(4,Text(4,1,"P003"),Text(4,2,"财务部")),
            Row(5,Text(5,1,"P004"),Text(5,2,"行政部"),Number(5,3,"350")),
            Row(6,Text(6,1,"P005"),Text(6,2,"行政部"),Text(6,3,"待确认")),
            Row(7,Text(7,1,"P006"),Text(7,2," 行政部 "),Number(7,3,"-50")),
            Row(8,Text(8,1,"P007"),Number(8,3,"100")),
            Row(10,Text(10,1,"P008"),Text(10,2,"行政部"),Number(10,3,"0")),
            Row(11,Text(11,1,"P009"),Text(11,2,"采购部"))
        };
        Workbook(path,"部门付款",rows);
    }
    static void ReloadWorkbook(string path,string amount) {
        Workbook(path,"部门付款",new List<string> {
            Row(1,Text(1,1,"部门"),Text(1,2,"金额")),
            Row(2,Text(2,1,"财务部"),Number(2,2,amount))
        });
    }
    static string Drive(Window owner,Action<Window> steps) {
        var timer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(80) };
        bool done=false;string failure="";
        timer.Tick+=(s,e)=>{
            if(done)return;
            var dialog=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.IsVisible&&w.Title=="按部门汇总");
            if(dialog==null)return;
            done=true;timer.Stop();
            try { steps(dialog); }catch(Exception error) { failure=error.ToString();dialog.Hide(); }
        };
        timer.Start();
        Click(owner,"按部门汇总");
        timer.Stop();
        if(failure.Length>0)throw new Exception("按部门汇总窗口执行失败："+failure);
        Check(!Application.Current.Windows.OfType<Window>().Any(w=>w.IsVisible&&w.Title=="按部门汇总"),"the summary window closes cleanly");
        return failure;
    }
    static string Totals(DataGrid grid) {
        return String.Join(";",grid.Items.Cast<DepartmentTotal>().Select(total=>total.Department+"|"+total.Payments+"|"+total.AmountText));
    }
    static string Cells(DataGrid grid) {
        return String.Join(",",grid.Items.Cast<DepartmentAnomaly>().Select(item=>item.Cell));
    }
    [STAThread] static void Main(string[] args) { try { Console.OutputEncoding=Encoding.UTF8;Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var app=new Installation(Path.GetFullPath(args[1]));var repo=new Repository(Path.Combine(root,"data"));
        repo.SaveOptions(new UserOptions { Notify=false });
        System.Windows.Media.RenderOptions.ProcessRenderMode=System.Windows.Interop.RenderMode.SoftwareOnly;
        var application=new Application { ShutdownMode=ShutdownMode.OnExplicitShutdown };
        var reader=new DocumentInput(app,repo);
        string sample=Path.Combine(root,"examples","付款表.xlsx");
        Check(File.Exists(sample),"the shipped example workbook is available to the desktop walkthrough");

        var blank=repo.NewTask("表格分析");repo.Save(blank);
        var window=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };
        window.Show();Call(window,"OpenPage","表格分析",blank);Pump();
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"按部门汇总")),"spreadsheet analysis exposes the department summary entry");
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"开始检查")),"the existing review entry stays on the same page");
        Save(window,Path.Combine(root,"01-汇总入口.png"));

        Drive(window,dialog=>{
            var message=Named<TextBlock>(dialog,"汇总提示");
            Check(message.Text.Contains("缺少文件"),"a task without a workbook is told which file is missing");
            Save(dialog,Path.Combine(root,"02-缺少文件.png"));
            Press(dialog,"执行部门汇总");
            Check(message.Text.Contains("缺少文件"),"汇总 keeps the explicit missing-file prompt instead of silently doing nothing");
            Check(Named<ComboBox>(dialog,"部门所在列").Items.Count==0&&Named<ComboBox>(dialog,"实付金额所在列").Items.Count==0,"column choices stay empty while no workbook is loaded");
            Press(dialog,"关闭按部门汇总");
        });

        var task=repo.NewTask("表格分析");
        task.Attachments.Add(reader.Read(sample,CancellationToken.None));
        task.Request="按部门汇总本月支出。";
        repo.Save(task);
        Call(window,"OpenPage","表格分析",task);Pump();
        Drive(window,dialog=>{
            var files=Named<ComboBox>(dialog,"汇总文件");
            Check(files.Items.Count==1&&((Attachment)files.Items[0]).Name=="付款表.xlsx","the imported workbook is offered as the only candidate and is preselected");
            var message=Named<TextBlock>(dialog,"汇总提示");
            var scope=Named<TextBlock>(dialog,"汇总范围");
            Check(message.Text.Contains("请选择部门所在列和实付金额所在列"),"the window asks for both column choices before汇总");
            Check(scope.Text.Contains("付款表.xlsx")&&scope.Text.Contains("部门付款"),"the window already shows the file and its single worksheet");
            var department=Named<ComboBox>(dialog,"部门所在列");
            var amount=Named<ComboBox>(dialog,"实付金额所在列");
            Check(department.Items.Count==3&&amount.Items.Count==3,"column choices are built from the first row headers");
            Check(department.SelectedIndex<0&&amount.SelectedIndex<0,"no column is preselected for the user");
            Press(dialog,"执行部门汇总");
            Check(message.Text.Contains("请选择部门所在列和实付金额所在列"),"clicking 汇总 without selections explains what is missing");
            amount.SelectedItem=amount.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="B · 实付金额");Pump();
            department.SelectedItem=department.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="C · 部门");Pump();
            Check(Convert.ToString(amount.SelectedItem)=="B · 实付金额"&&Convert.ToString(department.SelectedItem)=="C · 部门","the amount column can be chosen before the department column");
            amount.SelectedItem=department.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="C · 部门");Pump();
            Press(dialog,"执行部门汇总");
            Check(message.Text.Contains("不能是同一列"),"choosing the same column twice is refused with a clear message");
            Check(Named<DataGrid>(dialog,"部门汇总表").Items.Count==0,"a refused run leaves no half-built summary behind");
            amount.SelectedItem=amount.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="B · 实付金额");Pump();
            Press(dialog,"执行部门汇总");
            var totals=Named<DataGrid>(dialog,"部门汇总表");
            var anomalies=Named<DataGrid>(dialog,"汇总异常表");
            Check(Totals(totals)=="财务部|3|2000.50;行政部|4|300.00;采购部|1|无有效金额","the desktop summary matches the hand-checked counts and amounts");
            Check(Cells(anomalies)=="B4,B6,C8,B11"&&anomalies.Items.Count==4,"the anomaly list shows the four original worksheet cells");
            Check(anomalies.Items.Cast<DepartmentAnomaly>().All(item=>item.Reason.Length>0),"every anomaly carries a readable reason");
            Check(scope.Text.Contains("部门所在列：C · 部门")&&scope.Text.Contains("实付金额所在列：B · 实付金额")&&scope.Text.Contains("金额取值"),"the result header repeats the file, sheet, both columns and how amounts were read");
            Check(message.Text.Contains("汇总完成")&&message.Text.Contains("2000.50")&&message.Text.Contains("4 行"),"completion is reported inline with the totals and the anomaly count");
            dialog.UpdateLayout();
            var closeAction=Tree(dialog).OfType<Button>().Single(b=>AutomationProperties.GetName(b)=="关闭按部门汇总");
            var content=(FrameworkElement)dialog.Content;
            var place=closeAction.TranslatePoint(new Point(0,0),content);
            Check(place.Y>=0&&place.Y+closeAction.ActualHeight<=content.ActualHeight+0.5&&place.X+closeAction.ActualWidth<=content.ActualWidth+0.5,"the close action stays inside the window instead of being clipped");
            Save(dialog,Path.Combine(root,"03-汇总结果.png"));
            amount.SelectedItem=amount.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="A · 流水号");Pump();
            Press(dialog,"执行部门汇总");
            Check(Totals(totals)=="财务部|3|无有效金额;行政部|4|无有效金额;采购部|1|无有效金额","汇总 again recomputes from the current column choices");
            amount.SelectedItem=amount.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="B · 实付金额");Pump();
            Press(dialog,"执行部门汇总");
            Check(Totals(totals)=="财务部|3|2000.50;行政部|4|300.00;采购部|1|无有效金额"&&Cells(anomalies)=="B4,B6,C8,B11","returning to the original columns restores the same result");
            Press(dialog,"关闭按部门汇总");
        });
        var saved=repo.Load(task.Id);
        Check(saved.DepartmentSummary!=null&&saved.DepartmentSummary.Totals.Count==3&&saved.DepartmentSummary.Anomalies.Count==4,"the summary is saved with the task");
        Check(saved.Events.Last().Action=="按部门汇总"&&saved.Events.Last().Status=="完成"&&saved.Events.Last().Output.Contains("2000.50"),"the summary is written into the task history");

        string swappedPath=Path.Combine(root,"对调付款表.xlsx");SwappedWorkbook(swappedPath);
        var swappedTask=repo.NewTask("表格分析");
        swappedTask.Attachments.Add(reader.Read(swappedPath,CancellationToken.None));
        repo.Save(swappedTask);
        Call(window,"OpenPage","表格分析",swappedTask);Pump();
        Drive(window,dialog=>{
            var files=Named<ComboBox>(dialog,"汇总文件");
            var department=Named<ComboBox>(dialog,"部门所在列");
            var amount=Named<ComboBox>(dialog,"实付金额所在列");
            Check(((Attachment)files.SelectedItem).Name=="对调付款表.xlsx","selecting another workbook rebuilds the column choices");
            Check(amount.Items.Cast<DepartmentColumnInfo>().Any(item=>item.Label=="C · 实付金额")&&department.Items.Cast<DepartmentColumnInfo>().Any(item=>item.Label=="B · 部门"),"columns are still identified by letter and header after the two columns are exchanged");
            department.SelectedItem=department.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="B · 部门");Pump();
            amount.SelectedItem=amount.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="C · 实付金额");Pump();
            Press(dialog,"执行部门汇总");
            Check(Totals(Named<DataGrid>(dialog,"部门汇总表"))=="财务部|3|2000.50;行政部|4|300.00;采购部|1|无有效金额","exchanged columns reselected by header keep the same totals");
            Check(Cells(Named<DataGrid>(dialog,"汇总异常表"))=="C4,C6,B8,C11","exchanged columns move the reported anomaly cells with the data");
            Save(dialog,Path.Combine(root,"04-列顺序变化.png"));
            Press(dialog,"关闭按部门汇总");
        });

        string reloadPath=Path.Combine(root,"重导付款表.xlsx");
        ReloadWorkbook(reloadPath,"100");
        var reloadTask=repo.NewTask("表格分析");
        reloadTask.Attachments.Add(reader.Read(reloadPath,CancellationToken.None));
        repo.Save(reloadTask);
        Call(window,"OpenPage","表格分析",reloadTask);Pump();
        Drive(window,dialog=>{
            var department=Named<ComboBox>(dialog,"部门所在列");
            var amount=Named<ComboBox>(dialog,"实付金额所在列");
            department.SelectedItem=department.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="A · 部门");Pump();
            amount.SelectedItem=amount.Items.Cast<DepartmentColumnInfo>().Single(item=>item.Label=="B · 金额");Pump();
            Press(dialog,"执行部门汇总");
            Check(Totals(Named<DataGrid>(dialog,"部门汇总表"))=="财务部|1|100.00","the first import sums the amount saved on disk");
            ReloadWorkbook(reloadPath,"200");
            ((DepartmentSummaryWindow)dialog).LoadWorkbook(reloadPath);Pump();
            var message=Named<TextBlock>(dialog,"汇总提示");
            Check(Named<ComboBox>(dialog,"汇总文件").Items.Count==1,"reimporting the same path replaces the attachment instead of adding a second one");
            Check(message.Text.Contains("已从磁盘重新读取"),"reimport tells the user the file was read again from disk");
            Check(Convert.ToString(department.SelectedItem)=="A · 部门"&&Convert.ToString(amount.SelectedItem)=="B · 金额","reimport keeps the current column choices so the next 汇总 uses them");
            Check(Named<DataGrid>(dialog,"部门汇总表").Items.Count==0,"reimport clears the previous result before recomputing");
            Press(dialog,"执行部门汇总");
            Check(Totals(Named<DataGrid>(dialog,"部门汇总表"))=="财务部|1|200.00","汇总 after reimport uses the new amount from disk instead of the cached copy");
            Save(dialog,Path.Combine(root,"06-重新导入.png"));
            Press(dialog,"关闭按部门汇总");
        });
        var reloaded=repo.Load(reloadTask.Id);
        var reloadedFile=reloaded.Attachments.Single(item=>item.Name=="重导付款表.xlsx");
        Check(reloadedFile.Sheets[0].Cells[1][1]=="200","the saved task keeps exactly one attachment holding the refreshed amount");
        Check(reloaded.DepartmentSummary!=null&&reloaded.DepartmentSummary.Totals.Single().AmountText=="200.00","the recomputed summary is saved after reimport");
        Check(reloaded.Events.Any(entry=>entry.Action=="重新导入部门汇总文件"),"reimport is recorded in the task history");

        Call(window,"OpenPage","文件检查",null);Pump();
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"核对付款"))&&!Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"按部门汇总")),"file check keeps its own payment entry without the department summary action");
        var tasks=Tree(window).OfType<Button>().Single(b=>AutomationProperties.GetName(b)=="全部任务");
        tasks.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump();
        var history=Tree(window).OfType<DataGrid>().Single(grid=>AutomationProperties.GetName(grid)=="任务列表");
        var row=history.Items.Cast<HistoryRow>().Single(item=>item.Id==task.Id);
        Check(row.Feature=="表格分析"&&row.State=="完成","the summary task keeps its spreadsheet history entry and completion state");
        history.SelectedItem=row;Pump();
        Save(window,Path.Combine(root,"05-历史记录.png"));
        window.Close();application.Shutdown();
        File.WriteAllText(Path.Combine(root,"department-ui-result.txt"),"PASS "+count+" department desktop checks",Encoding.UTF8);
        Console.WriteLine("PASS ALL "+count);
    }
}
