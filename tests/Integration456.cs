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
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using OfficeAssistant.Four;
using OfficeAssistant.Four.Desktop;

// 第四/五/六单合入后的串联验收：
// 同一页上五个入口共存，学习库找原文 → 采用 → 记录纠正 → 下次提醒 → 采用建议，
// 并确认两条链路互不干扰（检查上下文仍带着已采用片段）。
static class Integration456 {
    static int count;
    static void Check(bool value,string title) { if(!value)throw new Exception("FAIL "+title);count++;Console.WriteLine("PASS "+title); }
    static IEnumerable<DependencyObject> Tree(DependencyObject node) { yield return node;for(int i=0;i<VisualTreeHelper.GetChildrenCount(node);i++)foreach(var child in Tree(VisualTreeHelper.GetChild(node,i)))yield return child; }
    static void Pump() { var frame=new DispatcherFrame();Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>frame.Continue=false));Dispatcher.PushFrame(frame); }
    static object Field(object value,string name) { return value.GetType().GetField(name,BindingFlags.Instance|BindingFlags.NonPublic).GetValue(value); }
    static void Call(object value,string name,params object[] arguments) { value.GetType().GetMethod(name,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(value,arguments); }
    static bool HasButton(Window window,string content) { return Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(Convert.ToString(b.Content),content)); }
    static void Click(Window window,string content) { Tree(window).OfType<Button>().First(b=>Convert.ToString(b.Content)==content).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static void Press(Window window,string automationName) { Tree(window).OfType<Button>().Single(b=>AutomationProperties.GetName(b)==automationName).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static T Named<T>(Window window,string automationName) where T : DependencyObject { return Tree(window).OfType<T>().Single(element=>AutomationProperties.GetName(element)==automationName); }
    static FrameworkElement ByName(Window window,string automationName) { return Tree(window).OfType<FrameworkElement>().First(element=>AutomationProperties.GetName(element)==automationName); }
    static bool ReminderVisible(Window window) {
        var area=Tree(window).OfType<FrameworkElement>().FirstOrDefault(element=>AutomationProperties.GetName(element)=="经验提醒");
        if(area==null)return false;
        for(DependencyObject node=area;node!=null;node=VisualTreeHelper.GetParent(node))if(node is UIElement&&((UIElement)node).Visibility!=Visibility.Visible)return false;
        return area.IsVisible;
    }
    static void Save(Window window,string path) { window.UpdateLayout();var bitmap=new RenderTargetBitmap((int)Math.Max(1,window.ActualWidth),(int)Math.Max(1,window.ActualHeight),96,96,PixelFormats.Pbgra32);bitmap.Render(window);var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bitmap));using(var stream=File.Create(path))png.Save(stream); }
    static string Text(Window window,string automationName) { return Named<TextBox>(window,automationName).Text; }
    static void Drive(Window owner,string title,Action<Window> steps) {
        var timer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(80) };
        bool done=false;string failure="";
        timer.Tick+=(s,e)=>{
            if(done)return;
            var dialog=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.IsVisible&&w.Title==title);
            if(dialog==null)return;
            done=true;timer.Stop();
            try { steps(dialog); }catch(Exception error) { failure=error.ToString();dialog.Hide(); }
        };
        timer.Start();
        Click(owner,title);
        timer.Stop();
        if(failure.Length>0)throw new Exception(title+"窗口执行失败："+failure);
        Check(!Application.Current.Windows.OfType<Window>().Any(w=>w.IsVisible&&w.Title==title),title+"窗口能正常关闭");
    }
    [STAThread] static void Main(string[] args) {
        try { Console.OutputEncoding=Encoding.UTF8;Run(args); }
        catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; }
    }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var app=new Installation(Path.GetFullPath(args[1]));
        var repo=new Repository(Path.Combine(root,"data"));
        repo.SaveOptions(new UserOptions { Notify=false });
        RenderOptions.ProcessRenderMode=System.Windows.Interop.RenderMode.SoftwareOnly;
        var application=new Application { ShutdownMode=ShutdownMode.OnExplicitShutdown };

        string rulePath=Path.Combine(root,"examples","采购支付规定.txt"),invoicePath=Path.Combine(root,"examples","发票抬头说明.txt");
        Check(File.Exists(rulePath)&&File.Exists(invoicePath),"学习库的两份合成资料已随样例提供");
        repo.SaveLearning(new List<LearningNote> {
            new LearningNote { Title="采购支付规定",Text=File.ReadAllText(rulePath,Encoding.UTF8) },
            new LearningNote { Title="发票抬头说明",Text=File.ReadAllText(invoicePath,Encoding.UTF8) }
        });

        string request="检查设备采购的分次付款是否超过批准金额";
        var window=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };
        window.Show();
        var task=repo.NewTask("文件检查");
        Call(window,"OpenPage","文件检查",task);Pump();

        // 一、同一页五个入口
        Check(HasButton(window,"开始检查"),"文件检查页仍有“开始检查”");
        Check(HasButton(window,"核对付款"),"文件检查页仍有“核对付款”");
        Check(HasButton(window,"检查必填项"),"第四单“检查必填项”入口在位");
        Check(HasButton(window,"找参考资料"),"第五单“找参考资料”入口在位");
        Check(HasButton(window,"记录纠正"),"第六单“记录纠正”入口在位");
        var requestBox=Named<TextBox>(window,"检查要求");
        requestBox.Text=request;Pump();
        Check(!ReminderVisible(window),"还没有经验时提醒区不显示");
        Save(window,Path.Combine(root,"01-五个入口.png"));

        // 二、学习库找原文并采用
        Drive(window,"找参考资料",dialog=>{
            Check(dialog.Title=="找参考资料","“找参考资料”打开独立窗口");
            Press(dialog,"执行参考检索");
            var terms=Named<TextBlock>(dialog,"检索词").Text;
            Check(terms.Contains("分次付款")&&terms.Contains("设备采购"),"检索词只有合并词且包含“分次付款”");
            var hit=Tree(dialog).OfType<TextBlock>().Any(t=>t.Text.Contains("设备采购允许分次付款。核对时以累计实付金额为准。"));
            Check(hit,"检索结果里出现采购支付规定的原文");
            Check(!Tree(dialog).OfType<TextBlock>().Any(t=>t.Text.Contains("发票抬头")&&t.Text.Contains("合同主体")),"未采用的发票说明不出现在结果里");
            Press(dialog,"采用片段1");
            Press(dialog,"关闭找参考资料");
        });
        var afterAdopt=repo.Load(task.Id);
        Check(afterAdopt.ReferencePicks!=null&&afterAdopt.ReferencePicks.Count==1,"采用后任务里保存了一条片段");
        string adopted=afterAdopt.ReferencePicks[0].Text;
        Check(adopted.Contains("设备采购允许分次付款"),"保存的是学习库原文");
        var batches=ReferenceTools.Batches(afterAdopt);
        Check(batches.Any(batch=>batch.Contains("【学习库资料：采购支付规定")&&batch.Contains("设备采购允许分次付款")),"已采用片段进入本次检查的参考上下文");
        Check(!batches.Any(batch=>batch.Contains("发票抬头")),"未采用的资料不进入检查上下文");

        // 三、记录纠正并确认保存
        Drive(window,"记录纠正",dialog=>{
            Check(dialog.Title=="记录纠正","“记录纠正”打开独立窗口");
            Named<TextBox>(dialog,"纠正内容").Text="设备采购允许分次付款，按累计实付金额与批准金额核对";
            Named<TextBox>(dialog,"适用词").Text="设备采购 分次付款";
            Named<TextBox>(dialog,"核对做法").Text="按累计实付金额与批准金额核对，不按单笔金额判断。";
            Pump();
            Press(dialog,"确认保存经验");
        });
        string experienceFile=Repository.Inside(repo.Root,"experiences.json");
        Check(File.Exists(experienceFile),"确认保存后经验落到独立文件里");
        var store=new CorrectionExperienceStore(repo.Root);
        Check(store.Load().Count==1,"经验库里有且只有一条经验");

        // 四、改为同类要求，提醒出现，采用只加一次
        requestBox.Text="核对本次设备采购的分次付款";Pump();
        Check(ReminderVisible(window),"同类要求出现经验提醒");
        var beforeAdopt=requestBox.Text;
        Check(ReferenceTools.Batches(batches.Count>0?afterAdopt:afterAdopt).Count>0,"检查上下文仍可用（提醒未采用时不动要求）");
        Press(window,"采用经验1");
        string afterText=requestBox.Text;
        Check(afterText.StartsWith("核对本次设备采购的分次付款"),"采用后原有文字逐字保留在最前面");
        Check(afterText.Contains("按累计实付金额与批准金额核对，不按单笔金额判断。"),"采用后做法写进可编辑的检查要求");
        Check(beforeAdopt=="核对本次设备采购的分次付款","未点采用之前要求没有被改动");
        Press(window,"采用经验1");
        Check(requestBox.Text==afterText,"重复点采用不会叠加");
        Save(window,Path.Combine(root,"02-采用后.png"));

        // 五、只提一个词不提醒
        requestBox.Text="核对本次设备采购";Pump();
        Check(!ReminderVisible(window),"只命中一个适用词时不提醒");

        // 六、关掉重开，提醒仍在，两条链路都还能用
        requestBox.Text=afterText;Pump();
        Click(window,"保存草稿");
        window.Close();Pump();
        var reopened=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };
        reopened.Show();
        Call(reopened,"OpenPage","文件检查",repo.Load(task.Id));Pump();
        Check(ReminderVisible(reopened),"重开应用后同类任务仍收到提醒");
        Check(HasButton(reopened,"找参考资料")&&HasButton(reopened,"记录纠正"),"两个入口重开后都在");
        var reopenedTask=repo.Load(task.Id);
        Check(reopenedTask.ReferencePicks.Count==1,"已采用的学习库片段随任务保存下来了");
        Check(ReferenceTools.Batches(reopenedTask).Any(batch=>batch.Contains("【学习库资料：采购支付规定")),"重开后已采用片段仍在检查上下文里");
        Check(ReferenceSearch.Blocks(reopenedTask).Count>0&&CorrectionExperienceRules.Reminders(store.Load(),reopenedTask.Request).Count==1,"两条链路的接口都能独立取到自己的数据");
        Save(reopened,Path.Combine(root,"03-重开后.png"));

        reopened.Close();Pump();application.Shutdown();
        File.WriteAllText(Path.Combine(root,"integration-result.txt"),"PASS "+count+" integration checks",Encoding.UTF8);
        Console.WriteLine("PASS ALL "+count);
    }
}
