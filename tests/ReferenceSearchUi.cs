using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using OfficeAssistant.Four;
using OfficeAssistant.Four.Desktop;

static class ReferenceSearchUi {
    static int count;
    static void Check(bool value,string title) { if(!value)throw new Exception("FAIL "+title);count++;Console.WriteLine("PASS "+title); }
    static IEnumerable<DependencyObject> Tree(DependencyObject node) { yield return node;for(int i=0;i<VisualTreeHelper.GetChildrenCount(node);i++)foreach(var child in Tree(VisualTreeHelper.GetChild(node,i)))yield return child; }
    static void Pump() { var frame=new DispatcherFrame();Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>frame.Continue=false));Dispatcher.PushFrame(frame); }
    static void Call(object value,string name,params object[] arguments) { value.GetType().GetMethod(name,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(value,arguments); }
    static void Click(Window window,string content) { Tree(window).OfType<Button>().First(b=>Convert.ToString(b.Content)==content).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static void Press(Window window,string automationName) { Tree(window).OfType<Button>().Single(b=>AutomationProperties.GetName(b)==automationName).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump(); }
    static T Named<T>(Window window,string automationName) where T : DependencyObject { return Tree(window).OfType<T>().Single(b=>AutomationProperties.GetName(b)==automationName); }
    static string Texts(DependencyObject node) { return String.Join("\n",Tree(node).OfType<TextBlock>().Select(block=>block.Text)); }
    static void Save(Window window,string path) {
        window.UpdateLayout();
        var bitmap=new RenderTargetBitmap((int)Math.Max(1,window.ActualWidth),(int)Math.Max(1,window.ActualHeight),96,96,PixelFormats.Pbgra32);
        bitmap.Render(window);var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bitmap));
        using(var stream=File.Create(path))png.Save(stream);
    }

    static void Open(Window owner,Action<Window> steps) {
        var timer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(90) };
        bool done=false;string failure="";
        timer.Tick+=(s,e)=>{
            if(done)return;
            var dialog=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.IsVisible&&w.Title=="找参考资料");
            if(dialog==null)return;
            done=true;timer.Stop();
            try { steps(dialog); }catch(Exception error) { failure=error.ToString();dialog.Hide(); }
        };
        timer.Start();
        Click(owner,"找参考资料");
        timer.Stop();
        if(failure.Length>0)throw new Exception("找参考资料窗口执行失败："+failure);
        Check(!Application.Current.Windows.OfType<Window>().Any(w=>w.IsVisible&&w.Title=="找参考资料"),"the reference window closes cleanly");
    }

    [STAThread] static void Main(string[] args) { try { Console.OutputEncoding=Encoding.UTF8;Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }

    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var app=new Installation(Path.GetFullPath(args[1]));
        var repo=new Repository(Path.Combine(root,"data"));
        repo.SaveOptions(new UserOptions { Notify=false });
        RenderOptions.ProcessRenderMode=System.Windows.Interop.RenderMode.SoftwareOnly;
        var application=new Application { ShutdownMode=ShutdownMode.OnExplicitShutdown };
        string examples=Path.GetFullPath(args[2]);
        string paymentPath=Path.Combine(examples,"采购支付规定.txt"),invoicePath=Path.Combine(examples,"发票抬头说明.txt");
        Check(File.Exists(paymentPath)&&File.Exists(invoicePath),"the two synthetic notes are available to the desktop walkthrough");
        string payment=File.ReadAllText(paymentPath).TrimStart('\uFEFF');
        string invoice=File.ReadAllText(invoicePath).TrimStart('\uFEFF');
        string trigger="设备采购允许分次付款。核对时以累计实付金额为准。";
        int triggerLine=Array.FindIndex(TextRules.Newlines(payment).Split('\n'),line=>line==trigger)+1;
        string expectedLocation="第"+triggerLine+"行";
        string request="检查设备采购的分次付款是否超过批准金额";
        repo.SaveLearning(new List<LearningNote> {
            new LearningNote { Title="采购支付规定",Text=payment },
            new LearningNote { Title="发票抬头说明",Text=invoice }
        });

        var task=repo.NewTask("文件检查");repo.Save(task);
        var window=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };
        window.Show();Call(window,"OpenPage","文件检查",task);Pump();
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"找参考资料")),"file check exposes the reference search entry");
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"开始检查")),"the existing start-check entry stays on the same page");
        Save(window,Path.Combine(root,"01-入口.png"));

        Open(window,dialog=>{
            Check(dialog.Title=="找参考资料","the reference window opens with the expected title");
            Check(Named<TextBox>(dialog,"检索要求").IsReadOnly,"the current requirement is shown read only");
            Press(dialog,"执行参考检索");
            Check(Named<TextBlock>(dialog,"检索提示").Text=="请先填写检查要求，再找参考资料。","an empty requirement is refused with the exact prompt");
            Check(Named<TextBlock>(dialog,"检索词").Text=="未提取到可用的检索词。","an empty requirement shows no matched words");
            Check(Named<StackPanel>(dialog,"检索结果").Children.Count==0&&task.ReferencePicks.Count==0,"an empty requirement lists nothing and adopts nothing");
            Press(dialog,"关闭找参考资料");
        });

        Named<TextBox>(window,"检查要求").Text=request;Pump();
        Open(window,dialog=>{
            Check(Named<TextBox>(dialog,"检索要求").Text.Contains(request),"the window shows the requirement typed on the check page");
            Press(dialog,"执行参考检索");
            string terms=Named<TextBlock>(dialog,"检索词").Text;
            Check(terms=="检索词：设备采购、分次付款","the window lists only the merged words that actually matched");
            var cards=Named<StackPanel>(dialog,"检索结果");
            string cardText=Texts(cards);
            Check(cards.Children.Count==1&&cardText.Contains("采购支付规定"),"only the strongest line is offered as a hit card");
            Check(cardText.Contains("命中：设备采购、分次付款"),"the hit card names the merged phrases instead of window fragments");
            Check(cardText.Contains(expectedLocation),"the hit card shows a locatable position inside the note");
            Check(cardText.Contains("命中字数：10"),"the hit card reports how many characters were matched");
            Check(!cardText.Contains("发票抬头说明"),"the invoice note is not offered for this requirement");
            Check(!cardText.Contains("超过批准"),"the weak fragment from the sanction line never reaches the card list");
            Check(task.ReferencePicks.Count==0,"browsing the hits adds nothing to the task");
            Save(dialog,Path.Combine(root,"02-命中.png"));

            Press(dialog,"采用片段1");
            var picks=Named<StackPanel>(dialog,"已采用依据");
            string adopted=Texts(picks);
            Check(task.ReferencePicks.Count==1,"clicking 作为本次检查依据 adopts exactly one pick");
            Check(adopted.Contains("采购支付规定")&&adopted.Contains(expectedLocation)&&adopted.Contains(trigger),"the adopted area shows the note, position and untouched text");
            Check(Named<TextBlock>(dialog,"检索提示").Text=="已采用：采购支付规定 "+expectedLocation,"the status line names what was adopted");
            Press(dialog,"采用片段1");
            Check(Named<TextBlock>(dialog,"检索提示").Text=="该片段已采用。","adopting the same card twice is refused with the exact prompt");
            Check(task.ReferencePicks.Count==1&&picks.Children.OfType<Border>().Count()==1,"a repeated adoption keeps a single entry");
            Save(dialog,Path.Combine(root,"03-已采用.png"));

            Press(dialog,"撤销片段1");
            Check(task.ReferencePicks.Count==0&&picks.Children.Count==0,"revoking empties the adopted area");
            Check(Named<TextBlock>(dialog,"检索提示").Text=="已撤销：采购支付规定 "+expectedLocation,"the status line reports the revoked line");
            Press(dialog,"采用片段1");
            Check(task.ReferencePicks.Count==1,"the same line can be adopted again after a revoke");
            Press(dialog,"关闭找参考资料");
        });

        var saved=repo.Load(task.Id);
        Check(saved.ReferencePicks!=null&&saved.ReferencePicks.Count==1&&saved.ReferencePicks[0].Text==trigger,"the adopted pick is saved with the task");
        Check(saved.ReferencePicks[0].NoteTitle=="采购支付规定"&&saved.ReferencePicks[0].Location==expectedLocation,"the saved pick keeps its source title and position");
        Check(saved.Events.Any(entry=>entry.Action=="采用参考片段")&&saved.Events.Any(entry=>entry.Action=="撤销参考片段"),"adopting and revoking are both recorded in the task history");

        Call(window,"OpenPage","文件检查",saved);Pump();
        Open(window,dialog=>{
            string adopted=Texts(Named<StackPanel>(dialog,"已采用依据"));
            Check(adopted.Contains("采购支付规定")&&adopted.Contains(expectedLocation)&&adopted.Contains(trigger),"reopening the same task still shows the adopted line with its source");
            Press(dialog,"关闭找参考资料");
        });

        Named<TextBox>(window,"检查要求").Text="核对差旅报销的住宿标准";Pump();
        Open(window,dialog=>{
            Press(dialog,"执行参考检索");
            Check(Named<TextBlock>(dialog,"检索提示").Text=="没有找到与当前检查要求相关的段落。","an unrelated requirement reports no matching paragraph");
            Check(Named<TextBlock>(dialog,"检索词").Text=="未提取到可用的检索词。","an unrelated requirement shows no matched words");
            Check(Named<StackPanel>(dialog,"检索结果").Children.Count==0,"no hit card survives the previous search");
            Save(dialog,Path.Combine(root,"04-无匹配.png"));
            Press(dialog,"关闭找参考资料");
        });

        var reloaded=repo.Load(saved.Id);
        string context=String.Join("\n",ReferenceTools.Batches(reloaded));
        Check(context.Contains("【学习库资料：采购支付规定")&&context.Contains(trigger),"the start-check context would carry the adopted library sentence");
        Check(!context.Contains("本说明只讲发票抬头与合同主体的一致要求"),"the unadopted invoice note stays out of the check context");

        window.Close();application.Shutdown();
        File.WriteAllText(Path.Combine(root,"reference-ui-result.txt"),"PASS "+count+" reference desktop checks",Encoding.UTF8);
        Console.WriteLine("PASS ALL "+count);
    }
}
