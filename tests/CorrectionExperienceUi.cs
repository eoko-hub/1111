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

static class CorrectionExperienceUi {
    static int count;
    static void Check(bool value,string title) {
        if(!value)throw new Exception("FAIL "+title);
        count++;Console.WriteLine("PASS "+title);
    }
    static IEnumerable<DependencyObject> Tree(DependencyObject node) {
        yield return node;
        for(int i=0;i<VisualTreeHelper.GetChildrenCount(node);i++)
            foreach(var child in Tree(VisualTreeHelper.GetChild(node,i)))yield return child;
    }
    static void Pump() {
        var frame=new DispatcherFrame();
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>frame.Continue=false));
        Dispatcher.PushFrame(frame);
    }
    static object Field(object value,string name) {
        return value.GetType().GetField(name,BindingFlags.Instance|BindingFlags.NonPublic).GetValue(value);
    }
    static void Call(object value,string name,params object[] arguments) {
        value.GetType().GetMethod(name,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(value,arguments);
    }
    static void Click(Window window,string name) {
        Tree(window).OfType<Button>().First(b=>Convert.ToString(b.Content)==name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump();
    }
    static void Press(Window window,string automationName) {
        Tree(window).OfType<Button>().Single(b=>AutomationProperties.GetName(b)==automationName).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Pump();
    }
    static T Named<T>(Window window,string automationName) where T : DependencyObject {
        return Tree(window).OfType<T>().Single(b=>AutomationProperties.GetName(b)==automationName);
    }
    static bool Has<T>(DependencyObject root,string automationName) where T : DependencyObject {
        return Tree(root).OfType<T>().Any(b=>AutomationProperties.GetName(b)==automationName);
    }
    static void Save(Window window,string path) {
        window.UpdateLayout();
        var bitmap=new RenderTargetBitmap((int)Math.Max(1,window.ActualWidth),(int)Math.Max(1,window.ActualHeight),96,96,PixelFormats.Pbgra32);
        bitmap.Render(window);
        var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bitmap));
        using(var stream=File.Create(path))png.Save(stream);
    }
    static string Texts(DependencyObject root) {
        return String.Join(" / ",Tree(root).OfType<TextBlock>().Select(t=>t.Text));
    }
    static void Fill(Window dialog,string correction,string keywords,string method) {
        Named<TextBox>(dialog,"纠正内容").Text=correction;
        Named<TextBox>(dialog,"适用词").Text=keywords;
        Named<TextBox>(dialog,"核对做法").Text=method;
        Pump();
    }
    static void Drive(Window owner,Action<Window> steps) {
        var timer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(80) };
        bool done=false;string failure="";
        timer.Tick+=(s,e)=>{
            if(done)return;
            var dialog=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.IsVisible&&w.Title=="记录纠正");
            if(dialog==null)return;
            done=true;timer.Stop();
            try { steps(dialog); }catch(Exception error) { failure=error.ToString();try { dialog.Close(); }catch { } }
        };
        timer.Start();
        Click(owner,"记录纠正");
        timer.Stop();
        if(failure.Length>0)throw new Exception("记录纠正窗口执行失败："+failure);
        Check(!Application.Current.Windows.OfType<Window>().Any(w=>w.IsVisible&&w.Title=="记录纠正"),"the correction window closes cleanly");
    }
    [STAThread] static void Main(string[] args) {
        try { Console.OutputEncoding=Encoding.UTF8;Run(args); }
        catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; }
    }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var app=new Installation(Path.GetFullPath(args[1]));var repo=new Repository(Path.Combine(root,"data"));
        repo.SaveOptions(new UserOptions { Notify=false });
        System.Windows.Media.RenderOptions.ProcessRenderMode=System.Windows.Interop.RenderMode.SoftwareOnly;
        var application=new Application { ShutdownMode=ShutdownMode.OnExplicitShutdown };
        var reader=new DocumentInput(app,repo);
        string approval=Path.Combine(root,"examples","批准单.docx"),payment=Path.Combine(root,"examples","付款明细.xlsx");
        Check(File.Exists(approval)&&File.Exists(payment),"the shipped payment example files are available for the walkthrough");
        var store=new CorrectionExperienceStore(repo.Root);
        string experienceFile=Repository.Inside(repo.Root,"experiences.json");
        string correction="设备采购允许分次付款，按累计实付金额与批准金额核对";
        string scope="设备采购 分次付款";
        string method="按累计实付金额与批准金额核对，不按单笔金额判断。";

        var window=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };
        window.Show();Call(window,"OpenPage","文件检查",null);Pump();

        // 1. 入口
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"记录纠正")),"the file-check page exposes the 记录纠正 entry");
        Check(Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"核对付款"))&&Tree(window).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"开始检查")),"the existing review and payment entries stay on the same page");
        Save(window,Path.Combine(root,"01-入口.png"));

        // 2. 从付款核对结果发起
        var paymentTask=repo.NewTask("文件检查");
        paymentTask.Attachments.Add(reader.Read(approval,CancellationToken.None));
        paymentTask.Attachments.Add(reader.Read(payment,CancellationToken.None));
        repo.Save(paymentTask);
        Call(window,"OpenPage","文件检查",paymentTask);Pump();
        System.Threading.SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(window.Dispatcher));
        Click(window,"核对付款");
        var timeout=DateTime.UtcNow.AddSeconds(20);
        while((bool)Field(window,"busy")&&DateTime.UtcNow<timeout) { System.Threading.Thread.Sleep(15);Pump(); }
        var checkedTask=repo.Load(paymentTask.Id);
        Check(!(bool)Field(window,"busy")&&checkedTask.PaymentCheck!=null&&checkedTask.PaymentCheck.Judgments.Any(item=>item.Rule=="金额一致性"),"the payment check result exists before a correction is recorded");
        Drive(window,dialog=>{
            Check(dialog.Title=="记录纠正","the entry opens a window titled 记录纠正");
            var source=Named<TextBlock>(dialog,"纠正来源");
            Check(source.Text.Contains("来源任务："+paymentTask.Title),"the source area carries the current task name");
            Check(source.Text.Contains("结果位置：付款核对结果"),"the source area carries the recognizable payment result location");
            Check(source.Text.Contains(checkedTask.PaymentCheck.OrderId),"the source location names the approved purchase order");
            Fill(dialog,correction,scope,method);
            var preview=Named<TextBox>(dialog,"经验预览");
            Check(preview.Text.Contains("经验："+correction)&&preview.Text.Contains("适用："+scope)&&preview.Text.Contains("做法："+method),"the preview drafts the three-part experience locally while typing");
            Check(preview.IsReadOnly,"the preview is read-only so the saved text matches what was shown");
            Press(dialog,"取消纠正记录");
        });
        Check(store.Load().Count==0,"cancelling the record writes no experience");
        Check(!File.Exists(experienceFile),"cancelling creates no experience file");
        var requestBox=Named<TextBox>(window,"检查要求");
        Check(requestBox.Text.Length==0,"cancelling leaves the current task requirement untouched");
        Check(Named<StackPanel>(window,"经验提醒").Visibility==Visibility.Collapsed,"cancelling produces no reminder on the same task");

        // 3. 填好后确认保存
        Drive(window,dialog=>{
            var message=Named<TextBlock>(dialog,"纠正提示");
            Press(dialog,"确认保存经验");
            Check(message.Text=="请填写纠正内容。","saving without the correction text explains what is missing");
            Named<TextBox>(dialog,"纠正内容").Text=correction;Pump();
            Press(dialog,"确认保存经验");
            Check(message.Text=="请填写至少一个适用词。","saving without keywords explains what is missing");
            Named<TextBox>(dialog,"适用词").Text=scope;Pump();
            Check(Named<TextBox>(dialog,"经验预览").Text.Contains("适用："+scope),"the preview follows the keywords as they are typed");
            Fill(dialog,correction,scope,method);
            Press(dialog,"确认保存经验");
        });
        var saved=store.Load();
        Check(saved.Count==1,"confirming the save writes exactly one experience");
        Check(saved[0].Text.Contains(correction)&&saved[0].Scope==scope&&saved[0].Method==method,"the saved experience keeps the drafted text, scope and method");
        Check(saved[0].Keywords.Count==2&&saved[0].Keywords[0]=="设备采购"&&saved[0].Keywords[1]=="分次付款","the two keywords are stored in the order they were typed");
        Check(saved[0].SourceTaskId==paymentTask.Id&&saved[0].SourceTaskTitle==paymentTask.Title,"the saved experience points back at the source task");
        Check(saved[0].Enabled&&!String.IsNullOrEmpty(saved[0].CreatedAt),"the saved experience is enabled and carries its confirmation time");
        Check(File.Exists(experienceFile),"the experience file exists after the confirmed save");
        var recorded=repo.Load(paymentTask.Id);
        Check(recorded.Events.Any(item=>item.Action=="记录纠正"&&item.Status=="完成"),"the source task history records the correction");

        // 4. 命中提醒：两个词都出现
        var matchTask=repo.NewTask("文件检查");
        matchTask.Request="核对本次设备采购的分次付款";
        repo.Save(matchTask);
        Call(window,"OpenPage","文件检查",matchTask);Pump();
        var reminder=Named<StackPanel>(window,"经验提醒");
        Check(reminder.Visibility==Visibility.Visible,"a request carrying both keywords shows the reminder area");
        var reminderText=Texts(reminder);
        Check(reminderText.Contains("设备采购允许分次付款"),"the reminder shows the experience content");
        Check(reminderText.Contains("适用范围："+scope),"the reminder shows where the experience applies");
        Check(reminderText.Contains("来源任务："+paymentTask.Title),"the reminder names the source task");
        Check(Has<Button>(reminder,"采用经验1"),"the reminder offers an 采用 action");
        requestBox=Named<TextBox>(window,"检查要求");
        Check(requestBox.Text=="核对本次设备采购的分次付款","the reminder does not rewrite the requirement by itself");
        Check(((OfficeTask)Field(window,"active")).Request=="核对本次设备采购的分次付款","the reminder never touches the saved task requirement");
        Save(window,Path.Combine(root,"02-提醒.png"));

        // 5. 采用
        Press(window,"采用经验1");
        var adopted=requestBox.Text;
        Check(adopted.StartsWith("核对本次设备采购的分次付款",StringComparison.Ordinal),"adopting keeps the original wording at the front");
        Check(adopted.Contains("补充要求（来自经验：")&&adopted.Contains(method),"adopting appends the method into the editable requirement");
        Check(adopted.Contains(correction.Substring(0,6)),"the appended block names the experience it came from");
        Save(window,Path.Combine(root,"03-采用后.png"));
        Press(window,"采用经验1");
        Check(requestBox.Text==adopted,"clicking 采用 twice does not stack the same block");
        Check(((OfficeTask)Field(window,"active")).Request=="核对本次设备采购的分次付款","adopting edits the editor only until the task is saved");

        // 6. 只提到一个词不提醒
        var partialTask=repo.NewTask("文件检查");
        partialTask.Request="核对本次设备采购";
        repo.Save(partialTask);
        Call(window,"OpenPage","文件检查",partialTask);Pump();
        Check(Named<StackPanel>(window,"经验提醒").Visibility==Visibility.Collapsed,"a request with only one keyword shows no reminder");
        Check(Named<TextBox>(window,"检查要求").Text=="核对本次设备采购","the untouched requirement of a partial match stays verbatim");

        // 7. 退出重开仍能提示
        window.Close();Pump();
        var reopened=new WorkspaceWindow(app,repo) { Width=1380,Height=900,Left=-1800,Top=0,ShowInTaskbar=false };
        reopened.Show();
        var reopenedTask=repo.Load(matchTask.Id);
        Call(reopened,"OpenPage","文件检查",reopenedTask);Pump();
        Check(Named<StackPanel>(reopened,"经验提醒").Visibility==Visibility.Visible,"the reminder is still there after closing and reopening the app");
        Check(Texts(Named<StackPanel>(reopened,"经验提醒")).Contains("来源任务："+paymentTask.Title),"the reopened reminder still shows where the experience came from");

        // 8. 停用后新任务不再提示，记录仍保留
        Drive(reopened,dialog=>{
            var list=Named<StackPanel>(dialog,"经验列表");
            var listed=Texts(list);
            Check(listed.Contains("设备采购允许分次付款"),"the saved experience list shows the content summary");
            Check(listed.Contains(scope)&&listed.Contains(paymentTask.Title),"the list shows the keywords and the source task");
            Check(Has<Button>(dialog,"停用经验1"),"an enabled experience offers 停用 and shows the enabled state");
            Save(dialog,Path.Combine(root,"04-已保存经验.png"));
            Press(dialog,"停用经验1");
            var afterDisable=Texts(Named<StackPanel>(dialog,"经验列表"));
            Check(afterDisable.Contains("设备采购允许分次付款"),"disabling keeps the record visible in the list");
            Check(Has<Button>(dialog,"启用经验1")&&!Has<Button>(dialog,"停用经验1"),"the disabled row offers 启用 instead of 停用");
            Save(dialog,Path.Combine(root,"05-停用后.png"));
            Press(dialog,"关闭纠正记录");
        });
        Check(store.Load().Count==1&&!store.Load()[0].Enabled,"the disabled experience is still stored");
        Check(Named<StackPanel>(reopened,"经验提醒").Visibility==Visibility.Collapsed,"a disabled experience stops reminding without reopening the page");
        var disabledTask=repo.NewTask("文件检查");
        disabledTask.Request="核对本次设备采购的分次付款";
        repo.Save(disabledTask);
        Call(reopened,"OpenPage","文件检查",disabledTask);Pump();
        Check(Named<StackPanel>(reopened,"经验提醒").Visibility==Visibility.Collapsed,"a new matching task gets no reminder from the disabled experience");

        // 9. 重新启用后恢复提醒
        Drive(reopened,dialog=>{
            Check(Texts(Named<StackPanel>(dialog,"经验列表")).Contains(correction)&&Has<Button>(dialog,"启用经验1"),"the disabled record is still listed and offers 启用");
            Press(dialog,"启用经验1");
            Check(Has<Button>(dialog,"停用经验1"),"re-enabling flips the row back");
            Press(dialog,"关闭纠正记录");
        });
        Check(store.Load().Count==1&&store.Load()[0].Enabled,"the re-enabled experience is enabled again");
        Call(reopened,"OpenPage","文件检查",repo.Load(disabledTask.Id));Pump();
        Check(Named<StackPanel>(reopened,"经验提醒").Visibility==Visibility.Visible,"re-enabling restores the reminder");

        // 10. 表格分析页也有入口，但提醒只跟着要求走
        Call(reopened,"OpenPage","表格分析",null);Pump();
        Check(Tree(reopened).OfType<Button>().Any(b=>b.IsVisible&&Equals(b.Content,"记录纠正")),"the spreadsheet page keeps the same correction entry");
        Check(Named<StackPanel>(reopened,"经验提醒").Visibility==Visibility.Collapsed,"a spreadsheet task without a matching requirement shows no reminder");

        // 11. 经验文件损坏：界面明说、不覆盖原件，备份并重建后才能继续保存
        File.WriteAllText(experienceFile,"{",new UTF8Encoding(true));
        string corrupted=File.ReadAllText(experienceFile,Encoding.UTF8);
        var brokenStore=new CorrectionExperienceStore(repo.Root);
        List<CorrectionExperience> ignored;string problem;
        Check(!brokenStore.TryLoad(out ignored,out problem)&&problem.Contains("经验文件无法解析"),"a corrupted experience file is reported instead of read as an empty library");
        Call(reopened,"OpenPage","文件检查",repo.Load(disabledTask.Id));Pump();
        var brokenArea=Named<StackPanel>(reopened,"经验提醒");
        Check(brokenArea.Visibility==Visibility.Visible&&Texts(brokenArea).Contains("经验文件无法解析"),"the page says the experience file is broken instead of silently dropping the reminder");
        Drive(reopened,dialog=>{
            Check(Texts(Named<StackPanel>(dialog,"经验列表")).Contains("经验文件无法解析"),"the correction window shows the read error");
            Check(Has<Button>(dialog,"重建经验库"),"the window offers a backup-and-rebuild action");
            Fill(dialog,correction,scope,method);
            Press(dialog,"确认保存经验");
            Check(Texts(dialog).Contains("保存失败")&&Texts(dialog).Contains("经验文件无法解析"),"saving is refused while the file is unreadable and the window stays open");
            Check(File.ReadAllText(experienceFile,Encoding.UTF8)==corrupted,"the corrupted file is untouched by the refused save");
            Press(dialog,"重建经验库");
            Check(Texts(Named<StackPanel>(dialog,"经验列表")).Contains("还没有保存的经验"),"after the rebuild the list starts empty");
            Check(!File.Exists(experienceFile),"the broken file is moved away only after the explicit rebuild");
            string[] backups=Directory.GetFiles(repo.Root,"experiences.corrupt-*.json");
            Check(backups.Length==1&&File.ReadAllText(backups[0],Encoding.UTF8)==corrupted,"the rebuild keeps the original bytes in a backup file next to the library");
            Fill(dialog,correction,scope,method);
            Press(dialog,"确认保存经验");
            Check(store.Load().Count==1&&store.Load()[0].Text.Contains(correction),"saving works again after the rebuild");
            Save(dialog,Path.Combine(root,"06-损坏经验文件.png"));
        });

        // 12. 提示出现后文件已恢复正常：重建不得把好文件挪进备份
        string healthy=File.ReadAllText(experienceFile,Encoding.UTF8);
        File.WriteAllText(experienceFile,"{",new UTF8Encoding(true));
        Call(reopened,"OpenPage","文件检查",repo.Load(disabledTask.Id));Pump();
        Drive(reopened,dialog=>{
            Check(Has<Button>(dialog,"重建经验库"),"the window still offers the rebuild action opened while the file was broken");
            File.WriteAllText(experienceFile,healthy,new UTF8Encoding(true));
            Press(dialog,"重建经验库");
            Check(Texts(dialog).Contains("已经恢复正常"),"pressing rebuild after the file was restored reports it as healthy");
            Check(Texts(Named<StackPanel>(dialog,"经验列表")).Contains(correction),"the restored experience is listed again instead of being moved away");
            Press(dialog,"关闭纠正记录");
        });
        Check(File.Exists(experienceFile)&&store.Load().Count==1,"the healthy experience file stays in place and stays active");
        Check(Directory.GetFiles(repo.Root,"experiences.corrupt-*.json").Length==1,"the stale rebuild created no extra corrupt backup");

        reopened.Close();Pump();application.Shutdown();
        File.WriteAllText(Path.Combine(root,"correction-ui-result.txt"),"PASS "+count+" correction desktop checks",Encoding.UTF8);
        Console.WriteLine("PASS ALL "+count);
    }
}
