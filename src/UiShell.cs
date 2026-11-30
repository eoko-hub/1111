using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow : Window {
        readonly Installation installation;readonly Repository repository;UserOptions options;
        readonly Dictionary<string,OfficeTask> sessions=new Dictionary<string,OfficeTask>();
        DockPanel shell;StackPanel navigation;ContentControl body;TextBlock pageTitle,status;Button cancelButton;ProgressBar progress;
        OfficeTask active;Action capture=()=>{};CancellationTokenSource cancellation;bool busy,dirty,composing,saving;int editVersion;DateTime edited;
        Task pendingSave=Task.FromResult(0);DispatcherTimer autosave;string page="工作台";
        readonly System.Windows.Forms.NotifyIcon notifications=new System.Windows.Forms.NotifyIcon();
        public WorkspaceWindow(Installation app,Repository data) {
            installation=app;repository=data;options=repository.Options();Title="知策办公 · 本地智能工作台";Width=1380;Height=900;MinWidth=820;MinHeight=620;WindowStartupLocation=WindowStartupLocation.CenterScreen;
            BuildShell();ApplyPreferences();AddShortcuts();OpenPage("工作台",null);autosave=new DispatcherTimer { Interval=TimeSpan.FromSeconds(1) };autosave.Tick+=SaveWhenIdle;autosave.Start();
            Closing+=OnClosing;Closed+=(s,e)=>{autosave.Stop();notifications.Dispose();};
        }
        void BuildShell() {
            shell=new DockPanel { LastChildFill=true,Background=UiTheme.Brush(UiTheme.Canvas) };Content=shell;
            var top=new DockPanel { Height=78,Background=Brushes.White,LastChildFill=true };DockPanel.SetDock(top,Dock.Top);shell.Children.Add(top);
            var separator=new Border { Height=1,Background=UiTheme.Brush(UiTheme.Line) };DockPanel.SetDock(separator,Dock.Bottom);top.Children.Add(separator);
            var mark=new Border { Width=40,Height=40,CornerRadius=new CornerRadius(11),Background=UiTheme.Brush(UiTheme.Accent),Margin=new Thickness(22,0,14,0),VerticalAlignment=VerticalAlignment.Center };
            mark.Child=new TextBlock { Text="OA",FontSize=15,FontWeight=FontWeights.Bold,Foreground=Brushes.White,HorizontalAlignment=HorizontalAlignment.Center,VerticalAlignment=VerticalAlignment.Center };
            DockPanel.SetDock(mark,Dock.Left);top.Children.Add(mark);
            var badge=new Border { Background=UiTheme.Tint(UiTheme.Accent,0.92),CornerRadius=new CornerRadius(14),Padding=new Thickness(11,5,11,5),Margin=new Thickness(18,0,22,0),VerticalAlignment=VerticalAlignment.Center };
            badge.Child=new TextBlock { Text="● 本地离线 · 数据不出机",FontSize=11,Foreground=UiTheme.Brush(UiTheme.Ink) };
            DockPanel.SetDock(badge,Dock.Right);top.Children.Add(badge);
            var heading=new StackPanel { VerticalAlignment=VerticalAlignment.Center };
            pageTitle=new TextBlock { FontSize=21,FontWeight=FontWeights.SemiBold,Foreground=UiTheme.Brush(UiTheme.Ink) };
            heading.Children.Add(pageTitle);
            heading.Children.Add(new TextBlock { Text="LOCAL INTELLIGENCE  /  OFFICE WORKSPACE",FontSize=10,Foreground=UiTheme.Brush(UiTheme.Muted),Margin=new Thickness(0,3,0,0) });
            top.Children.Add(heading);
            var bottom=new DockPanel { Height=48,Background=Brushes.White,LastChildFill=true };DockPanel.SetDock(bottom,Dock.Bottom);shell.Children.Add(bottom);
            var bottomLine=new Border { Height=1,Background=UiTheme.Brush(UiTheme.Line) };DockPanel.SetDock(bottomLine,Dock.Top);bottom.Children.Add(bottomLine);
            cancelButton=MakeButton("取消当前任务",()=>{if(cancellation!=null)cancellation.Cancel();});cancelButton.Style=UiTheme.SoftButton(UiTheme.Accent);cancelButton.IsEnabled=false;cancelButton.Margin=new Thickness(8,7,18,7);DockPanel.SetDock(cancelButton,Dock.Right);bottom.Children.Add(cancelButton);
            progress=new ProgressBar { Width=150,Height=4,Margin=new Thickness(8,0,8,0),VerticalAlignment=VerticalAlignment.Center,IsIndeterminate=true,Visibility=Visibility.Collapsed,Foreground=UiTheme.Brush(UiTheme.Accent) };DockPanel.SetDock(progress,Dock.Right);bottom.Children.Add(progress);
            var shortcutHint=new TextBlock { Text="Ctrl+S 保存    Ctrl+N 新建    Ctrl+E 导出",FontSize=11,Margin=new Thickness(10,0,6,0),VerticalAlignment=VerticalAlignment.Center,Foreground=UiTheme.Brush(UiTheme.Muted) };DockPanel.SetDock(shortcutHint,Dock.Right);bottom.Children.Add(shortcutHint);
            var dot=new System.Windows.Shapes.Ellipse { Width=8,Height=8,Fill=UiTheme.Brush(UiTheme.Accent),Margin=new Thickness(20,0,10,0),VerticalAlignment=VerticalAlignment.Center };DockPanel.SetDock(dot,Dock.Left);bottom.Children.Add(dot);
            status=new TextBlock { Text="就绪 · 离线处理",FontSize=12,TextTrimming=TextTrimming.CharacterEllipsis,VerticalAlignment=VerticalAlignment.Center,Foreground=UiTheme.Brush(UiTheme.Muted) };bottom.Children.Add(status);
            var side=new Grid { Width=196,Background=UiTheme.Sidebar() };DockPanel.SetDock(side,Dock.Left);shell.Children.Add(side);
            side.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });side.RowDefinitions.Add(new RowDefinition { Height=new GridLength(1,GridUnitType.Star) });
            var sideTop=new StackPanel { Margin=new Thickness(0,24,0,0) };side.Children.Add(sideTop);
            sideTop.Children.Add(new TextBlock { Text="知策办公",FontSize=18,FontWeight=FontWeights.SemiBold,Foreground=Brushes.White,Margin=new Thickness(20,0,0,0) });
            sideTop.Children.Add(new TextBlock { Text="OFFICE ASSISTANT 4",FontSize=10,Foreground=UiTheme.Brush(Color.FromRgb(142,168,190)),Margin=new Thickness(20,5,0,22) });
            sideTop.Children.Add(new Border { Height=1,Background=UiTheme.Brush(Color.FromArgb(42,255,255,255)),Margin=new Thickness(18,0,18,12) });
            navigation=new StackPanel { Margin=new Thickness(10,0,10,0) };sideTop.Children.Add(navigation);
            foreach(string name in new[]{"工作台","文件检查","表格分析","文本撰写","连续润色","历史记录","学习库","设置"}) { string destination=name;var button=MakeButton(name,()=>OpenPage(destination,null));button.Tag=name;button.Style=UiTheme.NavButton(UiTheme.Accent);button.HorizontalContentAlignment=HorizontalAlignment.Left;button.Margin=new Thickness(0,2,0,2);navigation.Children.Add(button); }
            var footer=new StackPanel { Margin=new Thickness(20,0,20,22),VerticalAlignment=VerticalAlignment.Bottom };Grid.SetRow(footer,1);side.Children.Add(footer);
            footer.Children.Add(new TextBlock { Text="VERSION 4.0.4",FontSize=10,Foreground=UiTheme.Brush(Color.FromRgb(142,168,190)) });
            footer.Children.Add(new TextBlock { Text="单机部署 · 无需联网",FontSize=11,Foreground=UiTheme.Brush(Color.FromRgb(184,202,217)),Margin=new Thickness(0,4,0,0) });
            body=new ContentControl { Margin=new Thickness(16,12,16,12),HorizontalContentAlignment=HorizontalAlignment.Stretch,VerticalContentAlignment=VerticalAlignment.Stretch };shell.Children.Add(body);
        }
        static Color ColorOf(string value) { return UiTheme.Parse(value); }
        static SolidColorBrush Mix(Color accent,double white) { return UiTheme.Tint(accent,white); }
        void ApplyPreferences() {
            var color=ColorOf(options.Accent);
            Background=UiTheme.Tint(color,0.955);Foreground=UiTheme.Brush(UiTheme.Ink);
            FontFamily=new FontFamily(String.IsNullOrEmpty(options.Typeface)?"Microsoft YaHei UI":options.Typeface);FontSize=Math.Max(12,Math.Min(24,options.TextSize));
            UiTheme.Apply(Resources,color);
            if(pageTitle!=null)pageTitle.Foreground=UiTheme.Brush(UiTheme.Ink);
            if(status!=null)status.Foreground=UiTheme.Brush(UiTheme.Muted);
            if(navigation==null)return;
            foreach(Button button in navigation.Children) {
                bool selected=Convert.ToString(button.Tag)==page;
                button.Background=UiTheme.Brush(selected?color:Color.FromRgb(26,48,68));
                button.Foreground=UiTheme.Brush(selected?Colors.White:Color.FromRgb(207,219,230));
                button.BorderBrush=selected?UiTheme.Brush(color):Brushes.Transparent;
                button.BorderThickness=selected?new Thickness(3,0,0,0):new Thickness(0);
                button.FontWeight=selected?FontWeights.SemiBold:FontWeights.Normal;
            }
        }
        Button MakeButton(string title,Action action) { var button=new Button { Content=title };button.Click+=(s,e)=>{try { action(); }catch(Exception error) { MessageBox.Show(this,error.Message,"办公助手4",MessageBoxButton.OK,MessageBoxImage.Information); }};return button; }
        TextBlock Note(string text) { return new TextBlock { Text=text,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(4,6,4,10),LineHeight=20,Foreground=UiTheme.Brush(UiTheme.Muted) }; }
        TextBox Edit(string value,bool multiline=true,bool readOnly=false) {
            var editor=new TextBox { Text=TextRules.Newlines(value).Replace("\n",Environment.NewLine),AcceptsReturn=multiline,AcceptsTab=multiline,TextWrapping=multiline?TextWrapping.Wrap:TextWrapping.NoWrap,VerticalScrollBarVisibility=multiline?ScrollBarVisibility.Auto:ScrollBarVisibility.Hidden,HorizontalScrollBarVisibility=ScrollBarVisibility.Auto,IsReadOnly=readOnly,MinHeight=multiline?160:36 };
            editor.TextChanged+=(s,e)=>{if(!readOnly)MarkEdited();};TextCompositionManager.AddPreviewTextInputStartHandler(editor,(s,e)=>composing=true);TextCompositionManager.AddPreviewTextInputUpdateHandler(editor,(s,e)=>composing=true);editor.PreviewTextInput+=(s,e)=>composing=false;editor.LostKeyboardFocus+=(s,e)=>composing=false;return editor;
        }
        ComboBox Choice(IEnumerable<string> values,string selected) { var box=new ComboBox { Margin=new Thickness(4),Padding=new Thickness(8),MinWidth=95,VerticalContentAlignment=VerticalAlignment.Center };foreach(string value in values)box.Items.Add(value);box.SelectedItem=selected;if(box.SelectedIndex<0)box.SelectedIndex=0;box.SelectionChanged+=(s,e)=>MarkEdited();return box; }
        WrapPanel Actions(params UIElement[] controls) {
            var wrap=new WrapPanel { Margin=new Thickness(0,6,0,10) };
            foreach(var control in controls) { var button=control as Button;if(button!=null)button.Style=UiTheme.PrimaryButton(UiTheme.Accent);wrap.Children.Add(control); }
            return wrap;
        }
        StackPanel Panel() { return new StackPanel { Margin=new Thickness(7),MinWidth=290 }; }
        Border Card(UIElement content) { return new Border { Style=UiTheme.Card(UiTheme.Accent),Child=content }; }
        Grid Columns(UIElement left,UIElement right) {
            var grid=new Grid();grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(40,GridUnitType.Star) });grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(60,GridUnitType.Star) });grid.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });grid.Children.Add(left);grid.Children.Add(right);Grid.SetColumn(right,1);
            grid.SizeChanged+=(s,e)=>{bool stack=grid.ActualWidth<1000*(FontSize/14);if(stack) { grid.ColumnDefinitions[0].Width=new GridLength(1,GridUnitType.Star);grid.ColumnDefinitions[1].Width=new GridLength(0);if(grid.RowDefinitions.Count==1)grid.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });Grid.SetColumn(right,0);Grid.SetRow(right,1); }else { grid.ColumnDefinitions[0].Width=new GridLength(40,GridUnitType.Star);grid.ColumnDefinitions[1].Width=new GridLength(60,GridUnitType.Star);Grid.SetColumn(right,1);Grid.SetRow(right,0); } };return grid;
        }
        void AddShortcuts() {
            Action<Key,ModifierKeys,Action> bind=(key,modifiers,action)=>{ var command=new RoutedCommand();command.InputGestures.Add(new KeyGesture(key,modifiers));CommandBindings.Add(new CommandBinding(command,(s,e)=>{try { action(); }catch(Exception error) { MessageBox.Show(this,error.Message,"知策办公",MessageBoxButton.OK,MessageBoxImage.Information); } })); };
            bind(Key.S,ModifierKeys.Control,()=>{SaveCurrent();status.Text="已保存当前任务。";});
            bind(Key.N,ModifierKeys.Control,()=>ResetTask());
            bind(Key.E,ModifierKeys.Control,()=>{if(active!=null)ExportDraft();});
        }
        void ShowHome() {
            var root=new StackPanel { Margin=new Thickness(10,4,10,10) };
            var hero=new Border { Style=UiTheme.Card(UiTheme.Accent),Padding=new Thickness(26,24,26,26) };var intro=new StackPanel();
            intro.Children.Add(new TextBlock { Text="知策办公 · 本地智能工作台",FontSize=26,FontWeight=FontWeights.SemiBold,Foreground=UiTheme.Brush(UiTheme.Ink) });
            intro.Children.Add(new TextBlock { Text="跨文件核验 · 文档撰写 · 演示生成 · Python 任务 —— 全部在本机完成，原始数据不上传。",FontSize=13,TextWrapping=TextWrapping.Wrap,Foreground=UiTheme.Brush(UiTheme.Muted),Margin=new Thickness(0,10,0,0) });
            intro.Children.Add(new TextBlock { Text="快捷键：Ctrl+S 保存 · Ctrl+N 新建 · Ctrl+E 导出",FontSize=11,Foreground=UiTheme.Brush(UiTheme.Muted),Margin=new Thickness(0,6,0,0) });
            var rows=repository.History();var model=String.IsNullOrEmpty(options.ModelFile)?installation.Runtime("models/assistant-qwen3-4b-q4_k_m.gguf"):options.ModelFile;
            var metrics=new WrapPanel { Margin=new Thickness(0,20,0,0) };
            foreach(var item in new[]{new[]{rows.Count.ToString(),"历史任务"},new[]{rows.Count(r=>r.State=="完成").ToString(),"已完成"},new[]{repository.Learning().Count.ToString(),"学习资料"},new[]{File.Exists(installation.Runtime("inference/llama-cli.exe"))&&File.Exists(model)?"已就绪":"待配置","推理引擎"}}) {
                var tile=new Border { Background=UiTheme.Tint(UiTheme.Accent,0.94),CornerRadius=new CornerRadius(10),Padding=new Thickness(18,12,18,12),Margin=new Thickness(0,0,14,0),MinWidth=132 };var stack=new StackPanel();
                stack.Children.Add(new TextBlock { Text=item[0],FontSize=19,FontWeight=FontWeights.Bold,Foreground=UiTheme.Brush(UiTheme.Accent) });
                stack.Children.Add(new TextBlock { Text=item[1],FontSize=11,Foreground=UiTheme.Brush(UiTheme.Muted),Margin=new Thickness(0,4,0,0) });tile.Child=stack;metrics.Children.Add(tile);
            }
            intro.Children.Add(metrics);hero.Child=intro;root.Children.Add(hero);
            root.Children.Add(new TextBlock { Text="功能入口",FontSize=16,FontWeight=FontWeights.SemiBold,Foreground=UiTheme.Brush(UiTheme.Ink),Margin=new Thickness(6,22,0,10) });
            var cards=new WrapPanel();
            foreach(var item in new[]{new[]{"文件检查","跨文件核对、逻辑一致性与事实数字检查","核对"},new[]{"表格分析","按记录匹配多个工作表，检查金额与日期","分析"},new[]{"文本撰写","基于学习资料撰写并导出多种办公格式","撰写"},new[]{"连续润色","保留上下文的逐段修改与事实约束","润色"},new[]{"历史记录","继续、导出或管理已有任务","查看"},new[]{"学习库","沉淀范文、格式说明与参考资料","管理"}}) {
                string target=item[0];var card=new Border { Style=UiTheme.Card(UiTheme.Accent),Width=352,MinHeight=158 };var stack=new StackPanel();
                stack.Children.Add(new TextBlock { Text=item[0],FontSize=17,FontWeight=FontWeights.SemiBold,Foreground=UiTheme.Brush(UiTheme.Ink) });
                stack.Children.Add(new TextBlock { Text=item[1],FontSize=12,TextWrapping=TextWrapping.Wrap,MinHeight=42,Foreground=UiTheme.Brush(UiTheme.Muted),Margin=new Thickness(0,8,0,14) });
                var enter=MakeButton(item[2]+"  →",()=>OpenPage(target,null));enter.HorizontalAlignment=HorizontalAlignment.Left;enter.Style=UiTheme.SoftButton(UiTheme.Accent);stack.Children.Add(enter);card.Child=stack;cards.Children.Add(card);
            }
            root.Children.Add(cards);Show(root);
        }
        void Show(UIElement element) { body.Content=new ScrollViewer { Content=element,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,HorizontalContentAlignment=HorizontalAlignment.Stretch }; }
        void MarkEdited() { if(busy)return;dirty=true;edited=DateTime.UtcNow;editVersion++; }
        void SaveCurrent() { if(active==null)return;capture();pendingSave.GetAwaiter().GetResult();repository.Save(active);dirty=false; }
        async void SaveWhenIdle(object sender,EventArgs args) {
            if(!dirty||busy||saving||composing||active==null||(DateTime.UtcNow-edited).TotalSeconds<3)return;capture();var snapshot=JsonText.Copy(active);int version=editVersion;saving=true;
            try { pendingSave=Task.Run(()=>repository.Save(snapshot));await pendingSave;if(active!=null&&active.Id==snapshot.Id&&version==editVersion)dirty=false; }
            catch(Exception error) { status.Text="自动保存失败："+error.Message; }finally { saving=false; }
        }
        void OpenPage(string feature,OfficeTask restored) {
            if(busy)return;SaveCurrent();capture=()=>{};active=null;page=feature;pageTitle.Text=feature;ApplyPreferences();
            if(new[]{"文件检查","表格分析","文本撰写","连续润色"}.Contains(feature)) { if(restored!=null)active=restored;else if(sessions.ContainsKey(feature))active=sessions[feature];else active=repository.NewTask(feature);sessions[feature]=active; }
            if(feature=="工作台")ShowHome();else if(feature=="文件检查"||feature=="表格分析")ShowReview(feature=="表格分析");else if(feature=="文本撰写")ShowWriting();else if(feature=="连续润色")ShowPolishing();else if(feature=="历史记录")ShowHistory();else if(feature=="学习库")ShowLearning();else ShowSettings();dirty=false;
        }
        void ResetTask() { if(active==null)return;string feature=active.Feature;SaveCurrent();sessions.Remove(feature);active=null;OpenPage(feature,null); }
        void AddKeywords(StackPanel target,TextBox request,IEnumerable<string> words) { var row=new WrapPanel();foreach(string word in words) { string term=word;row.Children.Add(MakeButton(word,()=>{request.AppendText((String.IsNullOrWhiteSpace(request.Text)?"":Environment.NewLine)+term);request.CaretIndex=request.Text.Length;request.Focus();})); }target.Children.Add(row); }
        async void RunJob(string action,Func<OfficeTask,TaskLogic,CancellationToken,string> work,Action<OfficeTask,string> apply) {
            if(busy||active==null)return;SaveCurrent();var snapshot=JsonText.Copy(active);repository.Record(snapshot,action,snapshot.Request,"开始处理","处理中");busy=true;body.IsEnabled=false;navigation.IsEnabled=false;cancelButton.IsEnabled=true;progress.Visibility=Visibility.Visible;cancellation=new CancellationTokenSource();
            try {
                Action<string> report=message=>Dispatcher.BeginInvoke((Action)(()=>status.Text=message));
                string result=await Task.Run(()=> { var local=new LocalTextModel(installation,repository,options,()=>repository.ModelBeginning(snapshot),report);var logic=new TaskLogic(repository,installation,local,report);return work(snapshot,logic,cancellation.Token); });
                active=snapshot;sessions[active.Feature]=active;apply(active,result);repository.Record(active,action,active.Request,result,"完成");status.Text=action+"完成，已保存历史。";
                if(options.Sound)System.Media.SystemSounds.Asterisk.Play();if(options.Notify) { notifications.Icon=System.Drawing.SystemIcons.Information;notifications.Visible=true;notifications.ShowBalloonTip(3500,"办公助手4",action+"完成",System.Windows.Forms.ToolTipIcon.Info); }
            }catch(OperationCanceledException) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,"本轮取消，保留已有内容。","已取消");status.Text="已取消，已有内容已保留。"; }
            catch(Exception error) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,error.Message,"失败");status.Text=action+"失败，已有内容已保留。";MessageBox.Show(this,error.Message,action,MessageBoxButton.OK,MessageBoxImage.Information); }
            finally { busy=false;body.IsEnabled=true;navigation.IsEnabled=true;cancelButton.IsEnabled=false;progress.Visibility=Visibility.Collapsed;cancellation.Dispose();cancellation=null;dirty=false; }
        }
        string SaveFile(string extension,string title) {
            string folder=installation.ExportDirectory(options);Directory.CreateDirectory(folder);string name=String.Concat(title.Select(c=>Path.GetInvalidFileNameChars().Contains(c)?'_':c));if(name.Length>80)name=name.Substring(0,80);
            var picker=new SaveFileDialog { InitialDirectory=folder,FileName=name+"."+extension,Filter=extension.ToUpperInvariant()+" 文件|*."+extension,OverwritePrompt=true };return picker.ShowDialog(this)==true?picker.FileName:null;
        }
        void ExportDraft() { SaveCurrent();string destination=SaveFile(active.Format.ToLowerInvariant(),active.Title);if(destination==null)return;RunJob("导出文档",(task,logic,token)=>new DocumentOutput(installation,repository).Export(task,destination,token),(task,result)=>{}); }
        void OnClosing(object sender,CancelEventArgs args) { if(busy) { if(cancellation!=null)cancellation.Cancel();args.Cancel=true;status.Text="正在完成或取消当前操作，结束后可关闭窗口。";return; }try { SaveCurrent(); }catch(Exception error) { args.Cancel=MessageBox.Show(this,"保存失败："+error.Message+"\n仍然退出吗？","关闭",MessageBoxButton.YesNo)!=MessageBoxResult.Yes; } }
    }
}
