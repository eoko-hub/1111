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
        DockPanel shell;StackPanel navigation;ContentControl body;TextBlock pageTitle,status;Button cancelButton;
        OfficeTask active;Action capture=()=>{};CancellationTokenSource cancellation;bool busy,dirty,composing,saving;int editVersion;DateTime edited;
        Task pendingSave=Task.FromResult(0);DispatcherTimer autosave;string page="文件检查";
        readonly System.Windows.Forms.NotifyIcon notifications=new System.Windows.Forms.NotifyIcon();
        public WorkspaceWindow(Installation app,Repository data) {
            installation=app;repository=data;options=repository.Options();Title="办公助手4";Width=1380;Height=900;MinWidth=820;MinHeight=620;WindowStartupLocation=WindowStartupLocation.CenterScreen;
            BuildShell();ApplyPreferences();OpenPage("文件检查",null);autosave=new DispatcherTimer { Interval=TimeSpan.FromSeconds(1) };autosave.Tick+=SaveWhenIdle;autosave.Start();
            Closing+=OnClosing;Closed+=(s,e)=>{autosave.Stop();notifications.Dispose();};
        }
        void BuildShell() {
            shell=new DockPanel { LastChildFill=true };Content=shell;
            var top=new DockPanel { Margin=new Thickness(24,18,24,14),LastChildFill=true };DockPanel.SetDock(top,Dock.Top);shell.Children.Add(top);
            var brand=new TextBlock { Text="OFFICE ASSISTANT  4",FontSize=13,FontWeight=FontWeights.SemiBold,Margin=new Thickness(0,0,30,0),VerticalAlignment=VerticalAlignment.Center };DockPanel.SetDock(brand,Dock.Left);top.Children.Add(brand);
            pageTitle=new TextBlock { FontSize=25,FontWeight=FontWeights.SemiBold };top.Children.Add(pageTitle);
            var bottom=new DockPanel { Margin=new Thickness(22,8,22,12),LastChildFill=true };DockPanel.SetDock(bottom,Dock.Bottom);shell.Children.Add(bottom);
            cancelButton=MakeButton("取消当前任务",()=>{if(cancellation!=null)cancellation.Cancel();});cancelButton.IsEnabled=false;DockPanel.SetDock(cancelButton,Dock.Right);bottom.Children.Add(cancelButton);
            status=new TextBlock { Text="就绪 · 离线处理",TextWrapping=TextWrapping.Wrap,VerticalAlignment=VerticalAlignment.Center };bottom.Children.Add(status);
            navigation=new StackPanel { Width=175,Margin=new Thickness(14,10,12,12) };DockPanel.SetDock(navigation,Dock.Left);shell.Children.Add(navigation);
            foreach(string name in new[]{"文件检查","表格分析","文本撰写","连续润色","历史记录","学习库","设置"}) { string destination=name;var button=MakeButton(name,()=>OpenPage(destination,null));button.HorizontalContentAlignment=HorizontalAlignment.Left;button.Margin=new Thickness(0,0,0,8);navigation.Children.Add(button); }
            body=new ContentControl { Margin=new Thickness(4,8,18,8),HorizontalContentAlignment=HorizontalAlignment.Stretch,VerticalContentAlignment=VerticalAlignment.Stretch };shell.Children.Add(body);
        }
        static Color ColorOf(string value) { try { return (Color)ColorConverter.ConvertFromString(value); }catch { return Color.FromRgb(39,105,165); } }
        static SolidColorBrush Mix(Color accent,double white) { return new SolidColorBrush(Color.FromRgb((byte)(accent.R*(1-white)+255*white),(byte)(accent.G*(1-white)+255*white),(byte)(accent.B*(1-white)+255*white))); }
        void ApplyPreferences() {
            var color=ColorOf(options.Accent);Background=Mix(color,0.94);Foreground=new SolidColorBrush(Color.FromRgb(29,48,67));FontFamily=new FontFamily(String.IsNullOrEmpty(options.Typeface)?"Microsoft YaHei UI":options.Typeface);FontSize=Math.Max(12,Math.Min(24,options.TextSize));
            var buttonStyle=new Style(typeof(Button));buttonStyle.Setters.Add(new Setter(Control.PaddingProperty,new Thickness(13,9,13,9)));buttonStyle.Setters.Add(new Setter(Control.MarginProperty,new Thickness(3)));buttonStyle.Setters.Add(new Setter(Control.BackgroundProperty,Mix(color,0.82)));buttonStyle.Setters.Add(new Setter(Control.BorderBrushProperty,Mix(color,0.55)));buttonStyle.Setters.Add(new Setter(Control.BorderThicknessProperty,new Thickness(1)));buttonStyle.Setters.Add(new Setter(Control.HorizontalContentAlignmentProperty,HorizontalAlignment.Center));Resources[typeof(Button)]=buttonStyle;
            var textStyle=new Style(typeof(TextBox));textStyle.Setters.Add(new Setter(Control.PaddingProperty,new Thickness(10,8,10,8)));textStyle.Setters.Add(new Setter(Control.MarginProperty,new Thickness(3)));textStyle.Setters.Add(new Setter(Control.BackgroundProperty,Brushes.White));textStyle.Setters.Add(new Setter(Control.BorderBrushProperty,Mix(color,0.6)));textStyle.Setters.Add(new Setter(TextBoxBase.SelectionBrushProperty,new SolidColorBrush(color)));textStyle.Setters.Add(new Setter(TextBoxBase.SelectionOpacityProperty,0.75));
            var focus=new Trigger { Property=UIElement.IsKeyboardFocusWithinProperty,Value=true };focus.Setters.Add(new Setter(Control.BorderBrushProperty,new SolidColorBrush(color)));focus.Setters.Add(new Setter(Control.BackgroundProperty,Mix(color,0.95)));textStyle.Triggers.Add(focus);Resources[typeof(TextBox)]=textStyle;
            foreach(Button button in navigation.Children) { bool selected=(string)button.Content==page;button.Background=selected?new SolidColorBrush(color):Mix(color,0.87);button.Foreground=selected?Brushes.White:Foreground; }
        }
        Button MakeButton(string title,Action action) { var button=new Button { Content=title };button.Click+=(s,e)=>{try { action(); }catch(Exception error) { MessageBox.Show(this,error.Message,"办公助手4",MessageBoxButton.OK,MessageBoxImage.Information); }};return button; }
        TextBlock Note(string text) { return new TextBlock { Text=text,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(6,8,6,6),Foreground=new SolidColorBrush(Color.FromRgb(76,95,112)) }; }
        TextBox Edit(string value,bool multiline=true,bool readOnly=false) {
            var editor=new TextBox { Text=TextRules.Newlines(value).Replace("\n",Environment.NewLine),AcceptsReturn=multiline,AcceptsTab=multiline,TextWrapping=multiline?TextWrapping.Wrap:TextWrapping.NoWrap,VerticalScrollBarVisibility=multiline?ScrollBarVisibility.Auto:ScrollBarVisibility.Hidden,HorizontalScrollBarVisibility=ScrollBarVisibility.Auto,IsReadOnly=readOnly,MinHeight=multiline?160:36 };
            editor.TextChanged+=(s,e)=>{if(!readOnly)MarkEdited();};TextCompositionManager.AddPreviewTextInputStartHandler(editor,(s,e)=>composing=true);TextCompositionManager.AddPreviewTextInputUpdateHandler(editor,(s,e)=>composing=true);editor.PreviewTextInput+=(s,e)=>composing=false;editor.LostKeyboardFocus+=(s,e)=>composing=false;return editor;
        }
        ComboBox Choice(IEnumerable<string> values,string selected) { var box=new ComboBox { Margin=new Thickness(4),Padding=new Thickness(8),MinWidth=95,VerticalContentAlignment=VerticalAlignment.Center };foreach(string value in values)box.Items.Add(value);box.SelectedItem=selected;if(box.SelectedIndex<0)box.SelectedIndex=0;box.SelectionChanged+=(s,e)=>MarkEdited();return box; }
        WrapPanel Actions(params UIElement[] controls) { var wrap=new WrapPanel { Margin=new Thickness(0,3,0,5) };foreach(var control in controls)wrap.Children.Add(control);return wrap; }
        StackPanel Panel() { return new StackPanel { Margin=new Thickness(7),MinWidth=290 }; }
        Border Card(UIElement content) { return new Border { Background=Brushes.White,Padding=new Thickness(10),Margin=new Thickness(4),CornerRadius=new CornerRadius(8),BorderThickness=new Thickness(1),BorderBrush=Mix(ColorOf(options.Accent),0.84),Child=content }; }
        Grid Columns(UIElement left,UIElement right) {
            var grid=new Grid();grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(40,GridUnitType.Star) });grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(60,GridUnitType.Star) });grid.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });grid.Children.Add(left);grid.Children.Add(right);Grid.SetColumn(right,1);
            grid.SizeChanged+=(s,e)=>{bool stack=grid.ActualWidth<1000*(FontSize/14);if(stack) { grid.ColumnDefinitions[0].Width=new GridLength(1,GridUnitType.Star);grid.ColumnDefinitions[1].Width=new GridLength(0);if(grid.RowDefinitions.Count==1)grid.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });Grid.SetColumn(right,0);Grid.SetRow(right,1); }else { grid.ColumnDefinitions[0].Width=new GridLength(40,GridUnitType.Star);grid.ColumnDefinitions[1].Width=new GridLength(60,GridUnitType.Star);Grid.SetColumn(right,1);Grid.SetRow(right,0); } };return grid;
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
            if(feature=="文件检查"||feature=="表格分析")ShowReview(feature=="表格分析");else if(feature=="文本撰写")ShowWriting();else if(feature=="连续润色")ShowPolishing();else if(feature=="历史记录")ShowHistory();else if(feature=="学习库")ShowLearning();else ShowSettings();dirty=false;
        }
        void ResetTask() { if(active==null)return;string feature=active.Feature;SaveCurrent();sessions.Remove(feature);active=null;OpenPage(feature,null); }
        void AddKeywords(StackPanel target,TextBox request,IEnumerable<string> words) { var row=new WrapPanel();foreach(string word in words) { string term=word;row.Children.Add(MakeButton(word,()=>{request.AppendText((String.IsNullOrWhiteSpace(request.Text)?"":Environment.NewLine)+term);request.CaretIndex=request.Text.Length;request.Focus();})); }target.Children.Add(row); }
        async void RunJob(string action,Func<OfficeTask,TaskLogic,CancellationToken,string> work,Action<OfficeTask,string> apply) {
            if(busy||active==null)return;SaveCurrent();var snapshot=JsonText.Copy(active);repository.Record(snapshot,action,snapshot.Request,"开始处理","处理中");busy=true;body.IsEnabled=false;navigation.IsEnabled=false;cancelButton.IsEnabled=true;cancellation=new CancellationTokenSource();
            try {
                string result=await Task.Run(()=> { var local=new LocalTextModel(installation,repository,options,()=>repository.ModelBeginning(snapshot));var logic=new TaskLogic(repository,installation,local,message=>Dispatcher.BeginInvoke((Action)(()=>status.Text=message)));return work(snapshot,logic,cancellation.Token); });
                active=snapshot;sessions[active.Feature]=active;apply(active,result);repository.Record(active,action,active.Request,result,"完成");status.Text=action+"完成，已保存历史。";
                if(options.Sound)System.Media.SystemSounds.Asterisk.Play();if(options.Notify) { notifications.Icon=System.Drawing.SystemIcons.Information;notifications.Visible=true;notifications.ShowBalloonTip(3500,"办公助手4",action+"完成",System.Windows.Forms.ToolTipIcon.Info); }
            }catch(OperationCanceledException) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,"本轮取消，保留已有内容。","已取消");status.Text="已取消，已有内容已保留。"; }
            catch(Exception error) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,error.Message,"失败");status.Text=action+"失败，已有内容已保留。";MessageBox.Show(this,error.Message,action,MessageBoxButton.OK,MessageBoxImage.Information); }
            finally { busy=false;body.IsEnabled=true;navigation.IsEnabled=true;cancelButton.IsEnabled=false;cancellation.Dispose();cancellation=null;dirty=false; }
        }
        string SaveFile(string extension,string title) {
            string folder=installation.ExportDirectory(options);Directory.CreateDirectory(folder);string name=String.Concat(title.Select(c=>Path.GetInvalidFileNameChars().Contains(c)?'_':c));if(name.Length>80)name=name.Substring(0,80);
            var picker=new SaveFileDialog { InitialDirectory=folder,FileName=name+"."+extension,Filter=extension.ToUpperInvariant()+" 文件|*."+extension,OverwritePrompt=true };return picker.ShowDialog(this)==true?picker.FileName:null;
        }
        void ExportDraft() { SaveCurrent();string destination=SaveFile(active.Format.ToLowerInvariant(),active.Title);if(destination==null)return;RunJob("导出文档",(task,logic,token)=>new DocumentOutput(installation,repository).Export(task,destination,token),(task,result)=>{}); }
        void OnClosing(object sender,CancelEventArgs args) { if(busy) { if(cancellation!=null)cancellation.Cancel();args.Cancel=true;status.Text="正在完成或取消当前操作，结束后可关闭窗口。";return; }try { SaveCurrent(); }catch(Exception error) { args.Cancel=MessageBox.Show(this,"保存失败："+error.Message+"\n仍然退出吗？","关闭",MessageBoxButton.YesNo)!=MessageBoxResult.Yes; } }
    }
}
