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
using System.Windows.Media.Effects;
using System.Windows.Threading;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow : Window {
        readonly Installation installation;readonly Repository repository;UserOptions options;
        readonly Dictionary<string,OfficeTask> sessions=new Dictionary<string,OfficeTask>();
        DockPanel shell;StackPanel navigation;ContentControl body;TextBlock pageTitle,status;Button cancelButton;
        Border navIndicator;Grid navHost;ProgressBar jobProgress;TranslateTransform navShift;
        System.Windows.Shapes.Path spinner;RotateTransform spinnerSpin;Border statusBand;
        OfficeTask active;Action capture=()=>{};CancellationTokenSource cancellation;bool busy,dirty,composing,saving;int editVersion;DateTime edited;
        Task pendingSave=Task.FromResult(0);DispatcherTimer autosave,progressTicker;string page="文件检查";double progressValue;double spinnerAngle;
        readonly System.Windows.Forms.NotifyIcon notifications=new System.Windows.Forms.NotifyIcon();
        public WorkspaceWindow(Installation app,Repository data) {
            installation=app;repository=data;options=repository.Options();Title="知策办公 4";Width=1380;Height=900;MinWidth=820;MinHeight=620;WindowStartupLocation=WindowStartupLocation.CenterScreen;
            BuildShell();ApplyPreferences();OpenPage("文件检查",null);autosave=new DispatcherTimer { Interval=TimeSpan.FromSeconds(1) };autosave.Tick+=SaveWhenIdle;autosave.Start();
            progressTicker=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(28) };progressTicker.Tick+=AnimateIndicator;progressTicker.Tick+=AdvanceProgress;progressTicker.Tick+=SpinLoading;progressTicker.Start();
            Closing+=OnClosing;Closed+=(s,e)=>{autosave.Stop();progressTicker.Stop();notifications.Dispose();};
        }
        void BuildShell() {
            shell=new DockPanel { LastChildFill=true };Content=shell;
            var top=new DockPanel { Margin=new Thickness(22,16,22,10),LastChildFill=true };DockPanel.SetDock(top,Dock.Top);shell.Children.Add(top);
            var brand=new TextBlock { Text="ZHI CE OFFICE  4",FontSize=13,FontWeight=FontWeights.Bold,Margin=new Thickness(0,0,30,0),VerticalAlignment=VerticalAlignment.Center,Foreground=new SolidColorBrush(ColorOf(options.Accent)) };DockPanel.SetDock(brand,Dock.Left);top.Children.Add(brand);
            pageTitle=new TextBlock { FontSize=26,FontWeight=FontWeights.SemiBold,Foreground=new SolidColorBrush(Color.FromRgb(31,29,43)) };top.Children.Add(pageTitle);
            jobProgress=new ProgressBar { Height=6,Minimum=0,Maximum=100,Value=0,Margin=new Thickness(22,0,22,10),Visibility=Visibility.Collapsed,Foreground=new SolidColorBrush(ColorOf(options.Accent)),Background=Mix(ColorOf(options.Accent),0.88) };DockPanel.SetDock(jobProgress,Dock.Top);shell.Children.Add(jobProgress);
            var bottom=new DockPanel { Margin=new Thickness(22,8,22,12),LastChildFill=true };DockPanel.SetDock(bottom,Dock.Bottom);shell.Children.Add(bottom);
            cancelButton=MakeButton("取消当前任务",()=>{if(cancellation!=null)cancellation.Cancel();});cancelButton.IsEnabled=false;DockPanel.SetDock(cancelButton,Dock.Right);bottom.Children.Add(cancelButton);
            spinnerSpin=new RotateTransform(0);
            spinner=new System.Windows.Shapes.Path { Width=22,Height=22,Stretch=Stretch.Fill,Stroke=new SolidColorBrush(ColorOf(options.Accent)),StrokeThickness=3,StrokeStartLineCap=PenLineCap.Round,StrokeEndLineCap=PenLineCap.Round,Data=ArcGeometry(),RenderTransform=spinnerSpin,RenderTransformOrigin=new Point(0.5,0.5),Visibility=Visibility.Collapsed,Margin=new Thickness(0,0,12,0),VerticalAlignment=VerticalAlignment.Center };DockPanel.SetDock(spinner,Dock.Left);bottom.Children.Add(spinner);
            status=new TextBlock { Text="就绪 · 离线处理",TextWrapping=TextWrapping.Wrap,VerticalAlignment=VerticalAlignment.Center,FontSize=15,FontWeight=FontWeights.SemiBold,Foreground=new SolidColorBrush(Color.FromRgb(92,88,110)) };
            statusBand=new Border { Background=new SolidColorBrush(Color.FromRgb(235,242,252)),CornerRadius=new CornerRadius(10),Padding=new Thickness(12,8,12,8),Child=status };bottom.Children.Add(statusBand);
            navHost=new Grid { Width=188,Margin=new Thickness(10,10,10,12) };DockPanel.SetDock(navHost,Dock.Left);shell.Children.Add(navHost);
            navigation=new StackPanel();navHost.Children.Add(navigation);
            navShift=new TranslateTransform(0,0);navIndicator=new Border { Width=4,Height=42,HorizontalAlignment=HorizontalAlignment.Left,VerticalAlignment=VerticalAlignment.Top,CornerRadius=new CornerRadius(2),RenderTransform=navShift };Grid.SetZIndex(navIndicator,1);navHost.Children.Add(navIndicator);
            foreach(string name in new[]{"文件检查","表格分析","文本撰写","连续润色","历史记录","学习库","设置"}) { string destination=name;var button=MakeButton(name,()=>OpenPage(destination,null));button.HorizontalContentAlignment=HorizontalAlignment.Left;button.Padding=new Thickness(16,11,16,11);button.MinHeight=44;button.Margin=new Thickness(0,0,0,5);navigation.Children.Add(button); }
            body=new ContentControl { Margin=new Thickness(4,8,18,8),HorizontalContentAlignment=HorizontalAlignment.Stretch,VerticalContentAlignment=VerticalAlignment.Stretch };shell.Children.Add(body);
        }
        static Color ColorOf(string value) { try { return (Color)ColorConverter.ConvertFromString(value); }catch { return Color.FromRgb(103,80,164); } }
        static SolidColorBrush Mix(Color accent,double white) { return new SolidColorBrush(Color.FromRgb((byte)(accent.R*(1-white)+255*white),(byte)(accent.G*(1-white)+255*white),(byte)(accent.B*(1-white)+255*white))); }
        static SolidColorBrush Deepen(Color accent,double amount) { return new SolidColorBrush(Color.FromRgb((byte)(accent.R*(1-amount)),(byte)(accent.G*(1-amount)),(byte)(accent.B*(1-amount)))); }
        static DropShadowEffect Elevation(int level) { double blur=level<=1?7:16,depth=level<=1?2:5,opacity=level<=1?0.10:0.18;return new DropShadowEffect { Color=Color.FromRgb(25,20,45),BlurRadius=blur,ShadowDepth=depth,Opacity=opacity,RenderingBias=RenderingBias.Performance }; }
        static Geometry ArcGeometry() {
            var fig=new PathFigure { StartPoint=new Point(18,11) };
            fig.Segments.Add(new ArcSegment { Point=new Point(4,11),Size=new Size(7,7),RotationAngle=0,SweepDirection=SweepDirection.Clockwise,IsLargeArc=true });
            var geo=new PathGeometry();geo.Figures.Add(fig);return geo;
        }
        void SpinLoading(object sender,EventArgs e) {
            if(spinner.Visibility!=Visibility.Visible)return;
            spinnerAngle=(spinnerAngle+9)%360;spinnerSpin.Angle=spinnerAngle;
        }
        void ApplyPreferences() {
            var color=ColorOf(options.Accent);
            Background=new SolidColorBrush(Color.FromRgb(245,243,249));Foreground=new SolidColorBrush(Color.FromRgb(31,29,43));FontFamily=new FontFamily(String.IsNullOrEmpty(options.Typeface)?"Microsoft YaHei UI":options.Typeface);FontSize=Math.Max(12,Math.Min(24,options.TextSize));
            var buttonStyle=new Style(typeof(Button));buttonStyle.Setters.Add(new Setter(Control.PaddingProperty,new Thickness(15,9,15,9)));buttonStyle.Setters.Add(new Setter(Control.MarginProperty,new Thickness(3)));buttonStyle.Setters.Add(new Setter(Control.ForegroundProperty,Brushes.White));buttonStyle.Setters.Add(new Setter(Control.FontWeightProperty,FontWeights.Medium));buttonStyle.Setters.Add(new Setter(Control.BorderThicknessProperty,new Thickness(0)));buttonStyle.Setters.Add(new Setter(Control.CursorProperty,Cursors.Hand));buttonStyle.Setters.Add(new Setter(Control.HorizontalContentAlignmentProperty,HorizontalAlignment.Center));
            var btnNormal=new Setter(Control.BackgroundProperty,new SolidColorBrush(color));buttonStyle.Setters.Add(btnNormal);
            var over=new Trigger { Property=UIElement.IsMouseOverProperty,Value=true };over.Setters.Add(new Setter(Control.BackgroundProperty,Deepen(color,0.16)));buttonStyle.Triggers.Add(over);
            var pressed=new Trigger { Property=Button.IsPressedProperty,Value=true };pressed.Setters.Add(new Setter(Control.BackgroundProperty,Deepen(color,0.28)));buttonStyle.Triggers.Add(pressed);
            var disabled=new Trigger { Property=UIElement.IsEnabledProperty,Value=false };disabled.Setters.Add(new Setter(Control.BackgroundProperty,Mix(color,0.62)));buttonStyle.Triggers.Add(disabled);
            Resources[typeof(Button)]=buttonStyle;
            var textStyle=new Style(typeof(TextBox));textStyle.Setters.Add(new Setter(Control.PaddingProperty,new Thickness(11,9,11,9)));textStyle.Setters.Add(new Setter(Control.MarginProperty,new Thickness(3)));textStyle.Setters.Add(new Setter(Control.BackgroundProperty,new SolidColorBrush(Color.FromRgb(252,251,255))));textStyle.Setters.Add(new Setter(Control.BorderBrushProperty,Mix(color,0.72)));textStyle.Setters.Add(new Setter(Control.BorderThicknessProperty,new Thickness(1)));textStyle.Setters.Add(new Setter(Control.FontSizeProperty,FontSize));textStyle.Setters.Add(new Setter(TextBoxBase.SelectionBrushProperty,new SolidColorBrush(color)));textStyle.Setters.Add(new Setter(TextBoxBase.SelectionOpacityProperty,0.45));
            var focus=new Trigger { Property=UIElement.IsKeyboardFocusWithinProperty,Value=true };focus.Setters.Add(new Setter(Control.BorderBrushProperty,new SolidColorBrush(color)));focus.Setters.Add(new Setter(Control.BorderThicknessProperty,new Thickness(2)));focus.Setters.Add(new Setter(Control.BackgroundProperty,Brushes.White));textStyle.Triggers.Add(focus);Resources[typeof(TextBox)]=textStyle;
            foreach(Button button in navigation.Children) { bool selected=(string)button.Content==page;button.Background=selected?new SolidColorBrush(color):Mix(color,0.80);button.Foreground=selected?Brushes.White:new SolidColorBrush(Color.FromRgb(70,64,90));button.FontWeight=selected?FontWeights.SemiBold:FontWeights.Normal;button.Effect=null; }
            navIndicator.Background=new SolidColorBrush(color);jobProgress.Foreground=new SolidColorBrush(color);jobProgress.Background=Mix(color,0.88);
            PositionIndicator();
        }
        double navTargetY=-1;
        void PositionIndicator() {
            int index=-1;for(int i=0;i<navigation.Children.Count;i++) { var b=navigation.Children[i] as Button;if(b!=null && (string)b.Content==page) { index=i;break; } }
            if(index<0)return;
            navTargetY=index*49.0+1;
            if(progressTicker==null) { navShift.Y=navTargetY;return; }
            if(Math.Abs(navShift.Y-navTargetY)<0.5) { navShift.Y=navTargetY;return; }
        }
        void AnimateIndicator(object sender,EventArgs e) {
            if(Math.Abs(navShift.Y-navTargetY)<0.6) { navShift.Y=navTargetY;return; }
            navShift.Y+=(navTargetY-navShift.Y)*0.32;
        }
        void AdvanceProgress(object sender,EventArgs e) {
            if(!busy)return;
            if(progressValue<90) { progressValue+=Math.Max(0.4,(92-progressValue)*0.05);jobProgress.Value=progressValue; }
        }
        void StartProgress() {
            progressValue=4;jobProgress.Value=4;jobProgress.Visibility=Visibility.Visible;
            spinner.Visibility=Visibility.Visible;spinnerAngle=0;spinnerSpin.Angle=0;
            statusBand.Background=new SolidColorBrush(ColorOf(options.Accent));
            status.Foreground=Brushes.White;status.FontWeight=FontWeights.Bold;status.FontSize=Math.Max(15,FontSize+1);
            status.Text="正在处理，请稍候…";
        }
        void FinishProgress(bool ok) {
            progressValue=100;jobProgress.Value=100;
            spinner.Visibility=Visibility.Collapsed;
            statusBand.Background=new SolidColorBrush(Color.FromRgb(235,242,252));
            status.Foreground=new SolidColorBrush(Color.FromRgb(92,88,110));status.FontWeight=FontWeights.SemiBold;status.FontSize=15;
            var hide=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(600) };hide.Tick+=(s,e)=>{jobProgress.Visibility=Visibility.Collapsed;((DispatcherTimer)s).Stop();};hide.Start();
        }
        Button MakeButton(string title,Action action) {
            var button=new Button { Content=title };
            button.Click+=(s,e)=>{try { action(); }catch(Exception error) { MessageBox.Show(this,error.Message,"知策办公 4",MessageBoxButton.OK,MessageBoxImage.Information); }};return button;
        }
        TextBlock Note(string text) { return new TextBlock { Text=text,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(6,8,6,6),Foreground=new SolidColorBrush(Color.FromRgb(92,88,110)) }; }
        TextBox Edit(string value,bool multiline=true,bool readOnly=false) {
            var editor=new TextBox { Text=TextRules.Newlines(value).Replace("\n",Environment.NewLine),AcceptsReturn=multiline,AcceptsTab=multiline,TextWrapping=multiline?TextWrapping.Wrap:TextWrapping.NoWrap,VerticalScrollBarVisibility=multiline?ScrollBarVisibility.Auto:ScrollBarVisibility.Hidden,HorizontalScrollBarVisibility=ScrollBarVisibility.Auto,IsReadOnly=readOnly,MinHeight=multiline?160:36 };
            editor.TextChanged+=(s,e)=>{if(!readOnly)MarkEdited();};TextCompositionManager.AddPreviewTextInputStartHandler(editor,(s,e)=>composing=true);TextCompositionManager.AddPreviewTextInputUpdateHandler(editor,(s,e)=>composing=true);editor.PreviewTextInput+=(s,e)=>composing=false;editor.LostKeyboardFocus+=(s,e)=>composing=false;return editor;
        }
        ComboBox Choice(IEnumerable<string> values,string selected) { var box=new ComboBox { Margin=new Thickness(4),Padding=new Thickness(8),MinWidth=95,VerticalContentAlignment=VerticalAlignment.Center };foreach(string value in values)box.Items.Add(value);box.SelectedItem=selected;if(box.SelectedIndex<0)box.SelectedIndex=0;box.SelectionChanged+=(s,e)=>MarkEdited();return box; }
        WrapPanel Actions(params UIElement[] controls) { var wrap=new WrapPanel { Margin=new Thickness(0,3,0,5) };foreach(var control in controls)wrap.Children.Add(control);return wrap; }
        StackPanel Panel() { return new StackPanel { Margin=new Thickness(7),MinWidth=290 }; }
        Border Card(UIElement content) {
            var color=ColorOf(options.Accent);
            var border=new Border { Background=Brushes.White,Padding=new Thickness(14),Margin=new Thickness(6),CornerRadius=new CornerRadius(14),BorderThickness=new Thickness(0,3,0,0),BorderBrush=new SolidColorBrush(color),Child=content,Effect=Elevation(1),RenderTransformOrigin=new Point(0.5,0.5),RenderTransform=new TranslateTransform(0,0) };
            var style=new Style(typeof(Border));
            var lift=new Trigger { Property=UIElement.IsMouseOverProperty,Value=true };
            lift.Setters.Add(new Setter(UIElement.RenderTransformProperty,new TranslateTransform(0,-4)));
            lift.Setters.Add(new Setter(UIElement.EffectProperty,Elevation(2)));
            style.Triggers.Add(lift);
            border.Style=style;
            return border;
        }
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
            if(busy||active==null)return;SaveCurrent();var snapshot=JsonText.Copy(active);repository.Record(snapshot,action,snapshot.Request,"开始处理","处理中");busy=true;body.IsEnabled=false;navigation.IsEnabled=false;cancelButton.IsEnabled=true;cancellation=new CancellationTokenSource();StartProgress();
            try {
                string result=await Task.Run(()=> { var local=new LocalTextModel(installation,repository,options,()=>repository.ModelBeginning(snapshot));var logic=new TaskLogic(repository,installation,local,message=>Dispatcher.BeginInvoke((Action)(()=>status.Text=message)));return work(snapshot,logic,cancellation.Token); });
                active=snapshot;sessions[active.Feature]=active;apply(active,result);repository.Record(active,action,active.Request,result,"完成");status.Text=action+"完成，已保存历史。";
                if(options.Sound)System.Media.SystemSounds.Asterisk.Play();if(options.Notify) { notifications.Icon=System.Drawing.SystemIcons.Information;notifications.Visible=true;notifications.ShowBalloonTip(3500,"知策办公 4",action+"完成",System.Windows.Forms.ToolTipIcon.Info); }
            }catch(OperationCanceledException) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,"本轮取消，保留已有内容。","已取消");status.Text="已取消，已有内容已保留。"; }
            catch(Exception error) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,error.Message,"失败");status.Text=action+"失败，已有内容已保留。";MessageBox.Show(this,error.Message,action,MessageBoxButton.OK,MessageBoxImage.Information); }
            finally { FinishProgress(true);busy=false;body.IsEnabled=true;navigation.IsEnabled=true;cancelButton.IsEnabled=false;cancellation.Dispose();cancellation=null;dirty=false; }
        }
        string SaveFile(string extension,string title) {
            string folder=installation.ExportDirectory(options);Directory.CreateDirectory(folder);string name=String.Concat(title.Select(c=>Path.GetInvalidFileNameChars().Contains(c)?'_':c));if(name.Length>80)name=name.Substring(0,80);
            var picker=new SaveFileDialog { InitialDirectory=folder,FileName=name+"."+extension,Filter=extension.ToUpperInvariant()+" 文件|*."+extension,OverwritePrompt=true };return picker.ShowDialog(this)==true?picker.FileName:null;
        }
        void ExportDraft() { SaveCurrent();string destination=SaveFile(active.Format.ToLowerInvariant(),active.Title);if(destination==null)return;RunJob("导出文档",(task,logic,token)=>new DocumentOutput(installation,repository).Export(task,destination,token),(task,result)=>{}); }
        void OnClosing(object sender,CancelEventArgs args) { if(busy) { if(cancellation!=null)cancellation.Cancel();args.Cancel=true;status.Text="正在完成或取消当前操作，结束后可关闭窗口。";return; }try { SaveCurrent(); }catch(Exception error) { args.Cancel=MessageBox.Show(this,"保存失败："+error.Message+"\n仍然退出吗？","关闭",MessageBoxButton.YesNo)!=MessageBoxResult.Yes; } }
    }
}
