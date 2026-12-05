using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow : Window {
        readonly Installation installation;readonly Repository repository;UserOptions options;
        readonly Dictionary<string,OfficeTask> sessions=new Dictionary<string,OfficeTask>();
        readonly Dictionary<string,Button> navigationButtons=new Dictionary<string,Button>();
        ScrollViewer navigation;ContentControl body;TextBlock pageTitle,pageDescription,status;Button cancelButton;
        OfficeTask active;Action capture=()=>{};CancellationTokenSource cancellation;bool busy,dirty,composing,saving;int editVersion;DateTime edited;
        Task pendingSave=Task.FromResult(0);DispatcherTimer autosave;string page="文件检查";
        readonly System.Windows.Forms.NotifyIcon notifications=new System.Windows.Forms.NotifyIcon();
        public WorkspaceWindow(Installation app,Repository data) {
            installation=app;repository=data;options=repository.Options();Title="知策办公 4";Width=1320;Height=860;MinWidth=820;MinHeight=620;WindowStartupLocation=WindowStartupLocation.CenterScreen;
            UseLayoutRounding=true;
            InitializeTheme();BuildShell();OpenPage("文件检查",null);autosave=new DispatcherTimer { Interval=TimeSpan.FromSeconds(1) };autosave.Tick+=SaveWhenIdle;autosave.Start();
            Closing+=OnClosing;Closed+=(s,e)=>{autosave.Stop();notifications.Dispose();};
        }
        void BuildShell() {
            var shell=new DockPanel();Content=shell;
            var rail=new DockPanel { Margin=new Thickness(12,16,12,14) };
            var railSurface=new Border { Width=178,Background=Rail,Child=rail };
            DockPanel.SetDock(railSurface,Dock.Left);shell.Children.Add(railSurface);
            var brand=new TextBlock { Text="知策办公",Foreground=Brushes.White,FontSize=19,
                FontWeight=FontWeights.SemiBold,Margin=new Thickness(9,2,0,24) };
            DockPanel.SetDock(brand,Dock.Top);rail.Children.Add(brand);

            var offline=new TextBlock { Text="本机运行",Foreground=RailMuted,FontSize=12,Margin=new Thickness(8,12,0,2) };
            DockPanel.SetDock(offline,Dock.Bottom);rail.Children.Add(offline);
            var links=new StackPanel();
            AddNavigationLink(links,"历史记录","全部任务","M3,3 H15 V15 H3 Z M6,7 H12 M6,11 H12");
            links.Children.Add(new TextBlock { Text="办公工具",Foreground=RailMuted,FontSize=12,Margin=new Thickness(8,17,0,5) });
            AddNavigationLink(links,"文件检查","文件检查","M5,2 H11 L15,6 V16 H5 Z M8,11 L10,13 L13,9");
            AddNavigationLink(links,"图片转表格","图片转表格","M2,3 H14 V13 H2 Z M4,6 H12 M4,9 H12 M6,11 H10"); // [OCR] 图片表格→文字表格
            AddNavigationLink(links,"表格分析","表格分析","M3,3 H15 V15 H3 Z M3,7 H15 M8,7 V15");
            AddNavigationLink(links,"文本撰写","文本撰写","M4,2 H11 L14,5 V16 H4 Z M7,8 H11 M7,11 H11");
            AddNavigationLink(links,"连续润色","连续润色","M4,13 L5,9 L12,2 L16,6 L9,13 Z M10,4 L14,8");
            links.Children.Add(new TextBlock { Text="资料与设置",Foreground=RailMuted,FontSize=12,Margin=new Thickness(8,17,0,5) });
            AddNavigationLink(links,"学习库","学习库","M9,5 Q6,2 2,4 V14 Q6,12 9,15 Q12,12 16,14 V4 Q12,2 9,5 V15");
            AddNavigationLink(links,"设置","设置","M3,5 H15 M3,9 H15 M3,13 H15 M6,3 V7 M12,7 V11 M8,11 V15");
            navigation=new ScrollViewer { Content=links,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled };
            rail.Children.Add(navigation);

            var workspace=new DockPanel();
            shell.Children.Add(new Border { BorderBrush=Line,BorderThickness=new Thickness(1,0,0,0),Background=Brushes.White,Child=workspace });
            var top=new Grid { MinHeight=49,Margin=new Thickness(20,0,20,0) };
            top.ColumnDefinitions.Add(new ColumnDefinition { Width=GridLength.Auto });
            top.ColumnDefinitions.Add(new ColumnDefinition());
            pageTitle=new TextBlock { FontSize=18,FontWeight=FontWeights.SemiBold,Foreground=Ink,VerticalAlignment=VerticalAlignment.Center };
            pageDescription=new TextBlock { Foreground=Muted,FontSize=12,TextTrimming=TextTrimming.CharacterEllipsis,
                Margin=new Thickness(15,0,0,0),VerticalAlignment=VerticalAlignment.Center };
            Grid.SetColumn(pageDescription,1);top.Children.Add(pageTitle);top.Children.Add(pageDescription);
            DockPanel.SetDock(top,Dock.Top);workspace.Children.Add(top);
            var topBorder=Rule();DockPanel.SetDock(topBorder,Dock.Top);workspace.Children.Add(topBorder);
            var bottom=new DockPanel { MinHeight=28,Margin=new Thickness(16,0,16,0) };
            cancelButton=MakeButton("取消当前任务",()=>{if(cancellation!=null)cancellation.Cancel();});
            cancelButton.IsEnabled=false;cancelButton.Visibility=Visibility.Collapsed;
            DockPanel.SetDock(cancelButton,Dock.Right);bottom.Children.Add(cancelButton);
            status=new TextBlock { Text="就绪",Foreground=Muted,FontSize=12,TextWrapping=TextWrapping.Wrap,VerticalAlignment=VerticalAlignment.Center };
            bottom.Children.Add(status);
            DockPanel.SetDock(bottom,Dock.Bottom);workspace.Children.Add(bottom);
            var bottomBorder=Rule();DockPanel.SetDock(bottomBorder,Dock.Bottom);workspace.Children.Add(bottomBorder);
            body=new ContentControl { HorizontalContentAlignment=HorizontalAlignment.Stretch,VerticalContentAlignment=VerticalAlignment.Stretch };
            workspace.Children.Add(body);
        }
        void AddNavigationLink(Panel links,string pageKey,string label,string geometry) {
            var button=MakeButton(label,()=>OpenPage(pageKey,null));
            var row=new StackPanel { Orientation=Orientation.Horizontal };
            var icon=new System.Windows.Shapes.Path { Data=Geometry.Parse(geometry),Stroke=RailMuted,StrokeThickness=1.3,
                Width=15,Height=15,Stretch=Stretch.Uniform,Margin=new Thickness(0,0,8,0),VerticalAlignment=VerticalAlignment.Center };
            row.Children.Add(icon);row.Children.Add(new TextBlock { Text=label,VerticalAlignment=VerticalAlignment.Center });
            button.Content=row;AutomationProperties.SetName(button,label);
            button.HorizontalContentAlignment=HorizontalAlignment.Left;button.Foreground=RailText;
            button.Margin=new Thickness(0,0,0,2);button.Padding=new Thickness(8,4,8,4);button.MinHeight=31;
            links.Children.Add(button);
            navigationButtons.Add(pageKey,button);
        }
        static Color ColorOf(string value) { try { return (Color)ColorConverter.ConvertFromString(value); }catch { return Color.FromRgb(52,93,145); } }
        static SolidColorBrush Mix(Color accent,double white) { return new SolidColorBrush(Color.FromRgb((byte)(accent.R*(1-white)+255*white),(byte)(accent.G*(1-white)+255*white),(byte)(accent.B*(1-white)+255*white))); }
        void ApplyPreferences() {
            var color=ColorOf(options.Accent);
            Background=Canvas;Foreground=Ink;
            string face=String.IsNullOrEmpty(options.Typeface)?"Noto Sans SC":options.Typeface;
            FontFamily=new FontFamily(face+", Microsoft YaHei UI");
            FontSize=Math.Max(12,Math.Min(24,options.TextSize));
            Resources["Brand"]=new SolidColorBrush(color);
            Resources["OnBrand"]=0.2126*color.ScR+0.7152*color.ScG+0.0722*color.ScB>0.179?Brushes.Black:Brushes.White;
            Resources["SelectedSurface"]=Mix(color,0.89);
            foreach(var entry in navigationButtons) {
                bool selected=entry.Key==page;
                entry.Value.Background=selected?RailSelection:Brushes.Transparent;
                entry.Value.Foreground=selected?Brushes.White:RailText;
                entry.Value.BorderBrush=Brushes.Transparent;
                entry.Value.FontWeight=selected?FontWeights.SemiBold:FontWeights.Normal;
            }
        }
        Button MakeButton(string title,Action action) { var button=new Button { Content=title };button.Click+=(s,e)=>{try { action(); }catch(Exception error) { MessageBox.Show(this,error.Message,"知策办公 4",MessageBoxButton.OK,MessageBoxImage.Information); }};return button; }
        TextBlock Note(string text) { return new TextBlock { Text=text,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(6,8,6,6),Foreground=Muted }; }
        TextBox Edit(string value,bool multiline=true,bool readOnly=false) {
            var editor=new TextBox { Text=TextRules.Newlines(value).Replace("\n",Environment.NewLine),AcceptsReturn=multiline,AcceptsTab=multiline,TextWrapping=multiline?TextWrapping.Wrap:TextWrapping.NoWrap,VerticalScrollBarVisibility=multiline?ScrollBarVisibility.Auto:ScrollBarVisibility.Hidden,HorizontalScrollBarVisibility=ScrollBarVisibility.Auto,IsReadOnly=readOnly,MinHeight=multiline?160:36 };
            editor.TextChanged+=(s,e)=>{if(!readOnly)MarkEdited();};TextCompositionManager.AddPreviewTextInputStartHandler(editor,(s,e)=>composing=true);TextCompositionManager.AddPreviewTextInputUpdateHandler(editor,(s,e)=>composing=true);editor.PreviewTextInput+=(s,e)=>composing=false;editor.LostKeyboardFocus+=(s,e)=>composing=false;return editor;
        }
        ComboBox Choice(IEnumerable<string> values,string selected) { var box=new ComboBox { Margin=new Thickness(4),Padding=new Thickness(8),MinWidth=95,VerticalContentAlignment=VerticalAlignment.Center };foreach(string value in values)box.Items.Add(value);box.SelectedItem=selected;if(box.SelectedIndex<0)box.SelectedIndex=0;box.SelectionChanged+=(s,e)=>MarkEdited();return box; }
        WrapPanel Actions(params UIElement[] controls) { var wrap=new WrapPanel { Margin=new Thickness(0,3,0,5) };foreach(var control in controls)wrap.Children.Add(control);return wrap; }
        StackPanel Panel() { return new StackPanel { Margin=new Thickness(7),MinWidth=290 }; }
        Grid Columns(UIElement left,UIElement right,double breakpoint=1000,double leftPercent=40) {
            var grid=new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(leftPercent,GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(100-leftPercent,GridUnitType.Star) });
            grid.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            grid.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            grid.Children.Add(left);grid.Children.Add(right);Grid.SetColumn(right,1);
            grid.SizeChanged+=(s,e)=>{
                bool stack=grid.ActualWidth<breakpoint*(FontSize/14);
                grid.ColumnDefinitions[0].Width=new GridLength(stack?1:leftPercent,GridUnitType.Star);
                grid.ColumnDefinitions[1].Width=stack?new GridLength(0):new GridLength(100-leftPercent,GridUnitType.Star);
                Grid.SetColumn(right,stack?0:1);Grid.SetRow(right,stack?1:0);
            };
            return grid;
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
            if(feature=="图片转表格") { if(!busy)ShowTableOcr(); return; } // [OCR] 打开独立窗口，不切换主页面
            if(busy)return;SaveCurrent();capture=()=>{};active=null;page=feature;pageTitle.Text=feature=="历史记录"?"全部任务":feature;ApplyPreferences();
            status.Text="就绪";
            pageDescription.Text=feature=="文件检查"?"对照原始资料并复核差异":feature=="表格分析"?"核对或汇总表格数据":"";
            pageDescription.Visibility=pageDescription.Text.Length==0?Visibility.Collapsed:Visibility.Visible;
            if(TaskFeatures.Contains(feature)) {
                if(restored!=null)active=restored;
                else if(sessions.ContainsKey(feature))active=sessions[feature];
                else if(feature=="文本撰写"||feature=="连续润色")active=repository.NewTask(feature,TextExportFormat(options.DefaultTextFormat));
                else active=repository.NewTask(feature);
                sessions[feature]=active;
            }
            if(feature=="文件检查"||feature=="表格分析")ShowReview(feature=="表格分析");else if(feature=="文本撰写")ShowWriting();else if(feature=="连续润色")ShowPolishing();else if(feature=="历史记录")ShowHistory();else if(feature=="学习库")ShowLearning();else ShowSettings();dirty=false;
        }
        void ResetTask() { if(active==null)return;string feature=active.Feature;SaveCurrent();sessions.Remove(feature);active=null;OpenPage(feature,null); }
        void AddKeywords(StackPanel target,TextBox request,IEnumerable<string> words) { var row=new WrapPanel();foreach(string word in words) { string term=word;row.Children.Add(MakeButton(word,()=>{request.AppendText((String.IsNullOrWhiteSpace(request.Text)?"":Environment.NewLine)+term);request.CaretIndex=request.Text.Length;request.Focus();})); }target.Children.Add(row); }
        async void RunJob(string action,Func<OfficeTask,TaskLogic,CancellationToken,string> work,Action<OfficeTask,string> apply,Action<string,bool> feedback=null) {
            if(busy||active==null)return;SaveCurrent();var snapshot=JsonText.Copy(active);repository.Record(snapshot,action,snapshot.Request,"开始处理","处理中");busy=true;body.IsEnabled=false;navigation.IsEnabled=false;cancelButton.IsEnabled=true;cancelButton.Visibility=Visibility.Visible;cancellation=new CancellationTokenSource();
            status.Text="正在"+action+"…";
            try {
                if(feedback!=null)feedback(status.Text,true);
                Action<string> report=message=>Dispatcher.BeginInvoke((Action)(()=>{status.Text=message;if(feedback!=null)feedback(message,true);}));
                string result=await Task.Run(()=> { var local=new LocalTextModel(installation,repository,options,()=>repository.ModelBeginning(snapshot),report);var logic=new TaskLogic(repository,installation,local,report);return work(snapshot,logic,cancellation.Token); });
                active=snapshot;sessions[active.Feature]=active;apply(active,result);repository.Record(active,action,active.Request,result,"完成");status.Text=action+"完成，已保存历史。";
                if(feedback!=null)feedback("",false);
                if(options.Sound)System.Media.SystemSounds.Asterisk.Play();if(options.Notify) { notifications.Icon=System.Drawing.SystemIcons.Information;notifications.Visible=true;notifications.ShowBalloonTip(3500,"知策办公 4",action+"完成",System.Windows.Forms.ToolTipIcon.Info); }
            }catch(OperationCanceledException) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,"本轮取消，保留已有内容。","已取消");status.Text="已取消，已有内容已保留。";if(feedback!=null)feedback(status.Text,false); }
            catch(Exception error) { active=snapshot;sessions[active.Feature]=active;repository.Record(active,action,active.Request,error.Message,"失败");status.Text=action+"失败，已有内容已保留。";if(feedback!=null)feedback(status.Text+" "+error.Message,false);else MessageBox.Show(this,error.Message,action,MessageBoxButton.OK,MessageBoxImage.Information); }
            finally { busy=false;body.IsEnabled=true;navigation.IsEnabled=true;cancelButton.IsEnabled=false;cancelButton.Visibility=Visibility.Collapsed;cancellation.Dispose();cancellation=null;dirty=false; }
        }
        string SaveFile(string extension,string title) {
            string folder=installation.ExportDirectory(options);Directory.CreateDirectory(folder);string name=String.Concat(title.Select(c=>Path.GetInvalidFileNameChars().Contains(c)?'_':c));if(name.Length>80)name=name.Substring(0,80);
            var picker=new SaveFileDialog { InitialDirectory=folder,FileName=name+"."+extension,Filter=extension.ToUpperInvariant()+" 文件|*."+extension,OverwritePrompt=true };return picker.ShowDialog(this)==true?picker.FileName:null;
        }
        void ExportDraft() { SaveCurrent();string destination=SaveFile(active.Format.ToLowerInvariant(),active.Title);if(destination==null)return;RunJob("导出文档",(task,logic,token)=>new DocumentOutput(installation,repository).Export(task,destination,token),(task,result)=>{}); }
        void OnClosing(object sender,CancelEventArgs args) { if(busy) { if(cancellation!=null)cancellation.Cancel();args.Cancel=true;status.Text="正在完成或取消当前操作，结束后可关闭窗口。";return; }try { SaveCurrent(); }catch(Exception error) { args.Cancel=MessageBox.Show(this,"保存失败："+error.Message+"\n仍然退出吗？","关闭",MessageBoxButton.YesNo)!=MessageBoxResult.Yes; } }
    }
}
