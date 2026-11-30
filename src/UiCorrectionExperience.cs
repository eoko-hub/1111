using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;

namespace OfficeAssistant.Four.Desktop {
    /// <summary>把一次纠正整理成经验：填内容与适用词，看本地成稿，确认后才跨任务生效。</summary>
    public sealed class CorrectionExperienceWindow : Window {
        static readonly Brush Ink=Freeze("#222D3C");
        static readonly Brush Muted=Freeze("#566378");
        static readonly Brush Line=Freeze("#D9DFE8");
        static readonly Brush Quiet=Freeze("#EDF1F6");
        static Brush Freeze(string value) {
            var brush=new SolidColorBrush((Color)ColorConverter.ConvertFromString(value));
            brush.Freeze();return brush;
        }

        readonly OfficeTask task;
        readonly Repository repository;
        readonly CorrectionExperienceStore store;
        readonly string location;
        TextBox correction,keywords,method,preview;
        TextBlock keywordHint,message;
        StackPanel list;

        /// <summary>点过「确认保存」才为 true；取消后保持 false，调用方据此不写历史。</summary>
        public bool Saved { get; private set; }
        public string Location { get { return location; } }

        public CorrectionExperienceWindow(Window owner,OfficeTask task,Repository repository,string location) {
            if(repository==null)throw new ArgumentNullException("repository");
            this.task=task;this.repository=repository;
            this.location=String.IsNullOrWhiteSpace(location)?"当前任务":location.Trim();
            store=new CorrectionExperienceStore(repository.Root);
            Owner=owner;Title="记录纠正";Width=880;Height=900;MinWidth=700;MinHeight=640;
            WindowStartupLocation=owner==null?WindowStartupLocation.CenterScreen:WindowStartupLocation.CenterOwner;
            Background=Brushes.White;
            if(owner!=null) {
                FontFamily=owner.FontFamily;FontSize=owner.FontSize;
                Resources.MergedDictionaries.Add(owner.Resources);
            }
            Content=Build();
            RefreshList();
            RefreshPreview();
        }

        UIElement Build() {
            var root=new DockPanel { Margin=new Thickness(18) };
            var body=new Grid();
            for(int index=0;index<5;index++)body.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            body.RowDefinitions.Add(new RowDefinition { Height=new GridLength(1,GridUnitType.Star) });

            var source=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Ink,LineHeight=Math.Max(20,FontSize*1.45) };
            AutomationProperties.SetName(source,"纠正来源");
            source.Text="来源任务："+(task==null||String.IsNullOrWhiteSpace(task.Title)?"当前任务":task.Title)
                +Environment.NewLine+"结果位置："+location;
            var sourceBox=new Border { Background=Quiet,CornerRadius=new CornerRadius(7),Padding=new Thickness(12,9,12,9),
                Margin=new Thickness(0,0,0,10),Child=source };

            correction=new TextBox { Height=72,AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,
                VerticalScrollBarVisibility=ScrollBarVisibility.Auto };
            AutomationProperties.SetName(correction,"纠正内容");
            correction.TextChanged+=(s,e)=>RefreshPreview();

            keywords=new TextBox { Height=34,AcceptsReturn=false,TextWrapping=TextWrapping.NoWrap };
            AutomationProperties.SetName(keywords,"适用词");
            keywords.ToolTip="用空格、顿号、逗号或分号分隔；全部出现时才提醒，例如 设备采购 分次付款。";
            keywordHint=new TextBlock { Text="设备采购 分次付款",Foreground=Brushes.Gray,IsHitTestVisible=false,
                VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(13,0,10,0) };
            var keywordField=new Grid();
            keywordField.Children.Add(keywords);
            keywordField.Children.Add(keywordHint);
            keywords.TextChanged+=(s,e)=>{
                keywordHint.Visibility=keywords.Text.Length==0?Visibility.Visible:Visibility.Collapsed;
                RefreshPreview();
            };

            method=new TextBox { Height=72,AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,
                VerticalScrollBarVisibility=ScrollBarVisibility.Auto };
            AutomationProperties.SetName(method,"核对做法");
            method.TextChanged+=(s,e)=>RefreshPreview();

            preview=new TextBox { Height=84,AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,IsReadOnly=true,
                Background=Quiet,VerticalScrollBarVisibility=ScrollBarVisibility.Auto };
            AutomationProperties.SetName(preview,"经验预览");
            preview.ToolTip="本地模板整理出的成稿，保存时按这份文字存下来。";

            message=new TextBlock { TextWrapping=TextWrapping.Wrap,Foreground=Muted,Margin=new Thickness(2,6,2,4) };
            AutomationProperties.SetName(message,"纠正提示");
            AutomationProperties.SetLiveSetting(message,AutomationLiveSetting.Polite);

            var save=new Button { Content="确认保存",Padding=new Thickness(16,6,16,6),Margin=new Thickness(0,0,8,0) };
            AutomationProperties.SetName(save,"确认保存经验");
            save.ToolTip="保存后立即跨任务生效；只有确认保存的经验才会参与下次提醒。";
            save.Click+=(s,e)=>SaveExperience();
            var cancel=new Button { Content="取消",Padding=new Thickness(14,6,14,6),Margin=new Thickness(0) };
            AutomationProperties.SetName(cancel,"取消纠正记录");
            cancel.ToolTip="什么都不写：不产生经验，也不产生提醒。";
            cancel.Click+=(s,e)=>Close();
            var formActions=new WrapPanel { HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(0,4,0,2) };
            formActions.Children.Add(save);
            formActions.Children.Add(cancel);

            list=new StackPanel();
            AutomationProperties.SetName(list,"经验列表");
            var listBox=new ScrollViewer { Content=list,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,MaxHeight=236 };
            var listPanel=new StackPanel { Margin=new Thickness(0,10,0,0) };
            listPanel.Children.Add(new TextBlock { Text="已保存经验",FontWeight=FontWeights.SemiBold,Foreground=Ink,Margin=new Thickness(2,0,0,4) });
            listPanel.Children.Add(new TextBlock { Text="停用后新任务不再收到该条提醒；原任务历史照旧可查。",Foreground=Muted,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(2,0,0,5) });
            listPanel.Children.Add(listBox);

            var footer=new WrapPanel { HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(0,12,0,0) };
            var close=new Button { Content="关闭",Padding=new Thickness(14,6,14,6),Margin=new Thickness(0) };
            AutomationProperties.SetName(close,"关闭纠正记录");
            close.Click+=(s,e)=>Close();
            footer.Children.Add(close);

            var form=new StackPanel();
            form.Children.Add(Label("纠正内容"));
            form.Children.Add(correction);
            form.Children.Add(Label("适用词"));
            form.Children.Add(keywordField);
            form.Children.Add(Note("用空格或顿号分隔多个词；这些词全部出现在任务要求里才提醒。"));
            form.Children.Add(Label("核对做法"));
            form.Children.Add(method);
            form.Children.Add(Label("经验预览"));
            form.Children.Add(preview);
            form.Children.Add(formActions);

            Grid.SetRow(sourceBox,0);body.Children.Add(sourceBox);
            Grid.SetRow(form,1);body.Children.Add(form);
            Grid.SetRow(message,2);body.Children.Add(message);
            Grid.SetRow(listPanel,3);body.Children.Add(listPanel);

            DockPanel.SetDock(footer,Dock.Bottom);root.Children.Add(footer);
            root.Children.Add(body);
            return root;
        }

        static TextBlock Label(string text) {
            return new TextBlock { Text=text,FontWeight=FontWeights.SemiBold,Foreground=Ink,Margin=new Thickness(3,6,3,2) };
        }
        static TextBlock Note(string text) {
            return new TextBlock { Text=text,Foreground=Muted,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(3,1,3,3) };
        }

        void Tell(string notice) { if(message!=null)message.Text=notice??""; }

        void RefreshPreview() {
            if(preview==null)return;
            string draft=CorrectionExperienceRules.Draft(correction==null?"":correction.Text,
                keywords==null?"":keywords.Text,method==null?"":method.Text);
            preview.Text=draft.Replace("\n",Environment.NewLine);
        }

        void SaveExperience() {
            if(String.IsNullOrWhiteSpace(correction.Text)) { Tell("请填写纠正内容。");correction.Focus();return; }
            var words=CorrectionExperienceRules.ParseKeywords(keywords.Text);
            if(words.Count==0) { Tell("请填写至少一个适用词。");keywords.Focus();return; }
            try {
                string excerpt=(task==null?"":(task.Draft??"")).Trim();
                if(excerpt.Length>200)excerpt=excerpt.Substring(0,200);
                var item=new CorrectionExperience {
                    Text=CorrectionExperienceRules.Draft(correction.Text,keywords.Text,method.Text),
                    Scope=keywords.Text.Trim(),Method=method.Text.Trim(),Keywords=words,
                    SourceTaskId=task==null?"":task.Id,
                    SourceTaskTitle=task==null?"":(task.Title??""),
                    SourceLocation=location,SourceExcerpt=excerpt
                };
                store.Add(item);
                Saved=true;
                Tell("已保存经验："+CorrectionExperienceRules.Summary(item)+"。下次遇到同类要求时会提醒。");
                RefreshList();
                Close();
            } catch(Exception error) { Tell("保存失败："+error.Message); }
        }

        void RefreshList() {
            if(list==null)return;
            list.Children.Clear();
            var header=new Grid { Margin=new Thickness(0,0,0,2) };
            AddColumn(header,new GridLength(1,GridUnitType.Star));
            AddColumn(header,new GridLength(150));
            AddColumn(header,new GridLength(160));
            AddColumn(header,new GridLength(52));
            AddColumn(header,new GridLength(74));
            header.Children.Add(Cell("内容摘要",0,"",true));
            header.Children.Add(Cell("适用词",1,"",true));
            header.Children.Add(Cell("来源任务",2,"",true));
            header.Children.Add(Cell("状态",3,"",true));
            header.Children.Add(Cell("操作",4,"",true));
            list.Children.Add(header);
            List<CorrectionExperience> items;string problem;
            if(!store.TryLoad(out items,out problem)) {
                // 读不出来就只报错：不显示空列表，也不覆盖原文件。
                list.Children.Add(new TextBlock { Text=problem,Foreground=Ink,TextWrapping=TextWrapping.Wrap,
                    LineHeight=Math.Max(20,FontSize*1.4),Margin=new Thickness(3,8,3,6) });
                var repair=new Button { Content="备份损坏文件并重建",Padding=new Thickness(14,6,14,6),
                    Margin=new Thickness(0,2,0,4),HorizontalAlignment=HorizontalAlignment.Left };
                AutomationProperties.SetName(repair,"重建经验库");
                repair.ToolTip="先把原文件改名备份在同一目录，再建一个空经验库；原始内容不会被删除。";
                repair.MinHeight=28;
                repair.Click+=(s,e)=>{
                    try {
                        bool stillBroken;
                        string backup=store.Quarantine(out stillBroken);
                        if(backup==null&&!stillBroken) Tell("经验文件已经恢复正常，本次没有备份也没有重建，列表已刷新。");
                        else if(backup==null) Tell("没有可备份的经验文件。");
                        else Tell("已把损坏文件备份为 "+backup+"，经验库已重建为空，可以重新保存经验。");
                        Dispatcher.BeginInvoke(new Action(RefreshList));
                    } catch(Exception error) { Tell("重建失败："+error.Message); }
                };
                list.Children.Add(repair);
                return;
            }
            if(items.Count==0) {
                list.Children.Add(new TextBlock { Text="还没有保存的经验。填写上面的内容并点“确认保存”后，这里会列出已保存经验，可随时停用。",
                    Foreground=Muted,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(3,8,3,4) });
                return;
            }
            for(int index=0;index<items.Count;index++) {
                var item=items[index];
                int number=index+1;
                string id=item.Id;
                bool enable=!item.Enabled;
                var row=new Grid();
                AddColumn(row,new GridLength(1,GridUnitType.Star));
                AddColumn(row,new GridLength(150));
                AddColumn(row,new GridLength(160));
                AddColumn(row,new GridLength(52));
                AddColumn(row,new GridLength(74));
                row.Children.Add(Cell(CorrectionExperienceRules.Summary(item),0,item.Text,false));
                row.Children.Add(Cell(item.Scope,1,item.Scope,false));
                row.Children.Add(Cell(item.SourceTaskTitle,2,item.SourceLocation,false));
                row.Children.Add(Cell(item.Enabled?"启用":"停用",3,item.CreatedAt,false));
                var toggle=new Button { Content=item.Enabled?"停用":"启用",Padding=new Thickness(9,2,9,2),
                    Margin=new Thickness(0),MinHeight=26,HorizontalAlignment=HorizontalAlignment.Left };
                AutomationProperties.SetName(toggle,(item.Enabled?"停用经验":"启用经验")+number);
                toggle.ToolTip=item.Enabled?"停用后新任务不再收到这条提醒，记录仍保留。":"启用后新任务会再次收到这条提醒。";
                toggle.Click+=(s,e)=>{
                    try {
                        store.SetEnabled(id,enable);
                        Tell(enable?"已启用第 "+number+" 条经验，新任务会再次收到提醒。"
                            :"已停用第 "+number+" 条经验，新任务不再收到该提醒，记录仍保留。");
                        Dispatcher.BeginInvoke(new Action(RefreshList));
                    } catch(Exception error) { Tell(error.Message); }
                };
                Grid.SetColumn(toggle,4);row.Children.Add(toggle);
                list.Children.Add(new Border { BorderBrush=Line,BorderThickness=new Thickness(0,0,0,1),
                    Background=Brushes.White,Child=row });
            }
        }

        static void AddColumn(Grid grid,GridLength width) { grid.ColumnDefinitions.Add(new ColumnDefinition { Width=width }); }
        static TextBlock Cell(string text,int column,string tooltip,bool heading) {
            var cell=new TextBlock {
                Text=text??"",TextTrimming=TextTrimming.CharacterEllipsis,
                VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(3,4,8,4),
                Foreground=heading?Muted:Ink,FontWeight=heading?FontWeights.SemiBold:FontWeights.Normal
            };
            if(!String.IsNullOrEmpty(tooltip))cell.ToolTip=tooltip;
            Grid.SetColumn(cell,column);
            return cell;
        }
    }

    public sealed partial class WorkspaceWindow {
        Action refreshCorrectionReminders;

        /// <summary>当前结果的可识别位置，作为经验的来源。</summary>
        string CorrectionLocation(OfficeTask task) {
            if(task==null)return "当前任务";
            if(task.PaymentCheck!=null) {
                string order=String.IsNullOrWhiteSpace(task.PaymentCheck.OrderId)?"":"采购编号 "+task.PaymentCheck.OrderId+"　";
                return "付款核对结果（"+order+FileName(task.PaymentCheck.ApprovalFile)+" 与 "+FileName(task.PaymentCheck.PaymentFile)+"）";
            }
            if(task.DepartmentSummary!=null)return "按部门汇总结果（文件："+FileName(task.DepartmentSummary.FileName)+"）";
            string head=Head(task.Draft,26);
            if(head.Length>0)return "检查报告（"+head+"）";
            if(!String.IsNullOrWhiteSpace(task.Request))return "检查要求（"+Head(task.Request,26)+"）";
            return "当前任务";
        }
        static string FileName(string name) { return String.IsNullOrWhiteSpace(name)?"未命名文件":name.Trim(); }
        static string Head(string text,int limit) {
            string line=TextRules.Newlines(text).Trim();
            int cut=line.IndexOf('\n');
            if(cut>=0)line=line.Substring(0,cut).Trim();
            if(line.Length>limit)line=line.Substring(0,limit)+"…";
            return line;
        }

        void ShowCorrectionExperience(OfficeTask task,string location) {
            if(task==null)return;
            string place=String.IsNullOrWhiteSpace(location)?CorrectionLocation(task):location;
            var dialog=new CorrectionExperienceWindow(this,task,repository,place);
            dialog.ShowDialog();
            if(dialog.Saved) {
                try {
                    repository.Record(task,"记录纠正",place,"已保存纠正经验，下次遇到同类要求时会提醒。","完成");
                    status.Text="已保存纠正经验，同类任务会给出提醒。";
                } catch(Exception error) {
                    status.Text="经验已保存；任务历史写入失败："+error.Message;
                }
            }
            if(refreshCorrectionReminders!=null)refreshCorrectionReminders();
        }

        /// <summary>“检查要求”下方的经验提醒条：只给建议，点「采用」才写入要求。</summary>
        UIElement CorrectionReminderArea(TextBox request) {
            var panel=new StackPanel { Margin=new Thickness(3,7,3,1),Visibility=Visibility.Collapsed };
            AutomationProperties.SetName(panel,"经验提醒");
            string signature=null;
            Action refresh=()=>{
                string text=request==null?"":(request.Text??"");
                List<CorrectionExperience> hits;string problem;
                var notes=new CorrectionExperienceStore(repository.Root);
                if(!notes.TryLoad(out hits,out problem)) {
                    // 经验文件读不出来：明说，不假装没有经验，也不写入任何东西。
                    if(signature=="!broken")return;
                    signature="!broken";
                    panel.Children.Clear();
                    panel.Visibility=Visibility.Visible;
                    panel.Children.Add(new Border { Background=BrushOf("#FFF3E1"),CornerRadius=new CornerRadius(7),
                        Padding=new Thickness(10,8,10,8),Margin=new Thickness(0,0,0,5),
                        Child=new TextBlock { Text="经验文件无法解析，本次不显示提醒；原文件已保留，没有被覆盖。请点“记录纠正”里的“备份损坏文件并重建”处理后再试。",
                            Foreground=Ink,TextWrapping=TextWrapping.Wrap,LineHeight=Math.Max(20,FontSize*1.4) } });
                    return;
                }
                hits=CorrectionExperienceRules.Reminders(hits,text);
                var stamp=new System.Text.StringBuilder();
                foreach(var item in hits)stamp.Append(item.Id).Append('|');
                string next=stamp.ToString();
                if(next==signature)return;
                signature=next;
                panel.Children.Clear();
                if(hits.Count==0) { panel.Visibility=Visibility.Collapsed;return; }
                panel.Visibility=Visibility.Visible;
                panel.Children.Add(new TextBlock { Text="同类任务的经验提醒（点「采用」才会写入检查要求）",
                    Foreground=Muted,Margin=new Thickness(3,0,3,4),TextWrapping=TextWrapping.Wrap });
                for(int index=0;index<hits.Count;index++) {
                    var item=hits[index];
                    var use=MakeButton("采用",()=>{
                        request.Text=CorrectionExperienceRules.Append(request.Text,CorrectionExperienceRules.Block(item));
                        request.CaretIndex=request.Text.Length;
                        MarkEdited();
                    });
                    AutomationProperties.SetName(use,"采用经验"+(index+1));
                    use.ToolTip="把这条经验的核对做法追加到检查要求末尾；原有文字不变，重复点击不会叠加。";
                    use.MinHeight=28;
                    use.VerticalAlignment=VerticalAlignment.Top;
                    var card=new Border { Background=Quiet,CornerRadius=new CornerRadius(7),
                        Padding=new Thickness(10,8,10,8),Margin=new Thickness(0,0,0,5) };
                    var row=new DockPanel();
                    DockPanel.SetDock(use,Dock.Right);
                    row.Children.Add(use);
                    var text2=new StackPanel();
                    text2.Children.Add(new TextBlock { Text=item.Text,Foreground=Ink,TextWrapping=TextWrapping.Wrap,
                        LineHeight=Math.Max(20,FontSize*1.4) });
                    text2.Children.Add(new TextBlock {
                        Text="适用范围："+item.Scope+"　来源任务："+item.SourceTaskTitle+" · "+item.SourceLocation,
                        Foreground=Muted,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,4,8,0) });
                    row.Children.Add(text2);
                    card.Child=row;
                    panel.Children.Add(card);
                }
            };
            refreshCorrectionReminders=refresh;
            if(request!=null)request.TextChanged+=(s,e)=>refresh();
            refresh();
            return panel;
        }
    }
}
