using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using OfficeAssistant.Four;

namespace OfficeAssistant.Four.Desktop {
    /// <summary>「找参考资料」窗口：用当前检查要求在本地学习库里检索，由经办人决定采用哪些原文。</summary>
    public sealed class ReferenceSearchWindow : Window {
        static readonly Brush LineBrush=new SolidColorBrush(Color.FromRgb(0xD9,0xDF,0xE8));
        static readonly Brush MutedBrush=new SolidColorBrush(Color.FromRgb(0x56,0x63,0x78));
        static readonly Brush InkBrush=new SolidColorBrush(Color.FromRgb(0x22,0x2D,0x3C));
        static readonly Brush QuietBrush=new SolidColorBrush(Color.FromRgb(0xED,0xF1,0xF6));
        readonly OfficeTask task;readonly Repository repository;
        TextBox requirement;TextBlock terms,message;StackPanel hits,picks;
        ReferenceSearchResult result=new ReferenceSearchResult();

        public ReferenceSearchWindow(Window owner,OfficeTask task,Repository repository) {
            this.task=task;this.repository=repository;
            Owner=owner;Title="找参考资料";Width=1000;Height=860;MinWidth=780;MinHeight=620;
            WindowStartupLocation=WindowStartupLocation.CenterOwner;Background=Brushes.White;
            FontFamily=owner.FontFamily;FontSize=owner.FontSize;
            Resources.MergedDictionaries.Add(owner.Resources);
            Content=Build();
            RenderPicks();
        }

        UIElement Build() {
            var root=new DockPanel { Margin=new Thickness(18,16,18,14) };
            var footer=new WrapPanel { HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(0,12,0,0) };
            var close=new Button { Content="关闭",Padding=new Thickness(15,6,15,6) };
            AutomationProperties.SetName(close,"关闭找参考资料");
            close.Click+=(s,e)=>Close();
            footer.Children.Add(close);
            DockPanel.SetDock(footer,Dock.Bottom);root.Children.Add(footer);

            var body=new StackPanel();
            body.Children.Add(new TextBlock { Text="当前检查要求",FontWeight=FontWeights.SemiBold,Foreground=InkBrush,Margin=new Thickness(0,0,0,4) });
            requirement=new TextBox {
                Text=TextRules.Newlines(task.Request??"").Replace("\n",Environment.NewLine),
                IsReadOnly=true,AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,Height=78,
                VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Margin=new Thickness(0)
            };
            AutomationProperties.SetName(requirement,"检索要求");
            body.Children.Add(requirement);

            var actions=new WrapPanel { Margin=new Thickness(0,7,0,0) };
            var run=new Button { Content="检索",Padding=new Thickness(18,6,18,6),Margin=new Thickness(0) };
            AutomationProperties.SetName(run,"执行参考检索");
            run.ToolTip="在本机学习库里按字面命中检索当前检查要求，不联网、不调用模型。";
            run.Click+=(s,e)=>Search();
            actions.Children.Add(run);
            terms=new TextBlock {
                Text="检索词：（未检索）",Foreground=MutedBrush,VerticalAlignment=VerticalAlignment.Center,
                TextWrapping=TextWrapping.Wrap,Margin=new Thickness(12,0,0,0),MaxWidth=780
            };
            AutomationProperties.SetName(terms,"检索词");
            actions.Children.Add(terms);
            body.Children.Add(actions);

            message=new TextBlock {
                Text="填好检查要求后点“检索”，再逐条查看原文，确认无误才作为本次检查依据。",
                TextWrapping=TextWrapping.Wrap,Foreground=InkBrush,Margin=new Thickness(0,8,0,4)
            };
            AutomationProperties.SetName(message,"检索提示");
            AutomationProperties.SetLiveSetting(message,AutomationLiveSetting.Polite);
            body.Children.Add(message);

            var main=new Grid();
            main.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            main.RowDefinitions.Add(new RowDefinition { Height=new GridLength(1,GridUnitType.Star) });
            main.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            main.Children.Add(body);

            hits=new StackPanel();
            AutomationProperties.SetName(hits,"检索结果");
            var hitBox=new Border {
                Background=QuietBrush,Margin=new Thickness(0,4,0,0),Padding=new Thickness(2),
                Child=new ScrollViewer { Content=hits,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                    HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,HorizontalContentAlignment=HorizontalAlignment.Stretch }
            };
            Grid.SetRow(hitBox,1);main.Children.Add(hitBox);

            var adoptedArea=new StackPanel();
            adoptedArea.Children.Add(new TextBlock { Text="已采用依据",FontWeight=FontWeights.SemiBold,Foreground=InkBrush,Margin=new Thickness(0,12,0,4) });
            adoptedArea.Children.Add(HeaderRow());
            picks=new StackPanel();
            AutomationProperties.SetName(picks,"已采用依据");
            adoptedArea.Children.Add(new ScrollViewer {
                Content=picks,MaxHeight=210,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,HorizontalContentAlignment=HorizontalAlignment.Stretch
            });
            adoptedArea.Children.Add(new TextBlock {
                Text="采用与撤销都会写入任务历史并随任务保存；未采用的资料不会进入本次检查上下文。",
                TextWrapping=TextWrapping.Wrap,Foreground=MutedBrush,Margin=new Thickness(0,8,0,0)
            });
            Grid.SetRow(adoptedArea,2);main.Children.Add(adoptedArea);
            root.Children.Add(main);
            return root;
        }

        static Grid Columns() {
            var grid=new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(1.3,GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(0.8,GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(2.6,GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width=GridLength.Auto });
            return grid;
        }
        static Border HeaderRow() {
            var grid=Columns();
            grid.Children.Add(Label("资料"));
            var location=Label("位置");Grid.SetColumn(location,1);grid.Children.Add(location);
            var text=Label("原文");Grid.SetColumn(text,2);grid.Children.Add(text);
            return new Border { Background=QuietBrush,Padding=new Thickness(4,3,4,3),Child=grid };
        }
        static TextBlock Label(string value) {
            return new TextBlock { Text=value,Foreground=MutedBrush,FontSize=12,Margin=new Thickness(6,0,4,0) };
        }

        Button Action(string label,Action action) {
            var button=new Button { Content=label,Padding=new Thickness(11,4,11,4),Margin=new Thickness(4,0,0,0) };
            button.Click+=(s,e)=>{ try { action(); }catch(Exception error) { Tell(error.Message); } };
            return button;
        }

        void Tell(string notice) { message.Text=notice??""; }

        /// <summary>按当前检查要求在本地学习库里检索；只是浏览，不给任务添加任何依据。</summary>
        public void Search() {
            result=ReferenceSearch.Run(TextRules.Newlines(requirement.Text),repository.Learning());
            terms.Text=result.Terms.Count==0?ReferenceSearch.NoTermsMessage:"检索词："+String.Join("、",result.Terms.ToArray());
            RenderHits();
            Tell(result.Message.Length>0?result.Message:"找到 "+result.Hits.Count+" 条相关原文；逐条查看后再决定是否采用。");
        }

        void RenderHits() {
            hits.Children.Clear();
            for(int index=0;index<result.Hits.Count;index++) {
                var hit=result.Hits[index];
                var adopt=Action("作为本次检查依据",()=>Adopt(hit));
                AutomationProperties.SetName(adopt,"采用片段"+(index+1));
                adopt.MinHeight=28;
                var head=new DockPanel { Margin=new Thickness(0,0,0,2) };
                DockPanel.SetDock(adopt,Dock.Right);head.Children.Add(adopt);
                head.Children.Add(new TextBlock {
                    Text=hit.NoteTitle,FontWeight=FontWeights.SemiBold,Foreground=InkBrush,
                    VerticalAlignment=VerticalAlignment.Center,TextTrimming=TextTrimming.CharacterEllipsis
                });
                var panel=new StackPanel { Margin=new Thickness(11,8,11,9) };
                panel.Children.Add(head);
                panel.Children.Add(new TextBlock {
                    Text="位置："+hit.Location+"　命中："+hit.Matched+"　命中字数："+hit.Score,
                    Foreground=MutedBrush,FontSize=12,Margin=new Thickness(0,2,0,4),TextWrapping=TextWrapping.Wrap
                });
                panel.Children.Add(new TextBlock {
                    Text=hit.Text,Foreground=InkBrush,TextWrapping=TextWrapping.Wrap,LineHeight=Math.Max(21,FontSize*1.45)
                });
                hits.Children.Add(new Border {
                    Background=Brushes.White,BorderBrush=LineBrush,BorderThickness=new Thickness(1),
                    CornerRadius=new CornerRadius(5),Margin=new Thickness(0,3,0,3),Child=panel
                });
            }
        }

        void RenderPicks() {
            picks.Children.Clear();
            var list=task.ReferencePicks??new List<ReferencePick>();
            for(int index=0;index<list.Count;index++) {
                var pick=list[index];
                var revoke=Action("撤销",()=>Revoke(pick));
                AutomationProperties.SetName(revoke,"撤销片段"+(index+1));
                revoke.MinHeight=26;revoke.Padding=new Thickness(9,2,9,2);
                var grid=Columns();
                var title=new TextBlock { Text=pick.NoteTitle,Foreground=InkBrush,TextTrimming=TextTrimming.CharacterEllipsis,VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(6,0,4,0) };
                grid.Children.Add(title);
                var location=new TextBlock { Text=pick.Location,Foreground=InkBrush,VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(6,0,4,0) };
                Grid.SetColumn(location,1);grid.Children.Add(location);
                var text=new TextBlock { Text=pick.Text,Foreground=InkBrush,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(6,0,4,0) };
                Grid.SetColumn(text,2);grid.Children.Add(text);
                Grid.SetColumn(revoke,3);grid.Children.Add(revoke);
                picks.Children.Add(new Border {
                    Background=Brushes.White,BorderBrush=LineBrush,BorderThickness=new Thickness(0,0,0,1),
                    Padding=new Thickness(2,4,2,4),Child=grid
                });
            }
        }

        void Adopt(ReferenceHit hit) {
            if(!ReferenceSearch.Adopt(task,hit)) { Tell(ReferenceSearch.DuplicateMessage);return; }
            repository.Record(task,"采用参考片段",hit.NoteTitle+" "+hit.Location,hit.Text,"完成");
            RenderPicks();
            Tell("已采用："+hit.NoteTitle+" "+hit.Location);
        }

        void Revoke(ReferencePick pick) {
            if(!ReferenceSearch.Revoke(task,pick))return;
            repository.Record(task,"撤销参考片段",pick.NoteTitle+" "+pick.Location,pick.Text,"完成");
            RenderPicks();
            Tell("已撤销："+pick.NoteTitle+" "+pick.Location);
        }
    }

    public sealed partial class WorkspaceWindow {
        void ShowReferenceSearch(OfficeTask task) {
            new ReferenceSearchWindow(this,task,repository).ShowDialog();
        }
    }
}
