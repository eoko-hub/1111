using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        sealed class PolishComparison : DockPanel {
            static readonly Brush AddedText = BrushOf("#14532D");
            static readonly Brush AddedRow = BrushOf("#EFFAF1");
            static readonly Brush AddedMark = BrushOf("#BBF7D0");
            static readonly Brush RemovedText = BrushOf("#8B2131");
            static readonly Brush RemovedRow = BrushOf("#FFF1F2");
            static readonly Brush RemovedMark = BrushOf("#FECDD3");

            readonly ComboBox mode;
            readonly TextBlock summary;
            readonly ContentControl presentation;
            PolishRevision revision;
            UIElement split;
            int removed,added;

            public PolishComparison() {
                Margin=new Thickness(3);
                var toolbar=new WrapPanel { Margin=new Thickness(0,3,0,7) };
                mode=new ComboBox { MinWidth=110,Margin=new Thickness(3) };
                AutomationProperties.SetName(mode,"修改对照方式");
                mode.Items.Add("并排对照");
                mode.Items.Add("修改前");
                mode.Items.Add("修改后");
                mode.SelectedIndex=0;
                toolbar.Children.Add(mode);
                summary=new TextBlock { Margin=new Thickness(8,3,0,3),VerticalAlignment=VerticalAlignment.Center,FontWeight=FontWeights.Normal };
                toolbar.Children.Add(summary);
                SetDock(toolbar,Dock.Top);
                Children.Add(toolbar);

                presentation=new ContentControl { HorizontalContentAlignment=HorizontalAlignment.Stretch };
                Children.Add(presentation);
                mode.SelectionChanged+=(s,e)=>Render();
            }

            public void ShowRevision(PolishRevision value) {
                if (value==null||revision==value) return;
                revision=value;
                split=null;
                if (mode.SelectedIndex==0) Render();
                else mode.SelectedIndex=0;
            }

            void Render() {
                if (revision==null) return;
                summary.Inlines.Clear();
                if (mode.SelectedIndex==0) {
                    if (split==null) split=BuildSplit(PolishDiff.CompareParagraphs(revision.Before,revision.After));
                    if (removed>0) summary.Inlines.Add(new Run("−"+removed+" 段") { Foreground=RemovedText });
                    if (removed>0&&added>0) summary.Inlines.Add(new Run("  "));
                    if (added>0) summary.Inlines.Add(new Run("+"+added+" 段") { Foreground=AddedText });
                    presentation.Content=split;
                    return;
                }

                bool before=mode.SelectedIndex==1;
                summary.Inlines.Add(new Run(before?"本轮开始时的文稿":"本轮生成时的结果") { Foreground=Muted });
                var document=new FlowDocument { PagePadding=new Thickness(16,10,16,12),FontWeight=FontWeights.Normal };
                var paragraph=new Paragraph { Margin=new Thickness(0),Foreground=Ink };
                string[] lines=TextRules.Newlines(before?revision.Before:revision.After).Split('\n');
                for (int i=0;i<lines.Length;i++) {
                    if (i>0) paragraph.Inlines.Add(new LineBreak());
                    paragraph.Inlines.Add(new Run(lines[i]));
                }
                document.Blocks.Add(paragraph);
                var viewer=new FlowDocumentScrollViewer {
                    Height=420,Document=document,VerticalScrollBarVisibility=ScrollBarVisibility.Auto
                };
                AutomationProperties.SetName(viewer,"润色完整文稿");
                presentation.Content=viewer;
            }

            FrameworkElement BuildSplit(List<PolishParagraphChange> rows) {
                var table=new DockPanel();
                var headings=Pair(HeadingCell("修改前"),HeadingCell("修改后"));
                headings.Background=Canvas;
                SetDock(headings,Dock.Top);
                table.Children.Add(headings);

                var body=new StackPanel();
                var scroll=new ScrollViewer {
                    Content=body,Height=410,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                    HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled
                };
                AutomationProperties.SetName(scroll,"润色并排对照");
                table.Children.Add(scroll);
                removed=0;
                added=0;
                for (int i=0;i<rows.Count;) {
                    var row=rows[i];
                    if (!row.IsUnchanged) {
                        body.Children.Add(BuildRow(row));
                        if (row.Before!=null) removed++;
                        if (row.After!=null) added++;
                        i++;
                        continue;
                    }
                    int start=i;
                    while (i<rows.Count&&rows[i].IsUnchanged) i++;
                    body.Children.Add(UnchangedGroup(rows,start,i));
                }
                if (removed+added==0) {
                    bool sameSpacing=TextRules.Newlines(revision.Before)==TextRules.Newlines(revision.After);
                    var message=new TextBlock {
                        Text=sameSpacing?"本轮没有文字变化":"段落文字相同，空行变化可在完整文稿中查看",
                        Foreground=Muted,Margin=new Thickness(12,10,12,10)
                    };
                    body.Children.Insert(0,message);
                }

                return new Border { Child=table,BorderBrush=Line,BorderThickness=new Thickness(1) };
            }

            static FrameworkElement UnchangedGroup(List<PolishParagraphChange> rows,int first,int end) {
                var content=new StackPanel();
                // Construct only the group the reader expands.
                var group=new Expander {
                    Content=content,Background=Canvas,Foreground=Muted,Padding=new Thickness(10,3,10,3),
                    BorderBrush=Line,BorderThickness=new Thickness(0,1,0,0),
                    Header="展开 "+(end-first)+" 段未修改内容"
                };
                group.Expanded+=(s,e)=>{
                    group.Header="收起 "+(end-first)+" 段未修改内容";
                    if (content.Children.Count==0) {
                        for (int index=first;index<end;index++) content.Children.Add(BuildRow(rows[index]));
                    }
                };
                group.Collapsed+=(s,e)=>group.Header="展开 "+(end-first)+" 段未修改内容";
                return group;
            }

            static FrameworkElement BuildRow(PolishParagraphChange row) {
                List<PolishChange> details=null;
                if (!row.IsUnchanged&&row.Before!=null&&row.After!=null) {
                    var changes=PolishDiff.Compare(row.Before,row.After);
                    int common=changes.Where(change=>change.Kind==PolishChangeKind.Same).Sum(change=>change.Text.Length);
                    int fragments=changes.Count(change=>change.Kind!=PolishChangeKind.Same);
                    int length=Math.Max(row.Before.Length,row.After.Length);
                    double minimumOverlap=length<24?0.6:0.72;
                    if (common>=length*minimumOverlap&&fragments<=8) details=changes;
                }
                return new Border {
                    BorderBrush=Line,BorderThickness=new Thickness(0,1,0,0),
                    Child=Pair(Cell(row.Before,row.BeforeNumber,row.IsUnchanged?PolishChangeKind.Same:PolishChangeKind.Removed,details),
                        Cell(row.After,row.AfterNumber,row.IsUnchanged?PolishChangeKind.Same:PolishChangeKind.Added,details))
                };
            }

            static Grid Pair(UIElement before,UIElement after) {
                var pair=new Grid();
                pair.ColumnDefinitions.Add(new ColumnDefinition());
                pair.ColumnDefinitions.Add(new ColumnDefinition());
                pair.Children.Add(before);
                var right=new Border { BorderBrush=Line,BorderThickness=new Thickness(1,0,0,0),Child=after };
                Grid.SetColumn(right,1);
                pair.Children.Add(right);
                return pair;
            }

            static TextBlock HeadingCell(string text) {
                return new TextBlock { Text=text,Margin=new Thickness(13,7,13,7),FontWeight=FontWeights.SemiBold,Foreground=Ink };
            }

            static FrameworkElement Cell(string text,int number,PolishChangeKind kind,List<PolishChange> details) {
                if (text==null) return new Border { Background=Canvas };
                bool removed=kind==PolishChangeKind.Removed,added=kind==PolishChangeKind.Added;
                var cell=new Grid { Background=removed?RemovedRow:added?AddedRow:Brushes.White };
                cell.ColumnDefinitions.Add(new ColumnDefinition { Width=GridLength.Auto });
                cell.ColumnDefinitions.Add(new ColumnDefinition { Width=new GridLength(1,GridUnitType.Star) });
                var gutter=new TextBlock {
                    Text=number.ToString()+(removed?"  −":added?"  +":""),MinWidth=42,
                    Margin=new Thickness(9,9,3,9),Foreground=removed?RemovedText:added?AddedText:Muted,
                    FontWeight=FontWeights.Normal,TextAlignment=TextAlignment.Right
                };
                cell.Children.Add(gutter);

                var passage=new TextBlock {
                    Margin=new Thickness(10,8,13,9),Foreground=Ink,
                    FontWeight=FontWeights.Normal,TextWrapping=TextWrapping.Wrap
                };
                if (details==null) passage.Text=text;
                else {
                    foreach (var change in details) {
                        if (change.Kind==PolishChangeKind.Same) passage.Inlines.Add(new Run(change.Text));
                        else if (change.Kind==kind) passage.Inlines.Add(new Run(change.Text) {
                            Background=removed?RemovedMark:AddedMark,Foreground=removed?RemovedText:AddedText,
                            TextDecorations=removed?TextDecorations.Strikethrough:TextDecorations.Underline
                        });
                    }
                }
                Grid.SetColumn(passage,1);
                cell.Children.Add(passage);
                return cell;
            }
        }
    }
}
