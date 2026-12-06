using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        static readonly string[] TaskFeatures = { "文件检查","表格分析","文本撰写","连续润色","图片转表格" }; // [OCR] 登记为任务型页面

        void ShowHistory() {
            var search = Edit("", false);
            search.Width = Math.Max(190, 15 * FontSize);
            AutomationProperties.SetName(search, "搜索任务");
            var searchField = new Grid();
            searchField.Children.Add(search);
            var placeholder = new TextBlock { Text = "搜索任务", Foreground = Muted, Margin = new Thickness(14,0,8,0),
                VerticalAlignment = VerticalAlignment.Center, IsHitTestVisible = false };
            searchField.Children.Add(placeholder);
            var type = Choice(new[]{"所有类型"}.Concat(TaskFeatures).Concat(new[]{"系统操作"}), "所有类型");
            AutomationProperties.SetName(type, "筛选任务类型");

            var rows = new DataGrid { AutoGenerateColumns = false, IsReadOnly = true,
                CanUserAddRows = false, SelectionMode = DataGridSelectionMode.Extended,
                SelectionUnit = DataGridSelectionUnit.FullRow, RowHeight = Math.Max(36, FontSize * 1.8),
                ColumnHeaderHeight = Math.Max(32, FontSize * 1.7) };
            AutomationProperties.SetName(rows, "任务列表");
            StyleRows(rows);
            var taskName = RowText(16);
            taskName.Setters.Add(new Setter(TextBlock.FontWeightProperty, FontWeights.SemiBold));
            var metadata = RowText();
            metadata.Setters.Add(new Setter(TextBlock.ForegroundProperty, Muted));
            var taskState = RowText();
            taskState.Setters.Add(new Setter(TextBlock.ForegroundProperty, Muted));
            var complete = new DataTrigger { Binding = new Binding("State"), Value = "完成" };
            complete.Setters.Add(new Setter(TextBlock.ForegroundProperty, BrushOf("#315D4E")));
            taskState.Triggers.Add(complete);
            var failed = new DataTrigger { Binding = new Binding("State"), Value = "失败" };
            failed.Setters.Add(new Setter(TextBlock.ForegroundProperty, BrushOf("#94442C")));
            taskState.Triggers.Add(failed);
            rows.Columns.Add(new DataGridTextColumn { Header = "任务名称", Binding = new Binding("Title"),
                ElementStyle = taskName, Width = new DataGridLength(1, DataGridLengthUnitType.Star), MinWidth = 90 });
            rows.Columns.Add(new DataGridTextColumn { Header = "类型", Binding = new Binding("Feature"), ElementStyle = metadata, Width = DataGridLength.SizeToCells, MinWidth = 5 * FontSize + 15 });
            rows.Columns.Add(new DataGridTextColumn { Header = "状态", Binding = new Binding("State"), ElementStyle = taskState, Width = DataGridLength.SizeToCells, MinWidth = 4 * FontSize + 14 });
            rows.Columns.Add(new DataGridTextColumn { Header = new TextBlock { Text = "任务时间", ToolTip = "模型最近开始的时间，草稿显示创建时间" },
                Binding = new Binding("Updated"), ElementStyle = metadata, Width = new DataGridLength(12.2 * FontSize) });

            var detailTitle = Heading("任务详情");
            detailTitle.Margin = new Thickness(2,0,0,5);
            var detailInfo = Note("选择一项任务，即可查看内容或继续处理。");
            detailInfo.Margin = new Thickness(2,0,2,9);
            var detail = new FlowDocumentScrollViewer {
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto, IsSelectionEnabled = true,
                Visibility = Visibility.Collapsed
            };
            AutomationProperties.SetName(detail,"任务内容和操作记录");
            Action continueTask = () => {
                var chosen = rows.SelectedItem as HistoryRow;
                if (rows.SelectedItems.Count != 1 || chosen == null || !TaskFeatures.Contains(chosen.Feature)) return;
                var task = repository.Load(chosen.Id);
                OpenPage(task.Feature,task);
            };
            var resume = PrimaryButton("继续任务", continueTask);
            resume.HorizontalAlignment = HorizontalAlignment.Left;
            resume.Margin = new Thickness(0,0,0,8);
            resume.IsEnabled = false;
            rows.MouseDoubleClick += (s,e) => {
                var original=e.OriginalSource as DependencyObject;
                if (original!=null && ItemsControl.ContainerFromElement(rows,original) is DataGridRow && resume.IsEnabled)
                    resume.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            };
            rows.PreviewKeyDown += (s,e) => {
                if (e.Key != Key.Enter || !resume.IsEnabled) return;
                e.Handled = true;
                resume.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            };

            var empty = new TextBlock { Foreground = Muted, HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(16), IsHitTestVisible = false };
            var list = new Grid();
            list.Children.Add(rows);
            list.Children.Add(empty);
            var count = new TextBlock { Foreground = Muted, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(7,0,7,0) };
            List<HistoryRow> history = repository.History();
            Action filter = () => {
                string term = search.Text.Trim();
                string chosenType = (string)type.SelectedItem;
                var matches = history.Where(row => (chosenType == "所有类型" || row.Feature == chosenType) &&
                    (term.Length == 0 || (row.Title+" "+row.Feature+" "+row.Updated).IndexOf(term,StringComparison.OrdinalIgnoreCase)>=0)).ToList();
                rows.ItemsSource = matches;
                count.Text = matches.Count+" 项";
                empty.Text = history.Count==0?"还没有任务。新建办公任务后会显示在这里。":"没有符合条件的任务。";
                empty.Visibility = matches.Count==0?Visibility.Visible:Visibility.Collapsed;
            };
            Action refresh = () => { history = repository.History(); filter(); };
            search.TextChanged += (s,e) => {
                placeholder.Visibility = search.Text.Length==0?Visibility.Visible:Visibility.Collapsed;
                filter();
            };
            type.SelectionChanged += (s,e) => filter();

            var selectAll = MakeButton("全选", () => rows.SelectAll());
            var export = MakeButton("导出所选", () => {
                var ids = rows.SelectedItems.Cast<HistoryRow>().Select(r=>r.Id).ToList();
                if (ids.Count==0) return;
                string destination = SaveFile("zip","第四版历史_"+DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                if (destination==null) return;
                repository.ExportHistory(ids,destination);
                status.Text = "已导出 "+ids.Count+" 项任务。";
            });
            var delete = MakeButton("删除所选", () => {
                var ids = rows.SelectedItems.Cast<HistoryRow>().Select(r=>r.Id).ToList();
                if (ids.Count==0 || MessageBox.Show(this,"删除这 "+ids.Count+" 项任务及其图片？已导出的文件和源文件会保留。",
                    "删除任务",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes) return;
                foreach (string id in ids) {
                    foreach (string key in sessions.Where(item=>item.Value.Id==id).Select(item=>item.Key).ToList()) sessions.Remove(key);
                    repository.Delete(id);
                }
                refresh();
                status.Text = "已删除所选任务。";
            });
            var import = MakeButton("导入记录", () => {
                var picker = new OpenFileDialog { Filter = "第四版历史 ZIP|*.zip" };
                if (picker.ShowDialog(this)!=true) return;
                int imported = repository.ImportHistory(picker.FileName);
                refresh();
                status.Text = "已导入 "+imported+" 项任务。";
            });
            export.IsEnabled = delete.IsEnabled = false;
            rows.SelectionChanged += (s,e) => {
                var chosen = rows.SelectedItem as HistoryRow;
                int selected = rows.SelectedItems.Count;
                resume.IsEnabled = selected==1 && chosen!=null && TaskFeatures.Contains(chosen.Feature);
                export.IsEnabled = delete.IsEnabled = selected>0;
                detail.Visibility = selected==1?Visibility.Visible:Visibility.Collapsed;
                detailTitle.Text = selected==1 && chosen!=null?chosen.Title:"任务详情";
                detailInfo.Text = selected>1?"已选择 "+selected+" 项任务。"
                    : chosen==null?"选择任务以查看详情。":chosen.Feature+"　"+chosen.State+"\n"+chosen.Updated;
                detail.Document = null;
                if (selected!=1 || chosen==null) return;
                var document = new FlowDocument { FontFamily = FontFamily, FontSize = FontSize, Foreground = Ink,
                    Background = Brushes.White, PagePadding = new Thickness(12), ColumnWidth = 10000 };
                try {
                    var task = repository.Load(chosen.Id);
                    if (!String.IsNullOrWhiteSpace(task.Request)) {
                        document.Blocks.Add(DetailLabel("处理要求"));
                        document.Blocks.Add(DetailText(task.Request));
                    }
                    if (!String.IsNullOrWhiteSpace(task.Draft)) {
                        document.Blocks.Add(DetailLabel("当前正文"));
                        string readingText = String.Join("\n",TextRules.Newlines(task.Draft).Split('\n')
                            .Select(line=>line.TrimStart().StartsWith("#",StringComparison.Ordinal)?line.TrimStart().TrimStart('#',' '):line));
                        document.Blocks.Add(DetailText(readingText));
                    }
                    if (!String.IsNullOrWhiteSpace(task.Python)) {
                        document.Blocks.Add(DetailLabel("脚本"));
                        var script = DetailText(task.Python);
                        script.FontFamily = new FontFamily("Consolas");
                        document.Blocks.Add(script);
                    }
                    if (task.Events.Count>0) {
                        document.Blocks.Add(DetailLabel("操作记录"));
                        document.Blocks.Add(DetailText(String.Join("\n\n",task.Events.Select(item=>item.Time+"  "+item.Action+"  "+item.Status+
                            "\n输入："+item.Input+"\n输出："+item.Output))));
                    }
                    if (document.Blocks.Count==0) document.Blocks.Add(DetailText("这项任务还没有填写内容。"));
                } catch(Exception error) { document.Blocks.Add(DetailText(error.Message)); }
                detail.Document = document;
            };

            var detailPane = new DockPanel();
            foreach (var element in new UIElement[]{detailTitle,detailInfo,resume}) {
                DockPanel.SetDock(element,Dock.Top);detailPane.Children.Add(element);
            }
            detailPane.Children.Add(detail);
            var details = new Border { Background = Quiet, BorderBrush = Line, BorderThickness = new Thickness(1,0,0,0),
                Padding = new Thickness(14,13,14,12), Child = detailPane };
            var sectionsGrid = new Grid();
            sectionsGrid.ColumnDefinitions.Add(new ColumnDefinition());
            sectionsGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(Math.Max(270, 20 * FontSize)) });
            sectionsGrid.RowDefinitions.Add(new RowDefinition());
            sectionsGrid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(0) });
            sectionsGrid.Children.Add(list);sectionsGrid.Children.Add(details);Grid.SetColumn(details,1);
            sectionsGrid.SizeChanged += (s,e) => {
                bool stack = sectionsGrid.ActualWidth < 740 * FontSize/14;
                sectionsGrid.ColumnDefinitions[1].Width = new GridLength(stack?0:Math.Max(270,20*FontSize));
                sectionsGrid.RowDefinitions[1].Height = stack?new GridLength(210):new GridLength(0);
                Grid.SetColumn(details,stack?0:1);Grid.SetRow(details,stack?1:0);
                details.BorderThickness=stack?new Thickness(0,1,0,0):new Thickness(1,0,0,0);
            };

            var toolbar = Actions(searchField,type,count,selectAll,export,delete,import);
            toolbar.Margin = new Thickness(12,5,12,5);
            var workspace = new DockPanel();
            DockPanel.SetDock(toolbar,Dock.Top);workspace.Children.Add(toolbar);
            var divider = Rule();DockPanel.SetDock(divider,Dock.Top);workspace.Children.Add(divider);
            workspace.Children.Add(sectionsGrid);
            filter();
            body.Content = workspace;
        }

        static Paragraph DetailText(string text) {
            return new Paragraph(new Run(text)) { Margin = new Thickness(0,0,0,7) };
        }

        static Paragraph DetailLabel(string text) {
            return new Paragraph(new Run(text)) { Foreground = Muted, FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(0,7,0,4) };
        }
    }
}
