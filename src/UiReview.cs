using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Media;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        void ShowReview(bool spreadsheets) {
            var title = Edit(active.Title, false);
            title.Width = Math.Min(320, 17 * FontSize);
            AutomationProperties.SetName(title, "任务名称");
            var taskBar = new DockPanel { Margin = new Thickness(13, 3, 13, 3) };
            var taskActions = Actions(MakeButton("新建任务", ResetTask), MakeButton("保存草稿", () => {
                SaveCurrent();
                repository.Record(active, "保存草稿", active.Request, "手动保存当前任务。", "已保存");
                status.Text = "草稿已保存。";
            }));
            DockPanel.SetDock(taskActions, Dock.Right);
            taskBar.Children.Add(taskActions);
            var taskName = Actions(Note("任务名称"), title);
            taskBar.Children.Add(taskName);

            var fileList = ReviewFileList();
            var request = Edit(active.Request);
            request.MinHeight = 102;
            request.Height = Math.Max(108, FontSize * 5);
            AutomationProperties.SetName(request, "检查要求");
            var placeholder = new TextBlock {
                Text = spreadsheets ? "例如：按部门汇总本月支出，标出超过预算的记录。"
                    : "例如：按订单号匹配，核对付款金额是否超过批准金额。",
                Margin = new Thickness(14, 12, 15, 10), Foreground = Muted, TextWrapping = TextWrapping.Wrap,
                IsHitTestVisible = false
            };
            var requestField = new Grid();
            requestField.Children.Add(request);
            requestField.Children.Add(placeholder);

            var emptyFiles = Note(spreadsheets ? "可添加 Excel、CSV 等表格。" : "可同时添加待检查的文件和参考材料。");
            emptyFiles.Margin = new Thickness(0,7,0,5);
            var addFiles = PrimaryButton("添加文件", () => {
                string filter = spreadsheets ? DocumentInput.SpreadsheetFilter :
                    DocumentInput.OfficeFilter + "|文档|*.txt;*.md;*.doc;*.docx;*.odt|" + DocumentInput.SpreadsheetFilter +
                    "|PDF|*.pdf|演示文稿|*.ppt;*.pptx;*.odp";
                var picker = new OpenFileDialog { Filter = filter, Multiselect = true };
                if (picker.ShowDialog(this) != true) return;
                string[] files = picker.FileNames;
                if (fileList.Items.Count + files.Length > 50) throw new ArgumentException("单个任务最多50个文件。");
                RunJob("导入附件", (task, logic, token) => {
                    var reader = new DocumentInput(installation, repository);
                    foreach (string path in files) {
                        // 同一路径再次导入时重新读取磁盘内容，避免继续使用改表前读到的旧数据。
                        var reloaded = reader.Read(path, token);
                        int existing = task.Attachments.FindIndex(a => String.Equals(a.OriginalPath, path, StringComparison.OrdinalIgnoreCase));
                        if (existing < 0) { task.Attachments.Add(reloaded); continue; }
                        var previous = task.Attachments[existing];
                        reloaded.IncludeInCheck = previous.IncludeInCheck;
                        reloaded.UseAsReference = previous.UseAsReference;
                        reloaded.ReferenceRole = previous.ReferenceRole;
                        reloaded.ReferenceExcerpt = previous.ReferenceExcerpt;
                        reloaded.ReferenceNotes = previous.ReferenceNotes;
                        task.Attachments[existing] = reloaded;
                    }
                    return "导入附件完成。";
                }, (task, message) => fileList.ItemsSource = task.Attachments);
            });
            var materials = new StackPanel();
            var fileHeading = new DockPanel();
            DockPanel.SetDock(addFiles, Dock.Right);
            fileHeading.Children.Add(addFiles);
            fileHeading.Children.Add(Heading("文件与用途"));
            materials.Children.Add(fileHeading);
            materials.Children.Add(emptyFiles);
            var fileHelp = Note("多个检查文件可联合核对。对照两份文件时，把提供标准的一份设为依据。");
            materials.Children.Add(fileHelp);
            materials.Children.Add(fileList);
            var reference = MakeButton("参考设置", () => {
                var file = fileList.SelectedItem as Attachment;
                if (file == null) return;
                var dialog = new ReferenceWindow(file) { Owner = this, FontFamily = FontFamily, FontSize = FontSize };
                dialog.Resources.MergedDictionaries.Add(Resources);
                if (dialog.ShowDialog() != true) return;
                file.ReferenceExcerpt = dialog.Excerpt;
                file.ReferenceRole = dialog.Role;
                file.ReferenceNotes = dialog.Notes;
                file.UseAsReference = true;
                fileList.Items.Refresh();
                MarkEdited();
            });
            reference.ToolTip = "选择文件后设置参考用途和范围";
            var remove = MakeButton("移除所选", () => {
                var files = (List<Attachment>)fileList.ItemsSource;
                foreach (Attachment file in fileList.SelectedItems.Cast<Attachment>().ToList()) files.Remove(file);
                fileList.Items.Refresh();
                MarkEdited();
            });
            var fileActions = Actions(reference, remove);
            materials.Children.Add(fileActions);
            var batchRoles = new ContextMenu();
            foreach (bool useAsReference in new[]{true,false}) {
                bool enabled = useAsReference;
                var item = new MenuItem { Header = enabled ? "将所选文件用作依据" : "取消所选文件的依据用途" };
                item.Click += (s, e) => {
                    foreach (Attachment file in fileList.SelectedItems) file.UseAsReference = enabled;
                    fileList.Items.Refresh();
                    MarkEdited();
                };
                batchRoles.Items.Add(item);
            }
            fileList.ContextMenu = batchRoles;

            var instructions = new StackPanel();
            instructions.Children.Add(Heading("检查要求"));
            instructions.Children.Add(requestField);
            // [第五单] 找参考资料入口
            instructions.Children.Add(Actions(MakeButton("找参考资料", () => { SaveCurrent(); ShowReferenceSearch(active); }))); // [第五单]
            var shortcuts = new StackPanel();
            AddKeywords(shortcuts, request, spreadsheets
                ? new[]{"跨表核对","按相同编号匹配","重复记录","缺失信息","日期先后关系","异常数值","按参考表核验","分类汇总"}
                : new[]{"跨文件核对","按相同编号匹配","逻辑一致性","错别字","结构完整性","事实与数字","语气规范","按参考资料核验"});
            instructions.Children.Add(new Expander { Header = "常用检查要求", Content = shortcuts, Margin = new Thickness(3, 5, 3, 0), Foreground = Muted });
            // [第六单] 经验提醒区
            instructions.Children.Add(CorrectionReminderArea(request)); // [第六单]
            var setup = new StackPanel();
            setup.Children.Add(new Border { Padding = new Thickness(16,12,16,14), Child = materials });
            setup.Children.Add(Rule());
            setup.Children.Add(new Border { Padding = new Thickness(16,13,16,14), Child = instructions });

            var report = Edit(active.Draft);
            report.MinHeight = 180;
            report.Height = 290;
            report.Visibility = Visibility.Collapsed;
            AutomationProperties.SetName(report, "编辑检查报告");
            var readerView = new FlowDocumentScrollViewer {
                MaxHeight = 500, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Zoom = 100
            };
            var emptyResult = new StackPanel { MinHeight = 116, Margin = new Thickness(23,20,23,18) };
            var emptyTitle = Heading("待生成报告");
            emptyTitle.FontFamily = DocumentHeadingFont;
            emptyTitle.FontSize = FontSize + 4;
            emptyResult.Children.Add(emptyTitle);
            var emptyHint = Note("检查结束后，在这里复核结论和引用。");
            emptyHint.Margin = new Thickness(0,9,0,0);
            emptyResult.Children.Add(emptyHint);
            var paperContent = new Grid();
            paperContent.Children.Add(emptyResult);
            paperContent.Children.Add(readerView);
            paperContent.Children.Add(report);
            var paper = new Border {
                Margin = new Thickness(0,12,0,4), Background = Brushes.White, BorderBrush = Line,
                BorderThickness = new Thickness(1), Child = paperContent
            };
            var feedbackMessage = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = Ink };
            AutomationProperties.SetLiveSetting(feedbackMessage, AutomationLiveSetting.Polite);
            var feedback = new Border {
                Background = Quiet, CornerRadius = new CornerRadius(7), Padding = new Thickness(10),
                Child = feedbackMessage, Visibility = Visibility.Collapsed, Margin = new Thickness(0, 8, 0, 0)
            };
            var format = Choice(new[]{"DOCX","PDF","TXT","XLSX"}, active.Format);
            AutomationProperties.SetName(format, "报告导出格式");
            Button statementAction = null;
            var reportActions = Actions(format,
                MakeButton("独立预览", () => { SaveCurrent(); ShowPreviewWindow(); }),
                MakeButton("导出报告", ExportDraft));
            bool editing = false;
            Button toggleEdit = null;
            Action render = () => {
                active.Draft = TextRules.Newlines(report.Text);
                bool hasReport = !String.IsNullOrWhiteSpace(active.Draft);
                toggleEdit.Content = editing ? "查看报告" : "编辑报告";
                report.Visibility = editing ? Visibility.Visible : Visibility.Collapsed;
                readerView.Visibility = !editing && hasReport ? Visibility.Visible : Visibility.Collapsed;
                emptyResult.Visibility = !editing && !hasReport ? Visibility.Visible : Visibility.Collapsed;
                reportActions.Visibility = hasReport ? Visibility.Visible : Visibility.Collapsed;
                bool canExplain=!spreadsheets&&((active.PaymentCheck!=null&&active.PaymentCheck.Judgments.Any(j=>j.Passed!=true))||(active.PaymentStatements!=null&&active.PaymentStatements.Count>0));
                if(statementAction!=null)statementAction.Visibility=canExplain?Visibility.Visible:Visibility.Collapsed;
                if (!editing && hasReport) {
                    var document = PreviewDocument(active);
                    document.PagePadding = new Thickness(23, 21, 23, 21);
                    document.Foreground = Ink;
                    document.LineHeight = Math.Max(24, FontSize * 1.65);
                    foreach (var paragraph in document.Blocks.OfType<Paragraph>()
                        .Where(p => p.Inlines.Count == 1 && p.Inlines.FirstInline is Run &&
                            String.IsNullOrWhiteSpace(((Run)p.Inlines.FirstInline).Text)).ToList())
                        document.Blocks.Remove(paragraph);
                    foreach (var heading in document.Blocks.OfType<Paragraph>().Where(p => p.FontWeight == FontWeights.SemiBold)) {
                        heading.FontFamily = DocumentHeadingFont;
                        bool titleHeading = ReferenceEquals(heading, document.Blocks.FirstBlock);
                        heading.FontSize = FontSize + (titleHeading ? 11 : 4);
                        heading.Margin = titleHeading ? new Thickness(0,0,0,18) : new Thickness(0,8,0,6);
                    }
                    readerView.Document = document;
                }
            };
            toggleEdit = MakeButton("编辑报告", () => {
                editing = !editing;
                render();
                if (editing) report.Focus();
            });
            report.TextChanged += (s, e) => reportActions.Visibility =
                String.IsNullOrWhiteSpace(report.Text) ? Visibility.Collapsed : Visibility.Visible;
            var result = new StackPanel();
            var resultHeading = new DockPanel();
            if(!spreadsheets) {
                statementAction=MakeButton("生成情况说明",()=>{SaveCurrent();ShowPaymentStatements(active);});
                statementAction.ToolTip="勾选付款核对中的单项发现，生成独立可编辑版本。";
                DockPanel.SetDock(statementAction,Dock.Right);resultHeading.Children.Add(statementAction);
            }
            // [第六单] 记录纠正入口
            var recordCorrection = MakeButton("记录纠正", () => { SaveCurrent(); ShowCorrectionExperience(active, CorrectionLocation(active)); }); // [第六单]
            recordCorrection.ToolTip = "把这次纠正整理成经验，确认后用于同类任务提醒。"; // [第六单]
            DockPanel.SetDock(recordCorrection, Dock.Right); resultHeading.Children.Add(recordCorrection); // [第六单]
            DockPanel.SetDock(toggleEdit, Dock.Right);
            resultHeading.Children.Add(toggleEdit);
            resultHeading.Children.Add(Heading("检查报告"));
            result.Children.Add(resultHeading);
            result.Children.Add(feedback);
            result.Children.Add(paper);
            result.Children.Add(reportActions);
            var results = new StackPanel();
            results.Children.Add(new Border { Padding = new Thickness(22,12,22,13), Child = result });

            var code = Edit(active.Python);
            code.FontFamily = new FontFamily("Consolas");
            code.TextWrapping = TextWrapping.NoWrap;
            code.Height = 200;
            AutomationProperties.SetName(code, "Python 代码");
            var error = Edit(active.ErrorFeedback);
            error.MinHeight = 96;
            AutomationProperties.SetName(error, "脚本报错或修改要求");
            var generate = MakeButton("生成Python", () => RunJob("生成Python", (task, logic, token) => logic.GeneratePython(task, false, token),
                (task, value) => { task.Python = value; code.Text = value; }));
            var scripts = new StackPanel();
            scripts.Children.Add(Note("生成脚本用于批量处理。请先审阅代码，再手动运行。"));
            scripts.Children.Add(Actions(generate, MakeButton("导出Python", () => {
                SaveCurrent();
                string path = SaveFile("py", active.Title);
                if (path == null) return;
                new PythonTasks(installation, repository).Export(active, path);
                repository.Record(active, "导出Python", active.Request, path, "完成");
                status.Text = "已导出代码和手动运行入口，请先审阅代码。";
            })));
            scripts.Children.Add(code);
            var revisions = new StackPanel();
            revisions.Children.Add(Note("粘贴运行报错，或说明哪里需要修改。"));
            revisions.Children.Add(error);
            revisions.Children.Add(MakeButton("结合报错优化", () => RunJob("修订Python", (task, logic, token) => logic.GeneratePython(task, true, token),
                (task, value) => { task.Python = value; code.Text = value; })));
            scripts.Children.Add(new Expander { Header = "报错与续改", Content = revisions, IsExpanded = !String.IsNullOrWhiteSpace(error.Text), Margin = new Thickness(3) });
            results.Children.Add(Rule());
            results.Children.Add(new Border { Padding = new Thickness(16,12,16,14), Child = new Expander {
                Header = "脚本工具", Foreground = Muted, Content = scripts,
                IsExpanded = !String.IsNullOrWhiteSpace(code.Text) || !String.IsNullOrWhiteSpace(error.Text)
            } });

            capture = () => {
                active.Attachments = (List<Attachment>)fileList.ItemsSource;
                active.Title = title.Text;
                active.Request = TextRules.Newlines(request.Text);
                active.Draft = TextRules.Newlines(report.Text);
                active.Python = TextRules.Newlines(code.Text);
                active.ErrorFeedback = TextRules.Newlines(error.Text);
                active.Format = Convert.ToString(format.SelectedItem);
            };
            var run = PrimaryButton("开始检查", () => RunJob("检查", (task, logic, token) => logic.Review(task, token), (task, value) => {
                task.PaymentCheck = null;
                report.Text = value;
                editing = false;
                render();
                result.BringIntoView();
            }, (message, running) => {
                feedbackMessage.Text = message;
                feedback.Background = running ? Quiet : BrushOf("#FFF3E1");
                feedback.Visibility = String.IsNullOrEmpty(message) ? Visibility.Collapsed : Visibility.Visible;
                emptyTitle.Text = running ? "正在检查" : "待生成报告";
                emptyHint.Visibility = running ? Visibility.Collapsed : Visibility.Visible;
                if (!running && feedback.Visibility == Visibility.Visible) feedback.BringIntoView();
            }));
            Button paymentRun = null;
            if (!spreadsheets) paymentRun = MakeButton("核对付款", () => RunJob("付款核对",
                (task, logic, token) => {
                    task.PaymentCheck = PaymentCheck.Run(task, token);
                    return PaymentCheck.Report(task.PaymentCheck);
                }, (task, value) => {
                    report.Text = value;
                    editing = false;
                    render();
                    result.BringIntoView();
                }, (message, running) => {
                    feedbackMessage.Text = message;
                    feedback.Background = running ? Quiet : BrushOf("#FFF3E1");
                    feedback.Visibility = String.IsNullOrEmpty(message) ? Visibility.Collapsed : Visibility.Visible;
                    emptyTitle.Text = running ? "正在核对" : "尚未生成报告";
                    emptyHint.Visibility = running ? Visibility.Collapsed : Visibility.Visible;
                    if (!running && feedback.Visibility == Visibility.Visible) feedback.BringIntoView();
                }));
            if (paymentRun != null) paymentRun.ToolTip = "无需填写检查要求；请勾选两份附件，使用完整 DOCX 与 XLSX 文件。批准单字段各占一个正文段落：采购编号：001、批准金额：1200.00、批准日期：2026-10-15。付款表限一个工作表，首行包含采购编号、实付金额、付款日期。若参考节选已启用，请先清除。";
            Button summaryRun = null;
            if (spreadsheets) {
                summaryRun = MakeButton("按部门汇总", () => { SaveCurrent(); ShowDepartmentSummary(active); });
                summaryRun.ToolTip = "导入一份只有一张工作表的 .xlsx 付款表，选择部门所在列和实付金额所在列，按部门统计付款笔数与金额合计，并列出需要人工检查的原表行。";
            }
            var guidance = Note("");
            guidance.VerticalAlignment = VerticalAlignment.Center;
            var buttonBar = new DockPanel();
            DockPanel.SetDock(run, Dock.Left);
            buttonBar.Children.Add(run);
            if (summaryRun != null) {
                DockPanel.SetDock(summaryRun, Dock.Left);
                summaryRun.Margin = new Thickness(8, 5, 12, 5);
                buttonBar.Children.Add(summaryRun);
            }
            if (paymentRun != null) {
                DockPanel.SetDock(paymentRun, Dock.Left);
                paymentRun.Margin = new Thickness(8, 5, 12, 5);
                buttonBar.Children.Add(paymentRun);
            }
            // [第四单] 检查必填项入口
            var requiredRun = MakeButton("检查必填项", () => { SaveCurrent(); ShowRequiredFields(active); }); // [第四单]
            requiredRun.ToolTip = "一次检查一份 .docx，按清单逐项判断必填项是否填写，并给出行内原文与段落号。"; // [第四单]
            if (!spreadsheets) { DockPanel.SetDock(requiredRun, Dock.Left); requiredRun.Margin = new Thickness(8, 5, 12, 5); buttonBar.Children.Add(requiredRun); } // [第四单]
            buttonBar.Children.Add(guidance);
            var footer = new Border { BorderBrush = Line, BorderThickness = new Thickness(0,1,0,0),
                Padding = new Thickness(14,4,14,4), Child = buttonBar };

            Action updateInputs = () => {
                bool hasFiles = fileList.Items.Count > 0;
                bool hasRequest = !String.IsNullOrWhiteSpace(request.Text);
                bool hasTarget = fileList.Items.Cast<Attachment>().Any(file => file.IncludeInCheck);
                emptyFiles.Visibility = hasFiles ? Visibility.Collapsed : Visibility.Visible;
                fileList.Visibility = hasFiles ? Visibility.Visible : Visibility.Collapsed;
                fileHelp.Visibility = hasFiles ? Visibility.Visible : Visibility.Collapsed;
                fileActions.Visibility = hasFiles ? Visibility.Visible : Visibility.Collapsed;
                reference.IsEnabled = fileList.SelectedItems.Count == 1;
                remove.IsEnabled = fileList.SelectedItems.Count > 0;
                foreach (MenuItem item in batchRoles.Items) item.IsEnabled = remove.IsEnabled;
                placeholder.Visibility = request.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
                run.IsEnabled = hasTarget && hasRequest;
                generate.IsEnabled = hasRequest;
                guidance.Text = !hasFiles ? "先添加需要检查的文件。" : !hasTarget ? "选择至少一份待检查文件。"
                    : !hasRequest ? "填写要检查的内容。" : "请对照原文复核报告中的判断。";
                addFiles.Background = hasFiles ? Brushes.White : (Brush)FindResource("Brand");
                addFiles.Foreground = hasFiles ? Ink : (Brush)FindResource("OnBrand");
                addFiles.BorderBrush = hasFiles ? Line : (Brush)FindResource("Brand");
            };
            ((System.Collections.Specialized.INotifyCollectionChanged)fileList.Items).CollectionChanged += (s, e) => updateInputs();
            fileList.SelectionChanged += (s, e) => updateInputs();
            fileList.AddHandler(ButtonBase.ClickEvent, new RoutedEventHandler((s, e) => {
                if (!(e.OriginalSource is CheckBox)) return;
                fileList.Items.Refresh();
                MarkEdited();
            }));
            request.TextChanged += (s, e) => updateInputs();
            updateInputs();
            render();

            var resultPane = new Border { Background = Canvas, BorderBrush = Line, BorderThickness = new Thickness(1,0,0,0), Child = results };
            var layout = Columns(setup, resultPane, 740, 44);
            layout.SizeChanged += (s,e) => {
                bool stacked = Grid.GetColumn(resultPane)==0;
                resultPane.BorderThickness = stacked ? new Thickness(0,1,0,0) : new Thickness(1,0,0,0);
                layout.RowDefinitions[0].Height = stacked ? GridLength.Auto : new GridLength(1,GridUnitType.Star);
            };
            var scroll = new ScrollViewer {
                Content = layout, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, HorizontalContentAlignment = HorizontalAlignment.Stretch
            };
            scroll.SizeChanged += (s,e) => layout.MinHeight = scroll.ActualHeight;
            var workspace = new DockPanel();
            DockPanel.SetDock(taskBar, Dock.Top);
            workspace.Children.Add(taskBar);
            var taskDivider = Rule();
            DockPanel.SetDock(taskDivider,Dock.Top);
            workspace.Children.Add(taskDivider);
            DockPanel.SetDock(footer, Dock.Bottom);
            workspace.Children.Add(footer);
            workspace.Children.Add(scroll);
            body.Content = workspace;
        }

        DataGrid ReviewFileList() {
            var grid = new DataGrid {
                AutoGenerateColumns = false, CanUserAddRows = false, CanUserDeleteRows = false,
                CanUserSortColumns = false, SelectionMode = DataGridSelectionMode.Extended,
                MaxHeight = 218, RowHeight = Math.Max(33, FontSize * 1.85), ColumnHeaderHeight = Math.Max(30, FontSize * 1.85),
                ItemsSource = active.Attachments
            };
            StyleRows(grid);
            var text = RowText();
            grid.Columns.Add(new DataGridTextColumn { Header = "文件", Binding = new Binding("Name"), IsReadOnly = true, ElementStyle = text, Width = new DataGridLength(1, DataGridLengthUnitType.Star), MinWidth = 65 });
            grid.Columns.Add(FileRoleColumn("待检查", "IncludeInCheck"));
            grid.Columns.Add(FileRoleColumn("作为依据", "UseAsReference"));
            grid.Columns.Add(new DataGridTextColumn {
                Header = "依据范围", IsReadOnly = true, ElementStyle = text,
                Binding = new Binding { Converter = new ReferenceScopeConverter() }, Width = new DataGridLength(6.5 * FontSize)
            });
            return grid;
        }

        static DataGridTemplateColumn FileRoleColumn(string label, string property) {
            var checkbox = new FrameworkElementFactory(typeof(CheckBox));
            checkbox.SetBinding(ToggleButton.IsCheckedProperty, new Binding(property) { Mode = BindingMode.TwoWay, UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged });
            checkbox.SetValue(AutomationProperties.NameProperty, label);
            checkbox.SetValue(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            checkbox.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
            return new DataGridTemplateColumn { Header = label, CellTemplate = new DataTemplate { VisualTree = checkbox }, Width = DataGridLength.SizeToHeader };
        }
    }
}
