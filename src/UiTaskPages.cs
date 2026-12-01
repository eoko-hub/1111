using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        void ShowWriting() {
            var left=Panel();var right=Panel();left.Children.Add(Heading("写作要求"));
            var title=Edit(active.Title,false);left.Children.Add(title);
            var format=Choice(new[]{"DOCX","DOC","TXT","PDF","PPTX","PPT","XLSX","XLS"},active.Format);var words=Edit(active.WordTarget,false);words.Width=100;var pages=Edit(active.PageTarget,false);pages.Width=90;
            left.Children.Add(Actions(format,Note("字数"),words,Note("页数"),pages));
            left.Children.Add(Note("本次撰写或修改要求"));var request=Edit(active.Request);request.MinHeight=122;request.Height=140;left.Children.Add(request);
            string styleLoadError;var styles=repository.SafeStylePreferences(out styleLoadError);if(styleLoadError.Length>0)status.Text="风格偏好无法读取，原文件已保留。";var stylePicker=new ComboBox { ItemsSource=styles,MinWidth=190,SelectedItem=styles.FirstOrDefault(x=>x.Id==active.StylePreferenceId),Margin=new Thickness(4) };
            var styleRules=Edit(active.StylePreferenceRules);styleRules.Height=75;var styleExcerpt=Edit(active.StylePreferenceExcerpt);styleExcerpt.Height=48;
            left.Children.Add(Note("选择一项可复用风格（任务中仅选一项）"));left.Children.Add(Actions(stylePicker,MakeButton("不使用风格",()=>{stylePicker.SelectedItem=null;styleRules.Text="";styleExcerpt.Text="";active.StylePreferenceId="";active.StylePreferenceType="";active.StylePreferenceRules="";active.StylePreferenceExcerpt="";MarkEdited();})));
            styleRules.MaxLength=1200;styleExcerpt.MaxLength=500;var styleDetailPanel=new StackPanel();styleDetailPanel.Children.Add(Note("可编辑规则"));styleDetailPanel.Children.Add(styleRules);styleDetailPanel.Children.Add(Note("可选短示例（仅供语气与结构参考）"));styleDetailPanel.Children.Add(styleExcerpt);var styleDetails=new Expander { Header="风格规则与示例",Content=styleDetailPanel,IsExpanded=!String.IsNullOrWhiteSpace(active.StylePreferenceRules),Margin=new Thickness(3) };left.Children.Add(styleDetails);
            stylePicker.SelectionChanged+=(s,e)=>{var chosen=stylePicker.SelectedItem as StylePreference;styleRules.Text=chosen==null?"":chosen.Rules;styleExcerpt.Text=chosen==null?"":chosen.Excerpt;active.StylePreferenceId=chosen==null?"":chosen.Id;active.StylePreferenceType=chosen==null?"":chosen.DocumentType;active.StylePreferenceRules=chosen==null?"":chosen.Rules;active.StylePreferenceExcerpt=chosen==null?"":chosen.Excerpt;styleDetails.IsExpanded=chosen!=null;MarkEdited();};styleRules.TextChanged+=(s,e)=>MarkEdited();styleExcerpt.TextChanged+=(s,e)=>MarkEdited();
            var library=new StackPanel();var selected=new List<KeyValuePair<LearningNote,CheckBox>>();
            foreach(var note in repository.Learning()) {
                var check=new CheckBox { Content=note.Title+"（"+note.Text.Length+"字）",IsChecked=active.LearningIds.Contains(note.Id),Padding=new Thickness(8),Margin=new Thickness(3),VerticalContentAlignment=VerticalAlignment.Center };
                var item=new Border { Child=check,CornerRadius=new CornerRadius(4),BorderThickness=new Thickness(2),Margin=new Thickness(1) };Action color=()=>{item.Background=check.IsChecked==true?Mix(ColorOf(options.Accent),0.78):Brushes.White;item.BorderBrush=check.IsChecked==true?new SolidColorBrush(ColorOf(options.Accent)):Brushes.Transparent;};check.Checked+=(s,e)=>{color();MarkEdited();};check.Unchecked+=(s,e)=>{color();MarkEdited();};color();library.Children.Add(item);selected.Add(new KeyValuePair<LearningNote,CheckBox>(note,check));
            }
            var sources=new StackPanel();
            if(selected.Count==0)sources.Children.Add(Note("可在学习库添加范文和参考资料。"));
            else {
                sources.Children.Add(Actions(MakeButton("全选",()=>{foreach(var item in selected)item.Value.IsChecked=true;}),MakeButton("全不选",()=>{foreach(var item in selected)item.Value.IsChecked=false;})));
                sources.Children.Add(new ScrollViewer { Content=library,MaxHeight=140,VerticalScrollBarVisibility=ScrollBarVisibility.Auto });
            }
            var slideHelp=Note("PPT 未指定页数时，由模型根据主题和资料自主规划。导出前可预览实际页数。");
            Action adapt=()=>{
                string value=Convert.ToString(format.SelectedItem);
                bool slides=value=="PPT"||value=="PPTX",spreadsheet=value=="XLS"||value=="XLSX";
                words.IsEnabled=!slides&&!spreadsheet;pages.IsEnabled=!spreadsheet;
                slideHelp.Visibility=slides?Visibility.Visible:Visibility.Collapsed;
            };
            format.SelectionChanged+=(s,e)=>adapt();adapt();
            left.Children.Add(slideHelp);
            left.Children.Add(new Expander { Header="引用学习资料",Content=sources,Margin=new Thickness(3,4,3,7),IsExpanded=active.LearningIds.Count>0 });
            var editor=Edit(active.Draft);editor.Height=385;var preview=new FlowDocumentScrollViewer { Height=385,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,IsToolBarVisible=true };
            var tabs=new TabControl { Margin=new Thickness(4) };TabItem editTab=new TabItem { Header="编辑正文",Content=editor },previewTab=new TabItem { Header="图文预览",Content=preview };tabs.Items.Add(editTab);tabs.Items.Add(previewTab);
            capture=()=>{active.Title=title.Text;active.Request=TextRules.Newlines(request.Text);active.Format=Convert.ToString(format.SelectedItem);active.WordTarget=words.IsEnabled?words.Text:"无";active.PageTarget=pages.IsEnabled?pages.Text:"无";active.Draft=TextRules.Newlines(editor.Text);var chosenStyle=stylePicker.SelectedItem as StylePreference;active.StylePreferenceId=chosenStyle==null?"":chosenStyle.Id;active.StylePreferenceType=chosenStyle==null?"":chosenStyle.DocumentType;active.StylePreferenceRules=TextRules.Newlines(styleRules.Text);active.StylePreferenceExcerpt=TextRules.Newlines(styleExcerpt.Text);active.LearningIds=selected.Where(item=>item.Value.IsChecked==true).Select(item=>item.Key.Id).ToList();};
            Action<OfficeTask,string> apply=(task,result)=>{task.Draft=result;editor.Text=result;preview.Document=PreviewDocument(task);tabs.SelectedItem=previewTab;};
            tabs.SelectionChanged+=(s,e)=>{if(e.Source==tabs&&tabs.SelectedItem==previewTab) { SaveCurrent();preview.Document=PreviewDocument(active); }};
            left.Children.Add(Actions(PrimaryButton("按要求撰写",()=>RunJob("文本撰写",(task,logic,token)=>logic.Write(task,token),apply)),MakeButton("新建任务",ResetTask)));
            right.Children.Add(Heading("文稿"));
            right.Children.Add(Actions(MakeButton("导出文件",ExportDraft),MakeButton("修改正文",()=>RunJob("修改正文",(task,logic,token)=>logic.Revise(task,false,token),apply)),MakeButton("扩写正文",()=>RunJob("扩写正文",(task,logic,token)=>logic.Revise(task,true,token),apply)),MakeButton("独立预览",()=>{SaveCurrent();ShowPreviewWindow();})));
            right.Children.Add(tabs);
            right.Children.Add(new Expander { Header="排版与资料工具",Margin=new Thickness(4,7,4,3),Content=Actions(MakeButton("插入表格",()=>{tabs.SelectedItem=editTab;editor.SelectedText="\n| 项目 | 内容 |\n| --- | --- |\n| 示例 | 请填写 |\n";}),MakeButton("添加图片",()=>{var picker=new OpenFileDialog { Filter="图片|*.png;*.jpg;*.jpeg;*.bmp",Multiselect=true };if(picker.ShowDialog(this)!=true)return;SaveCurrent();foreach(string path in picker.FileNames) { repository.AddImage(active,path);editor.AppendText("\n[图片"+active.ImageNames.Count+"]\n"); }tabs.SelectedItem=editTab;}),MakeButton("分页",()=>{editor.SelectedText="\n"+DocumentMarkup.PageBreak+"\n";tabs.SelectedItem=editTab;}),MakeButton("加入学习库",()=>{SaveCurrent();if(String.IsNullOrWhiteSpace(active.Draft))throw new ArgumentException("当前正文为空。");var notes=repository.Learning();notes.Add(new LearningNote { Title=active.Title,Text=active.Draft });repository.SaveLearning(notes);repository.Record(active,"加入学习库",active.Request,active.Title,"完成");status.Text="已加入学习库。";})) });
            Show(Columns(new Border { Padding=new Thickness(10),Child=left },new Border { Padding=new Thickness(10),Child=right },745,43));
        }
        void ShowPolishing() {
            var panel=Panel();panel.Margin=new Thickness(16,12,16,12);
            TextBox title=Edit(active.Title,false),request=Edit(active.Request);request.MinHeight=95;request.Height=104;
            title.MinWidth=200;panel.Children.Add(Actions(Note("任务名称"),title));
            panel.Children.Add(Note("润色要求"));panel.Children.Add(request);
            string solutionLoadError;var solutions=repository.SafePolishSolutions(out solutionLoadError);if(solutionLoadError.Length>0)status.Text="润色方案无法读取，原文件已保留。";var solutionPicker=new ComboBox { ItemsSource=solutions,MinWidth=190,SelectedItem=solutions.FirstOrDefault(s=>s.Id==active.PolishSolutionId),Margin=new Thickness(4) };var solutionRules=Edit(active.PolishSolutionRules,false);solutionRules.Height=58;solutionRules.IsReadOnly=true;var solutionDetails=new Expander { Header="当前方案规则",Content=solutionRules,IsExpanded=!String.IsNullOrWhiteSpace(active.PolishSolutionRules),Margin=new Thickness(3) };
            panel.Children.Add(Note("可选复用润色方案"));panel.Children.Add(Actions(solutionPicker,MakeButton("不使用方案",()=>{solutionPicker.SelectedItem=null;solutionRules.Text="";active.PolishSolutionId="";active.PolishSolutionRules="";solutionDetails.IsExpanded=false;MarkEdited();})));panel.Children.Add(solutionDetails);
            solutionPicker.SelectionChanged+=(s,e)=>{var picked=solutionPicker.SelectedItem as PolishSolution;solutionRules.Text=picked==null?"":picked.Rules;active.PolishSolutionId=picked==null?"":picked.Id;active.PolishSolutionRules=picked==null?"":picked.Rules;solutionDetails.IsExpanded=picked!=null;MarkEdited();};
            string preferenceError;var preferences=repository.SafeStylePreferences(out preferenceError);if(preferenceError.Length>0)status.Text="风格偏好无法读取，原文件已保留。";var stylePicker=new ComboBox { ItemsSource=preferences,MinWidth=190,SelectedItem=preferences.FirstOrDefault(x=>x.Id==active.StylePreferenceId),Margin=new Thickness(4) };
            var styleRules=Edit(active.StylePreferenceRules);styleRules.Height=70;var styleExcerpt=Edit(active.StylePreferenceExcerpt);styleExcerpt.Height=45;
            styleRules.MaxLength=1200;styleExcerpt.MaxLength=500;var styleDetailPanel=new StackPanel();styleDetailPanel.Children.Add(Note("可编辑规则"));styleDetailPanel.Children.Add(styleRules);styleDetailPanel.Children.Add(Note("可选短示例（只参考表达方式）"));styleDetailPanel.Children.Add(styleExcerpt);var styleDetails=new Expander { Header="风格规则与示例",Content=styleDetailPanel,IsExpanded=!String.IsNullOrWhiteSpace(active.StylePreferenceRules),Margin=new Thickness(3) };
            panel.Children.Add(Actions(Note("写作偏好"),stylePicker,MakeButton("不使用风格",()=>{
                stylePicker.SelectedItem=null;
                styleRules.Text="";styleExcerpt.Text="";
                active.StylePreferenceId="";active.StylePreferenceType="";
                styleDetails.IsExpanded=false;
                MarkEdited();
            })));
            panel.Children.Add(styleDetails);
            stylePicker.SelectionChanged+=(s,e)=>{var chosen=stylePicker.SelectedItem as StylePreference;styleRules.Text=chosen==null?"":chosen.Rules;styleExcerpt.Text=chosen==null?"":chosen.Excerpt;active.StylePreferenceId=chosen==null?"":chosen.Id;active.StylePreferenceType=chosen==null?"":chosen.DocumentType;active.StylePreferenceRules=chosen==null?"":chosen.Rules;active.StylePreferenceExcerpt=chosen==null?"":chosen.Excerpt;styleDetails.IsExpanded=chosen!=null;MarkEdited();};styleRules.TextChanged+=(s,e)=>MarkEdited();styleExcerpt.TextChanged+=(s,e)=>MarkEdited();
            var left=Panel();var right=Panel();
            left.Children.Add(Note("原始文稿"));
            var original=Edit(active.Original);original.Height=430;left.Children.Add(original);
            var result=Edit(active.Draft);result.Height=430;
            var comparison=new PolishComparison();
            right.Children.Add(Note("当前结果，可编辑后继续润色"));
            right.Children.Add(result);
            var saveSolution=MakeButton("保存为润色方案",()=>{SaveCurrent();SavePolishSolutionFromTask(active);string selectedId=active.PolishSolutionId;solutionPicker.ItemsSource=null;solutions=repository.PolishSolutions();solutionPicker.ItemsSource=solutions;solutionPicker.SelectedItem=solutions.FirstOrDefault(s=>s.Id==selectedId);});saveSolution.IsEnabled=active.LastPolish!=null;
            var resultTab=new TabItem { Header="编辑文稿",Content=Columns(left,right,720,50) };
            var comparisonTab=new TabItem { Header="本轮修改",Content=comparison,IsEnabled=active.LastPolish!=null };
            comparisonTab.ToolTip=active.LastPolish==null?"完成一轮润色后可查看对照":"对比本轮输入与生成结果";
            ToolTipService.SetShowOnDisabled(comparisonTab,true);
            var tabs=new TabControl { Margin=new Thickness(3,0,3,0) };
            tabs.Items.Add(resultTab);tabs.Items.Add(comparisonTab);
            tabs.SelectionChanged+=(s,e)=>{
                if(e.Source==tabs&&tabs.SelectedItem==comparisonTab)comparison.ShowRevision(active.LastPolish);
            };
            var format=Choice(TextExportFormats,active.Format);capture=()=>{active.Title=title.Text;active.Request=TextRules.Newlines(request.Text);active.Original=TextRules.Newlines(original.Text);active.Draft=TextRules.Newlines(result.Text);active.Format=format.Text;var chosenStyle=stylePicker.SelectedItem as StylePreference;active.StylePreferenceId=chosenStyle==null?"":chosenStyle.Id;active.StylePreferenceType=chosenStyle==null?"":chosenStyle.DocumentType;active.StylePreferenceRules=TextRules.Newlines(styleRules.Text);active.StylePreferenceExcerpt=TextRules.Newlines(styleExcerpt.Text);};
            var import=MakeButton("导入原文",()=>{
                SaveCurrent();
                if(active.Original.Length>0||active.Draft.Length>0)throw new ArgumentException("当前任务已有文稿，请先重置新任务。");
                var picker=new OpenFileDialog { Filter=DocumentInput.OfficeFilter };
                if(picker.ShowDialog(this)!=true)return;
                string path=picker.FileName;
                RunJob("导入原文",(task,logic,token)=>{
                    var file=new DocumentInput(installation,repository).Read(path,token);
                    task.Attachments.Add(file);
                    return file.PlainText;
                },(task,value)=>{task.Original=value;original.Text=value;});
            });
            var polish=PrimaryButton("开始或继续润色",()=>RunJob("连续润色",
                (task,logic,token)=>logic.Polish(task,token),
                (task,value)=>{
                    task.Draft=value;saveSolution.IsEnabled=true;
                    result.Text=value;
                    original.IsReadOnly=true;
                    comparisonTab.IsEnabled=true;
                    comparisonTab.ToolTip="对比本轮输入与生成结果";
                    tabs.SelectedItem=comparisonTab;
                    comparison.ShowRevision(task.LastPolish);
                }));
            panel.Children.Add(Actions(import,polish,MakeButton("重置新任务",ResetTask),format,MakeButton("导出文稿",ExportDraft),MakeButton("预览",()=>{SaveCurrent();ShowPreviewWindow();})));
            panel.Children.Add(Actions(saveSolution));
            panel.Children.Add(Rule());panel.Children.Add(tabs);Show(panel);
        }
        FlowDocument PreviewDocument(OfficeTask task) {
            string content=task.Draft;if(task.Format=="PPT"||task.Format=="PPTX") { var slides=SlidePlan.Build(task);content=String.Join("\n\n"+DocumentMarkup.PageBreak+"\n\n",slides.Select((slide,index)=>"# 第"+(index+1)+"页（共"+slides.Count+"页） "+slide.Title+"\n\n"+String.Join("\n\n",slide.Lines)+(slide.Image<0?"":"\n[图片"+(slide.Image+1)+"]\n")+(slide.Rows.Count==0?"":"\n"+String.Join("\n",slide.Rows.Select(row=>"| "+String.Join(" | ",row.Select(cell=>cell.Replace("\n"," ")))+" |"))))); }
            var doc=new FlowDocument { FontFamily=FontFamily,FontSize=FontSize,PagePadding=new Thickness(24),Background=Brushes.White,ColumnWidth=10000 };foreach(var block in DocumentMarkup.Parse(content)) {
                if(block.Type=="page")doc.Blocks.Add(new Paragraph(new Run("──────── 下一页 ────────")) { Foreground=Brushes.SlateGray });
                else if(block.Type=="image") { if(block.Image<0||block.Image>=task.ImageNames.Count) { doc.Blocks.Add(new Paragraph(new Run("图片标记无效，请重新添加图片。")));continue; }string file=repository.AssetFile(task,task.ImageNames[block.Image]);if(!File.Exists(file)) { doc.Blocks.Add(new Paragraph(new Run("图片文件缺失。")));continue; }var image=new BitmapImage();image.BeginInit();image.CacheOption=BitmapCacheOption.OnLoad;image.UriSource=new Uri(file);image.EndInit();image.Freeze();doc.Blocks.Add(new BlockUIContainer(new Image { Source=image,MaxWidth=650,MaxHeight=420,Stretch=Stretch.Uniform,HorizontalAlignment=HorizontalAlignment.Left })); }
                else if(block.Type=="table") { var table=new Table { CellSpacing=0,Margin=new Thickness(0,10,0,10) };int count=block.Rows.Max(r=>r.Count);for(int i=0;i<count;i++)table.Columns.Add(new TableColumn());var group=new TableRowGroup();for(int r=0;r<block.Rows.Count;r++) { var row=new TableRow();for(int c=0;c<count;c++)row.Cells.Add(new TableCell(new Paragraph(new Run(c<block.Rows[r].Count?block.Rows[r][c]:""))) { BorderBrush=Brushes.LightSlateGray,BorderThickness=new Thickness(0.5),Padding=new Thickness(8),Background=r==0?Mix(ColorOf(options.Accent),0.85):Brushes.White });group.Rows.Add(row); }table.RowGroups.Add(group);doc.Blocks.Add(table); }
                else doc.Blocks.Add(new Paragraph(new Run(block.Text)) { FontSize=block.Type=="heading"?FontSize+5:FontSize,FontWeight=block.Type=="heading"?FontWeights.SemiBold:FontWeights.Normal,Margin=new Thickness(0,3,0,8) });
            }return doc;
        }
        void ShowPreviewWindow() { var window=new Window { Owner=this,Title=active.Title+" · 预览",Width=980,Height=740,WindowStartupLocation=WindowStartupLocation.CenterOwner,Content=new FlowDocumentScrollViewer { Document=PreviewDocument(active),IsToolBarVisible=true } };window.Show(); }
    }
}
