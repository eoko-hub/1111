using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        void OpenStyleExtraction(List<LearningNote> notes) {
            var checks=new List<KeyValuePair<LearningNote,CheckBox>>();var sourceList=new StackPanel();
            foreach(var note in notes) { var check=new CheckBox { Content=note.Title+" ("+note.Text.Length+"字)",Margin=new Thickness(5),Padding=new Thickness(4) };sourceList.Children.Add(check);checks.Add(new KeyValuePair<LearningNote,CheckBox>(note,check)); }
            var name=new TextBox { Text="",MaxLength=80,Margin=new Thickness(4) };var type=new TextBox { Text="",MaxLength=80,Margin=new Thickness(4) };
            var rules=new TextBox { AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,MinHeight=90,MaxLength=1200,Margin=new Thickness(4) };
            var excerpt=new TextBox { AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,MinHeight=52,MaxLength=500,Margin=new Thickness(4) };
            var suggest=new Button { Content="提炼规则草稿",Margin=new Thickness(4),Padding=new Thickness(12,5,12,5) };var save=new Button { Content="保存风格偏好",Margin=new Thickness(4),Padding=new Thickness(12,5,12,5),IsDefault=true };var cancel=new Button { Content="取消",Margin=new Thickness(4),Padding=new Thickness(12,5,12,5),IsCancel=true };
            var panel=new StackPanel { Margin=new Thickness(12) };panel.Children.Add(new TextBlock { Text="选择1到3篇同一文档类型的代表文章（只发送选中的短文本）",Margin=new Thickness(4) });
            var scroll=new ScrollViewer { Content=sourceList,Height=130,VerticalScrollBarVisibility=ScrollBarVisibility.Auto };panel.Children.Add(scroll);
            panel.Children.Add(new TextBlock { Text="风格名称",Margin=new Thickness(4) });panel.Children.Add(name);panel.Children.Add(new TextBlock { Text="文档类型",Margin=new Thickness(4) });panel.Children.Add(type);
            panel.Children.Add(new TextBlock { Text="可复用规则（模型先起草，你可以修改）",Margin=new Thickness(4) });panel.Children.Add(rules);panel.Children.Add(new TextBlock { Text="可选短示例（仅作语气/结构参照，不作事实来源）",Margin=new Thickness(4) });panel.Children.Add(excerpt);
            var actions=new StackPanel { Orientation=Orientation.Horizontal,HorizontalAlignment=HorizontalAlignment.Right };actions.Children.Add(suggest);actions.Children.Add(save);actions.Children.Add(cancel);panel.Children.Add(actions);
            var window=new Window { Owner=this,Title="提炼文档风格",Width=620,Height=700,MinWidth=520,MinHeight=560,WindowStartupLocation=WindowStartupLocation.CenterOwner,Content=panel,ShowInTaskbar=false };
            CancellationTokenSource extraction=null;
            suggest.Click+=async(s,e)=>{
                var selected=checks.Where(x=>x.Value.IsChecked==true).Select(x=>x.Key).ToList();if(selected.Count<1||selected.Count>3){MessageBox.Show(window,"请选择1到3篇文章。","提炼文档风格");return;}
                if(String.IsNullOrWhiteSpace(name.Text)||String.IsNullOrWhiteSpace(type.Text)){MessageBox.Show(window,"请填写风格名称和文档类型。","提炼文档风格");return;}
                string oldButtonText=Convert.ToString(suggest.Content);suggest.Content="正在提炼…";suggest.IsEnabled=false;save.IsEnabled=false;name.IsEnabled=false;type.IsEnabled=false;scroll.IsEnabled=false;extraction=new CancellationTokenSource();
                try { var snapshot=selected.Select(x=>new LearningNote { Title=x.Title,Text=x.Text }).ToList();var modelOptions=options;var app=installation;var data=repository;string styleName=name.Text,documentType=type.Text;
                    var draft=await Task.Run(()=>{var local=new LocalTextModel(app,data,modelOptions,()=>{});var logic=new TaskLogic(data,app,local,message=>{});return logic.SuggestStylePreference(styleName,documentType,snapshot,extraction.Token);});
                    if(extraction.IsCancellationRequested)return;rules.Text=draft.Rules;excerpt.Text=draft.Excerpt;status.Text="风格规则草稿已生成，请检查并编辑后再保存。";save.IsEnabled=true;
                }catch(OperationCanceledException){status.Text="风格提炼已取消，资料和已保存规则未更改。";}catch(Exception error){MessageBox.Show(window,error.Message,"提炼文档风格",MessageBoxButton.OK,MessageBoxImage.Information);}finally{suggest.Content=oldButtonText;suggest.IsEnabled=true;name.IsEnabled=true;type.IsEnabled=true;scroll.IsEnabled=true;save.IsEnabled=window.IsVisible;if(extraction!=null){extraction.Dispose();extraction=null;}}
            };
            save.Click+=(s,e)=>{try { var preference=new StylePreference { Name=name.Text.Trim(),DocumentType=type.Text.Trim(),Rules=TextRules.Newlines(rules.Text).Trim(),Excerpt=TextRules.Newlines(excerpt.Text).Trim() };repository.SaveStylePreference(preference);status.Text="风格偏好已保存；任务中仍需手动选择。";window.DialogResult=true; }catch(Exception error){MessageBox.Show(window,error.Message,"保存风格偏好",MessageBoxButton.OK,MessageBoxImage.Information);} };
            cancel.Click+=(s,e)=>{if(extraction!=null)extraction.Cancel();window.DialogResult=false;};window.Closing+=(s,e)=>{if(extraction!=null)extraction.Cancel();};window.ShowDialog();
        }
        bool EditStylePreference(StylePreference existing) {
            var name=new TextBox { Text=existing.Name,MaxLength=80,Margin=new Thickness(4) };var type=new TextBox { Text=existing.DocumentType,MaxLength=80,Margin=new Thickness(4) };
            var rules=new TextBox { Text=existing.Rules,AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,MinHeight=110,MaxLength=1200,Margin=new Thickness(4) };
            var excerpt=new TextBox { Text=existing.Excerpt,AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,MinHeight=60,MaxLength=500,Margin=new Thickness(4) };
            var content=new StackPanel { Margin=new Thickness(12) };content.Children.Add(new TextBlock { Text="风格名称",Margin=new Thickness(4) });content.Children.Add(name);content.Children.Add(new TextBlock { Text="文档类型",Margin=new Thickness(4) });content.Children.Add(type);content.Children.Add(new TextBlock { Text="可复用规则",Margin=new Thickness(4) });content.Children.Add(rules);content.Children.Add(new TextBlock { Text="可选风格示例（仅供表达参考）",Margin=new Thickness(4) });content.Children.Add(excerpt);
            var save=new Button { Content="保存修改",IsDefault=true,Padding=new Thickness(12,5,12,5),Margin=new Thickness(4),HorizontalAlignment=HorizontalAlignment.Right };content.Children.Add(save);
            var window=new Window { Owner=this,Title="编辑风格偏好",Width=540,Height=510,WindowStartupLocation=WindowStartupLocation.CenterOwner,Content=content,ShowInTaskbar=false };
            save.Click+=(s,e)=>{try { var updated=new StylePreference { Id=existing.Id,Name=name.Text.Trim(),DocumentType=type.Text.Trim(),Rules=TextRules.Newlines(rules.Text).Trim(),Excerpt=TextRules.Newlines(excerpt.Text).Trim() };repository.SaveStylePreference(updated);existing.Name=updated.Name;existing.DocumentType=updated.DocumentType;existing.Rules=updated.Rules;existing.Excerpt=updated.Excerpt;window.DialogResult=true;status.Text="风格偏好已更新。"; }catch(Exception error){MessageBox.Show(window,error.Message,"保存风格偏好",MessageBoxButton.OK,MessageBoxImage.Information);} };
            return window.ShowDialog()==true;
        }
    }
}
