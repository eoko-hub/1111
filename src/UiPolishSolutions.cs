using System;
using System.Windows;
using System.Windows.Controls;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        void SavePolishSolutionFromTask(OfficeTask task) {
            var name=new TextBox { Text=(String.IsNullOrWhiteSpace(task.Title)?"润色方案":task.Title+"润色方案"),Margin=new Thickness(4) };
            // Only explicit requirements seed the draft. The user reviews and confirms before saving.
            var rules=new TextBox { Text=task.Request??"",AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,MinHeight=150,MaxLength=2000,Margin=new Thickness(4) };
            var content=new StackPanel { Margin=new Thickness(12) };
            content.Children.Add(new TextBlock { Text="方案名称",Margin=new Thickness(4) });content.Children.Add(name);
            content.Children.Add(new TextBlock { Text="可复用规则（请检查并编辑；文稿正文、附件和历史内容不会保存）",Margin=new Thickness(4) });content.Children.Add(rules);
            var save=new Button { Content="保存润色方案",IsDefault=true,Padding=new Thickness(14,6,14,6),Margin=new Thickness(4),HorizontalAlignment=HorizontalAlignment.Right };
            var window=new Window { Owner=this,Title="保存为润色方案",Width=520,Height=350,WindowStartupLocation=WindowStartupLocation.CenterOwner,Content=content,ShowInTaskbar=false };
            save.Click+=(s,e)=>{try { var solution=new PolishSolution { Name=name.Text.Trim(),Rules=TextRules.Newlines(rules.Text).Trim() };repository.SavePolishSolution(solution);window.DialogResult=true; }catch(Exception error){MessageBox.Show(window,error.Message,"保存润色方案",MessageBoxButton.OK,MessageBoxImage.Information);} };
            content.Children.Add(save);window.ShowDialog();
        }
    }
}
