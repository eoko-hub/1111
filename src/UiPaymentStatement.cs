using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Microsoft.Win32;
using OfficeAssistant.Four;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        void ShowPaymentStatements(OfficeTask task) {
            if(task.PaymentStatements==null)task.PaymentStatements=new List<PaymentStatementVersion>();
            var window=new Window { Owner=this,Title="生成情况说明",Width=880,Height=740,MinWidth=680,MinHeight=560,WindowStartupLocation=WindowStartupLocation.CenterOwner,Background=System.Windows.Media.Brushes.White };
            var root=new Grid { Margin=new Thickness(20) };
            root.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height=new GridLength(190) });
            root.RowDefinitions.Add(new RowDefinition { Height=new GridLength(1,GridUnitType.Star) });
            root.RowDefinitions.Add(new RowDefinition { Height=GridLength.Auto });
            var versionRow=new DockPanel { Margin=new Thickness(0,0,0,12) };
            var versions=new ComboBox { DisplayMemberPath="Title",MinWidth=230,Margin=new Thickness(8,0,0,0) };AutomationProperties.SetName(versions,"已保存版本");
            versionRow.Children.Add(new TextBlock { Text="已保存版本",VerticalAlignment=VerticalAlignment.Center });versionRow.Children.Add(versions);
            var generationButtons=new WrapPanel { HorizontalAlignment=HorizontalAlignment.Right };
            var generate=new Button { Content="生成草稿",Padding=new Thickness(12,6,12,6),Margin=new Thickness(3),IsEnabled=false };AutomationProperties.SetName(generate,"生成情况说明草稿");
            var three=new Button { Content="整理成三点",Padding=new Thickness(12,6,12,6),Margin=new Thickness(3),IsEnabled=false };AutomationProperties.SetName(three,"整理成三点");three.ToolTip="按当前草稿保存的所选发现重排，保留各项数值和原文位置。";
            DockPanel.SetDock(generationButtons,Dock.Right);generationButtons.Children.Add(three);generationButtons.Children.Add(generate);versionRow.Children.Add(generationButtons);Grid.SetRow(versionRow,0);root.Children.Add(versionRow);

            var findingsPanel=new StackPanel();
            findingsPanel.Children.Add(new TextBlock { Text="选择需要说明的核对发现",FontSize=17,FontWeight=FontWeights.SemiBold,Margin=new Thickness(0,0,0,5) });
            findingsPanel.Children.Add(new TextBlock { Text="只有勾选的结果会写进说明。",Foreground=System.Windows.Media.Brushes.DimGray,Margin=new Thickness(0,0,0,6) });
            var checks=new List<CheckBox>();var current=task.PaymentCheck==null?null:task.PaymentCheck.Judgments.Where(j=>j.Passed!=true).ToList();
            if(current!=null)foreach(var judgment in current) {
                string state=judgment.Passed==null?"待核实":"未通过";
                var box=new CheckBox { Content=judgment.Rule+"："+judgment.Message+"（"+state+"）",Tag=judgment,Margin=new Thickness(3,3,3,3),IsChecked=false };
                AutomationProperties.SetName(box,"选择发现："+judgment.Rule);checks.Add(box);findingsPanel.Children.Add(box);
            }
            if(checks.Count==0)findingsPanel.Children.Add(new TextBlock { Text="当前没有可选发现。可以切换查看已保存的说明版本。",Foreground=System.Windows.Media.Brushes.DimGray,Margin=new Thickness(0,4,0,6) });
            var selection=new ScrollViewer { Content=findingsPanel,VerticalScrollBarVisibility=ScrollBarVisibility.Auto };Grid.SetRow(selection,1);root.Children.Add(selection);

            var editorPanel=new DockPanel { Margin=new Thickness(0,12,0,0) };var editorLabel=new TextBlock { Text="请明确勾选一项或多项发现，再生成草稿。",Margin=new Thickness(0,0,0,7),Foreground=System.Windows.Media.Brushes.DimGray };DockPanel.SetDock(editorLabel,Dock.Top);editorPanel.Children.Add(editorLabel);
            var editor=new TextBox { AcceptsReturn=true,AcceptsTab=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,FontSize=16,Padding=new Thickness(14) };AutomationProperties.SetName(editor,"情况说明正文");editorPanel.Children.Add(editor);Grid.SetRow(editorPanel,2);root.Children.Add(editorPanel);

            var footer=new WrapPanel { HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(0,12,0,0) };Grid.SetRow(footer,3);root.Children.Add(footer);
            var save=new Button { Content="保存为新版本",Padding=new Thickness(13,6,13,6),Margin=new Thickness(3),IsEnabled=false };AutomationProperties.SetName(save,"保存为新版本");footer.Children.Add(save);
            var export=new Button { Content="导出 Word",Padding=new Thickness(13,6,13,6),Margin=new Thickness(3),IsEnabled=false };AutomationProperties.SetName(export,"导出情况说明 Word");footer.Children.Add(export);
            var close=new Button { Content="关闭",Padding=new Thickness(13,6,13,6),Margin=new Thickness(3) };AutomationProperties.SetName(close,"关闭");footer.Children.Add(close);

            string basisOrder="",baseline="";List<PaymentCheckJudgment> draftBasis=null;PaymentStatementVersion displayed=null;bool loading=false,dirty=false;
            Action refreshVersions=()=>{loading=true;versions.ItemsSource=null;versions.ItemsSource=task.PaymentStatements.OrderBy(v=>v.CreatedAt).ToList();if(displayed!=null)versions.SelectedItem=task.PaymentStatements.FirstOrDefault(v=>v.Id==displayed.Id);loading=false;};
            Action update=()=>{generate.IsEnabled=checks.Any(b=>b.IsChecked==true);three.IsEnabled=draftBasis!=null;save.IsEnabled=draftBasis!=null&&(displayed==null||dirty)&&!String.IsNullOrWhiteSpace(editor.Text);export.IsEnabled=!String.IsNullOrWhiteSpace(editor.Text);};
            Func<bool> confirmDiscard=()=>!dirty||MessageBox.Show(window,"正文有未保存的编辑，继续操作会放弃这些编辑。是否继续？","未保存的编辑",MessageBoxButton.YesNo,MessageBoxImage.Question)==MessageBoxResult.Yes;
            Action loadSelected=()=>{
                if(loading)return;var version=versions.SelectedItem as PaymentStatementVersion;if(version==null)return;if(!confirmDiscard()){loading=true;versions.SelectedItem=displayed;loading=false;return;}
                displayed=version;draftBasis=version.Findings.Select(j=>JsonText.Copy(j)).ToList();basisOrder=version.OrderId??"";editor.Text=version.Text??"";baseline=TextRules.Newlines(editor.Text);dirty=false;editorLabel.Text="版本："+version.CreatedAt+"。可继续编辑并另存为新版本。";update();
            };
            versions.SelectionChanged+=(s,e)=>loadSelected();
            foreach(var box in checks)box.Checked+=(s,e)=>update();foreach(var box in checks)box.Unchecked+=(s,e)=>update();
            editor.TextChanged+=(s,e)=>{dirty=draftBasis!=null&&(displayed==null||TextRules.Newlines(editor.Text)!=baseline);update();};
            generate.Click+=(s,e)=>{
                var selected=checks.Where(b=>b.IsChecked==true).Select(b=>JsonText.Copy((PaymentCheckJudgment)b.Tag)).ToList();
                if(selected.Count==0){MessageBox.Show(window,"请至少勾选一项未通过或待核实的发现。","生成情况说明",MessageBoxButton.OK,MessageBoxImage.Information);return;}
                if(!confirmDiscard())return;loading=true;versions.SelectedItem=null;loading=false;draftBasis=selected;basisOrder=task.PaymentCheck==null?"":task.PaymentCheck.OrderId??"";displayed=null;
                editor.Text=PaymentStatement.Draft(basisOrder,draftBasis,false);baseline=TextRules.Newlines(editor.Text);dirty=true;editorLabel.Text="新草稿尚未保存。保存后会保留为独立版本。";update();
            };
            three.Click+=(s,e)=>{if(draftBasis==null)return;if(dirty&&!confirmDiscard())return;loading=true;versions.SelectedItem=null;loading=false;displayed=null;editor.Text=PaymentStatement.Draft(basisOrder,draftBasis,true);baseline=TextRules.Newlines(editor.Text);dirty=true;editorLabel.Text="已按此草稿保存的所选发现整理成三点；请检查并保存为新版本。";update();};
            Action persist=()=>{
                string body=TextRules.Newlines(editor.Text);if(String.IsNullOrWhiteSpace(body))throw new InvalidOperationException("情况说明正文为空，无法保存。");if(draftBasis==null||draftBasis.Count==0)throw new InvalidOperationException("请先生成草稿或打开一个已保存版本。");
                var version=new PaymentStatementVersion { Title="情况说明 第 "+(task.PaymentStatements.Count+1)+" 版",OrderId=basisOrder,Findings=draftBasis.Select(j=>JsonText.Copy(j)).ToList(),Text=body };
                var snapshot=JsonText.Copy(task);if(snapshot.PaymentStatements==null)snapshot.PaymentStatements=new List<PaymentStatementVersion>();snapshot.PaymentStatements.Add(version);repository.Record(snapshot,"保存情况说明版本",version.OrderId,body,"已保存");
                task.PaymentStatements=snapshot.PaymentStatements;task.Events=snapshot.Events;displayed=version;refreshVersions();versions.SelectedItem=version;baseline=body;dirty=false;editorLabel.Text="版本："+version.CreatedAt+"。当前版本已保存。";update();
            };
            save.Click+=(s,e)=>{try{persist();}catch(Exception ex){MessageBox.Show(window,ex.Message,"保存情况说明",MessageBoxButton.OK,MessageBoxImage.Information);}};
            export.Click+=(s,e)=>{var picker=new SaveFileDialog { FileName="付款情况说明.docx",Filter="Word 文档|*.docx",OverwritePrompt=true };if(picker.ShowDialog(window)!=true)return;try{PaymentStatement.ExportDocx(editor.Text,picker.FileName);var snapshot=JsonText.Copy(task);repository.Record(snapshot,"导出情况说明",basisOrder,picker.FileName,"完成");task.Events=snapshot.Events;}catch(Exception ex){MessageBox.Show(window,ex.Message,"导出情况说明",MessageBoxButton.OK,MessageBoxImage.Information);}};
            bool closeConfirmed=false;close.Click+=(s,e)=>{if(confirmDiscard()){closeConfirmed=true;window.Close();}};window.Closing+=(s,e)=>{if(!closeConfirmed&&!confirmDiscard())e.Cancel=true;};
            refreshVersions();if(task.PaymentStatements.Count>0){var latest=task.PaymentStatements.OrderBy(v=>v.CreatedAt).Last();versions.SelectedItem=latest;}
            update();window.Content=root;window.ShowDialog();
        }
    }
}
