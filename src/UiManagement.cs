using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        void LogOperation(string title,string outcome) { var task=repository.NewTask("系统操作");task.Title=title;repository.Record(task,title,"",outcome,"完成"); }
        void ShowLearning() {
            var panel=Panel();panel.Margin=new Thickness(16,12,16,12);
            var list=new ListBox { Height=320,Margin=new Thickness(4),BorderBrush=Line,BorderThickness=new Thickness(1) };
            TextBox title=Edit("",false),content=Edit("");content.Height=355;
            var notes=repository.Learning();Action refresh=()=>{list.ItemsSource=null;list.ItemsSource=notes;list.DisplayMemberPath="Title";};list.SelectionChanged+=(s,e)=>{var note=list.SelectedItem as LearningNote;title.Text=note==null?"":note.Title;content.Text=note==null?"":note.Text;};
            panel.Children.Add(Actions(MakeButton("新增资料",()=>{var note=new LearningNote();notes.Add(note);repository.SaveLearning(notes);refresh();list.SelectedItem=note;}),MakeButton("导入文档",async()=>{var picker=new OpenFileDialog { Filter=DocumentInput.OfficeFilter,Multiselect=true };if(picker.ShowDialog(this)!=true)return;busy=true;navigation.IsEnabled=false;body.IsEnabled=false;try { var reader=new DocumentInput(installation,repository);foreach(string path in picker.FileNames) { var file=await Task.Run(()=>reader.Read(path,CancellationToken.None));notes.Add(new LearningNote { Title=file.Name,Text=file.PlainText }); }repository.SaveLearning(notes);LogOperation("导入学习资料",String.Join("；",picker.SafeFileNames));refresh();status.Text="学习资料已导入。"; }catch(Exception error) { MessageBox.Show(this,error.Message,"导入资料"); }finally { busy=false;navigation.IsEnabled=true;body.IsEnabled=true; } }),MakeButton("保存资料",()=>{var note=list.SelectedItem as LearningNote;if(note==null)throw new ArgumentException("先选择或新增一条资料。");if(String.IsNullOrWhiteSpace(title.Text))throw new ArgumentException("请填写资料名称。");note.Title=title.Text;note.Text=TextRules.Newlines(content.Text);repository.SaveLearning(notes);LogOperation("修改学习资料",note.Title);refresh();list.SelectedItem=note;status.Text="资料已保存。";}),MakeButton("删除资料",()=>{var note=list.SelectedItem as LearningNote;if(note==null)return;if(MessageBox.Show(this,"删除资料“"+note.Title+"”？","删除资料",MessageBoxButton.YesNo)!=MessageBoxResult.Yes)return;notes.Remove(note);repository.SaveLearning(notes);LogOperation("删除学习资料",note.Title);refresh();})));
            var listPane=Panel();listPane.Children.Add(Heading("我的资料"));listPane.Children.Add(list);
            var editor=Panel();editor.Children.Add(Heading("资料内容"));editor.Children.Add(Note("资料名称"));editor.Children.Add(title);
            editor.Children.Add(Note("正文"));editor.Children.Add(content);
            panel.Children.Add(Rule());panel.Children.Add(Columns(listPane,editor,720,34));refresh();Show(panel);
        }
        void ShowSettings() {
            var panel=Panel();panel.Margin=new Thickness(16,14,16,14);
            panel.Children.Add(Heading("显示"));
            var colors=new[]{"文书蓝 #345D91","蓝色 #2769A5","绿色 #28765B","紫色 #6C5194","暖灰 #796A5D"};
            var palette=Choice(colors,colors.FirstOrDefault(x=>x.EndsWith(options.Accent,StringComparison.OrdinalIgnoreCase))??colors[0]);
            if(!palette.Items.Cast<string>().Any(item=>item.EndsWith(options.Accent,StringComparison.OrdinalIgnoreCase))) { string custom="自定义 "+options.Accent;palette.Items.Add(custom);palette.SelectedItem=custom; }
            var fontNames=Fonts.SystemFontFamilies.Select(font=>font.Source).Concat(new[]{"Noto Sans SC","Microsoft YaHei UI"}).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(name=>name);
            var fonts=Choice(fontNames,options.Typeface);fonts.MinWidth=280;var size=Choice(new[]{"12","14","16","18","20","22","24"},options.TextSize.ToString(System.Globalization.CultureInfo.InvariantCulture));
            panel.Children.Add(Note("整体色调"));panel.Children.Add(Actions(palette,MakeButton("自定义色调",()=>{using(var dialog=new System.Windows.Forms.ColorDialog { FullOpen=true,Color=System.Drawing.ColorTranslator.FromHtml(palette.Text.Substring(palette.Text.IndexOf('#'))) })if(dialog.ShowDialog()==System.Windows.Forms.DialogResult.OK) { string custom="自定义 "+System.Drawing.ColorTranslator.ToHtml(dialog.Color);if(!palette.Items.Contains(custom))palette.Items.Add(custom);palette.SelectedItem=custom; }})));panel.Children.Add(Note("字体与字号"));panel.Children.Add(Actions(fonts,size));
            panel.Children.Add(Rule());
            var folder=Edit(installation.ExportDirectory(options),false);panel.Children.Add(Note("默认保存目录"));panel.Children.Add(folder);panel.Children.Add(Actions(MakeButton("选择保存文件夹",()=>{using(var picker=new System.Windows.Forms.FolderBrowserDialog { SelectedPath=folder.Text,Description="选择第四版生成文件的默认保存目录" })if(picker.ShowDialog()==System.Windows.Forms.DialogResult.OK)folder.Text=picker.SelectedPath;})));
            CheckBox notify=new CheckBox { Content="允许应用显示完成通知",IsChecked=options.Notify,Margin=new Thickness(8) },sound=new CheckBox { Content="任务完成提示音",IsChecked=options.Sound,Margin=new Thickness(8) };panel.Children.Add(notify);panel.Children.Add(sound);
            string chosen=options.ModelFile;var modelPath=new TextBlock { Text=String.IsNullOrEmpty(chosen)?"随包 Qwen3 4B 模型":chosen,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(8) };panel.Children.Add(Note("本地模型"));panel.Children.Add(modelPath);panel.Children.Add(Actions(MakeButton("选择GGUF文件",()=>{var picker=new OpenFileDialog { Filter="GGUF模型|*.gguf" };if(picker.ShowDialog(this)==true){chosen=picker.FileName;modelPath.Text=chosen;} }),MakeButton("使用随包模型",()=>{chosen="";modelPath.Text="随包 Qwen3 4B 模型";})));
            panel.Children.Add(Actions(MakeButton("保存并应用设置",()=>{string destination=Path.GetFullPath(folder.Text);Directory.CreateDirectory(destination);var changed=new UserOptions { Accent=palette.Text.Substring(palette.Text.IndexOf('#')),Typeface=fonts.Text,TextSize=Double.Parse(size.Text,System.Globalization.CultureInfo.InvariantCulture),ExportFolder=installation.PortableDirectory(destination),Notify=notify.IsChecked==true,Sound=sound.IsChecked==true,ModelFile=chosen };repository.SaveOptions(changed);options=changed;LogOperation("保存设置",JsonText.Write(changed));ApplyPreferences();OpenPage("设置",null);status.Text="设置已应用。通知还受Windows通知权限控制。";}),MakeButton("打开操作指南",()=>{string file=Path.Combine(installation.Root,"操作指南.pdf");if(!File.Exists(file))throw new FileNotFoundException("操作指南文件缺失。");Process.Start(new ProcessStartInfo(file) { UseShellExecute=true });}),MakeButton("校验交付文件",async()=>{busy=true;navigation.IsEnabled=false;body.IsEnabled=false;status.Text="正在核对所有交付文件，包含模型，可能需要片刻……";try { string result=await Task.Run(()=>VerifyDelivery());status.Text=result;MessageBox.Show(this,result,"文件校验"); }catch(Exception error) { status.Text=error.Message;MessageBox.Show(this,error.Message,"文件校验"); }finally { busy=false;navigation.IsEnabled=true;body.IsEnabled=true; } })));
            panel.Children.Add(Note("数据目录："+repository.Root+"\n临时文件也只存放在此目录。默认导出至交付包内的“输出”，或你明确选择的文件夹。系统不自动导入其他版本资料。"));Show(panel);
        }
        string VerifyDelivery() {
            string manifest=Path.Combine(installation.Root,"交付文件_SHA256.txt");if(!File.Exists(manifest))throw new FileNotFoundException("校验清单缺失。");int count=0;var failures=new List<string>();
            foreach(string line in File.ReadAllLines(manifest,System.Text.Encoding.UTF8)) { var parts=line.Split('\t');if(parts.Length!=2)throw new InvalidDataException("清单格式错误。");string file=Repository.Inside(installation.Root,parts[0]);string actual="缺失";if(File.Exists(file))using(var input=File.OpenRead(file))using(var digest=SHA256.Create())actual=BitConverter.ToString(digest.ComputeHash(input)).Replace("-","");if(!String.Equals(parts[1],actual,StringComparison.OrdinalIgnoreCase))failures.Add(parts[0]);count++; }
            return failures.Count==0?"全部"+count+"个运行文件校验通过。":"发现"+failures.Count+"项文件缺失或变化：\n"+String.Join("\n",failures.Take(20));
        }
    }
}
