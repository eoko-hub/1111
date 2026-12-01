using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        void LogOperation(string title,string outcome) { var task=repository.NewTask("系统操作");task.Title=title;repository.Record(task,title,"",outcome,"完成"); }
        void ShowLearning() {
            var panel=Panel();panel.Margin=new Thickness(16,12,16,12);
            var list=new ListBox { Height=320,Margin=new Thickness(4),BorderBrush=Line,BorderThickness=new Thickness(1) };
            string styleLoadError;var styleRows=repository.SafeStylePreferences(out styleLoadError);if(styleLoadError.Length>0)status.Text="风格偏好无法读取，原文件已保留。";var savedStyles=new ListBox { Height=90,Margin=new Thickness(4),ItemsSource=styleRows };panel.Children.Add(new Expander { Header="已保存的风格偏好",Content=savedStyles,Margin=new Thickness(3) });
            TextBox title=Edit("",false),content=Edit("");content.Height=355;
            var notes=repository.Learning();Action refresh=()=>{list.ItemsSource=null;list.ItemsSource=notes;list.DisplayMemberPath="Title";};list.SelectionChanged+=(s,e)=>{var note=list.SelectedItem as LearningNote;title.Text=note==null?"":note.Title;content.Text=note==null?"":note.Text;};
            panel.Children.Add(Actions(MakeButton("提炼风格偏好",()=>{OpenStyleExtraction(notes);savedStyles.ItemsSource=repository.SafeStylePreferences(out styleLoadError);} ),MakeButton("编辑已存风格",()=>{var selectedStyle=savedStyles.SelectedItem as StylePreference;if(selectedStyle==null)throw new ArgumentException("先选择一项已保存的风格。");if(EditStylePreference(selectedStyle))savedStyles.ItemsSource=repository.SafeStylePreferences(out styleLoadError);})));
            panel.Children.Add(Actions(MakeButton("新增资料",()=>{var note=new LearningNote();notes.Add(note);repository.SaveLearning(notes);refresh();list.SelectedItem=note;}),MakeButton("导入文档",async()=>{var picker=new OpenFileDialog { Filter=DocumentInput.OfficeFilter,Multiselect=true };if(picker.ShowDialog(this)!=true)return;busy=true;navigation.IsEnabled=false;body.IsEnabled=false;try { var reader=new DocumentInput(installation,repository);foreach(string path in picker.FileNames) { var file=await Task.Run(()=>reader.Read(path,CancellationToken.None));notes.Add(new LearningNote { Title=file.Name,Text=file.PlainText }); }repository.SaveLearning(notes);LogOperation("导入学习资料",String.Join("；",picker.SafeFileNames));refresh();status.Text="学习资料已导入。"; }catch(Exception error) { MessageBox.Show(this,error.Message,"导入资料"); }finally { busy=false;navigation.IsEnabled=true;body.IsEnabled=true; } }),MakeButton("保存资料",()=>{var note=list.SelectedItem as LearningNote;if(note==null)throw new ArgumentException("先选择或新增一条资料。");if(String.IsNullOrWhiteSpace(title.Text))throw new ArgumentException("请填写资料名称。");note.Title=title.Text;note.Text=TextRules.Newlines(content.Text);repository.SaveLearning(notes);LogOperation("修改学习资料",note.Title);refresh();list.SelectedItem=note;status.Text="资料已保存。";}),MakeButton("删除资料",()=>{var note=list.SelectedItem as LearningNote;if(note==null)return;if(MessageBox.Show(this,"删除资料“"+note.Title+"”？","删除资料",MessageBoxButton.YesNo)!=MessageBoxResult.Yes)return;notes.Remove(note);repository.SaveLearning(notes);LogOperation("删除学习资料",note.Title);refresh();})));
            var listPane=Panel();listPane.Children.Add(Heading("我的资料"));listPane.Children.Add(list);
            var editor=Panel();editor.Children.Add(Heading("资料内容"));editor.Children.Add(Note("资料名称"));editor.Children.Add(title);
            editor.Children.Add(Note("正文"));editor.Children.Add(content);
            panel.Children.Add(Rule());panel.Children.Add(Columns(listPane,editor,720,34));refresh();Show(panel);
        }
        string VerifyDelivery() {
            string manifest=Path.Combine(installation.Root,"交付文件_SHA256.txt");if(!File.Exists(manifest))throw new FileNotFoundException("校验清单缺失。");int count=0;var failures=new List<string>();
            foreach(string line in File.ReadAllLines(manifest,System.Text.Encoding.UTF8)) { var parts=line.Split('\t');if(parts.Length!=2)throw new InvalidDataException("清单格式错误。");string file=Repository.Inside(installation.Root,parts[0]);string actual="缺失";if(File.Exists(file))using(var input=File.OpenRead(file))using(var digest=SHA256.Create())actual=BitConverter.ToString(digest.ComputeHash(input)).Replace("-","");if(!String.Equals(parts[1],actual,StringComparison.OrdinalIgnoreCase))failures.Add(parts[0]);count++; }
            return failures.Count==0?"全部"+count+"个运行文件校验通过。":"发现"+failures.Count+"项文件缺失或变化：\n"+String.Join("\n",failures.Take(20));
        }
    }
}
