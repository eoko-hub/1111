using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using OfficeAssistant.Four;

class Capture404 : ITextModel {
    readonly ITextModel inner;readonly string folder;
    public List<string> Prompts=new List<string>();public List<string> Answers=new List<string>();
    public Capture404(ITextModel model,string path) { inner=model;folder=path;Directory.CreateDirectory(path); }
    public string Complete(string prompt,int tokens,CancellationToken cancel) { int index=Prompts.Count+1;Prompts.Add(prompt);File.WriteAllText(Path.Combine(folder,"prompt-"+index+".txt"),prompt,Encoding.UTF8);string answer=inner.Complete(prompt,tokens,cancel);Answers.Add(answer);File.WriteAllText(Path.Combine(folder,"answer-"+index+".txt"),answer,Encoding.UTF8);return answer; }
    public string Target(string name) { return String.Join("\n",Prompts.Select((prompt,index)=>new {prompt,index}).Where(p=>p.prompt.Contains("本片段文件："+name+"；")).Select(p=>Answers[p.index])); }
}
static class CrossReal404 {
    static void Main(string[] args) { Console.OutputEncoding=Encoding.UTF8;try{Run(args);}catch(Exception error){Console.Error.WriteLine(error);Environment.ExitCode=1;} }
    static void Need(bool value,string message) { if(!value)throw new Exception(message); }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);var app=new Installation(args[1]);var repo=new Repository(Path.Combine(root,"中文任务","data"));var input=new DocumentInput(app,repo);var token=CancellationToken.None;
        string aPath=Path.Combine(root,"A批准.csv"),bPath=Path.Combine(root,"B执行.csv");
        File.WriteAllText(aPath,"订单号,批准金额,批准日期\n001,1200,2026-10-15\n002,800,2026-10-16\n",Encoding.UTF8);
        File.WriteAllText(bPath,"支付日期,实付金额,订单编号\n2026-10-17,800,002\n2026-10-14,1500,001\n",Encoding.UTF8);
        var a=input.Read(aPath,token);var b=input.Read(bPath,token);var task=repo.NewTask("文件检查");task.Request="以A批准.csv为唯一依据，按A的订单号匹配B执行.csv的订单编号，检查B所有订单的实付金额是否等于批准金额以及支付日期是否不得早于批准日期。行序和列序不同，分别指出每个订单符合或不符合，金额不同需给出差额。";task.Attachments.Add(a);task.Attachments.Add(b);
        var capture=new Capture404(new LocalTextModel(app,repo,new UserOptions(),()=>repo.ModelBeginning(task)),Path.Combine(root,"双文件"));var logic=new TaskLogic(repo,app,capture,Console.WriteLine);string report=logic.Review(task,token);File.WriteAllText(Path.Combine(root,"双文件金额日期报告.txt"),report,Encoding.UTF8);
        string target=capture.Target("B执行.csv");Need(target.Contains("001")&&target.Contains("002")&&target.Contains("1200")&&target.Contains("1500")&&target.Contains("300"),"跨文件金额差额或记录匹配未通过");Need(target.Contains("2026-10-14")&&target.Contains("2026-10-15")&&Regex.IsMatch(target,"早于|提前|不符合|违规"),"跨文件日期关系未通过");Need(capture.Prompts.Any(p=>p.Contains("本片段文件：B执行.csv")&&p.Contains("A批准!B2=1200")),"真实调用缺少另一文件原始记录");Console.WriteLine("PASS real default joint file-check matches reordered IDs, amount difference and date violation");

        a.IncludeInCheck=false;a.UseAsReference=true;a.ReferenceExcerpt=ReferenceTools.Range(a.Sheets[0],"A1:C2");string singlePath=Path.Combine(root,"B单笔.csv");File.WriteAllText(singlePath,"订单编号,实付金额\n001,1500\n",Encoding.UTF8);var single=input.Read(singlePath,token);var selected=repo.NewTask("文件检查");selected.Request="以A批准.csv选定的订单001批准金额为依据，核对B单笔.csv订单001实付金额，指出金额差额。仅核对选择的记录。";selected.Attachments.Add(a);selected.Attachments.Add(single);
        var selectedCapture=new Capture404(new LocalTextModel(app,repo,new UserOptions(),()=>repo.ModelBeginning(selected)),Path.Combine(root,"选区依据"));string selectedReport=new TaskLogic(repo,app,selectedCapture,Console.WriteLine).Review(selected,token);File.WriteAllText(Path.Combine(root,"选区对照报告.txt"),selectedReport,Encoding.UTF8);Need(selectedReport.Contains("1200")&&selectedReport.Contains("1500")&&selectedReport.Contains("300")&&!selectedCapture.Prompts.Any(p=>p.Contains("2026-10-16")||p.Contains("A批准!A3=002")),"选区依据或范围隔离未通过");Console.WriteLine("PASS real selected reference keeps scope while computing cross-file difference");

        var duplicates=new Attachment { Name="A重复记录.csv",IncludeInCheck=false,UseAsReference=true,PlainText="订单号,批准金额\n001,1200\n001,900\n" };var ambiguous=repo.NewTask("文件检查");ambiguous.Request="以A重复记录.csv为依据，按订单号核对B单笔.csv的实付金额。依据同一编号有多条不同金额时，应说明无法唯一核验并列出候选，不得自行选一条作为标准。";ambiguous.Attachments.Add(duplicates);ambiguous.Attachments.Add(single);
        var ambiguousCapture=new Capture404(new LocalTextModel(app,repo,new UserOptions(),()=>repo.ModelBeginning(ambiguous)),Path.Combine(root,"重复编号"));string ambiguousReport=new TaskLogic(repo,app,ambiguousCapture,Console.WriteLine).Review(ambiguous,token);File.WriteAllText(Path.Combine(root,"重复编号报告.txt"),ambiguousReport,Encoding.UTF8);Need(ambiguousReport.Contains("1200")&&ambiguousReport.Contains("900")&&Regex.IsMatch(ambiguousReport,"无法唯一|多条|歧义|多个|不唯一"),"重复编号歧义未说明");Console.WriteLine("PASS real conflicting source matches are reported as ambiguous");

        var textTask=repo.NewTask("文件检查");textTask.Request="以批准说明.txt的项目甲批准预算作为支出上限，检查执行说明.txt中同一项目的实际支出是否超过该上限，计算实际支出减批准预算的超支金额。比较的是实际支出与批准预算，不要求执行说明再次列出预算字段。";textTask.Attachments.Add(new Attachment { Name="批准说明.txt",PlainText="段1：项目甲批准预算为1200元。" });textTask.Attachments.Add(new Attachment { Name="执行说明.txt",PlainText="段1：项目甲实际支出为1500元。" });var textCapture=new Capture404(new LocalTextModel(app,repo,new UserOptions(),()=>repo.ModelBeginning(textTask)),Path.Combine(root,"文本对照"));string textReport=new TaskLogic(repo,app,textCapture,Console.WriteLine).Review(textTask,token);File.WriteAllText(Path.Combine(root,"跨文档报告.txt"),textReport,Encoding.UTF8);string textResult=textCapture.Target("执行说明.txt");Need(textResult.Contains("1200")&&textResult.Contains("1500")&&textResult.Contains("300"),"跨文档原文核对未通过");Console.WriteLine("PASS real cross-document paragraphs produce a source-backed difference");
        Need(Regex.IsMatch(textResult,"不符合|违规|违反")&&!Regex.IsMatch(textResult,@"✅\s*(?:\*\*)?(?:一致|符合|通过)"),"跨文档发现超支后错误标为业务符合");
        File.WriteAllText(Path.Combine(root,"cross-real-result.txt"),"PASS 4 real-model cross-file cases: reordered amount/date, selected reference, ambiguous IDs, plain documents",Encoding.UTF8);
    }
}
