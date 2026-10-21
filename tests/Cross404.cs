using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using OfficeAssistant.Four;

class Recording404 : ITextModel {
    public List<string> Prompts=new List<string>();
    public string Complete(string prompt,int tokens,CancellationToken cancel) { Prompts.Add(prompt);return "位置：本批两侧文件\n短证据：样例记录\n分析：请按已提供对应关系核对\n建议：复核对应字段"; }
}
static class Cross404 {
    static int count;
    static void Check(bool valid,string name) { if(!valid)throw new Exception("FAIL "+name);count++;Console.WriteLine("PASS "+name); }
    static void Main(string[] args) { Console.OutputEncoding=Encoding.UTF8;try { Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);var app=new Installation(args[1]);var repo=new Repository(Path.Combine(root,"data"));var input=new DocumentInput(app,repo);var token=CancellationToken.None;
        string aPath=Path.Combine(root,"A批准.csv"),bPath=Path.Combine(root,"B执行.csv");
        File.WriteAllText(aPath,"订单号,批准金额,批准日期\n001,1200,2026-10-15\n002,800,2026-10-16\n",Encoding.UTF8);
        File.WriteAllText(bPath,"支付日期,实付金额,订单编号\n2026-10-17,800,002\n2026-10-14,1500,001\n",Encoding.UTF8);
        var a=input.Read(aPath,token);var b=input.Read(bPath,token);var task=new OfficeTask { Title="跨文件回归",Feature="文件检查",Request="以A批准.csv为准，按订单号对应B执行.csv的订单编号，核对金额及支付不得早于批准的日期关系。",Attachments=new List<Attachment>{a,b} };
        var recorder=new Recording404();var logic=new TaskLogic(repo,app,recorder,Console.WriteLine);string report=logic.Review(task,token);var calls=recorder.Prompts.Where(p=>p.Contains("本片段文件：")).ToList();
        Check(calls.Count==2,"two checked files create a joint review without manual reference flags");
        string bPrompt=calls.Single(p=>p.Contains("本片段文件：B执行.csv"));string aPrompt=calls.Single(p=>p.Contains("本片段文件：A批准.csv"));
        Check(bPrompt.Contains("联合核对文件：A批准.csv")&&bPrompt.Contains("1200")&&bPrompt.Contains("1500"),"file-check target receives raw source and target values together");
        Check(aPrompt.Contains("联合核对文件：B执行.csv"),"the other checked file receives joint evidence too");
        Check(bPrompt.Contains("批准金额")&&bPrompt.Contains("实付金额")&&bPrompt.Contains("A批准!B2=1200")&&bPrompt.Contains("B执行!B3=1500"),"different column names and original coordinates remain available");
        Check(bPrompt.Contains("B执行!C2=002")&&bPrompt.Contains("B执行!C3=001"),"reordered columns and rows preserve string identifiers and leading zeroes");
        Check(bPrompt.Contains("不能按行号对齐")&&bPrompt.Contains("不得反向把B当标准判错A"),"matching and direction instructions are explicit");
        Check(report.Contains("联合核对文件：A批准.csv、B执行.csv"),"report identifies the joint file scope");
        Check(!recorder.Prompts.Any(p=>p.Contains("整理以下资料")),"original evidence is not summarized before comparison");
        recorder.Prompts.Clear();task.Feature="表格分析";logic.Review(task,token);
        Check(recorder.Prompts.Any(p=>p.Contains("本片段文件：B执行.csv")&&p.Contains("A批准!B2=1200")),"spreadsheet analysis uses the same raw cross-file route");
        var hidden=new Attachment { Name="未选择.txt",PlainText="DO-NOT-USE-948751",IncludeInCheck=false,UseAsReference=false };task.Attachments.Add(hidden);recorder.Prompts.Clear();logic.Review(task,token);
        Check(!recorder.Prompts.Any(p=>p.Contains("DO-NOT-USE-948751")),"unselected nonreference files are not exposed");
        a.UseAsReference=true;a.ReferenceExcerpt="工作表：批准\n订单001批准金额1200";a.ReferenceNotes="只按选定记录核对";a.ReferenceRole="事实依据";
        var selected=ReviewContext.Evidence(task,b);Check(selected.Any(s=>s.Contains("1200")&&s.Contains("只按选定记录核对"))&&!selected.Any(s=>s.Contains("2026-10-16")||s.Contains("800")),"checked reference files still obey their reference excerpt in other-file evidence");
        Check(ReviewContext.Segments(a).Any(s=>s.Contains("2026-10-16")),"the same reference file retains its full own checking scope");
        a.UseAsReference=false;a.ReferenceExcerpt="";
        var longSheet=new WorkbookSheet { Title="长表",Cells=new List<List<string>>{new List<string>{"业务编号","批准金额","批准日期"}} };
        for(int i=1;i<=140;i++)longSheet.Cells.Add(new List<string>{"R"+i.ToString("D3"),(1000+i).ToString(),"2026-10-15"});
        var longFile=new Attachment { Name="长依据.xlsx",Sheets=new List<WorkbookSheet>{longSheet},PlainText="普通文本不含末行，必须使用完整表格快照" };var chunks=ReviewContext.Segments(longFile);
        Check(chunks.Count>1&&chunks.All(s=>s.Contains("业务编号")&&s.Contains("批准金额")&&s.Contains("工作表：长表")),"every table fragment repeats the source first row and sheet name");
        Check(chunks.Last().Contains("长表!A141=R140")&&chunks.Last().Contains("长表!B141=1140"),"last table rows keep exact source positions and values");
        var tailTask=new OfficeTask { Feature="文件检查",Title="末行核对",Request="核对R140",Attachments=new List<Attachment>{longFile,b} };var evidence=ReviewContext.Evidence(tailTask,b);
        Check(evidence.Any(s=>s.Contains("长表!A141=R140"))&&!evidence.Any(s=>s.Contains("普通文本不含末行")),"cross-file evidence uses full structured rows instead of a summary snapshot");
        Check(evidence.All(s=>s.Length<5000),"evidence batches stay bounded without cutting off table tails");
        var textA=new Attachment { Name="批准说明.txt",PlainText="段1：项目甲核定预算为1200元。" };var textB=new Attachment { Name="执行说明.txt",PlainText="段1：项目甲实际支出为1500元。" };var textTask=new OfficeTask { Feature="文件检查",Title="跨文档",Request="按批准说明核对执行说明的项目甲预算",Attachments=new List<Attachment>{textA,textB} };recorder.Prompts.Clear();logic.Review(textTask,token);
        Check(recorder.Prompts.Any(p=>p.Contains("本片段文件：执行说明.txt")&&p.Contains("批准说明.txt")&&p.Contains("1200")&&p.Contains("1500")),"plain documents also receive cross-file original paragraphs");
        var longRow=new Attachment { Name="长单元格.csv",Sheets=new List<WorkbookSheet>{new WorkbookSheet { Title="长内容",Cells=new List<List<string>>{new List<string>{"编号","说明"},new List<string>{"X001",new string('文',7000)+"TAIL-77881"}} }} };var longParts=ReviewContext.Segments(longRow);
        Check(longParts.Any(s=>s.Contains("TAIL-77881"))&&longParts.Where(s=>s.Contains("续片")).All(s=>s.Contains("X001")&&s.Contains("原表第2行")),"long rows retain tail text and same-row identity across fragments");
        var single=new OfficeTask { Title="单文件",Feature="文件检查",Request="核对措辞",Attachments=new List<Attachment>{textA} };Check(ReviewContext.Evidence(single,textA).Single()=="","single nonreference file does not become its own comparison source");
        var huge=new OfficeTask { Title="范围保护",Feature="文件检查",Request="要求甲；要求乙；要求丙",Attachments=new List<Attachment>{new Attachment { Name="大文件.txt",PlainText=new string('文',3000*90) }} };int before=recorder.Prompts.Count;bool rejected=false;try{logic.Review(huge,token);}catch(InvalidDataException){rejected=true;}Check(rejected&&recorder.Prompts.Count==before,"oversized comparison work is rejected before any model call");
        File.WriteAllText(Path.Combine(root,"cross-result.txt"),"PASS "+count+" cross-file regression checks",Encoding.UTF8);
    }
}
