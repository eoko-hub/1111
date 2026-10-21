using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Linq;
using OfficeAssistant.Four;

class Fake402 : ITextModel {
    public List<string> Prompts=new List<string>();public Func<string,string> Respond;
    public string Complete(string prompt,int tokens,CancellationToken cancel) { Prompts.Add(prompt);return Respond(prompt); }
}
static class Regression402 {
    static int count;static void Check(bool valid,string message) { if(!valid)throw new Exception("FAIL "+message);count++;Console.WriteLine("PASS "+message); }
    static int Slides(string path) { using(var zip=ZipFile.OpenRead(path))return zip.Entries.Count(e=>Regex.IsMatch(e.FullName,@"^ppt/slides/slide\d+\.xml$")); }
    static void Main(string[] args) { try { Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);var app=new Installation(Path.GetFullPath(args[1]));var repo=new Repository(Path.Combine(root,"data"));var token=CancellationToken.None;
        var sheet=new WorkbookSheet { Title="预算",Cells=new List<List<string>>{new List<string>{"订单","金额"},new List<string>{"A01","1200"},new List<string>{"A02","秘密99999"}} };
        var reference=new Attachment { Name="批准预算.csv",UseAsReference=true,IncludeInCheck=false,PlainText="A01=1200;A02=秘密99999",ReferenceRole="事实依据",Sheets=new List<WorkbookSheet>{sheet} };
        reference.ReferenceExcerpt=ReferenceTools.Range(sheet,"A1:B2");Check(reference.ReferenceExcerpt.Contains("金额")&&reference.ReferenceExcerpt.Contains("预算!B2=1200")&&!reference.ReferenceExcerpt.Contains("99999"),"range retains headers and exact selected values only");
        Check(ReferenceTools.Append(reference.ReferenceExcerpt,reference.ReferenceExcerpt)==reference.ReferenceExcerpt,"repeated reference additions do not duplicate");
        var beyond=new WorkbookSheet { Title="完整表",Cells=Enumerable.Range(0,6001).Select(i=>new List<string>{"R"+i,i.ToString()}).ToList() };Check(ReferenceTools.Range(beyond,"A6001:B6001").Contains("B6001=6000"),"typed reference range reaches beyond preview limit without truncating rows");
        bool failed=false;try { ReferenceTools.Range(sheet,"A2:B20"); }catch(ArgumentException) { failed=true; }Check(failed,"invalid range rejected without silent clamping");
        var task=new OfficeTask { Feature="表格分析",Title="跨表核验",Request="按批准预算核对A01金额",Attachments=new List<Attachment>{new Attachment { Name="待核.csv",PlainText="A01金额1500" },reference} };
        string snapshot=PythonTasks.Snapshot(task,false);Check(snapshot.Contains("1200")&&!snapshot.Contains("秘密99999"),"reference-only Python snapshot excludes nonselected data");
        var fake=new Fake402 { Respond=p=>"位置：待核.csv A01\n短证据：金额1500\n参考证据：批准预算.csv A01=1200\n分析：不一致，差额300\n建议：核实修改" };var logic=new TaskLogic(repo,app,fake,Console.WriteLine);
        string report=logic.Review(task,token);Check(fake.Prompts[0].Contains("1200")&&!fake.Prompts[0].Contains("99999")&&fake.Prompts[0].Contains("格式范本"),"model review receives selected reference and usage constraints");Check(report.Contains("批准预算.csv")&&report.Contains("选区"),"report states actual reference scope");
        fake.Respond=p=>"**短证据**："+new string('证',60)+"\n分析：需核对";string clipped=logic.Review(task,token);Check(!clipped.Contains(new string('证',26)),"bold Markdown evidence labels still enforce short quotations");fake.Respond=p=>"位置：待核.csv\n分析：已对照本批参考";
        reference.ReferenceExcerpt="";reference.PlainText=String.Join("\n",Enumerable.Range(1,150).Select(i=>"记录"+i+"："+new string('证',30)))+"\nTAIL-90317";fake.Prompts.Clear();logic.Review(task,token);Check(fake.Prompts.Any(p=>p.Contains("TAIL-90317"))&&!fake.Prompts.Any(p=>p.Contains("整理以下资料")),"long reference tail is reviewed as original rather than lost in summaries");
        reference.ReferenceExcerpt="仅参考这段";reference.IncludeInCheck=true;Check(PythonTasks.Snapshot(task,false).Contains("秘密99999"),"reference file selected for checking retains its whole data");
        repo.Save(task);var restored=repo.Load(task.Id);Check(restored.Attachments[1].ReferenceRole=="事实依据"&&restored.Attachments[1].ReferenceExcerpt=="仅参考这段","reference role and selection survive task history");
        Check(SlidePlan.PageCount(new OfficeTask { PageTarget="无",Request="写一份项目介绍" })==0,"unspecified PPT count requests model planning");Check(SlidePlan.PageCount(new OfficeTask { PageTarget="无",Request="请写四页演示文稿" })==4,"Chinese slide count in requirements respected");Check(SlidePlan.PageCount(new OfficeTask { PageTarget="2",Request="请写六页" })==2,"explicit slide count field takes priority");
        string focus=TaskLogic.FocusSlideMaterial("文件检查：用户导入办公文件并对照参考内容核验，结果给出位置、短证据和建议。表格分析：用户导入多份表格核对金额、日期和业务条件，并导出报告。文本撰写：用户输入主题后生成多页内容，还可以编辑和扩写。历史记录：用户可以搜索、继续、导出和删除以前任务。","文件检查的操作方法");Check(focus.Contains("文件检查")&&!focus.Contains("表格分析")&&!focus.Contains("文本撰写"),"per-slide source filtering excludes unrelated feature facts");
        int planned=4;fake.Prompts.Clear();
        fake.Respond=p=>p.Contains("页数规划任务")?planned.ToString():p.Contains("每行一个页标题")?String.Join("\n",Enumerable.Range(1,Int32.Parse(Regex.Match(p,@"恰好(\d+)").Groups[1].Value)).Select(i=>"模拟主题"+i)):"- "+Regex.Match(p,@"页标题：([^\n]+)").Groups[1].Value+"的第一项验收说明\n- 本页结果应经过人工核对";
        var deck=new OfficeTask { Feature="文本撰写",Title="项目验收说明",Format="PPTX",PageTarget="无",Request="制作项目验收说明" };deck.Draft=logic.Write(deck,token);Check(deck.Draft.Split(new[]{DocumentMarkup.PageBreak},StringSplitOptions.None).Length==4,"automatic writing follows four-page model outline");Check(SlidePlan.Build(deck).Count==4,"model-planned pages remain four after real layout");
        Check(fake.Prompts[0].Contains("自行决定")&&!fake.Prompts[0].Contains("恰好")&&!fake.Prompts[0].Contains("6页"),"automatic planner receives no fixed page count");
        foreach(int selected in new[]{1,2,8}) { planned=selected;var free=new OfficeTask { Feature="文本撰写",Title="模型自主规划",Format="PPTX",PageTarget="无",Request="按内容自由规划" };free.Draft=logic.Write(free,token);Check(SlidePlan.Build(free).Count==selected,"automatic outline can choose "+selected+" pages without padding or truncation"); }
        var fixedDeck=new OfficeTask { Feature="文本撰写",Title="用户指定页数",Format="PPTX",PageTarget="2",Request="按资料撰写" };fixedDeck.Draft=logic.Write(fixedDeck,token);Check(SlidePlan.Build(fixedDeck).Count==2,"explicit numeric page target still drives generation");
        var responder=fake.Respond;int outlineAttempts=0;fake.Respond=p=>p.Contains("每行一个页标题")&&++outlineAttempts==1?"":responder(p);var retry=new OfficeTask { Feature="文本撰写",Title="规划重试",Format="PPTX",Request="自由组织内容" };retry.Draft=logic.Write(retry,token);Check(outlineAttempts==2&&SlidePlan.Build(retry).Count==8,"invalid automatic outline is retried without a fixed fallback");
        fake.Respond=p=>"";bool rejected=false;try { logic.Write(new OfficeTask { Feature="文本撰写",Title="保留原稿",Format="PPTX",Request="自由组织",Draft="原稿内容" },token); }catch(InvalidDataException) { rejected=true; }Check(rejected,"failed automatic planning reports failure instead of generating fixed pages");fake.Respond=responder;
        var output=new DocumentOutput(app,repo);string pptx=Path.Combine(root,"模型规划四页.pptx");output.Export(deck,pptx,token);Check(Slides(pptx)==4,"actual native PPTX follows model-planned count");
        using(var zip=ZipFile.OpenRead(pptx)) { var slide=DocumentInput.ReadXml(zip,"ppt/slides/slide1.xml");XNamespace a="http://schemas.openxmlformats.org/drawingml/2006/main";Check(slide.Descendants(a+"srgbClr").Any(n=>(string)n.Attribute("val")=="FFFFFF")&&!slide.Descendants(a+"srgbClr").Any(n=>(string)n.Attribute("val")=="00FF00"),"explicit white slide and text styles avoid inherited green fill");Check(slide.Descendants(a+"ea").Any(n=>(string)n.Attribute("typeface")=="Microsoft YaHei"),"Chinese font assigned explicitly"); }
        string legacy=Path.Combine(root,"模型规划四页.ppt");output.Export(deck,legacy,token);var conversion=new OfficeConversion(app,repo);string roundtrip=conversion.ConvertFile(legacy,"pptx",Path.Combine(root,"ppt-roundtrip"),token);Check(Slides(roundtrip)==4,"legacy PPT roundtrip preserves model-planned count");
        conversion.ConvertFile(pptx,"pdf",Path.Combine(root,"render-input"),token);
        var rich=repo.NewTask("文本撰写");rich.Title="表格与图片验收";rich.Format="PPTX";rich.Draft="# 正文验收\n- 第一项说明\n- 第二项说明\n---分页---\n# 预算表\n| 项目 | 金额 |\n| --- | --- |\n| 设备 | 1200 |\n| 服务 | 800 |\n| 合计 | 2000 |\n---分页---\n# 图片验收\n[图片1]";
        string icon=Path.Combine(root,"样例图片.png");using(var image=System.Drawing.SystemIcons.Information.ToBitmap())image.Save(icon,System.Drawing.Imaging.ImageFormat.Png);repo.AddImage(rich,icon);string richPath=Path.Combine(root,"图表三页.pptx");output.Export(rich,richPath,token);Check(Slides(richPath)==3,"text table and image generate separate readable slides");
        using(var zip=ZipFile.OpenRead(richPath)) { XNamespace a="http://schemas.openxmlformats.org/drawingml/2006/main";Check(DocumentInput.ReadXml(zip,"ppt/slides/slide2.xml").Descendants(a+"tbl").Any(),"presentation table remains native and editable");Check(zip.Entries.Any(e=>e.FullName.StartsWith("ppt/media/")),"presentation embeds source image"); }
        conversion.ConvertFile(richPath,"pdf",Path.Combine(root,"render-input"),token);
        var dense=new OfficeTask { Title="长文分页",Format="PPTX",Draft="# 长文自动分页\n"+String.Join("\n",Enumerable.Range(1,55).Select(i=>"记录"+i.ToString("D3")+"："+new string('文',55))) };string densePath=Path.Combine(root,"长文分页.pptx");output.Export(dense,densePath,token);Check(Slides(densePath)>1,"long draft automatically continues onto more slides");
        using(var zip=ZipFile.OpenRead(densePath)) { XNamespace a="http://schemas.openxmlformats.org/drawingml/2006/main";string all=String.Join("",zip.Entries.Where(e=>Regex.IsMatch(e.FullName,@"^ppt/slides/slide\d+\.xml$")).Select(e=>String.Join("",DocumentInput.ReadXml(zip,e.FullName).Descendants(a+"t").Select(t=>t.Value))));Check(Enumerable.Range(1,55).All(i=>all.Contains("记录"+i.ToString("D3"))),"automatic pagination retains every record"); }
        var headers=new OfficeTask { Title="历史正文",Draft="# 第一主题\n第一部分内容\n# 第二主题\n第二部分内容" };Check(SlidePlan.Build(headers).Count==2,"existing heading-based draft splits without explicit markers");
        var largeTable=new OfficeTask { Title="长表分页",Draft="# 长表\n| 订单 | 金额 |\n| --- | --- |\n"+String.Join("\n",Enumerable.Range(1,28).Select(i=>"| T"+i.ToString("D3")+" | "+(i*100)+" |")) };string largePath=Path.Combine(root,"长表分页.pptx");output.Export(largeTable,largePath,token);Check(Slides(largePath)==3,"long native table splits across three readable slides");using(var zip=ZipFile.OpenRead(largePath)) { XNamespace a="http://schemas.openxmlformats.org/drawingml/2006/main";string values=String.Join("",zip.Entries.Where(e=>Regex.IsMatch(e.FullName,@"^ppt/slides/slide\d+\.xml$")).Select(e=>String.Join("",DocumentInput.ReadXml(zip,e.FullName).Descendants(a+"t").Select(t=>t.Value))));Check(Enumerable.Range(1,28).All(i=>values.Contains("T"+i.ToString("D3"))),"table continuation preserves all rows"); }conversion.ConvertFile(largePath,"pdf",Path.Combine(root,"render-input"),token);
        File.WriteAllText(Path.Combine(root,"core-result.txt"),"PASS "+count+" regression checks",Encoding.UTF8);Console.WriteLine("PASS ALL "+count);
    }
}
