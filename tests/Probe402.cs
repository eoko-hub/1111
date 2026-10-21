using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using OfficeAssistant.Four;

class ProbeModel404 : ITextModel {
    public bool HasCounterpart;
    public string Complete(string prompt,int tokens,CancellationToken cancel) {
        if(prompt.Contains("本片段文件：B核对.csv")&&prompt.Contains("联合核对文件：A依据.csv")&&prompt.Contains("A依据!B2=1200")&&prompt.Contains("B核对!A2=1500"))HasCounterpart=true;
        return "位置：B核对.csv\n判断：本批原始记录已提供";
    }
}

static class Probe402 {
    static int Count(string path) { using(var zip=ZipFile.OpenRead(path))return zip.Entries.Count(e=>Regex.IsMatch(e.FullName,@"^ppt/slides/slide\d+\.xml$")); }
    static void Main(string[] args) { try { Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);var app=new Installation(Path.GetFullPath(args[1]));var repo=new Repository(Path.Combine(root,"data"));var token=CancellationToken.None;var exporter=new DocumentOutput(app,repo);
        var task=new OfficeTask { Title="解压包验收",Format="PPTX",Draft="# 第一页\n- 第一页内容\n---分页---\n# 第二页\n- 第二页内容" };string native=Path.Combine(root,"两页验证.pptx");exporter.Export(task,native,token);if(Count(native)!=2)throw new Exception("native page count");Console.WriteLine("PASS extracted native PPTX two-page export");
        string ppt=Path.Combine(root,"两页验证.ppt");exporter.Export(task,ppt,token);var converter=new OfficeConversion(app,repo);string back=converter.ConvertFile(ppt,"pptx",Path.Combine(root,"roundtrip"),token);if(Count(back)!=2)throw new Exception("legacy PPT page count");Console.WriteLine("PASS extracted legacy PPT two-page roundtrip");
        var book=new OfficeTask { Title="编号保留",Draft="# 编号验收\n| 编号 | 金额 |\n| --- | --- |\n| 001 | 1200 |" };string xls=Path.Combine(root,"编号验收.xls");exporter.Export(book,xls,token);var imported=new DocumentInput(app,repo).Read(xls,token);if(!imported.Sheets.Any(s=>s.Cells.Any(row=>row.Contains("001"))))throw new Exception("Excel text identifier");Console.WriteLine("PASS extracted conversion runtime preserves Excel text identifiers");
        string folder=app.Runtime("office/program/opencl");if(Directory.GetFiles(folder,".~lock.*").Length>0)throw new Exception("unexpected conversion self-test lock");Console.WriteLine("PASS no hardware self-test lock in released runtime");
        string sourcePath=Path.Combine(root,"A依据.csv"),targetPath=Path.Combine(root,"B核对.csv");File.WriteAllText(sourcePath,"订单号,金额\n001,1200\n",Encoding.UTF8);File.WriteAllText(targetPath,"金额,订单编号\n1500,001\n",Encoding.UTF8);var input=new DocumentInput(app,repo);var model=new ProbeModel404();var review=new OfficeTask { Title="跨文件解压验收",Feature="文件检查",Request="以A依据.csv为准，按订单号对应订单编号，检查B核对.csv金额。",Attachments=new List<Attachment>{input.Read(sourcePath,token),input.Read(targetPath,token)} };new TaskLogic(repo,app,model,s=>{}).Review(review,token);if(!model.HasCounterpart)throw new Exception("extracted cross-file context");Console.WriteLine("PASS extracted file-check passes both files original rows to the same model call");
        File.WriteAllText(Path.Combine(root,"probe-result.txt"),"PASS extracted native/legacy slide exports, Excel text identifier, CPU-only conversion and cross-file data flow",Encoding.UTF8);
    }
}
