using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using OfficeAssistant.Four;

static class PaymentCheckTests {
    static int count;
    static void Check(bool valid,string name) { if(!valid)throw new Exception("FAIL "+name);count++;Console.WriteLine("PASS "+name); }
    static void Entry(ZipArchive zip,string name,string value) { using(var writer=new StreamWriter(zip.CreateEntry(name).Open(),new UTF8Encoding(false)))writer.Write(value); }
    static void Word(string path,string id,string amount,string date,bool omitAmount=false) {
        string paragraphs="<w:p><w:r><w:t>采购编号："+id+"</w:t></w:r></w:p>"+(omitAmount?"":"<w:p><w:r><w:t>批准金额："+amount+"</w:t></w:r></w:p>")+"<w:p><w:r><w:t>批准日期："+date+"</w:t></w:r></w:p>";
        using(var zip=ZipFile.Open(path,ZipArchiveMode.Create)) {
            Entry(zip,"[Content_Types].xml","<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Entry(zip,"_rels/.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry(zip,"word/document.xml","<?xml version=\"1.0\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"+paragraphs+"<w:sectPr/></w:body></w:document>");
        }
    }
    static void Workbook(string path,string[][] rows) {
        var sb=new StringBuilder("<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>");
        for(int r=0;r<rows.Length;r++) { sb.Append("<row r=\"").Append(r+1).Append("\">");for(int c=0;c<rows[r].Length;c++)if(rows[r][c]!=null) {
            string cell=DocumentInput.ColumnName(c)+(r+1);sb.Append("<c r=\"").Append(cell).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">").Append(System.Security.SecurityElement.Escape(rows[r][c])).Append("</t></is></c>");
        }sb.Append("</row>"); }sb.Append("</sheetData></worksheet>");
        using(var zip=ZipFile.Open(path,ZipArchiveMode.Create)) {
            Entry(zip,"[Content_Types].xml","<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
            Entry(zip,"_rels/.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Entry(zip,"xl/workbook.xml","<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"付款明细\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Entry(zip,"xl/_rels/workbook.xml.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            Entry(zip,"xl/worksheets/sheet1.xml",sb.ToString());
        }
    }
    static OfficeTask Load(Repository repo,DocumentInput input,string root,string[][] rows,string id="001",string amount="1200.00",string approvalDate="2026-10-15",bool omitAmount=false) {
        string suffix=Guid.NewGuid().ToString("N");
        string word=Path.Combine(root,"approval-"+suffix+".docx"),excel=Path.Combine(root,"payment-"+suffix+".xlsx");Word(word,id,amount,approvalDate,omitAmount);Workbook(excel,rows);
        return new OfficeTask { Feature="文件检查",Title="付款核对",Attachments=new List<Attachment>{input.Read(word,CancellationToken.None),input.Read(excel,CancellationToken.None)} };
    }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);var repo=new Repository(Path.Combine(root,"data"));var input=new DocumentInput(new Installation(Path.GetFullPath(args[1])),repo);
        var reordered=new[]{new[]{"付款日期","实付金额","采购编号"},new[]{"2026-10-15","1200.00","001"},new[]{"2026-10-20","800","002"}};
        var normal=PaymentCheck.Run(Load(repo,input,root,reordered));
        Check(normal.Passed&&normal.Judgments.Single(j=>j.Rule=="金额一致性").Difference==0m,"equal amount and same-day payment pass with reordered columns and leading-zero ID");
        Check(normal.Judgments.Any(j=>j.Rule=="采购编号匹配"&&j.ApprovalLocation.Contains("段落1")&&j.PaymentLocation.Contains("C2"))&&normal.Judgments.Any(j=>j.Rule=="金额一致性"&&j.ApprovalLocation.Contains("段落2")&&j.PaymentLocation.Contains("B2")),"report retains source locations for matched ID and amount");
        var delta=PaymentCheck.Run(Load(repo,input,root,new[]{new[]{"付款日期","采购编号","实付金额"},new[]{"2026-10-14","001","1500.00"}}));
        Check(!delta.Passed&&delta.Judgments.Single(j=>j.Rule=="金额一致性").Difference==300m&&delta.Judgments.Single(j=>j.Rule=="金额一致性").Message.Contains("300"),"positive 300 difference is reported exactly");
        Check(delta.Judgments.Single(j=>j.Rule=="付款日期").Passed==false,"early payment date fails its own rule");
        var amountFinding=delta.Judgments.Single(j=>j.Rule=="金额一致性");var dateFinding=delta.Judgments.Single(j=>j.Rule=="付款日期");
        string amountDraft=PaymentStatement.Draft(delta.OrderId,new[]{amountFinding},false);
        Check(amountDraft.Contains("001")&&amountDraft.Contains("1200.00")&&amountDraft.Contains("1500.00")&&amountDraft.Contains("300")&&amountDraft.Contains("段落2")&&amountDraft.Contains("C2")&&!amountDraft.Contains("2026-10-14")&&!amountDraft.Contains("付款日期"),"amount-only statement preserves exact values and amount locations without date facts");
        string bothDraft=PaymentStatement.Draft(delta.OrderId,new[]{amountFinding,dateFinding},false);
        Check(bothDraft.Contains("1200.00")&&bothDraft.Contains("1500.00")&&bothDraft.Contains("2026-10-15")&&bothDraft.Contains("2026-10-14")&&bothDraft.Contains("段落3")&&bothDraft.Contains("A2"),"selecting amount and date keeps both facts and their source positions");
        var uncertain=new PaymentCheckJudgment { Rule="付款日期",Passed=null,Message="日期记录需要核实。",ApprovalValue="2026-10-15",PaymentValue="2026-10-14",ApprovalLocation="批准单（段落3）",PaymentLocation="付款表（工作表“付款明细”，A2）" };
        string uncertainDraft=PaymentStatement.Draft("001",new[]{uncertain},true);
        Check(uncertainDraft.Contains("待核实")&&!uncertainDraft.Contains("付款日期早于批准日期")&&uncertainDraft.Contains("一、核对对象")&&uncertainDraft.Contains("二、核对发现")&&uncertainDraft.Contains("三、原文出处"),"uncertain findings remain pending and three-point revision has exactly three sections");
        string statementDocx=Path.Combine(root,"payment-statement.docx");PaymentStatement.ExportDocx(bothDraft,statementDocx);
        using(var package=ZipFile.OpenRead(statementDocx)) {
            var rootRels=XDocument.Load(package.GetEntry("_rels/.rels").Open());var types=XDocument.Load(package.GetEntry("[Content_Types].xml").Open());var document=XDocument.Load(package.GetEntry("word/document.xml").Open());
            XNamespace relNs="http://schemas.openxmlformats.org/package/2006/relationships",typeNs="http://schemas.openxmlformats.org/package/2006/content-types",wordNs="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            string docText=String.Concat(document.Descendants(wordNs+"t").Select(n=>n.Value));
            Check(rootRels.Root.Elements(relNs+"Relationship").Any(r=>(string)r.Attribute("Target")=="word/document.xml")&&types.Root.Elements(typeNs+"Override").Any(t=>(string)t.Attribute("PartName")=="/word/document.xml")&&docText.Contains("2026-10-14")&&docText.Contains("A2"),"native DOCX package has root relationship, content type, source facts, and positions");
        }
        var duplicate=PaymentCheck.Run(Load(repo,input,root,new[]{new[]{"采购编号","实付金额","付款日期"},new[]{"001","1200","2026-10-15"},new[]{"001","1200","2026-10-15"}}));
        Check(!duplicate.Passed&&duplicate.Judgments.Any(j=>j.Rule=="采购编号匹配"&&j.Message.Contains("A2")&&j.Message.Contains("A3")),"duplicate ID reports every matching row without choosing one");
        var missing=PaymentCheck.Run(Load(repo,input,root,new[]{new[]{"采购编号","实付金额","付款日期"},new[]{"002","1200","2026-10-15"}}));
        Check(!missing.Passed&&missing.Judgments.Any(j=>j.Rule=="采购编号匹配"&&j.Message.Contains("未找到")),"missing payment row is an explicit finding");
        var invalid=PaymentCheck.Run(Load(repo,input,root,new[]{new[]{"采购编号","实付金额","付款日期"},new[]{"001","bad","not-a-date"}}));
        Check(!invalid.Passed&&invalid.Judgments.Any(j=>j.Rule=="金额有效性")&&invalid.Judgments.Any(j=>j.Rule=="日期有效性"),"invalid payment cells are reported independently");
        var blank=PaymentCheck.Run(Load(repo,input,root,new[]{new[]{"采购编号","实付金额","付款日期"},new[]{"001",null,""}}));
        Check(!blank.Passed&&blank.Judgments.Count(j=>j.Rule=="付款表数据")==2,"blank matched cells are reported with their individual locations");
        var noField=PaymentCheck.Run(Load(repo,input,root,new[]{new[]{"采购编号","实付金额","付款日期"},new[]{"001","1200","2026-10-15"}},omitAmount:true));
        Check(!noField.Passed&&noField.Judgments.Any(j=>j.Rule=="批准单字段"&&j.Message.Contains("批准金额"))&&noField.Judgments.Any(j=>j.Rule=="付款日期"&&j.Passed==true),"missing approval value does not hide independently valid date check");
        var wrongHeader=PaymentCheck.Run(Load(repo,input,root,new[]{new[]{"采购编号","实付金额","付款日"},new[]{"001","1200","2026-10-15"}}));
        Check(!wrongHeader.Passed&&wrongHeader.Judgments.Any(j=>j.Rule=="付款表字段"&&j.Message.Contains("付款日期")),"missing expected workbook header is identified");
        var task=Load(repo,input,root,reordered);task.PaymentCheck=normal;task.Draft=PaymentCheck.Report(normal);repo.Record(task,"付款核对","approval.docx、payment.xlsx",task.Draft,"通过");
        Check(repo.Load(task.Id).PaymentCheck.Judgments.Single(j=>j.Rule=="金额一致性").Difference==0m,"structured result is saved with task history");
        Check(JsonText.Read<OfficeTask>("{\"Attachments\":[],\"Events\":[],\"LearningIds\":[],\"ImageNames\":[]}").PaymentCheck==null,"older task snapshots without payment data remain readable");
        var statementTask=Load(repo,input,root,new[]{new[]{"采购编号","实付金额","付款日期"},new[]{"001","1500.00","2026-10-14"}});statementTask.PaymentCheck=delta;statementTask.Draft=PaymentCheck.Report(delta);
        var firstVersion=new PaymentStatementVersion { Title="情况说明 v1",OrderId=delta.OrderId,Text=amountDraft+"\n已编辑。",Findings=new List<PaymentCheckJudgment>{JsonText.Copy(amountFinding)} };statementTask.PaymentStatements.Add(firstVersion);repo.Record(statementTask,"保存情况说明版本",delta.OrderId,firstVersion.Text,"已保存");
        var secondVersion=new PaymentStatementVersion { Title="情况说明 v2",OrderId=delta.OrderId,Text=bothDraft,Findings=new List<PaymentCheckJudgment>{JsonText.Copy(amountFinding),JsonText.Copy(dateFinding)} };statementTask.PaymentStatements.Add(secondVersion);statementTask.PaymentCheck=null;repo.Record(statementTask,"保存情况说明版本",delta.OrderId,secondVersion.Text,"已保存");
        var reopened=repo.Load(statementTask.Id);
        Check(reopened.PaymentStatements.Count==2&&reopened.PaymentStatements[0].Text.Contains("已编辑")&&reopened.PaymentStatements[1].Findings.Count==2&&reopened.PaymentCheck==null,"separate edited versions reopen after payment result changes without replacing base report");
        Check(reopened.Draft==PaymentCheck.Report(delta),"situation statement versions leave the original payment report unchanged");
        Console.WriteLine("PASS ALL "+count);
    }
    static void Main(string[] args) { try { Run(args); } catch(Exception ex) { Console.Error.WriteLine(ex);Environment.ExitCode=1; } }
}
