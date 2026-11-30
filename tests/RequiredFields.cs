using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using OfficeAssistant.Four;

static class RequiredFieldsTests {
    static int count;
    static void Check(bool valid,string name) { if(!valid)throw new Exception("FAIL "+name);count++;Console.WriteLine("PASS "+name); }
    static void Entry(ZipArchive zip,string name,string value) { using(var writer=new StreamWriter(zip.CreateEntry(name).Open(),new UTF8Encoding(false)))writer.Write(value); }
    static string Escape(string value) { return System.Security.SecurityElement.Escape(value); }
    static string Paragraph(string text) { return "<w:p><w:r><w:t xml:space=\"preserve\">"+Escape(text)+"</w:t></w:r></w:p>"; }
    /// <summary>一段之内用 &lt;w:br/&gt;（Word 里的 Shift+Enter 段内换行）分隔的文本。</summary>
    static string ParagraphBreak(params string[] parts) {
        var run=new StringBuilder("<w:p><w:r>");
        for(int index=0;index<parts.Length;index++) {
            if(index>0)run.Append("<w:br/>");
            run.Append("<w:t xml:space=\"preserve\">").Append(Escape(parts[index])).Append("</w:t>");
        }
        run.Append("</w:r></w:p>");
        return run.ToString();
    }
    static string Table(params string[] cells) {
        var row=new StringBuilder("<w:tr>");
        foreach(string cell in cells)row.Append("<w:tc>").Append(Paragraph(cell)).Append("</w:tc>");
        row.Append("</w:tr>");
        return "<w:tbl>"+row+"</w:tbl>";
    }
    /// <summary>写一份真实的 .docx：body 里按顺序放段落与可选表格。</summary>
    static void Word(string path,IEnumerable<string> body) {
        if(File.Exists(path))File.Delete(path);
        using(var zip=ZipFile.Open(path,ZipArchiveMode.Create)) {
            Entry(zip,"[Content_Types].xml","<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Entry(zip,"_rels/.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry(zip,"word/document.xml","<?xml version=\"1.0\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"+String.Concat(body.ToArray())+"<w:sectPr/></w:body></w:document>");
            Entry(zip,"word/_rels/document.xml.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>");
        }
    }
    static RequiredFieldItem Item(RequiredFieldsResult result,string label) {
        return result.Items.First(item=>String.Equals(item.Label,label,StringComparison.Ordinal));
    }
    static string Failure(Action action) {
        try { action(); }catch(Exception error) { return error.Message; }return "";
    }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var repo=new Repository(Path.Combine(root,"data"));var app=new Installation(Path.GetFullPath(args[1]));
        var reader=new DocumentInput(app,repo);var token=CancellationToken.None;
        var labels=RequiredFields.Default;

        // 1. 验收样本：标题 / 申请人已填 / 审批日期留空 / 预算金额没有
        string acceptance=Path.Combine(root,"采购申请.docx");
        Word(acceptance,new[]{
            Paragraph("采购申请单"),Paragraph("申请人：陈晨"),Paragraph("审批日期："),Paragraph("预估费用：1200 元")
        });
        var file=reader.Read(acceptance,token);
        var result=RequiredFields.Run(file,labels);
        Check(result.FileName=="采购申请.docx"&&result.Labels.SequenceEqual(new[]{"申请人","审批日期","预算金额"}),"the result names the file and keeps the requested label order");
        Check(result.Items.Count==3,"the acceptance sample is judged field by field with one row per label");
        Check(Item(result,"申请人").Status=="已填写"&&Item(result,"申请人").Value=="陈晨","申请人 is 已填写 and keeps the original value");
        Check(Item(result,"申请人").Location=="采购申请.docx（段落2）","申请人 is located at paragraph 2 of the checked file");
        Check(Item(result,"审批日期").Status=="未填写"&&Item(result,"审批日期").Location=="采购申请.docx（段落3）","审批日期 is 未填写 and points at paragraph 3");
        Check(Item(result,"审批日期").Value=="审批日期：","a 未填写 field shows the original paragraph instead of an invented value");
        Check(Item(result,"预算金额").Status=="未找到"&&Item(result,"预算金额").Value==""&&Item(result,"预算金额").Location=="采购申请.docx（未找到）","预算金额 is 未找到 without inventing a value or a paragraph");
        Check(Item(result,"预算金额").Note.Contains("没有"),"未找到 carries a readable note instead of a blank cell");
        Check(result.Basis.Contains("正文段落")&&result.Basis.Contains("表格")&&result.Basis.Contains("整段相等"),"the basis sentence states the paragraph scope, the table exclusion and the exact-label rule");

        // 2. 变体：半角冒号 + 值 0 / 0.00 / -1 / 是 / 否 都算已填写
        foreach(string value in new[]{"0","0.00","-1","是","否"}) {
            string path=Path.Combine(root,"变体-"+value.Replace(".","_")+".docx");
            Word(path,new[]{Paragraph("采购申请单"),Paragraph("预算金额: "+value)});
            var variant=RequiredFields.Run(reader.Read(path,token),labels);
            Check(Item(variant,"预算金额").Status=="已填写"&&Item(variant,"预算金额").Value==value&&Item(variant,"预算金额").Location=="变体-"+value.Replace(".","_")+".docx（段落2）","a half-width colon with the value "+value+" counts as 已填写 and keeps the original text");
        }

        // 3. 同一字段两处 → 需人工确认，列出两处段落号与原值
        string repeated=Path.Combine(root,"重复申请人.docx");
        Word(repeated,new[]{
            Paragraph("采购申请单"),Paragraph("申请人：陈晨"),Paragraph("审批日期：2026-10-15"),Paragraph("预算金额：1200"),Paragraph("申请人：王强")
        });
        var twice=RequiredFields.Run(reader.Read(repeated,token),labels);
        Check(Item(twice,"申请人").Status=="需人工确认","a field written twice is escalated to 需人工确认");
        Check(Item(twice,"申请人").Value=="段落2=陈晨；段落5=王强","需人工确认 lists every occurrence as paragraph plus original value");
        Check(Item(twice,"申请人").Location=="重复申请人.docx（段落2、段落5）"&&Item(twice,"申请人").Note.Contains("2 处"),"需人工确认 names both locations and says how many were found");
        Check(Item(twice,"审批日期").Status=="已填写"&&Item(twice,"预算金额").Status=="已填写","the other fields of the same file are still judged normally");

        // 4. 近似标签不命中
        string similar=Path.Combine(root,"近似标签.docx");
        Word(similar,new[]{Paragraph("申请人电话：13800000000")});
        var near=RequiredFields.Run(reader.Read(similar,token),labels);
        Check(Item(near,"申请人").Status=="未找到","申请人电话 does not satisfy 申请人 because the label must match the whole text before the colon");
        Check(RequiredFields.Run(reader.Read(similar,token),new List<string>{"申请人电话"}).Items[0].Status=="已填写","the near label is a field of its own and can be checked explicitly");

        // 5. 全角半角混用、标签前后空格、冒号后空格、值里中文数字混排
        string mixed=Path.Combine(root,"混排空格.docx");
        Word(mixed,new[]{
            Paragraph(" 申请人 ： 陈 晨 A1 "),Paragraph("审批日期:2026-10-15"),Paragraph("预算金额　：　1,200 元")
        });
        var padded=RequiredFields.Run(reader.Read(mixed,token),labels);
        Check(Item(padded,"申请人").Status=="已填写"&&Item(padded,"申请人").Value=="陈 晨 A1"&&Item(padded,"申请人").Location=="混排空格.docx（段落1）","padded labels and values are trimmed while the value keeps its inner text");
        Check(Item(padded,"审批日期").Status=="已填写"&&Item(padded,"审批日期").Value=="2026-10-15","a half-width colon without spaces is accepted");
        Check(Item(padded,"预算金额").Status=="已填写"&&Item(padded,"预算金额").Value=="1,200 元","a full-width ideographic space around the colon is accepted and the value keeps digits and Chinese");

        // 6. 自定义清单 + 清单清理
        var parsed=RequiredFields.Parse("申请人\n\n  申请人  \n\t审批日期\r\n合同编号\n   \n");
        Check(parsed.SequenceEqual(new[]{"申请人","审批日期","合同编号"}),"the label list drops blank lines, trims padding and removes duplicates");
        string custom=Path.Combine(root,"自定义清单.docx");
        Word(custom,new[]{Paragraph("合同编号：HT-2026-001"),Paragraph("经办人：")});
        var customResult=RequiredFields.Run(reader.Read(custom,token),RequiredFields.Parse("合同编号\r\n经办人\r\n供应商"));
        Check(customResult.Items.Select(item=>item.Label).SequenceEqual(new[]{"合同编号","经办人","供应商"}),"any custom label list is honoured in the given order");
        Check(Item(customResult,"合同编号").Status=="已填写"&&Item(customResult,"合同编号").Value=="HT-2026-001","a custom label is read like a built-in one");
        Check(Item(customResult,"经办人").Status=="未填写"&&Item(customResult,"供应商").Status=="未找到","an empty custom field and a missing custom field stay distinguishable");

        // 7. 缺文件 / 空清单 / 空正文都给中文提示，不抛 NRE
        Check(Failure(()=>RequiredFields.Run(null,labels)).Contains("请先导入一份 .docx 文件"),"a missing file is refused with a Chinese message instead of a null reference");
        Check(Failure(()=>RequiredFields.Run(file,new List<string>())).Contains("请至少填写一个字段名"),"an empty label list is refused with a Chinese message");
        Check(Failure(()=>RequiredFields.Run(file,null)).Contains("请至少填写一个字段名"),"a null label list is refused with a Chinese message");
        Check(Failure(()=>RequiredFields.Run(file,RequiredFields.Parse("\n \r\n"))).Contains("请至少填写一个字段名"),"a list of blank lines is refused with a Chinese message");
        Check(Failure(()=>RequiredFields.Run(new Attachment { Name="空.docx",PlainText="" },labels)).Contains("没有可检查的正文段落"),"an attachment without extracted paragraphs is refused with a Chinese message");
        Check(RequiredFields.Parse("").Count==0&&RequiredFields.Parse(null).Count==0,"parsing an empty or null label text yields no labels");

        // 8. 表格里的同名字段按未找到处理
        string tabled=Path.Combine(root,"表格申请人.docx");
        Word(tabled,new[]{Paragraph("采购申请单"),Table("申请人：张三","预算金额：800")});
        var table=RequiredFields.Run(reader.Read(tabled,token),labels);
        Check(Item(table,"申请人").Status=="未找到"&&Item(table,"预算金额").Status=="未找到","fields that only live in a Word table are reported as 未找到 in the first version");
        Check(reader.Read(tabled,token).PlainText.Contains("表格"),"the table is still part of the extracted text, so the exclusion is a stated rule rather than a silent one");

        // 9. 报告文本
        var report=RequiredFields.Report(result);
        Check(report.Contains("# 检查必填项")&&report.Contains("文件：采购申请.docx")&&report.Contains("字段清单：申请人、审批日期、预算金额"),"the report restates the file and the checked label list");
        Check(report.Contains("- 申请人（已填写）：陈晨")&&report.Contains("位置：采购申请.docx（段落2）"),"the report shows the filled value and its paragraph");
        Check(report.Contains("- 审批日期（未填写）")&&report.Contains("位置：采购申请.docx（段落3）"),"the report shows the empty field and its paragraph");
        Check(report.Contains("- 预算金额（未找到）")&&report.Contains("位置：采购申请.docx（未找到）"),"the report shows the missing field without inventing a paragraph");
        Check(report.Contains("结论：共 3 项")&&report.Contains("已填写 1")&&report.Contains("未填写 1")&&report.Contains("未找到 1")&&report.Contains("需人工确认 0"),"the report summarises how many fields fall into each state");
        Check(report.Contains("口径：")&&report.Contains("整段相等"),"the report ends with the stated rule so the reader knows what was checked");
        Check(Failure(()=>RequiredFields.Report(null)).Length>0,"reporting a null result is refused instead of throwing a null reference");

        // 10. 任务保存后重新读取，字段不丢
        var task=new OfficeTask { Feature="文件检查",Title="必填项检查" };
        task.Attachments.Add(file);task.RequiredFields=result;
        repo.Record(task,"检查必填项","采购申请.docx；申请人、审批日期、预算金额",report,"完成");
        var reopened=repo.Load(task.Id);
        Check(reopened.RequiredFields!=null&&reopened.RequiredFields.Items.Count==3&&reopened.RequiredFields.Labels.Count==3,"the structured result survives save and load with the task");
        Check(reopened.RequiredFields.Items[0].Status=="已填写"&&reopened.RequiredFields.Items[0].Location=="采购申请.docx（段落2）","the reloaded result keeps every status and location");
        Check(reopened.Events.Last().Action=="检查必填项"&&reopened.Events.Last().Status=="完成"&&reopened.Events.Last().Output.Contains("未找到"),"the check is written into the task event history with its report");
        Check(JsonText.Read<OfficeTask>("{\"Attachments\":[],\"Events\":[],\"LearningIds\":[],\"ImageNames\":[]}").RequiredFields==null,"older task snapshots without a required-fields result remain readable");
        Check(JsonText.Copy(task).RequiredFields.Items[1].Location=="采购申请.docx（段落3）","copying a task keeps the required-fields result intact");

        // 11. 随包样例
        if(args.Length>2&&Directory.Exists(args[2])) {
            string sample=Path.Combine(args[2],"采购申请.docx");
            if(File.Exists(sample)) {
                var shippedFile=reader.Read(sample,token);
                var shipped=RequiredFields.Run(shippedFile,labels);
                Check(shippedFile.PlainText.Contains("段1：采购申请单")&&shippedFile.PlainText.Contains("段4：预估费用：1200 元"),"the shipped example document really holds the four acceptance paragraphs");
                Check(Item(shipped,"申请人").Status=="已填写"&&Item(shipped,"申请人").Value=="陈晨"&&Item(shipped,"申请人").Location=="采购申请.docx（段落2）","the shipped example reproduces 申请人 已填写 at paragraph 2");
                Check(Item(shipped,"审批日期").Status=="未填写"&&Item(shipped,"审批日期").Location=="采购申请.docx（段落3）","the shipped example reproduces 审批日期 未填写 at paragraph 3");
                Check(Item(shipped,"预算金额").Status=="未找到","the shipped example reproduces 预算金额 未找到");
            } else Check(false,"the shipped example 采购申请.docx is present in examples");
        }
        // 12. 段内换行（Shift+Enter）算同一段落
        string linebreak=Path.Combine(root,"采购申请-段内换行.docx");
        Word(linebreak,new[]{
            Paragraph("采购申请单"),
            Paragraph("申请人：陈晨"),
            ParagraphBreak("审批日期：","2026-12-01"),
            ParagraphBreak("预估费用：","1200 元","（含运费）")
        });
        var breakFile=reader.Read(linebreak,token);
        Check(breakFile.PlainText.Contains("段3：审批日期：\n2026-12-01"),"the extracted text keeps the in-paragraph break inside paragraph 3");
        var breakResult=RequiredFields.Run(breakFile,labels);
        Check(Item(breakResult,"审批日期").Status=="已填写"&&Item(breakResult,"审批日期").Value=="2026-12-01","a value written after a shift+enter break counts as filled in");
        Check(Item(breakResult,"审批日期").Location=="采购申请-段内换行.docx（段落3）","the in-paragraph break does not shift the paragraph number");
        Check(Item(breakResult,"申请人").Status=="已填写"&&Item(breakResult,"申请人").Value=="陈晨"&&Item(breakResult,"申请人").Location=="采购申请-段内换行.docx（段落2）","the paragraph before the break keeps its number and value");
        Check(Item(breakResult,"预算金额").Status=="未找到","the missing label stays missing when other paragraphs carry breaks");

        // 13. 段落文字里出现“段8：”这种形似段落标记的内容，不会虚增段落号
        string phantom=Path.Combine(root,"采购申请-伪段落.docx");
        Word(phantom,new[]{
            Paragraph("采购申请单"),
            Paragraph("申请人：陈晨"),
            ParagraphBreak("审批日期：","2026-12-01"),
            ParagraphBreak("备注：","段8：这句话是备注里的正文，不是第 8 段")
        });
        var phantomFile=reader.Read(phantom,token);
        var phantomLabels=new List<string>{ "申请人","审批日期","备注" };
        var phantomResult=RequiredFields.Run(phantomFile,phantomLabels);
        Check(Item(phantomResult,"备注").Status=="已填写"&&Item(phantomResult,"备注").Value.Contains("段8："),"text that looks like a paragraph marker stays inside its own paragraph");
        Check(Item(phantomResult,"备注").Location=="采购申请-伪段落.docx（段落4）","no paragraph number beyond the real paragraphs is reported");
        Check(!RequiredFields.Report(phantomResult).Contains("段落8")&&!RequiredFields.Report(phantomResult).Contains("段落5"),"the report never mentions a paragraph the document does not have");

        // 14. 段内换行后只有空白，仍按未填写处理
        string blankBreak=Path.Combine(root,"采购申请-空值换行.docx");
        Word(blankBreak,new[]{
            Paragraph("采购申请单"),
            ParagraphBreak("审批日期：","   ")
        });
        var blankBreakResult=RequiredFields.Run(reader.Read(blankBreak,token),new List<string>{ "审批日期" });
        Check(Item(blankBreakResult,"审批日期").Status=="未填写"&&Item(blankBreakResult,"审批日期").Location=="采购申请-空值换行.docx（段落2）","a break followed by spaces is still an empty field at its own paragraph");

        // 15. 段落里的“段3：预算金额：”只是文字，不构成第 3 段
        string fake=Path.Combine(root,"采购申请-伪字段.docx");
        Word(fake,new[]{
            Paragraph("采购申请单"),
            ParagraphBreak("采购说明：设备采购","段3：预算金额：999 元"),
            Paragraph("申请人：张三")
        });
        var fakeFile=reader.Read(fake,token);
        Check(fakeFile.Paragraphs.Count==3&&fakeFile.Paragraphs[1].Contains("段3：预算金额：999 元"),"the imported document carries three real paragraphs, the fake marker staying inside paragraph 2");
        var fakeResult=RequiredFields.Run(fakeFile,labels);
        Check(Item(fakeResult,"预算金额").Status=="未找到","a paragraph marker written inside a paragraph does not create a budget field");
        Check(Item(fakeResult,"申请人").Status=="已填写"&&Item(fakeResult,"申请人").Value=="张三"&&Item(fakeResult,"申请人").Location=="采购申请-伪字段.docx（段落3）","the real third paragraph still provides its own field");
        Check(RequiredFields.Report(fakeResult).Contains("段落3")&&!RequiredFields.Report(fakeResult).Contains("段落4"),"the report stays within the document's own paragraphs");

        // 16. 字段名与值之间多留一行空白，仍算已填写
        string gap=Path.Combine(root,"采购申请-空行.docx");
        Word(gap,new[]{
            Paragraph("采购申请单"),
            ParagraphBreak("申请人：","","陈晨")
        });
        var gapResult=RequiredFields.Run(reader.Read(gap,token),new List<string>{ "申请人" });
        Check(Item(gapResult,"申请人").Status=="已填写"&&Item(gapResult,"申请人").Value=="陈晨"&&Item(gapResult,"申请人").Location=="采购申请-空行.docx（段落2）","a blank line inside the same paragraph does not turn a filled field into an empty one");

        // 17. 旧快照没有结构化段落时，回退解析仍给出同样的结论
        var legacyFile=JsonText.Copy(file);
        legacyFile.Paragraphs=new List<string>();
        Check(legacyFile.PlainText.Contains("段2：申请人：陈晨")&&legacyFile.Paragraphs.Count==0,"the legacy snapshot keeps only the flattened text");
        var legacyResult=RequiredFields.Run(legacyFile,labels);
        Check(Item(legacyResult,"申请人").Status=="已填写"&&Item(legacyResult,"申请人").Value=="陈晨","an old snapshot without paragraph structure still parses through the documented fallback");

        Console.WriteLine("PASS ALL "+count);
    }
    static void Main(string[] args) { try { Console.OutputEncoding=Encoding.UTF8;Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
}
