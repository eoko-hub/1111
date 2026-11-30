using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace OfficeAssistant.Four {
    public static class PaymentStatement {
        static string Clean(string value) { return value??""; }
        static string Source(PaymentCheckJudgment item) {
            var parts=new List<string>();
            if(!String.IsNullOrWhiteSpace(item.ApprovalLocation))parts.Add("批准单："+item.ApprovalLocation);
            if(!String.IsNullOrWhiteSpace(item.PaymentLocation))parts.Add("付款表："+item.PaymentLocation);
            return parts.Count==0?"":"依据："+String.Join("；",parts)+"。";
        }
        static string Fact(PaymentCheckJudgment item) {
            if(item.Rule=="金额一致性"&&item.Difference.HasValue) {
                string value="批准金额为"+Clean(item.ApprovalValue)+"元，实付金额为"+Clean(item.PaymentValue)+"元，差额（实付－批准）为"+item.Difference.Value.ToString("0.############################",CultureInfo.InvariantCulture)+"元。";
                return item.Passed==null?"待核实："+value:"金额核对结果："+value;
            }
            if(item.Rule=="付款日期") {
                if(item.Passed==null)return "待核实：付款日期为"+Clean(item.PaymentValue)+"，批准日期为"+Clean(item.ApprovalValue)+"。";
                if(item.Passed==false)return "付款日期为"+Clean(item.PaymentValue)+"，早于批准日期（"+Clean(item.ApprovalValue)+"）。";
                return "付款日期为"+Clean(item.PaymentValue)+"，批准日期为"+Clean(item.ApprovalValue)+"。";
            }
            string values="";
            if(!String.IsNullOrWhiteSpace(item.ApprovalValue))values="批准单记录“"+item.ApprovalValue+"”";
            if(!String.IsNullOrWhiteSpace(item.PaymentValue))values+=(values.Length==0?"":"，")+"付款表记录“"+item.PaymentValue+"”";
            string message=Clean(item.Message).TrimEnd('。','；',';',' ');
            string fact=(String.IsNullOrWhiteSpace(item.Rule)?"核对项":item.Rule)+"："+(values.Length>0?values+"；":"")+message+"。";
            return item.Passed==null?"待核实："+fact:fact;
        }
        public static string Draft(string orderId,IEnumerable<PaymentCheckJudgment> findings,bool threePoints) {
            if(findings==null)throw new ArgumentNullException("findings");var items=findings.ToList();if(items.Count==0)throw new ArgumentException("请至少勾选一项未通过或待核实的发现。","findings");
            var text=new StringBuilder("付款情况说明");if(!String.IsNullOrWhiteSpace(orderId))text.Append("（采购编号：").Append(orderId).Append("）");text.AppendLine().AppendLine();
            if(threePoints) {
                text.AppendLine("一、核对对象").AppendLine(String.IsNullOrWhiteSpace(orderId)?"本说明依据所选付款核对记录整理。":"采购编号："+orderId+"。");
                text.AppendLine().AppendLine("二、核对发现");foreach(var item in items)text.AppendLine(Fact(item));
                text.AppendLine().AppendLine("三、原文出处");foreach(var item in items){string source=Source(item);if(source.Length>0)text.AppendLine((String.IsNullOrWhiteSpace(item.Rule)?"核对项":item.Rule)+"："+source.Substring(3));}
            } else {
                text.AppendLine("根据付款核对记录，现将所选事项说明如下：");
                foreach(var item in items) { text.AppendLine();text.AppendLine(Fact(item));string source=Source(item);if(source.Length>0)text.AppendLine(source); }
            }
            return text.ToString().TrimEnd();
        }
        static XNamespace W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        static XElement Paragraph(string text) { return new XElement(W+"p",new XElement(W+"r",new XElement(W+"t",new XAttribute(XNamespace.Xml+"space","preserve"),text??""))); }
        public static void ExportDocx(string text,string destination) {
            if(String.IsNullOrWhiteSpace(text))throw new InvalidDataException("情况说明正文为空。");
            string full=Path.GetFullPath(destination),folder=Path.GetDirectoryName(full);Directory.CreateDirectory(folder);string temp=full+"."+Guid.NewGuid().ToString("N")+".tmp";
            try {
                using(var zip=ZipFile.Open(temp,ZipArchiveMode.Create)) {
                    Action<string,XDocument> add=(name,document)=>{var entry=zip.CreateEntry(name);using(var stream=entry.Open())document.Save(stream,SaveOptions.DisableFormatting);};
                    XNamespace ct="http://schemas.openxmlformats.org/package/2006/content-types";
                    add("[Content_Types].xml",new XDocument(new XElement(ct+"Types",new XElement(ct+"Default",new XAttribute("Extension","rels"),new XAttribute("ContentType","application/vnd.openxmlformats-package.relationships+xml")),new XElement(ct+"Default",new XAttribute("Extension","xml"),new XAttribute("ContentType","application/xml")),new XElement(ct+"Override",new XAttribute("PartName","/word/document.xml"),new XAttribute("ContentType","application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")))));
                    XNamespace rel="http://schemas.openxmlformats.org/package/2006/relationships";
                    add("_rels/.rels",new XDocument(new XElement(rel+"Relationships",new XElement(rel+"Relationship",new XAttribute("Id","rId1"),new XAttribute("Type","http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),new XAttribute("Target","word/document.xml")))));
                    var body=new XElement(W+"body",text.Replace("\r\n","\n").Replace('\r','\n').Split('\n').Select(Paragraph));
                    body.Add(new XElement(W+"sectPr",new XElement(W+"pgSz",new XAttribute(W+"w","11906"),new XAttribute(W+"h","16838"))));
                    add("word/document.xml",new XDocument(new XDeclaration("1.0","UTF-8","yes"),new XElement(W+"document",body)));
                }
                if(File.Exists(full))File.Replace(temp,full,null);else File.Move(temp,full);
            } finally { if(File.Exists(temp))File.Delete(temp); }
        }
    }
}
