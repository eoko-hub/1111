using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Linq;

namespace OfficeAssistant.Four {
    public sealed class ContentBlock {
        public string Type="text",Text="";public int Image=-1;public List<List<string>> Rows=new List<List<string>>();
    }
    public static class DocumentMarkup {
        public const string PageBreak="---分页---";
        public static List<ContentBlock> Parse(string value) {
            var blocks=new List<ContentBlock>();string[] lines=TextRules.Newlines(value).Split('\n');
            for(int index=0;index<lines.Length;index++) {
                string line=lines[index],trimmed=line.Trim();var image=Regex.Match(trimmed,@"^\[图片\s*(\d+)\]$");
                if(trimmed==PageBreak)blocks.Add(new ContentBlock { Type="page" });
                else if(image.Success)blocks.Add(new ContentBlock { Type="image",Image=Int32.Parse(image.Groups[1].Value)-1 });
                else if(trimmed.StartsWith("|")&&trimmed.EndsWith("|")) {
                    var table=new ContentBlock { Type="table" };
                    while(index<lines.Length&&lines[index].Trim().StartsWith("|")&&lines[index].Trim().EndsWith("|")) {
                        string row=lines[index].Trim();if(!Regex.IsMatch(row,@"^[|\s:\-]+$"))table.Rows.Add(row.Substring(1,row.Length-2).Split('|').Select(c=>c.Trim()).ToList());index++;
                    }index--;if(table.Rows.Count>0)blocks.Add(table);
                }
                else blocks.Add(new ContentBlock { Type=trimmed.StartsWith("#")?"heading":"text",Text=trimmed.StartsWith("#")?trimmed.TrimStart('#',' '):line });
            }return blocks;
        }
    }
    public sealed class DocumentOutput {
        readonly Repository repository;readonly OfficeConversion conversion;
        static readonly XNamespace office="urn:oasis:names:tc:opendocument:xmlns:office:1.0",style="urn:oasis:names:tc:opendocument:xmlns:style:1.0",text="urn:oasis:names:tc:opendocument:xmlns:text:1.0",table="urn:oasis:names:tc:opendocument:xmlns:table:1.0",draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
        public DocumentOutput(Installation app,Repository data) { repository=data;conversion=new OfficeConversion(app,data); }
        static XAttribute A(XNamespace space,string name,object value) { return new XAttribute(space+name,value); }
        static string Cm(double value) { return value.ToString("0.###",CultureInfo.InvariantCulture)+"cm"; }
        XElement Start(string kind) {
            var root=new XElement(office+"document",A(XNamespace.Xmlns,"office",office),A(XNamespace.Xmlns,"style",style),A(XNamespace.Xmlns,"text",text),A(XNamespace.Xmlns,"table",table),A(XNamespace.Xmlns,"draw",draw),A(XNamespace.Xmlns,"svg",svg),A(XNamespace.Xmlns,"fo",fo),A(office,"version","1.3"),A(office,"mimetype","application/vnd.oasis.opendocument."+kind));
            var common=new XElement(office+"styles");
            foreach(var item in new[]{new {Name="Body",Size=11,Bold=false},new {Name="Heading",Size=18,Bold=true},new {Name="DeckTitle",Size=28,Bold=true},new {Name="DeckBody",Size=17,Bold=false},new {Name="Cell",Size=10,Bold=false}})
                common.Add(new XElement(style+"style",A(style,"name",item.Name),A(style,"family","paragraph"),new XElement(style+"paragraph-properties",A(fo,"margin-bottom","0.16cm"),A(fo,"line-height","130%")),new XElement(style+"text-properties",A(fo,"font-family","Microsoft YaHei"),A(style,"font-name-asian","Microsoft YaHei"),A(fo,"font-size",item.Size+"pt"),A(style,"font-size-asian",item.Size+"pt"),A(fo,"font-weight",item.Bold?"bold":"normal"))));
            common.Add(new XElement(style+"style",A(style,"name","GridCell"),A(style,"family","table-cell"),new XElement(style+"table-cell-properties",A(fo,"border","0.5pt solid #CBD5DF"),A(fo,"padding","0.13cm"))));
            common.Add(new XElement(style+"style",A(style,"name","HeaderCell"),A(style,"family","table-cell"),A(style,"parent-style-name","GridCell"),new XElement(style+"table-cell-properties",A(fo,"background-color","#E4EEF8"))));
            common.Add(new XElement(style+"style",A(style,"name","Break"),A(style,"family","paragraph"),new XElement(style+"paragraph-properties",A(fo,"break-before","page"))));
            var automatic=new XElement(office+"automatic-styles",new XElement(style+"page-layout",A(style,"name","PageLayout"),new XElement(style+"page-layout-properties",A(fo,"page-width",kind=="presentation"?"32cm":"21.59cm"),A(fo,"page-height",kind=="presentation"?"18cm":"27.94cm"),A(style,"print-orientation",kind=="presentation"?"landscape":"portrait"),A(fo,"margin",kind=="presentation"?"0cm":"1.8cm"))));
            root.Add(common,automatic,new XElement(office+"master-styles",new XElement(style+"master-page",A(style,"name","Standard"),A(style,"page-layout-name","PageLayout"))));return root;
        }
        static XElement Paragraph(string value,string name) { return new XElement(text+"p",A(text,"style-name",name),value??""); }
        static XElement MakeTable(List<List<string>> rows,string title) {
            int width=rows.Max(r=>r.Count);var result=new XElement(table+"table",A(table,"name",title),new XElement(table+"table-column",A(table,"number-columns-repeated",width)));
            for(int r=0;r<rows.Count;r++) {
                var row=new XElement(table+"table-row");for(int c=0;c<width;c++)row.Add(new XElement(table+"table-cell",A(office,"value-type","string"),A(table,"style-name",r==0?"HeaderCell":"GridCell"),Paragraph(c<rows[r].Count?rows[r][c]:"","Cell")));result.Add(row);
            }return result;
        }
        XElement Picture(OfficeTask task,int number,double x,double y,double width,double height) {
            if(number<0||number>=task.ImageNames.Count)throw new InvalidDataException("正文引用了不存在的图片 "+(number+1));string file=repository.AssetFile(task,task.ImageNames[number]);
            using(var image=System.Drawing.Image.FromFile(file)) { double aspect=(double)image.Width/image.Height;if(width/height>aspect)width=height*aspect;else height=width/aspect; }
            return new XElement(draw+"frame",A(draw,"name","Image"+(number+1)),A(text,"anchor-type","as-char"),A(svg,"x",Cm(x)),A(svg,"y",Cm(y)),A(svg,"width",Cm(width)),A(svg,"height",Cm(height)),new XElement(draw+"image",new XElement(office+"binary-data",Convert.ToBase64String(File.ReadAllBytes(file)))));
        }
        XElement Word(OfficeTask task) {
            var root=Start("text");var body=new XElement(office+"text");int tables=0;
            foreach(var block in DocumentMarkup.Parse(task.Draft)) {
                if(block.Type=="page")body.Add(Paragraph("","Break"));else if(block.Type=="table")body.Add(MakeTable(block.Rows,"表格"+(++tables)));
                else if(block.Type=="image")body.Add(new XElement(text+"p",Picture(task,block.Image,0,0,16,10)));
                else if(block.Type=="heading")body.Add(new XElement(text+"h",A(text,"style-name","Heading"),A(text,"outline-level","1"),block.Text));else body.Add(Paragraph(block.Text,"Body"));
            }root.Add(new XElement(office+"body",body));return root;
        }
        XElement Workbook(OfficeTask task) {
            var root=Start("spreadsheet");var spreadsheet=new XElement(office+"spreadsheet");var prose=new List<List<string>>();var blocks=DocumentMarkup.Parse(task.Draft);int count=0;
            foreach(var block in blocks)if(block.Type=="text"||block.Type=="heading")prose.Add(new List<string>{block.Text});
            if(prose.Count==0)prose.Add(new List<string>{task.Title});var main=MakeTable(prose,"正文");var shapes=new XElement(table+"shapes");int imageIndex=0;
            foreach(var block in blocks)if(block.Type=="image") { var picture=Picture(task,block.Image,12,imageIndex*8,12,7);picture.Attribute(text+"anchor-type").Remove();shapes.Add(picture);imageIndex++; }
            if(shapes.HasElements)main.AddFirst(shapes);spreadsheet.Add(main);foreach(var block in blocks.Where(b=>b.Type=="table"))spreadsheet.Add(MakeTable(block.Rows,"表格"+(++count)));root.Add(new XElement(office+"body",spreadsheet));return root;
        }
        public string Export(OfficeTask task,string destination,CancellationToken cancel) {
            if(String.IsNullOrWhiteSpace(task.Draft))throw new InvalidDataException("没有可导出的内容。");string extension=Path.GetExtension(destination).TrimStart('.').ToLowerInvariant();
            if(extension=="txt") { Repository.WriteAtomic(destination,TextRules.Newlines(task.Draft).Replace("\n",Environment.NewLine));return destination; }
            if(!new[]{"docx","doc","pdf","pptx","ppt","xlsx","xls"}.Contains(extension))throw new InvalidDataException("导出类型不受支持。");
            string scratch=Repository.Inside(repository.Temp,"export-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(scratch);string temporary=destination+"."+Guid.NewGuid().ToString("N")+".tmp";
            try {
                bool deck=extension=="pptx"||extension=="ppt",book=extension=="xlsx"||extension=="xls";string source=Path.Combine(scratch,"document."+(deck?"pptx":book?"fods":"fodt"));
                if(deck)new PptxOutput(repository).Export(task,source);else new XDocument(new XDeclaration("1.0","utf-8",null),book?Workbook(task):Word(task)).Save(source);
                string converted=extension=="pptx"?source:conversion.ConvertFile(source,extension,Path.Combine(scratch,"converted"),cancel);Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(destination)));File.Copy(converted,temporary);
                if(File.Exists(destination))File.Replace(temporary,destination,null);else File.Move(temporary,destination);return destination;
            } finally { if(File.Exists(temporary))File.Delete(temporary);repository.CleanTemporary(scratch); }
        }
    }
}
