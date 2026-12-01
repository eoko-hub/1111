using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace OfficeAssistant.Four {
    public sealed class OfficeConversion {
        readonly Installation installation;readonly Repository repository;readonly ComponentRunner runner;
        public OfficeConversion(Installation app,Repository data) { installation=app;repository=data;runner=new ComponentRunner(data); }
        public string ConvertFile(string source,string extension,string output,CancellationToken cancel) {
            string scratch=Repository.Inside(repository.Temp,"convert-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(scratch);Directory.CreateDirectory(output);
            try {
                string profile=Path.Combine(scratch,"profile");Directory.CreateDirectory(Path.Combine(profile,"user"));
                File.WriteAllText(Path.Combine(profile,"user","registrymodifications.xcu"),"<?xml version=\"1.0\"?><oor:items xmlns:oor=\"http://openoffice.org/2001/registry\"><item oor:path=\"/org.openoffice.Office.Common/Security/Scripting\"><prop oor:name=\"MacroSecurityLevel\" oor:op=\"fuse\"><value>3</value></prop></item><item oor:path=\"/org.openoffice.Office.Calc/Content/Update\"><prop oor:name=\"Link\" oor:op=\"fuse\"><value>0</value></prop></item></oor:items>",new UTF8Encoding(false));
                string local=Path.Combine(scratch,Path.GetFileName(source));File.Copy(source,local);string filter=extension;
                var filters=new Dictionary<string,string>{{"docx","docx:Office Open XML Text"},{"doc","doc:MS Word 97"},{"pptx","pptx:Impress MS PowerPoint 2007 XML"},{"ppt","ppt:MS PowerPoint 97"},{"xlsx","xlsx:Calc MS Excel 2007 XML"},{"xls","xls:MS Excel 97"}};
                if(filters.ContainsKey(extension))filter=filters[extension];string office=installation.Runtime("office/program/soffice.com");
                string arguments="-env:UserInstallation="+ComponentRunner.Argument(new Uri(profile+"\\").AbsoluteUri)+" --headless --nologo --nodefault --norestore --convert-to "+ComponentRunner.Argument(filter)+" --outdir "+ComponentRunner.Argument(output)+" "+ComponentRunner.Argument(local);
                string log=runner.Execute(office,arguments,Path.GetDirectoryName(office),180,cancel);string result=Path.Combine(output,Path.GetFileNameWithoutExtension(source)+"."+extension);
                if(!File.Exists(result)||new FileInfo(result).Length==0)throw new InvalidDataException("转换没有生成结果。文件可能损坏、加密或格式不适用。"+TextRules.Shorten(log,700));return result;
            } finally { repository.CleanTemporary(scratch); }
        }
    }
    public sealed class DocumentInput {
        readonly Repository repository;readonly OfficeConversion conversion;
        public const string OfficeFilter="办公文件|*.txt;*.md;*.docx;*.doc;*.pdf;*.pptx;*.ppt;*.xlsx;*.xls;*.csv;*.tsv;*.odt;*.ods;*.odp";
        public const string SpreadsheetFilter="表格|*.xlsx;*.xls;*.csv;*.tsv;*.ods";
        public DocumentInput(Installation app,Repository data) { repository=data;conversion=new OfficeConversion(app,data); }
        public static XDocument ReadXml(ZipArchive archive,string entryName) {
            var entry=archive.GetEntry(entryName);if(entry==null)throw new InvalidDataException("文件内部缺少 "+entryName);if(entry.Length>64*1024*1024)throw new InvalidDataException("文档内部数据过大，请拆分处理。");
            using(var stream=entry.Open())using(var reader=XmlReader.Create(stream,new XmlReaderSettings { XmlResolver=null,DtdProcessing=DtdProcessing.Prohibit,MaxCharactersInDocument=64*1024*1024 }))return XDocument.Load(reader);
        }
        public static string TextFile(string source) {
            byte[] bytes=File.ReadAllBytes(source);string value;
            if(bytes.Length>=2&&bytes[0]==255&&bytes[1]==254)value=Encoding.Unicode.GetString(bytes);
            else if(bytes.Length>=2&&bytes[0]==254&&bytes[1]==255)value=Encoding.BigEndianUnicode.GetString(bytes);
            else { try { value=new UTF8Encoding(false,true).GetString(bytes); }catch(DecoderFallbackException) { value=Encoding.GetEncoding("GB18030").GetString(bytes); } }
            return TextRules.Newlines(value.TrimStart('\uFEFF'));
        }
        public Attachment Read(string source,CancellationToken cancel) {
            if(!File.Exists(source))throw new FileNotFoundException("源文件不存在。",source);if(new FileInfo(source).Length>64*1024*1024)throw new InvalidDataException("单个文件不得超过64MB，请拆分后导入。");
            var attachment=new Attachment { Name=Path.GetFileName(source),OriginalPath=Path.GetFullPath(source) };string extension=Path.GetExtension(source).ToLowerInvariant();cancel.ThrowIfCancellationRequested();
            switch(extension) {
                case ".txt": case ".md": attachment.PlainText=TextFile(source);break;
                case ".csv": case ".tsv": attachment.Sheets.Add(new WorkbookSheet { Title=Path.GetFileNameWithoutExtension(source),Cells=ParseDelimited(TextFile(source),extension==".csv"?',':'\t') });break;
                case ".xlsx": attachment.Sheets=ReadWorkbook(source);break;
                case ".docx": { List<string> paragraphs;attachment.PlainText=ReadWord(source,out paragraphs);attachment.Paragraphs=paragraphs;break; }
                case ".pptx": attachment.PlainText=ReadSlides(source);break;
                case ".odt": case ".odp": case ".odg": using(var archive=ZipFile.OpenRead(source)) { XNamespace text="urn:oasis:names:tc:opendocument:xmlns:text:1.0";attachment.PlainText=String.Join("\n",ReadXml(archive,"content.xml").Descendants().Where(e=>e.Name==text+"p"||e.Name==text+"h").Select(e=>e.Value)); }break;
                case ".doc": case ".ppt": case ".pdf": case ".xls": case ".ods": {
                    string scratch=Repository.Inside(repository.Temp,"read-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(scratch);
                    try { string format=extension==".doc"?"docx":extension==".ppt"?"pptx":extension==".pdf"?"odg":"xlsx";var extracted=Read(conversion.ConvertFile(source,format,scratch,cancel),cancel);attachment.PlainText=extracted.PlainText;attachment.Sheets=extracted.Sheets;attachment.Paragraphs=extracted.Paragraphs; }
                    finally { repository.CleanTemporary(scratch); }break;
                }
                default: throw new InvalidDataException("尚不支持文件类型 "+extension);
            }
            if(attachment.Sheets.Count>0) {
                var rows=new StringBuilder();foreach(var sheet in attachment.Sheets) { rows.AppendLine("工作表："+sheet.Title);for(int r=0;r<sheet.Cells.Count;r++)rows.AppendLine("行"+(r+1)+"："+String.Join(" | ",sheet.Cells[r].Select((value,c)=>ColumnName(c)+(r+1)+"="+value))); }attachment.PlainText=rows.ToString();
            }
            if(String.IsNullOrWhiteSpace(attachment.PlainText))throw new InvalidDataException("没有提取到可读文字；扫描图片请先转为可复制文字，系统未内置OCR。");if(attachment.PlainText.Length>2000000)throw new InvalidDataException("提取内容超过200万字符，请拆分文件。");return attachment;
        }
        static string WordParagraph(XElement element,XNamespace word) { return String.Concat(element.Descendants().Where(e=>e.Name==word+"t"||e.Name==word+"br"||e.Name==word+"tab").Select(e=>e.Name==word+"t"?e.Value:e.Name==word+"tab"?"\t":"\n")); }
        static string ReadWord(string source) { List<string> ignored;return ReadWord(source,out ignored); }
        /// <summary>读 Word 正文；paragraphs 按真实段落顺序给出每段文本（段内换行保留为段内换行符）。</summary>
        static string ReadWord(string source,out List<string> paragraphs) {
            XNamespace word="http://schemas.openxmlformats.org/wordprocessingml/2006/main";var output=new StringBuilder();paragraphs=new List<string>();using(var archive=ZipFile.OpenRead(source)) {
                var body=ReadXml(archive,"word/document.xml").Descendants(word+"body").First();int index=0;
                foreach(var element in body.Elements())if(element.Name==word+"p") {
                    string text=WordParagraph(element,word);
                    paragraphs.Add(text);
                    output.AppendLine("段"+(++index)+"："+text);
                } else if(element.Name==word+"tbl") {
                    output.AppendLine("表格");foreach(var row in element.Elements(word+"tr"))output.AppendLine("| "+String.Join(" | ",row.Elements(word+"tc").Select(cell=>String.Join(" / ",cell.Elements(word+"p").Select(p=>WordParagraph(p,word)))))+" |");
                }
            }return output.ToString();
        }
        static string ReadSlides(string source) {
            XNamespace drawing="http://schemas.openxmlformats.org/drawingml/2006/main";var output=new StringBuilder();using(var archive=ZipFile.OpenRead(source))foreach(var slide in archive.Entries.Where(e=>Regex.IsMatch(e.FullName,@"^ppt/slides/slide\d+\.xml$")).OrderBy(e=>Int32.Parse(Regex.Match(e.FullName,@"\d+").Value))) { output.AppendLine("幻灯片 "+Regex.Match(slide.FullName,@"\d+").Value);foreach(var paragraph in ReadXml(archive,slide.FullName).Descendants(drawing+"p"))output.AppendLine(String.Concat(paragraph.Descendants(drawing+"t").Select(e=>e.Value))); }return output.ToString();
        }
        public static string ColumnName(int column) { string name="";for(int current=column+1;current>0;current=(current-1)/26)name=(char)('A'+(current-1)%26)+name;return name; }
        static int ColumnNumber(string name) { int value=0;foreach(char letter in name) { if(letter<'A'||letter>'Z')break;value=checked(value*26+letter-'A'+1); }return value-1; }
        static List<WorkbookSheet> ReadWorkbook(string source) {
            XNamespace excel="http://schemas.openxmlformats.org/spreadsheetml/2006/main",relations="http://schemas.openxmlformats.org/officeDocument/2006/relationships",package="http://schemas.openxmlformats.org/package/2006/relationships";var sheets=new List<WorkbookSheet>();
            using(var archive=ZipFile.OpenRead(source)) {
                var strings=archive.GetEntry("xl/sharedStrings.xml")==null?new List<string>():ReadXml(archive,"xl/sharedStrings.xml").Descendants(excel+"si").Select(e=>String.Concat(e.Descendants(excel+"t").Select(t=>t.Value))).ToList();
                var styles=archive.GetEntry("xl/styles.xml")==null?null:ReadXml(archive,"xl/styles.xml");var formats=styles==null?new List<int>():styles.Descendants(excel+"cellXfs").Elements(excel+"xf").Select(e=>(int?)e.Attribute("numFmtId")??0).ToList();
                var custom=styles==null?new Dictionary<int,string>():styles.Descendants(excel+"numFmt").ToDictionary(e=>(int)e.Attribute("numFmtId"),e=>(string)e.Attribute("formatCode"));
                var links=ReadXml(archive,"xl/_rels/workbook.xml.rels");
                foreach(var info in ReadXml(archive,"xl/workbook.xml").Descendants(excel+"sheet")) {
                    string id=(string)info.Attribute(relations+"id");var link=links.Descendants(package+"Relationship").First(e=>(string)e.Attribute("Id")==id);if((string)link.Attribute("TargetMode")=="External")throw new InvalidDataException("工作表指向外部文件，无法读取。");
                    string target=(string)link.Attribute("Target"),entry=target.StartsWith("/")?target.TrimStart('/'):new Uri(new Uri("https://local.invalid/xl/"),target).AbsolutePath.TrimStart('/');var sheet=new WorkbookSheet { Title=(string)info.Attribute("name") };
                    foreach(var row in ReadXml(archive,entry).Descendants(excel+"sheetData").Elements(excel+"row")) {
                        int rowId=(int?)row.Attribute("r")??sheet.Cells.Count+1;if(rowId<1||rowId>100000)throw new InvalidDataException("表格行数超过10万。");while(sheet.Cells.Count<rowId)sheet.Cells.Add(new List<string>());var values=sheet.Cells[rowId-1];
                        foreach(var cell in row.Elements(excel+"c")) {
                            string coordinate=(string)cell.Attribute("r")??"A"+rowId;int column=ColumnNumber(coordinate);if(column<0||column>2000)throw new InvalidDataException("表格列数异常。");while(values.Count<=column)values.Add("");string kind=(string)cell.Attribute("t"),value=(string)cell.Element(excel+"v")??"";
                            if(kind=="s") { int index;if(Int32.TryParse(value,out index)&&index>=0&&index<strings.Count)value=strings[index]; }
                            else if(kind=="inlineStr")value=String.Concat(cell.Descendants(excel+"t").Select(e=>e.Value));
                            else { int style=(int?)cell.Attribute("s")??0,numberFormat=style<formats.Count?formats[style]:0;string format=custom.ContainsKey(numberFormat)?custom[numberFormat]:"";double numeric;
                                if(Double.TryParse(value,NumberStyles.Float,CultureInfo.InvariantCulture,out numeric)) { if(numberFormat>=14&&numberFormat<=22||Regex.IsMatch(format,@"[yY].*[dD]|[dD].*[yY]")) { try { value=DateTime.FromOADate(numeric).ToString("yyyy-MM-dd HH:mm:ss",CultureInfo.InvariantCulture).Replace(" 00:00:00",""); }catch(ArgumentException) { } }else if(Regex.IsMatch(format,@"^0{2,20}$")&&numeric>=0&&numeric==Math.Floor(numeric))value=numeric.ToString(format,CultureInfo.InvariantCulture); }
                            }
                            values[column]=value;sheet.Types[coordinate]=kind??"n";var formula=cell.Element(excel+"f");if(formula!=null)sheet.Formulas[coordinate]=formula.Value;
                        }
                    }sheets.Add(sheet);
                }
            }return sheets;
        }
        public static List<List<string>> ParseDelimited(string input,char separator) {
            var result=new List<List<string>>();var row=new List<string>();var field=new StringBuilder();bool quoted=false;
            for(int i=0;i<input.Length;i++) {
                char c=input[i];if(c=='"') { if(quoted&&i+1<input.Length&&input[i+1]=='"') { field.Append('"');i++; }else if(quoted||field.Length==0)quoted=!quoted;else field.Append(c); }
                else if(!quoted&&c==separator) { row.Add(field.ToString());field.Clear(); }
                else if(!quoted&&(c=='\n'||c=='\r')) { if(c=='\r'&&i+1<input.Length&&input[i+1]=='\n')i++;row.Add(field.ToString());result.Add(row);row=new List<string>();field.Clear(); }
                else field.Append(c);
            }
            if(quoted)throw new InvalidDataException("分隔文本的引号未闭合。");if(row.Count>0||field.Length>0) { row.Add(field.ToString());result.Add(row); }return result;
        }
    }
}
