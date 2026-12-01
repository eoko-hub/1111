using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAssistant.Four {
    /// <summary>必填项清单里的一项判定结果。</summary>
    public sealed class RequiredFieldItem {
        public string Label { get; set; }      // 清单里的字段名
        public string Status { get; set; }     // 已填写 / 未填写 / 未找到 / 需人工确认
        public string Value { get; set; }      // 已填写=原值；未填写=原段落；需人工确认=段落N=值；未找到=空
        public string Location { get; set; }   // 文件名（段落N）或 文件名（未找到）
        public string Note { get; set; }       // 补充说明，界面不强制显示
        public RequiredFieldItem() { Label="";Status="";Value="";Location="";Note=""; }
    }
    /// <summary>一份 .docx 的必填项检查结果。</summary>
    public sealed class RequiredFieldsResult {
        public string FileName { get; set; }
        public string SheetTitle { get; set; }   // 本功能只检查 Word 正文，留空
        public List<string> Labels { get; set; }
        public List<RequiredFieldItem> Items { get; set; }
        public string Basis { get; set; }
        public RequiredFieldsResult() {
            FileName="";SheetTitle="";Labels=new List<string>();Items=new List<RequiredFieldItem>();Basis=RequiredFields.Basis;
        }
    }

    /// <summary>
    /// 按用户清单检查 Word 正文里每个必填项有没有填写。
    /// 只读 Attachment.PlainText 里形如「段2：申请人：陈晨」的行，不判断日期或金额的业务有效性。
    /// </summary>
    public static class RequiredFields {
        public const string Filled="已填写", Blank="未填写", Missing="未找到", Ambiguous="需人工确认";
        public const string Basis="只在 Word 正文段落里按“字段名：”整段标签比对：全角冒号和半角冒号等价，标签前后与冒号后的空格不计；标签必须整段相等，所以“申请人电话”不算“申请人”；段内换行（Shift+Enter 或行内换页）算同一段落，标签与内容分行书写同样识别，段落号按 Word 的真实段落计；表格里的同名字段不参与，按“未找到”处理；本版只判断填没填，不校验日期或金额是否有效。";
        public static List<string> Default = new List<string>{ "申请人","审批日期","预算金额" };

        static readonly Regex ParagraphLine=new Regex(@"^段(\d+)：(.*)$",RegexOptions.CultureInvariant);
        static readonly Regex LineJoiner=new Regex(@"[ \t]*[\r\n]+[ \t]*",RegexOptions.CultureInvariant);
        /// <summary>段内换行在显示时并成一行，文字本身不丢。</summary>
        static string OneLine(string text) { return LineJoiner.Replace((text??"").Trim()," ").Trim(); }
        static readonly Regex FieldLine=new Regex(@"^\s*([^：:]*?)\s*[：:]\s*(.*)$",RegexOptions.CultureInvariant|RegexOptions.Singleline);

        sealed class Paragraph { public int Number; public string Text; }
        sealed class Split { public string Label; public string Value; }

        /// <summary>每行一个字段；去空行、去首尾空格、按首次出现顺序去重。</summary>
        public static List<string> Parse(string lines) {
            var labels=new List<string>();
            foreach(string line in (lines??"").Split(new[]{"\r\n","\n","\r"},StringSplitOptions.None)) {
                string label=line.Trim();
                if(label.Length==0)continue;
                if(!labels.Contains(label))labels.Add(label);
            }
            return labels;
        }

        /// <summary>
        /// 取正文段落。优先用 DocumentInput 记下的 Word 真实段落结构：一段一条，段内换行（Shift+Enter）
        /// 属于同一段，段落号就是这里的序号，因此段落里出现形如「段3：」的文字也不会被当成新段落。
        /// 旧快照没有该结构时，退回按「段N：」连续编号解析，同样不虚增段落号。
        /// </summary>
        static List<Paragraph> ReadParagraphs(Attachment file) {
            var paragraphs=new List<Paragraph>();
            if(file.Paragraphs!=null&&file.Paragraphs.Count>0) {
                for(int index=0;index<file.Paragraphs.Count;index++)
                    paragraphs.Add(new Paragraph { Number=index+1,Text=file.Paragraphs[index]??"" });
                return paragraphs;
            }
            Paragraph current=null;
            foreach(string line in (file.PlainText??"").Split(new[]{"\r\n","\n"},StringSplitOptions.None)) {
                var match=ParagraphLine.Match(line);
                if(match.Success) {
                    int number;
                    bool numbered=Int32.TryParse(match.Groups[1].Value,out number);
                    if(numbered&&number==paragraphs.Count+1) {
                        current=new Paragraph { Number=number,Text=match.Groups[2].Value };
                        paragraphs.Add(current);
                        continue;
                    }
                    // 编号不连续：不是正文段落边界（例如段落内容里出现形如“段8：”的文字），按续行处理。
                }
                if(current==null)continue;
                string text=(line??"").TrimEnd();
                if(text=="表格"||text.StartsWith("|",StringComparison.Ordinal)) { current=null;continue; }
                current.Text=current.Text.Length==0?text:current.Text+(text.Length==0?"":" "+text);
            }
            return paragraphs;
        }

        /// <summary>按第一个全角或半角冒号拆出标签和值；没有冒号返回 null。</summary>
        static Split ReadField(string text) {
            var match=FieldLine.Match(text??"");
            if(!match.Success)return null;
            return new Split { Label=match.Groups[1].Value.Trim(),Value=OneLine(match.Groups[2].Value) };
        }

        static RequiredFieldItem Judge(Attachment file,string label,List<KeyValuePair<Paragraph,Split>> hits) {
            var item=new RequiredFieldItem { Label=label };
            if(hits.Count==0) {
                item.Status=Missing;
                item.Value="";
                item.Location=file.Name+"（未找到）";
                item.Note="正文段落里没有“"+label+"”这个字段。";
                return item;
            }
            if(hits.Count>1) {
                item.Status=Ambiguous;
                item.Value=String.Join("；",hits.Select(hit=>"段落"+hit.Key.Number+"="+hit.Value.Value).ToArray());
                item.Location=file.Name+"（"+String.Join("、",hits.Select(hit=>"段落"+hit.Key.Number).ToArray())+"）";
                item.Note="同一字段在正文里出现 "+hits.Count+" 处，请人工确认以哪一处为准。";
                return item;
            }
            var single=hits[0];
            item.Location=file.Name+"（段落"+single.Key.Number+"）";
            if(single.Value.Value.Length==0) {
                item.Status=Blank;
                item.Value=OneLine(single.Key.Text);
                item.Note="找到了该字段，但冒号后只有空白。";
            } else {
                item.Status=Filled;
                item.Value=single.Value.Value;
            }
            return item;
        }

        public static RequiredFieldsResult Run(Attachment file,List<string> labels) {
            if(file==null)throw new InvalidDataException("缺少文件：请先导入一份 .docx 文件。");
            var wanted=new List<string>();
            if(labels!=null)foreach(string label in labels) {
                string trimmed=(label??"").Trim();
                if(trimmed.Length==0)continue;
                if(!wanted.Contains(trimmed))wanted.Add(trimmed);
            }
            if(wanted.Count==0)throw new InvalidDataException("请至少填写一个字段名。");
            if(String.IsNullOrWhiteSpace(file.PlainText))throw new InvalidDataException("文件里没有可检查的正文段落。");
            var paragraphs=ReadParagraphs(file);
            var result=new RequiredFieldsResult { FileName=file.Name??"",SheetTitle="",Basis=Basis };
            foreach(string label in wanted) {
                result.Labels.Add(label);
                var hits=new List<KeyValuePair<Paragraph,Split>>();
                foreach(var paragraph in paragraphs) {
                    var field=ReadField(paragraph.Text);
                    if(field==null)continue;
                    if(!String.Equals(field.Label,label,StringComparison.Ordinal))continue;
                    hits.Add(new KeyValuePair<Paragraph,Split>(paragraph,field));
                }
                result.Items.Add(Judge(file,label,hits));
            }
            return result;
        }

        public static string Report(RequiredFieldsResult result) {
            if(result==null)throw new ArgumentNullException("result");
            var items=result.Items??new List<RequiredFieldItem>();
            var text=new StringBuilder();
            text.AppendLine("# 检查必填项");
            text.Append("文件：").AppendLine(String.IsNullOrEmpty(result.FileName)?"—":result.FileName);
            text.Append("字段清单：").AppendLine(result.Labels==null||result.Labels.Count==0?"—":String.Join("、",result.Labels.ToArray()));
            text.Append("结论：共 ").Append(items.Count).Append(" 项");
            foreach(string status in new[]{Filled,Blank,Missing,Ambiguous}) {
                int number=items.Count(item=>String.Equals(item.Status,status,StringComparison.Ordinal));
                text.Append("，").Append(status).Append(" ").Append(number);
            }
            text.AppendLine("。");
            text.AppendLine();
            if(items.Count==0)text.AppendLine("没有可报告的检查项。");
            foreach(var item in items) {
                text.Append("- ").Append(item.Label).Append("（").Append(item.Status).Append("）");
                if(!String.IsNullOrEmpty(item.Value))text.Append("：").Append(item.Value);
                text.AppendLine();
                text.Append("  位置：").AppendLine(item.Location);
                if(!String.IsNullOrEmpty(item.Note))text.Append("  说明：").AppendLine(item.Note);
            }
            text.Append("口径：").AppendLine(result.Basis);
            return text.ToString().TrimEnd();
        }
    }
}
