using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAssistant.Four {
    public static class ReferenceTools {
        public static string Effective(Attachment file) { return String.IsNullOrWhiteSpace(file.ReferenceExcerpt)?file.PlainText:file.ReferenceExcerpt; }
        public static string Summary(Attachment file) { return !file.UseAsReference?"未启用":(String.IsNullOrWhiteSpace(file.ReferenceExcerpt)?"全文":"选区 "+file.ReferenceExcerpt.Length+"字")+" / "+(file.ReferenceRole??"事实依据"); }
        public static List<string> Batches(OfficeTask task) {
            var batches=new List<string>();var current=new StringBuilder();
            foreach(var file in task.Attachments.Where(a=>a.UseAsReference)) {
                string value=Effective(file);if(String.IsNullOrWhiteSpace(value))throw new InvalidDataException("参考文件没有可用内容："+file.Name);
                var parts=TextRules.Pieces(value,2700);
                for(int index=0;index<parts.Count;index++) {
                    string part="【参考文件："+file.Name+"；用途："+(file.ReferenceRole??"事实依据")+"；范围："+(String.IsNullOrWhiteSpace(file.ReferenceExcerpt)?"全文":"用户选区")+"；片段："+(index+1)+"/"+parts.Count+"】\n"+(String.IsNullOrWhiteSpace(file.ReferenceNotes)?"":"使用说明："+file.ReferenceNotes+"\n")+parts[index];
                    if(current.Length>0&&current.Length+part.Length>3400) { batches.Add(current.ToString());current.Clear(); }
                    current.AppendLine(part);current.AppendLine();
                }
            }
            // [第五单] 已采用的学习库片段参与本次参考上下文
            foreach(string extra in ReferenceSearch.Blocks(task)) { // [第五单]
                if(current.Length>0&&current.Length+extra.Length>3400) { batches.Add(current.ToString());current.Clear(); } // [第五单]
                current.AppendLine(extra);current.AppendLine(); // [第五单]
            } // [第五单]
            if(current.Length>0)batches.Add(current.ToString());
            if(batches.Count>24)throw new InvalidDataException("参考资料过多，本轮超过24个片段。请在“参考设置”中选择相关文字或单元格范围后重试；系统没有截断或替换您的资料。");
            if(batches.Count==0)batches.Add("");return batches;
        }
        public static string Cells(WorkbookSheet sheet,IEnumerable<Tuple<int,int>> selected) {
            var cells=selected.Distinct().OrderBy(c=>c.Item1).ThenBy(c=>c.Item2).ToList();
            if(cells.Count==0)return "";if(cells.Count>20000)throw new ArgumentException("单次最多加入20000个参考单元格，请缩小范围。");
            var result=new StringBuilder("工作表："+sheet.Title+"\n");var columns=cells.Select(c=>c.Item2).Distinct().OrderBy(c=>c).ToList();
            if(sheet.Cells.Count>0)result.AppendLine("列说明（原表第1行）："+String.Join(" | ",columns.Select(c=>DocumentInput.ColumnName(c)+"="+(c<sheet.Cells[0].Count?sheet.Cells[0][c]:""))));
            foreach(var item in cells) {
                int r=item.Item1,c=item.Item2;if(r<0||r>=sheet.Cells.Count||c<0)continue;
                result.AppendLine(sheet.Title+"!"+DocumentInput.ColumnName(c)+(r+1)+"="+(c<sheet.Cells[r].Count?sheet.Cells[r][c]:""));
            }return result.ToString().Trim();
        }
        static int Column(string value) { int number=0;foreach(char c in value.ToUpperInvariant())number=checked(number*26+c-'A'+1);return number-1; }
        public static string Range(WorkbookSheet sheet,string range) {
            var match=Regex.Match((range??"").Trim(),@"^\$?([A-Za-z]{1,3})\$?(\d+)(?:\s*:\s*\$?([A-Za-z]{1,3})\$?(\d+))?$");
            if(!match.Success)throw new ArgumentException("请输入单元格范围，例如A1:D20或B5。");
            int firstRow=Int32.Parse(match.Groups[2].Value)-1,lastRow=match.Groups[4].Success?Int32.Parse(match.Groups[4].Value)-1:firstRow;
            int firstColumn=Column(match.Groups[1].Value),lastColumn=match.Groups[3].Success?Column(match.Groups[3].Value):firstColumn;
            if(firstRow<0||lastRow<firstRow||lastRow>=sheet.Cells.Count||lastColumn<firstColumn||lastColumn>16383)throw new ArgumentException("参考范围超出工作表或起止顺序不正确。");
            long count=(long)(lastRow-firstRow+1)*(lastColumn-firstColumn+1);if(count>20000)throw new ArgumentException("单次最多加入20000个参考单元格，请缩小范围。");
            var selected=new List<Tuple<int,int>>();for(int r=firstRow;r<=lastRow;r++)for(int c=firstColumn;c<=lastColumn;c++)selected.Add(Tuple.Create(r,c));return Cells(sheet,selected);
        }
        public static string Append(string existing,string block) {
            if(String.IsNullOrWhiteSpace(block))return existing??"";if((existing??"").Contains(block))return existing;return String.IsNullOrWhiteSpace(existing)?block:existing.TrimEnd()+"\n\n"+block;
        }
    }
}
