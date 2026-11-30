using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace OfficeAssistant.Four {
    public static class ReviewContext {
        public const int MaximumCalls=256;
        public const string DecisionInstructions="【业务判断准则】逐条匹配记录按用户给定的业务约束给出判断：符合、不符合、无法核验。匹配成功不代表业务符合，完成检查也不代表记录通过。违反用户指定的金额上限、日期先后等约束时必须判不符合，列明违规及差额；不能写成符合‘检查是否超支’的要求，也不能在已经发现违规后写‘不一致点：无’或‘无异常’。没有业务约束时只陈述可核验事实，不自行设定标准。\n";
        // Keep source positions and repeat the actual first row in every table
        // fragment. Never summarize comparison values before checking them.
        public static List<string> Segments(Attachment file) {
            if(file.Sheets.Count==0)return TextRules.Pieces(file.PlainText,3000);
            var result=new List<string>();
            foreach(var sheet in file.Sheets) {
                if(sheet.Cells.Count==0)continue;
                string first=String.Join(" | ",sheet.Cells[0].Select((value,column)=>DocumentInput.ColumnName(column)+"1="+value));
                string prefix="工作表："+sheet.Title+"\n原表第1行（供理解列含义，不预设主键或唯一性）："+first+"\n";
                if(prefix.Length>1000)throw new InvalidDataException("工作表“"+sheet.Title+"”首行过长，请提取本次核对所需的列，或改用Python任务处理完整表格。");
                var current=new StringBuilder(prefix);int capacity=2900-prefix.Length;
                for(int row=0;row<sheet.Cells.Count;row++) {
                    string value="原表第"+(row+1)+"行："+String.Join(" | ",sheet.Cells[row].Select((cell,column)=>sheet.Title+"!"+DocumentInput.ColumnName(column)+(row+1)+"="+cell));
                    if(value.Length<=capacity) {
                        if(current.Length>prefix.Length&&current.Length+value.Length+1>2900) { result.Add(current.ToString());current=new StringBuilder(prefix); }
                        current.AppendLine(value);
                    } else {
                        if(current.Length>prefix.Length) { result.Add(current.ToString());current=new StringBuilder(prefix); }
                        var pieces=TextRules.Pieces(value,Math.Max(500,capacity-240));
                        for(int part=0;part<pieces.Count;part++)result.Add(prefix+"原表第"+(row+1)+"行续片"+(part+1)+"/"+pieces.Count+"（属于同一行，不是新增记录）；首列定位值："+TextRules.Shorten(sheet.Cells[row].FirstOrDefault()??"",100)+"\n"+pieces[part]);
                    }
                }
                if(current.Length>prefix.Length)result.Add(current.ToString());
            }
            if(result.Count==0)throw new InvalidDataException("表格没有可核对的记录："+file.Name);
            return result;
        }
        public static List<string> Evidence(OfficeTask task,Attachment target,IDictionary<string,List<string>> cache=null) {
            var sources=ReferenceTools.Batches(task).Where(s=>!String.IsNullOrWhiteSpace(s)).ToList();
            foreach(var file in task.Attachments.Where(a=>a.IncludeInCheck&&!a.UseAsReference&&a.Id!=target.Id)) {
                List<string> segments;
                if(cache==null||!cache.TryGetValue(file.Id,out segments))segments=Segments(file);
                for(int index=0;index<segments.Count;index++)sources.Add("【联合核对文件："+file.Name+"；范围：完整检查数据；片段："+(index+1)+"/"+segments.Count+"；用途：按用户要求关联其他文件，不自动视为标准】\n"+segments[index]);
            }
            var batches=new List<string>();var current=new StringBuilder();
            foreach(string source in sources) {
                if(current.Length>0&&current.Length+source.Length+2>3800) { batches.Add(current.ToString());current.Clear(); }
                current.AppendLine(source);current.AppendLine();
            }
            if(current.Length>0)batches.Add(current.ToString());
            if(batches.Count>24)throw new InvalidDataException("跨文件对照资料较多，请缩小本次文件范围，或把依据文件设为参考并选择相关记录；也可使用Python任务核对完整数据。本次尚未开始模型检查，没有截断原始记录。");
            if(batches.Count==0)batches.Add("");return batches;
        }
    }
}
