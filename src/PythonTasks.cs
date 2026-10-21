using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

namespace OfficeAssistant.Four {
    public sealed class PythonTasks {
        readonly Installation installation;readonly Repository repository;
        public PythonTasks(Installation app,Repository data) { installation=app;repository=data; }
        public static string Extract(string value) {
            string source=TextRules.Newlines(value).Trim();int fence=source.IndexOf("```",StringComparison.Ordinal);
            if(fence>=0) { int line=source.IndexOf('\n',fence);if(line<0)return "";int end=source.IndexOf("```",line+1,StringComparison.Ordinal);return (end<0?source.Substring(line+1):source.Substring(line+1,end-line-1)).Trim(); }return source;
        }
        public static string Snapshot(OfficeTask task,bool sample) {
            return JsonText.Write(task.Attachments.Select(a=>new { name=a.Name,reference=a.UseAsReference,check=a.IncludeInCheck,selection=a.ReferenceExcerpt,reference_role=a.ReferenceRole,reference_notes=a.ReferenceNotes,reference_text=a.UseAsReference?(sample?TextRules.Shorten(ReferenceTools.Effective(a),1500):ReferenceTools.Effective(a)):"",text=ReferenceOnlySelection(a)?ReferenceTools.Effective(a):sample?TextRules.Shorten(a.PlainText,900):a.PlainText,sheets=SnapshotSheets(a,sample) }).ToArray());
        }
        static bool ReferenceOnlySelection(Attachment file) { return file.UseAsReference&&!file.IncludeInCheck&&!String.IsNullOrWhiteSpace(file.ReferenceExcerpt); }
        static IEnumerable<WorkbookSheet> SnapshotSheets(Attachment file,bool sample) { return ReferenceOnlySelection(file)?Enumerable.Empty<WorkbookSheet>():file.Sheets.Select(sheet=>new WorkbookSheet { Title=sheet.Title,Cells=sample?sheet.Cells.Take(8).ToList():sheet.Cells,Formulas=sheet.Formulas }); }
        public static bool EveryRow(string request) { return System.Text.RegularExpressions.Regex.IsMatch(request??"","逐条|逐行|每条|每行|全部记录|所有记录"); }
        public string PrepareRows(string code,CancellationToken cancel) {
            string folder=Repository.Inside(repository.Temp,"row-task-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(folder);
            try { string input=Path.Combine(folder,"input.py"),output=Path.Combine(folder,"prepared.py");File.WriteAllText(input,code,new UTF8Encoding(false));string result=new ComponentRunner(repository).Execute(installation.Runtime("python/python.exe"),"-I -X utf8 -B "+ComponentRunner.Argument(installation.Runtime("tasks/prepare_row_task.py"))+" "+ComponentRunner.Argument(input)+" "+ComponentRunner.Argument(output),folder,30,cancel).Trim();if(result!="OK"||!File.Exists(output))throw new InvalidDataException(result);return File.ReadAllText(output,Encoding.UTF8); }
            finally { repository.CleanTemporary(folder); }
        }
        public string Validate(string code,CancellationToken cancel,bool everyRow=false) {
            if(String.IsNullOrWhiteSpace(code))return "代码为空。";string scratch=Repository.Inside(repository.Temp,"python-check-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(scratch);
            try { string source=Path.Combine(scratch,"candidate.py");File.WriteAllText(source,TextRules.Newlines(code),new UTF8Encoding(false));string python=installation.Runtime("python/python.exe"),checker=installation.Runtime("tasks/check_python.py");string result=new ComponentRunner(repository).Execute(python,"-I -X utf8 -B "+ComponentRunner.Argument(checker)+" "+ComponentRunner.Argument(source)+" "+(everyRow?"every-row":"general"),scratch,30,cancel).Trim();return result=="OK"?"":result; }
            finally { repository.CleanTemporary(scratch); }
        }
        public void Export(OfficeTask task,string destination) {
            string error=Validate(task.Python,CancellationToken.None,EveryRow(task.Request));if(error.Length>0)throw new InvalidDataException("代码未通过校验，请把以下错误填入报错区继续修订：\n"+error);
            string header="# -*- coding: utf-8 -*-\n# OfficeAssistant4 data snapshot. Review the complete code before running.\n# Syntax validation is not a security sandbox or a correctness guarantee.\nimport json\nDATA = json.loads("+JsonText.Write(Snapshot(task,false))+")\n\n";
            Repository.WriteAtomic(destination,header+TextRules.Newlines(task.Python));
            string python=installation.Runtime("python/python.exe"),entry=installation.Runtime("tasks/run_reviewed_task.py");if(destination.Contains("%")||python.Contains("%"))return;
            File.WriteAllText(Path.ChangeExtension(destination,".cmd"),"@echo off\r\nchcp 65001 >nul\r\nsetlocal\r\n\""+python+"\" -I -X utf8 -B \""+entry+"\" \"%~dpn0.py\"\r\npause\r\n",new UTF8Encoding(false));
        }
    }
}
