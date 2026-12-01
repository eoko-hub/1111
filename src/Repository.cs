using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace OfficeAssistant.Four {
    public static class JsonText {
        static JavaScriptSerializer Serializer() { return new JavaScriptSerializer { MaxJsonLength=64*1024*1024,RecursionLimit=100 }; }
        public static string Write(object value) { return Serializer().Serialize(value); }
        public static T Read<T>(string text) { return Serializer().Deserialize<T>(text); }
        public static T Copy<T>(T value) { return Read<T>(Write(value)); }
    }
    public sealed class Repository {
        readonly object sync=new object();readonly Dictionary<string,HistoryRow> historyIndex=new Dictionary<string,HistoryRow>();bool historyLoaded;
        public string Root { get; private set; }
        public string Temp { get { string p=Path.Combine(Root,"temp");Directory.CreateDirectory(p);return p; } }
        public Repository(string root) { Root=Path.GetFullPath(root);Directory.CreateDirectory(Root); }
        public void CleanTemporary(string directory) {
            string prefix=Path.GetFullPath(Temp).TrimEnd('\\')+"\\",target=Path.GetFullPath(directory);
            if(!target.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))throw new InvalidDataException("清理目标不在本次临时目录内。");
            for(int retry=0;retry<4;retry++) {
                try { if(!Directory.Exists(target))return;foreach(string file in Directory.GetFiles(target,"*",SearchOption.AllDirectories))File.SetAttributes(file,FileAttributes.Normal);Directory.Delete(target,true);return; }
                catch(IOException) { }catch(UnauthorizedAccessException) { }
                if(retry<3)System.Threading.Thread.Sleep(150);
            }
            // A component may briefly retain its own lock. Preserve the operation result;
            // all leftovers are confined to this application's temporary directory.
        }
        public static string Inside(string root,string relative) {
            if(String.IsNullOrWhiteSpace(relative)||Path.IsPathRooted(relative))throw new InvalidDataException("目录内文件名无效。");
            string prefix=Path.GetFullPath(root).TrimEnd('\\','/')+Path.DirectorySeparatorChar;
            string result=Path.GetFullPath(Path.Combine(prefix,relative));
            if(!result.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))throw new InvalidDataException("文件路径超出目标目录。");return result;
        }
        public static string CheckId(string id) { Guid parsed;if(!Guid.TryParseExact(id,"N",out parsed))throw new InvalidDataException("任务编号无效。");return id; }
        public static void WriteAtomic(string file,string text) {
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(file)));string temp=file+"."+Guid.NewGuid().ToString("N")+".tmp";
            try { File.WriteAllText(temp,text,new UTF8Encoding(true));if(File.Exists(file))File.Replace(temp,file,null);else File.Move(temp,file); }
            finally { if(File.Exists(temp))File.Delete(temp); }
        }
        string TaskFile(string id) { return Inside(Root,"history/"+CheckId(id)+".json"); }
        public OfficeTask NewTask(string feature) { return NewTask(feature,"DOCX"); }
        public OfficeTask NewTask(string feature,string format) {
            lock(sync) {
                string path=Inside(Root,"counters.json");var numbers=File.Exists(path)?JsonText.Read<Dictionary<string,int>>(File.ReadAllText(path,Encoding.UTF8)):new Dictionary<string,int>();int count;numbers.TryGetValue(feature,out count);
                foreach(var row in History().Where(r=>r.Feature==feature)) { var match=Regex.Match(row.Title??"","^"+Regex.Escape(feature)+@"(\d+)$");int used;if(match.Success&&Int32.TryParse(match.Groups[1].Value,out used))count=Math.Max(count,used); }
                numbers[feature]=checked(count+1);WriteAtomic(path,JsonText.Write(numbers));var task=new OfficeTask { Feature=feature,Title=feature+numbers[feature],Format=format };Save(task);return task;
            }
        }
        public void Save(OfficeTask task) {
            lock(sync) {
                Validate(task);string file=TaskFile(task.Id);string text=JsonText.Write(task);WriteAtomic(file,text);
                var row=new HistoryRow { Id=task.Id,Feature=task.Feature,Title=task.Title,Updated=String.IsNullOrEmpty(task.ModelStartedAt)?task.CreatedAt:task.ModelStartedAt,State=task.Events.Count==0?"草稿":task.Events.Last().Status,Steps=task.Events.Count,Bytes=Encoding.UTF8.GetByteCount(text) };
                WriteAtomic(Inside(Root,"index/"+task.Id+".json"),JsonText.Write(row));EnsureIndex();historyIndex[row.Id]=row;
            }
        }
        static void Validate(OfficeTask task) {
            if(task==null)throw new InvalidDataException("任务为空。");CheckId(task.Id);
            if(task.Attachments==null||task.Events==null||task.LearningIds==null||task.ImageNames==null)throw new InvalidDataException("任务结构不完整。");
            if(task.Attachments.Any(a=>a==null||a.PlainText==null||a.Sheets==null))throw new InvalidDataException("任务附件结构不完整。");
            foreach(string name in task.ImageNames)if(Path.GetFileName(name)!=name||name.Contains(".."))throw new InvalidDataException("图片文件名无效。");
        }
        public OfficeTask Load(string id) { lock(sync) { var task=JsonText.Read<OfficeTask>(File.ReadAllText(TaskFile(id),Encoding.UTF8));Validate(task);return task; } }
        void EnsureIndex() {
            if(historyLoaded)return;
            string folder=Inside(Root,"index");Directory.CreateDirectory(folder);
            foreach(string file in Directory.GetFiles(folder,"*.json")) {
                string id=Path.GetFileNameWithoutExtension(file);
                try { var row=JsonText.Read<HistoryRow>(File.ReadAllText(file,Encoding.UTF8));CheckId(row.Id);historyIndex[row.Id]=row; }
                catch { historyIndex[id]=new HistoryRow{Id=id,Title="历史索引损坏",State="损坏",Updated=""}; }
            }
            historyLoaded=true;
        }
        public List<HistoryRow> History() { lock(sync) { EnsureIndex();return historyIndex.Values.OrderByDescending(r=>r.Updated).ToList(); } }
        public void Record(OfficeTask task,string action,string input,string output,string status) { task.Events.Add(new TaskEvent { Action=action,Input=input??"",Output=output??"",Status=status });Save(task); }
        public void ModelBeginning(OfficeTask task) { task.ModelStartedAt=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");Save(task); }
        public void Delete(string id) {
            lock(sync) { foreach(string file in new[]{TaskFile(id),Inside(Root,"index/"+CheckId(id)+".json")})if(File.Exists(file))File.Delete(file);string folder=Inside(Root,"assets/"+CheckId(id));if(Directory.Exists(folder))Directory.Delete(folder,true);EnsureIndex();historyIndex.Remove(id); }
        }
        public string AssetFile(OfficeTask task,string name) { CheckId(task.Id);return Inside(Root,"assets/"+task.Id+"/"+name); }
        public string AddImage(OfficeTask task,string source) {
            using(var image=System.Drawing.Image.FromFile(source)) {
                if(image.Width>16000||image.Height>16000)throw new InvalidDataException("图片尺寸过大。");
                string name=Guid.NewGuid().ToString("N")+".png",path=AssetFile(task,name);Directory.CreateDirectory(Path.GetDirectoryName(path));image.Save(path,System.Drawing.Imaging.ImageFormat.Png);task.ImageNames.Add(name);Save(task);return name;
            }
        }
        public List<LearningNote> Learning() { lock(sync) { string file=Inside(Root,"learning.json");return File.Exists(file)?JsonText.Read<List<LearningNote>>(File.ReadAllText(file,Encoding.UTF8)):new List<LearningNote>(); } }
        public void SaveLearning(List<LearningNote> notes) { lock(sync)WriteAtomic(Inside(Root,"learning.json"),JsonText.Write(notes)); }
        public List<PolishSolution> PolishSolutions() { lock(sync) { string file=Inside(Root,"polish-solutions.json");if(!File.Exists(file))return new List<PolishSolution>();var rows=JsonText.Read<List<PolishSolution>>(File.ReadAllText(file,Encoding.UTF8));if(rows==null||rows.Any(s=>s==null||String.IsNullOrWhiteSpace(s.Id)||String.IsNullOrWhiteSpace(s.Name)||String.IsNullOrWhiteSpace(s.Rules)||s.Name.Length>80||s.Rules.Length>2000))throw new InvalidDataException("润色方案数据无效；原文件已保留，请检查或备份后修复。");return rows; } }
        public List<PolishSolution> SafePolishSolutions(out string error) { try { error="";return PolishSolutions(); }catch(Exception ex){error=ex.Message;return new List<PolishSolution>();} }
        public void SavePolishSolution(PolishSolution solution) { if(solution==null||String.IsNullOrWhiteSpace(solution.Name)||String.IsNullOrWhiteSpace(solution.Rules))throw new InvalidDataException("请填写方案名称和润色规则。");if(solution.Name.Length>80||solution.Rules.Length>2000)throw new InvalidDataException("方案名称限80字，规则限2000字。");lock(sync) { var rows=PolishSolutions();var existing=rows.FirstOrDefault(s=>s.Id==solution.Id);if(existing==null)rows.Add(solution);else { existing.Name=solution.Name;existing.Rules=solution.Rules; }WriteAtomic(Inside(Root,"polish-solutions.json"),JsonText.Write(rows)); } }
        public List<StylePreference> StylePreferences() { lock(sync) { string file=Inside(Root,"style-preferences.json");if(!File.Exists(file))return new List<StylePreference>();var rows=JsonText.Read<List<StylePreference>>(File.ReadAllText(file,Encoding.UTF8));if(rows==null||rows.Any(s=>s==null||String.IsNullOrWhiteSpace(s.Id)||String.IsNullOrWhiteSpace(s.Name)||String.IsNullOrWhiteSpace(s.DocumentType)||String.IsNullOrWhiteSpace(s.Rules)||s.Name.Length>80||s.DocumentType.Length>80||s.Rules.Length>1200||((s.Excerpt??"").Length>500)))throw new InvalidDataException("风格偏好数据无效；原文件已保留，请检查或备份后修复。");return rows; } }
        public List<StylePreference> SafeStylePreferences(out string error) { try { error="";return StylePreferences(); }catch(Exception ex){error=ex.Message;return new List<StylePreference>();} }
        public void SaveStylePreference(StylePreference preference) { if(preference==null||String.IsNullOrWhiteSpace(preference.Name)||String.IsNullOrWhiteSpace(preference.DocumentType)||String.IsNullOrWhiteSpace(preference.Rules))throw new InvalidDataException("请填写风格名称、文档类型和规则。");if(preference.Name.Length>80||preference.DocumentType.Length>80||preference.Rules.Length>1200||(preference.Excerpt??"").Length>500)throw new InvalidDataException("风格名称和类型限80字，规则限1200字，示例限500字。");lock(sync) { var rows=StylePreferences();var existing=rows.FirstOrDefault(s=>s.Id==preference.Id);if(existing==null)rows.Add(preference);else { existing.Name=preference.Name;existing.DocumentType=preference.DocumentType;existing.Rules=preference.Rules;existing.Excerpt=preference.Excerpt??""; }WriteAtomic(Inside(Root,"style-preferences.json"),JsonText.Write(rows)); } }
        public UserOptions Options() { string file=Inside(Root,"preferences.json");return File.Exists(file)?JsonText.Read<UserOptions>(File.ReadAllText(file,Encoding.UTF8)):new UserOptions(); }
        public void SaveOptions(UserOptions options) { WriteAtomic(Inside(Root,"preferences.json"),JsonText.Write(options)); }
        public void ExportHistory(IEnumerable<string> ids,string destination) {
            string temporary=destination+"."+Guid.NewGuid().ToString("N")+".tmp";
            try { using(var zip=ZipFile.Open(temporary,ZipArchiveMode.Create))foreach(string id in ids.Distinct()) { var task=Load(id);var entry=zip.CreateEntry("tasks/"+task.Id+".json");using(var writer=new StreamWriter(entry.Open(),Encoding.UTF8))writer.Write(JsonText.Write(task));foreach(string name in task.ImageNames)zip.CreateEntryFromFile(AssetFile(task,name),"assets/"+task.Id+"/"+name); }if(File.Exists(destination))File.Replace(temporary,destination,null);else File.Move(temporary,destination); }
            finally { if(File.Exists(temporary))File.Delete(temporary); }
        }
        public int ImportHistory(string source) {
            var tasks=new List<OfficeTask>();var created=new List<string>();
            using(var zip=ZipFile.OpenRead(source)) {
                var entries=zip.Entries.Where(e=>e.FullName.StartsWith("tasks/",StringComparison.Ordinal)&&e.FullName.EndsWith(".json",StringComparison.Ordinal)).ToList();
                if(entries.Count==0||entries.Count>500)throw new InvalidDataException("请选择第四版历史导出包，单次不超过500项。");long budget=0;
                foreach(var entry in entries) { if(entry.Length>32*1024*1024)throw new InvalidDataException("历史任务过大。");OfficeTask task;using(var reader=new StreamReader(entry.Open(),Encoding.UTF8))task=JsonText.Read<OfficeTask>(reader.ReadToEnd());Validate(task);budget+=entry.Length;foreach(string name in task.ImageNames){var image=zip.GetEntry("assets/"+task.Id+"/"+name);if(image==null||image.Length>20*1024*1024)throw new InvalidDataException("历史图片缺失或过大。");budget+=image.Length;}if(budget>256L*1024*1024)throw new InvalidDataException("历史包解压内容超过256MB，请分批导入。");tasks.Add(task); }
                try { foreach(var task in tasks) { string old=task.Id;task.Id=Guid.NewGuid().ToString("N");created.Add(task.Id);foreach(string name in task.ImageNames) { string file=AssetFile(task,name);Directory.CreateDirectory(Path.GetDirectoryName(file));zip.GetEntry("assets/"+old+"/"+name).ExtractToFile(file); }Save(task); } }
                catch { foreach(string id in created)Delete(id);throw; }
            }return tasks.Count;
        }
    }
}
