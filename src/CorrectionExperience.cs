using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OfficeAssistant.Four {
    /// <summary>一条把纠正整理成的经验。保存后跨任务复用；停用只停提醒，不删记录。</summary>
    public sealed class CorrectionExperience {
        public string Id { get; set; }
        public string Text { get; set; }
        public string Scope { get; set; }
        public string Method { get; set; }
        public List<string> Keywords { get; set; }
        public string SourceTaskId { get; set; }
        public string SourceTaskTitle { get; set; }
        public string SourceLocation { get; set; }
        public string SourceExcerpt { get; set; }
        public string CreatedAt { get; set; }
        public bool Enabled { get; set; }
        public CorrectionExperience() {
            Id=Guid.NewGuid().ToString("N");Text="";Scope="";Method="";Keywords=new List<string>();
            SourceTaskId="";SourceTaskTitle="";SourceLocation="";SourceExcerpt="";
            CreatedAt=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");Enabled=true;
        }
    }

    /// <summary>经验单独存放在 experiences.json，不占用任务历史文件。</summary>
    public sealed class CorrectionExperienceStore {
        readonly object sync=new object();
        readonly string root;
        public CorrectionExperienceStore(string root) {
            if(String.IsNullOrWhiteSpace(root))throw new ArgumentNullException("root");
            this.root=Path.GetFullPath(root);
        }
        string FilePath { get { return Repository.Inside(root,"experiences.json"); } }
        /// <summary>文件不存在时返回空列表；文件存在但读不出来时抛异常，绝不当成空库覆盖原件。</summary>
        public List<CorrectionExperience> Load() {
            lock(sync) {
                string file=FilePath;
                if(!File.Exists(file))return new List<CorrectionExperience>();
                List<CorrectionExperience> stored=null;
                string problem=null;
                try { stored=JsonText.Read<List<CorrectionExperience>>(File.ReadAllText(file,Encoding.UTF8)); }
                catch(Exception error) { problem=error.Message; }
                if(problem!=null||stored==null)throw new InvalidDataException(
                    "经验文件无法解析，程序没有写入，原文件保持不变："+Path.GetFileName(file)
                    +"。请先备份该文件，或点“备份损坏文件并重建”后再保存。");
                var items=new List<CorrectionExperience>();
                foreach(var item in stored) {
                    if(item==null)continue;
                    Normalize(item);items.Add(item);
                }
                return items;
            }
        }
        /// <summary>给界面用：读不出来时返回 false 和中文原因，不抛异常。</summary>
        public bool TryLoad(out List<CorrectionExperience> items,out string error) {
            try { items=Load();error="";return true; }
            catch(Exception problem) { items=new List<CorrectionExperience>();error=problem.Message;return false; }
        }
        /// <summary>
        /// 用户在“备份并重建”里确认时调用：先重新读当前文件。
        /// 文件已经恢复正常就什么都不做（返回 null，stillBroken=false），绝不把好文件挪走；
        /// 仍然读不出来才改名备份（不删除）并返回备份文件名。
        /// </summary>
        public string Quarantine(out bool stillBroken) {
            lock(sync) {
                stillBroken=false;
                string file=FilePath;
                if(!File.Exists(file))return null;
                bool healthy;
                try { Load();healthy=true; }
                catch { healthy=false; }
                if(healthy)return null;
                stillBroken=true;
                string stamp=DateTime.Now.ToString("yyyyMMdd-HHmmss");
                string backup=Repository.Inside(root,"experiences.corrupt-"+stamp+".json");
                int round=1;
                while(File.Exists(backup)) { backup=Repository.Inside(root,"experiences.corrupt-"+stamp+"-"+((++round)).ToString()+".json"); }
                File.Move(file,backup);
                return Path.GetFileName(backup);
            }
        }
        public string Quarantine() { bool ignored;return Quarantine(out ignored); }
        public void Save(List<CorrectionExperience> items) {
            lock(sync) {
                var stored=new List<CorrectionExperience>();
                if(items!=null)foreach(var item in items)if(item!=null)stored.Add(item);
                Repository.WriteAtomic(FilePath,JsonText.Write(stored));
            }
        }
        public CorrectionExperience Add(CorrectionExperience item) {
            if(item==null)throw new ArgumentNullException("item");
            lock(sync) {
                if(String.IsNullOrWhiteSpace(item.Id))item.Id=Guid.NewGuid().ToString("N");
                if(String.IsNullOrWhiteSpace(item.CreatedAt))item.CreatedAt=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                if(item.Keywords==null)item.Keywords=new List<string>();
                Normalize(item);
                var items=Load();items.Add(item);Save(items);
                return item;
            }
        }
        public void SetEnabled(string id,bool enabled) {
            if(String.IsNullOrWhiteSpace(id))return;
            lock(sync) {
                var items=Load();bool changed=false;
                foreach(var item in items) {
                    if(!String.Equals(item.Id,id,StringComparison.OrdinalIgnoreCase))continue;
                    item.Enabled=enabled;changed=true;
                }
                if(changed)Save(items);
            }
        }
        public CorrectionExperience Find(string id) {
            if(String.IsNullOrWhiteSpace(id))return null;
            foreach(var item in Load())if(String.Equals(item.Id,id,StringComparison.OrdinalIgnoreCase))return item;
            return null;
        }
        static void Normalize(CorrectionExperience item) {
            if(item.Keywords==null)item.Keywords=new List<string>();
            if(item.Text==null)item.Text="";
            if(item.Scope==null)item.Scope="";
            if(item.Method==null)item.Method="";
            if(item.SourceTaskId==null)item.SourceTaskId="";
            if(item.SourceTaskTitle==null)item.SourceTaskTitle="";
            if(item.SourceLocation==null)item.SourceLocation="";
            if(item.SourceExcerpt==null)item.SourceExcerpt="";
            if(item.CreatedAt==null)item.CreatedAt="";
        }
    }

    /// <summary>成稿、匹配与追加都是本地规则，不依赖模型。</summary>
    public static class CorrectionExperienceRules {
        static readonly char[] KeywordSeparators={ ' ','\t','\r','\n','\u3000','、','，',',','；',';','|' };
        /// <summary>空格、顿号、逗号、分号分隔；去空去重，保持填写顺序。</summary>
        public static List<string> ParseKeywords(string text) {
            var words=new List<string>();
            if(String.IsNullOrEmpty(text))return words;
            foreach(string part in text.Split(KeywordSeparators)) {
                string word=part.Trim();
                if(word.Length==0)continue;
                bool seen=false;
                foreach(string existing in words)if(String.Equals(existing,word,StringComparison.OrdinalIgnoreCase)) { seen=true;break; }
                if(!seen)words.Add(word);
            }
            return words;
        }
        static string Line(string value) {
            string text=TextRules.Newlines(value).Trim();
            return text.Length==0?"未填写":text;
        }
        /// <summary>本地模板成稿，固定三段，便于展示和断言。</summary>
        public static string Draft(string correction,string scope,string method) {
            return "经验："+Line(correction)+"\n适用："+Line(scope)+"\n做法："+Line(method);
        }
        /// <summary>所有关键词都出现才算命中；没有关键词的经验不提示任何任务。</summary>
        public static bool Matches(CorrectionExperience item,string request) {
            if(item==null||item.Keywords==null||item.Keywords.Count==0)return false;
            string text=request??"";
            foreach(string keyword in item.Keywords) {
                string word=(keyword??"").Trim();
                if(word.Length==0)return false;
                if(text.IndexOf(word,StringComparison.OrdinalIgnoreCase)<0)return false;
            }
            return true;
        }
        /// <summary>只有启用中的经验参与提醒。</summary>
        public static List<CorrectionExperience> Reminders(List<CorrectionExperience> all,string request) {
            var hits=new List<CorrectionExperience>();
            if(all==null)return hits;
            foreach(var item in all) {
                if(item==null||!item.Enabled)continue;
                if(Matches(item,request))hits.Add(item);
            }
            return hits;
        }
        /// <summary>成稿第一行去掉“经验：”前缀后的摘要，超长截断。</summary>
        public static string Summary(CorrectionExperience item) {
            if(item==null)return "";
            string text=TextRules.Newlines(item.Text);
            int cut=text.IndexOf('\n');
            string first=(cut>=0?text.Substring(0,cut):text).Trim();
            if(first.StartsWith("经验：",StringComparison.Ordinal))first=first.Substring(3).Trim();
            if(first.Length==0)first=(item.Method??"").Trim();
            if(first.Length>34)first=first.Substring(0,34)+"…";
            return first;
        }
        /// <summary>采用时追加到检查要求末尾的补充要求块。</summary>
        public static string Block(CorrectionExperience item) {
            string title=Summary(item);
            if(title.Length==0)title="已保存经验";
            return "补充要求（来自经验："+title+"）："+(item==null?"":(item.Method??"")).Trim();
        }
        /// <summary>保留原文字追加；已包含同一段则不重复追加。</summary>
        public static string Append(string request,string block) {
            string text=request??"";
            string addition=(block??"").Trim();
            if(addition.Length==0)return text;
            if(text.IndexOf(addition,StringComparison.OrdinalIgnoreCase)>=0)return text;
            string head=text.TrimEnd();
            return head.Length==0?addition:head+"\n\n"+addition;
        }
    }
}
