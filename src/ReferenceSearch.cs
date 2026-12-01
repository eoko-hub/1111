using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAssistant.Four {
    /// <summary>一条已采用的学习库片段，随任务保存，重开任务可核对原文与位置。</summary>
    public sealed class ReferencePick {
        public string Id; public string NoteId; public string NoteTitle;
        public string Location; public string Text; public string ConfirmedAt;
        public ReferencePick() { Id=Guid.NewGuid().ToString("N");NoteId="";NoteTitle="";Location="";Text="";ConfirmedAt=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"); }
    }
    /// <summary>一条检索结果，尚未采用；浏览不改变任务上的任何依据。</summary>
    public sealed class ReferenceHit {
        public string NoteId; public string NoteTitle; public string Location;
        public string Text; public int Score; public string Matched;
        public ReferenceHit() { NoteId="";NoteTitle="";Location="";Text="";Matched=""; }
    }
    public sealed class ReferenceSearchResult {
        public List<ReferenceHit> Hits = new List<ReferenceHit>();
        /// <summary>本次实际命中的合并词（去重、按首次出现顺序），不含候选窗口碎片。</summary>
        public List<string> Terms = new List<string>();
        public string Message = "";
        public bool Empty { get { return Hits.Count==0; } }
    }
    /// <summary>
    /// 本地字面检索，不调用模型、不改写原文。
    /// 1 切词：按中英文/数字连续串切开，标点与空白都是分隔符，所以窗口不会跨标点；
    ///   长度 ≤ 4 的连续串整串入词；长度 &gt; 4 的串按 4 字窗口、步长 1 取全部窗口；整串等于停用词时去掉。
    /// 2 扩展：每个命中窗口在要求串和资料行里同时向左/右逐字扩成最长的公共子串。
    /// 3 合并：同一行里重叠、或间隔 ≤ 2 个字且间隔不是句末标点的命中并成一段；
    ///   合并后这一段按原文整段字数计分（含两处命中之间的连接词），得分 = 一行内各命中段的字数之和。
    /// 4 排序与阈值：得分降序、同分按资料顺序与行序；只保留得分 ≥ 最高分一半的条目，最多 5 条。
    /// </summary>
    public static class ReferenceSearch {
        const int WindowSize=4;
        const int MergeGap=2;
        const int MaximumHits=5;
        const int MaximumCandidates=200;
        public const string EmptyRequestMessage="请先填写检查要求，再找参考资料。";
        public const string EmptyLibraryMessage="学习库里还没有资料，请先在“学习库”添加。";
        public const string NoMatchMessage="没有找到与当前检查要求相关的段落。";
        public const string DuplicateMessage="该片段已采用。";
        public const string NoTermsMessage="未提取到可用的检索词。";
        static readonly HashSet<string> StopWords=new HashSet<string>(new[]{"检查","是否","本次","我们","这个","请","的","了","和","与","是","有","在","一下","核对"});

        sealed class Block {
            public string NoteId; public string NoteTitle; public string Location; public string Text;
            public int NoteOrder; public int LineOrder;
        }
        sealed class Segment { public int Start; public int End; public List<string> Words=new List<string>(); }
        sealed class Ranked { public Block Block; public int Score; public List<string> Words=new List<string>(); }

        public static ReferenceSearchResult Run(string request,List<LearningNote> notes) {
            var result=new ReferenceSearchResult();
            string text=TextRules.Newlines(request??"");
            if(String.IsNullOrWhiteSpace(text)) { result.Message=EmptyRequestMessage;return result; }
            var terms=Terms(text);
            if(notes==null||notes.Count==0) { result.Message=EmptyLibraryMessage;return result; }
            var ranked=new List<Ranked>();
            foreach(var block in Split(notes)) {
                var segments=Segments(text,block.Text,terms);
                if(segments.Count==0)continue;
                var item=new Ranked { Block=block };
                foreach(var segment in segments) {
                    item.Score+=segment.End-segment.Start;
                    foreach(string word in segment.Words)if(!item.Words.Contains(word))item.Words.Add(word);
                }
                ranked.Add(item);
            }
            if(ranked.Count==0) { result.Message=NoMatchMessage;return result; }
            ranked.Sort(delegate(Ranked left,Ranked right) {
                if(left.Score!=right.Score)return right.Score.CompareTo(left.Score);
                if(left.Block.NoteOrder!=right.Block.NoteOrder)return left.Block.NoteOrder.CompareTo(right.Block.NoteOrder);
                return left.Block.LineOrder.CompareTo(right.Block.LineOrder);
            });
            int best=ranked[0].Score;
            foreach(var item in ranked) {
                if(item.Score*2<best)continue;
                if(result.Hits.Count>=MaximumHits)break;
                result.Hits.Add(new ReferenceHit {
                    NoteId=item.Block.NoteId,NoteTitle=item.Block.NoteTitle,Location=item.Block.Location,
                    Text=item.Block.Text,Score=item.Score,Matched=String.Join("、",item.Words.ToArray())
                });
                foreach(string word in item.Words)if(!result.Terms.Contains(word))result.Terms.Add(word);
            }
            if(result.Hits.Count==0)result.Message=NoMatchMessage;
            return result;
        }

        /// <summary>候选检索词：长度 ≤ 4 的连续串整串入词，更长的串按 4 字窗口、步长 1 取窗口。</summary>
        public static List<string> Terms(string request) {
            var terms=new List<string>();var current=new StringBuilder();
            foreach(char character in TextRules.Newlines(request??"")) {
                if(Char.IsLetterOrDigit(character)) { current.Append(character);continue; }
                AddRun(terms,current.ToString());current.Length=0;
            }
            AddRun(terms,current.ToString());
            return terms;
        }
        static void AddRun(List<string> terms,string run) {
            if(run.Length==0)return;
            if(run.Length<=WindowSize) {
                if(!StopWords.Contains(run)&&!terms.Contains(run))terms.Add(run);
                return;
            }
            for(int start=0;start+WindowSize<=run.Length;start++) {
                string window=run.Substring(start,WindowSize);
                if(StopWords.Contains(window))continue;
                if(!terms.Contains(window))terms.Add(window);
            }
        }

        /// <summary>资料按行切块；形如“段N：内容”的行记作第N段，其余行记作第N行，原文不改写。</summary>
        static List<Block> Split(List<LearningNote> notes) {
            var result=new List<Block>();
            for(int order=0;order<notes.Count;order++) {
                var note=notes[order];if(note==null)continue;
                string[] lines=TextRules.Newlines(note.Text??"").Split('\n');
                string title=String.IsNullOrWhiteSpace(note.Title)?"未命名资料":note.Title;
                for(int index=0;index<lines.Length;index++) {
                    string line=lines[index];if(String.IsNullOrWhiteSpace(line))continue;
                    var match=Regex.Match(line,@"^\s*段\s*(\d+)\s*[：:]");
                    result.Add(new Block {
                        NoteId=note.Id??"",NoteTitle=title,
                        Location=match.Success?"第"+match.Groups[1].Value+"段":"第"+(index+1)+"行",
                        Text=line,NoteOrder=order,LineOrder=index
                    });
                }
            }
            return result;
        }

        /// <summary>把每个命中窗口双向扩展成最长公共子串，再把重叠或相邻的命中并成一段。</summary>
        static List<Segment> Segments(string request,string block,List<string> terms) {
            var candidates=new List<Segment>();
            foreach(string term in terms) {
                if(term.Length>block.Length||term.Length>request.Length)continue;
                foreach(int blockIndex in Occurrences(block,term)) {
                    foreach(int requestIndex in Occurrences(request,term)) {
                        int start=blockIndex,left=requestIndex,end=blockIndex+term.Length,right=requestIndex+term.Length;
                        while(start>0&&left>0&&block[start-1]==request[left-1]) { start--;left--; }
                        while(end<block.Length&&right<request.Length&&block[end]==request[right]) { end++;right++; }
                        if(!Duplicated(candidates,start,end))
                            candidates.Add(new Segment { Start=start,End=end,Words=new List<string> { Word(block.Substring(start,end-start)) } });
                        if(candidates.Count>=MaximumCandidates)break;
                    }
                    if(candidates.Count>=MaximumCandidates)break;
                }
                if(candidates.Count>=MaximumCandidates)break;
            }
            var merged=new List<Segment>();
            foreach(var item in candidates.OrderBy(segment=>segment.Start).ThenBy(segment=>segment.End)) {
                if(merged.Count>0) {
                    var last=merged[merged.Count-1];
                    int space=item.Start-last.End;
                    if(item.Start<last.End||(space<=MergeGap&&Bridging(block,last.End,item.Start))) {
                        if(item.End>last.End)last.End=item.End;
                        foreach(string word in item.Words)if(!last.Words.Contains(word))last.Words.Add(word);
                        continue;
                    }
                }
                merged.Add(new Segment { Start=item.Start,End=item.End,Words=new List<string>(item.Words) });
            }
            return merged;
        }
        static bool Duplicated(List<Segment> segments,int start,int end) {
            foreach(var segment in segments)if(segment.Start==start&&segment.End==end)return true;
            return false;
        }
        /// <summary>去掉合并词两端多余的单字连接词，让检索词能直接读；词本身仍是两侧原文的真实子串。</summary>
        static string Word(string value) {
            int start=0,end=value.Length;
            while(start<end-1&&"与和的及并".IndexOf(value[start])>=0)start++;
            while(end>start+1&&"与和的及并".IndexOf(value[end-1])>=0)end--;
            return value.Substring(start,end-start);
        }
        static bool Bridging(string block,int start,int end) {
            for(int index=start;index<end;index++)if("。！？；!?;".IndexOf(block[index])>=0)return false;
            return true;
        }
        static IEnumerable<int> Occurrences(string text,string term) {
            int index=text.IndexOf(term,StringComparison.Ordinal);
            while(index>=0) { yield return index;index=text.IndexOf(term,index+1,StringComparison.Ordinal); }
        }

        /// <summary>已采用片段按批进入参考上下文；空列表返回空列表，不抛异常（兼容旧快照）。</summary>
        public static List<string> Blocks(OfficeTask task) {
            var result=new List<string>();
            if(task==null||task.ReferencePicks==null)return result;
            foreach(var pick in task.ReferencePicks) {
                if(pick==null||String.IsNullOrWhiteSpace(pick.Text))continue;
                string title=String.IsNullOrWhiteSpace(pick.NoteTitle)?"未命名资料":pick.NoteTitle;
                string location=String.IsNullOrWhiteSpace(pick.Location)?"位置未知":pick.Location;
                result.Add("【学习库资料："+title+"；位置："+location+"；片段】\n"+pick.Text);
            }
            return result;
        }
        public static List<string> Batches(OfficeTask task) { return Blocks(task); }

        public static bool Contains(OfficeTask task,string noteId,string location,string text) {
            if(task==null||task.ReferencePicks==null)return false;
            foreach(var pick in task.ReferencePicks) {
                if(pick==null)continue;
                if(!String.Equals(pick.NoteId??"",noteId??"",StringComparison.Ordinal))continue;
                if(String.Equals(pick.Location??"",location??"",StringComparison.Ordinal))return true;
                if(String.Equals(pick.Text??"",text??"",StringComparison.Ordinal))return true;
            }
            return false;
        }
        /// <summary>采用一条命中；同一段原文只保留一条，重复采用返回 false。</summary>
        public static bool Adopt(OfficeTask task,ReferenceHit hit) {
            if(task==null||hit==null)return false;
            if(task.ReferencePicks==null)task.ReferencePicks=new List<ReferencePick>();
            if(Contains(task,hit.NoteId,hit.Location,hit.Text))return false;
            task.ReferencePicks.Add(new ReferencePick {
                NoteId=hit.NoteId??"",NoteTitle=hit.NoteTitle??"",Location=hit.Location??"",Text=hit.Text??""
            });
            return true;
        }
        public static bool Revoke(OfficeTask task,ReferencePick pick) {
            if(task==null||pick==null||task.ReferencePicks==null)return false;
            return task.ReferencePicks.Remove(pick);
        }
    }
}
