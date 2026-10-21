using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAssistant.Four {
    public sealed class SlidePage {
        public string Title="";public List<string> Lines=new List<string>();
        public List<List<string>> Rows=new List<List<string>>();public int Image=-1;
        public bool IsCover;public double BodySize=22;
    }
    public static class SlidePlan {
        public const double Width=13.333333333,Height=7.5;
        static int ChineseNumber(string value) {
            int position=value.IndexOf('十');string digits="〇一二三四五六七八九";
            if(value=="两")return 2;if(position<0)return digits.IndexOf(value[0]);
            int tens=position==0?1:digits.IndexOf(value[0]);int ones=position==value.Length-1?0:digits.IndexOf(value[value.Length-1]);return tens*10+ones;
        }
        public static int PageCount(OfficeTask task) {
            int count=TextRules.Target(task.PageTarget,"PPT页数",30);if(count>0)return count;
            var match=Regex.Match(task.Request??"",@"(?<!每)(\d{1,2}|[一二两三四五六七八九十]{1,3})\s*(?:页|张)");
            if(match.Success) { if(!Int32.TryParse(match.Groups[1].Value,out count))count=ChineseNumber(match.Groups[1].Value);if(count<1||count>30)throw new ArgumentException("PPT页数请设为1至30。");return count; }return 0;
        }
        public static string ShortTopic(string value) { string result=Regex.Replace((value??"").Trim(),@"^\s*(?:[-*#]+|(?:第?\d+[页章节.、)）:：\s]*)|[一二三四五六七八九十]+[、.])\s*","").Trim().Trim('"','“','”');return Regex.Replace(result,@"^(?:首页|封面|第[一二三四五六七八九十\d]+页)\s*[：:]\s*",""); }
        public static List<string> FallbackTopics(string title,int count) {
            string[] labels={"主题概览","背景与概念","核心内容","重点说明","应用与注意事项","要点总结"};var values=new List<string>();
            for(int i=0;i<count;i++)values.Add(i==0&&title.Length>0&&title.Length<=28&&!Regex.IsMatch(title,@"^文本撰写\d+$")?title:i==count-1?"要点总结":i<labels.Length?labels[i]:"主题说明 "+(i+1));return values;
        }
        public static double Units(string text) { return (text??"").Sum(c=>c<=127?0.55:1); }
        public static List<string> Wrap(string text,double capacity) {
            var result=new List<string>();var line=new StringBuilder();double used=0;
            foreach(char c in text??"") { double width=c<=127?0.55:1;if(c=='\n'||(used+width>capacity&&line.Length>0)) { result.Add(line.ToString());line.Clear();used=0;if(c=='\n')continue; }line.Append(c);used+=width; }
            if(line.Length>0)result.Add(line.ToString());return result;
        }
        public static int LineCount(string text,double size,double width=12.1) { return Math.Max(1,Wrap(text,width*72/size*0.92).Count); }
        static string Clean(string value) { return Regex.Replace((value??"").Trim(),@"^\s*(?:[-*•]\s+|\d+[.、)）]\s*)",""); }
        static SlidePage NewPage(string heading,int continuation) { return new SlidePage { Title=heading+(continuation>0?"（续"+continuation+"）":"") }; }
        public static List<SlidePage> Build(OfficeTask task) {
            var pages=new List<SlidePage>();var parts=new List<List<ContentBlock>>();var current=new List<ContentBlock>();
            bool hasExplicit=TextRules.Newlines(task.Draft).Split('\n').Any(l=>l.Trim()==DocumentMarkup.PageBreak);
            foreach(var block in DocumentMarkup.Parse(task.Draft)) {
                if(block.Type=="page"||(!hasExplicit&&block.Type=="heading"&&current.Any(b=>b.Type=="text"&&!String.IsNullOrWhiteSpace(b.Text)||b.Type=="table"||b.Type=="image"))) { if(current.Count>0)parts.Add(current);current=new List<ContentBlock>();if(block.Type=="page")continue; }
                current.Add(block);
            }if(current.Count>0)parts.Add(current);
            foreach(var part in parts) {
                string title=part.FirstOrDefault(b=>b.Type=="heading")!=null?part.First(b=>b.Type=="heading").Text:task.Title;
                if(String.IsNullOrWhiteSpace(title))title="演示文稿";int continuation=0;var page=NewPage(title,0);double used=0;
                if(title.Length>64) { page.Title=title.Substring(0,30)+"…";page.Lines.Add("完整标题："+title);used=LineCount(title,22)*0.43+0.12; }
                foreach(var block in part) {
                    if(block.Type=="heading"&&block.Text==title)continue;
                    if(block.Type=="table"||block.Type=="image") {
                        if(page.Lines.Count>0) { pages.Add(page);page=NewPage(title,++continuation);used=0; }
                        if(block.Type=="image") { page.Image=block.Image;pages.Add(page);page=NewPage(title,++continuation); }
                        else {
                            int columns=block.Rows.Max(r=>r.Count);int chunkWidth=Math.Min(6,columns);
                            for(int first=0;first<columns;first+=chunkWidth) {
                                var rows=block.Rows.Select(r=>Enumerable.Range(first,Math.Min(chunkWidth,columns-first)).Select(c=>c<r.Count?r[c]:"").ToList()).ToList();
                                var header=rows[0];var group=new List<List<string>>{header};double height=TableRowHeight(header,rows[0].Count);
                                foreach(var row in rows.Skip(1)) {
                                    int max=rows[0].Count;var split=row.Select(cell=>Wrap(cell,11.9/max*72/15*0.87)).ToList();
                                    int rowLines=split.Max(lines=>Math.Max(1,lines.Count));
                                    for(int start=0;start<rowLines;start+=7) {
                                        var piece=split.Select(lines=>String.Join("\n",lines.Skip(start).Take(7))).ToList();double next=TableRowHeight(piece,max);
                                        if(group.Count>1&&height+next>4.7) { page.Rows=group;pages.Add(page);page=NewPage(title,++continuation);group=new List<List<string>>{header};height=TableRowHeight(header,max); }
                                        group.Add(piece);height+=next;
                                    }
                                }
                                if(group.Count>0) { page.Rows=group;pages.Add(page);page=NewPage(title,++continuation); }
                            }
                        }continue;
                    }
                    string text=Clean(block.Text);if(text.Length==0)continue;
                    var wrappedText=Wrap(text,12.1*72/22*0.92);
                    for(int first=0;first<wrappedText.Count;) {
                        int available=Math.Max(0,(int)Math.Floor((4.75-used-0.14)/0.43));
                        if(available<1) { pages.Add(page);page=NewPage(title,++continuation);used=0;continue; }
                        int take=Math.Min(available,wrappedText.Count-first);string segment=String.Join("",wrappedText.Skip(first).Take(take));page.Lines.Add(segment);used+=take*0.43+0.14;first+=take;
                    }
                }
                if(page.Lines.Count>0||page.Rows.Count>0||page.Image>=0)pages.Add(page);
                else if(!pages.Any()||part.Count==1)pages.Add(page);
            }
            if(pages.Count==0)pages.Add(new SlidePage { Title=task.Title });
            if(pages.Count>200)throw new ArgumentException("内容超过200张幻灯片，请拆分导出。");
            pages[0].IsCover=pages[0].Rows.Count==0&&pages[0].Image<0&&pages[0].Lines.Count<=3&&pages[0].Lines.Sum(l=>l.Length)<180;
            return pages;
        }
        public static double TableRowHeight(List<string> cells,int columns) { return Math.Max(0.42,cells.Max(c=>Math.Max(1,Wrap(c,11.9/columns*72/15*0.87).Count))*0.28+0.12); }
    }
}
