using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using OfficeAssistant.Four;

sealed class StyleFake : ITextModel {
    public readonly List<string> Prompts=new List<string>();
    public string Complete(string prompt,int tokens,CancellationToken cancel) { cancel.ThrowIfCancellationRequested();Prompts.Add(prompt);if(prompt.Contains("RULES:"))return "RULES:\nUse short, direct sentences.\nEXCERPT:\nA fabricated sample that is not in the source.";if(prompt.Contains("仅输出本段润色结果"))return "润色后的短句。";return prompt.Contains("撰写任务规划")?"唯一主题":"简洁清晰的正文。"; }
}
static class StylePreferencesTest {
    static int count;
    static void Check(bool value,string text) { if(!value)throw new Exception("FAIL "+text);count++;Console.WriteLine("PASS "+text); }
    static void Main(string[] args) { try { Run(args); }catch(Exception error){Console.Error.WriteLine(error);Environment.ExitCode=1;} }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);var repo=new Repository(Path.Combine(root,"data"));var app=new Installation(Path.GetFullPath(args[1]));var fake=new StyleFake();var logic=new TaskLogic(repo,app,fake,m=>{});var token=CancellationToken.None;
        var sample=new LearningNote { Title="Brief A",Text="The first sample. A named institution and 2024 date." };var unused=new LearningNote { Title="Unselected",Text="Never send this corpus entry." };
        var preference=logic.SuggestStylePreference("Brief style","brief",new List<LearningNote>{sample},token);
        Check(preference.Rules.Contains("short")&&fake.Prompts[0].Contains("Brief A")&&fake.Prompts[0].Contains("brief")&&!fake.Prompts[0].Contains(unused.Text),"style extraction uses only explicitly selected examples");
        Check(preference.Excerpt=="","fabricated style examples are discarded unless they are literal source spans");
        repo.SaveStylePreference(preference);repo.SavePolishSolution(new PolishSolution { Name="Reusable",Rules="Prefer concise paragraphs." });
        var task=new OfficeTask { Feature="文本撰写",Title="New document",Request="Write a short note",StylePreferenceId=preference.Id,StylePreferenceType=preference.DocumentType,StylePreferenceRules=preference.Rules,StylePreferenceExcerpt=preference.Excerpt };
        repo.Save(task);var loaded=new Repository(repo.Root).Load(task.Id);
        Check(loaded.StylePreferenceId==preference.Id&&loaded.StylePreferenceRules==preference.Rules&&new Repository(repo.Root).StylePreferences().Single().Id==preference.Id&&new Repository(repo.Root).PolishSolutions().Single().Rules=="Prefer concise paragraphs.","task snapshots and saved preference/solution survive reload");
        fake.Prompts.Clear();logic.Write(loaded,token);
        Check(fake.Prompts.All(p=>p.Contains(preference.Rules))&&!fake.Prompts.Any(p=>p.Contains("named institution")),"writing prompts apply bounded style guidance separately from factual materials");
        fake.Prompts.Clear();var schemeOnly=new OfficeTask { Feature="连续润色",Original="这是一段待润色的文字。",PolishSolutionId="scheme-id",PolishSolutionRules="Use short sentences." };logic.Polish(schemeOnly,token);
        Check(fake.Prompts.Count==1&&fake.Prompts[0].Contains("方案")&&fake.Prompts[0].Contains("Use short sentences.")&&schemeOnly.LastPolish!=null,"a reusable solution can polish without a new task requirement and creates a comparison revision");
        var corruptFile=Repository.Inside(repo.Root,"style-preferences.json");Repository.WriteAtomic(corruptFile,"{");string corrupt=File.ReadAllText(corruptFile);string error;var safe=repo.SafeStylePreferences(out error);
        Check(safe.Count==0&&error.Length>0,"corrupt style file is reported without blocking safe reads");bool rejected=false;try{repo.SaveStylePreference(new StylePreference { Name="new",DocumentType="brief",Rules="short" });}catch(Exception){rejected=true;}
        Check(rejected&&File.ReadAllText(corruptFile)==corrupt,"saving never overwrites a corrupt preference file");
        Console.WriteLine("PASS StylePreferences "+count);
    }
}
