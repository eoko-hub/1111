using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using OfficeAssistant.Four;

static class CorrectionExperienceTests {
    static int count;
    static void Check(bool valid,string name) {
        if(!valid)throw new Exception("FAIL "+name);
        count++;Console.WriteLine("PASS "+name);
    }
    static string Failure(Action action) {
        try { action();return ""; }catch(Exception error) { return error.Message; }
    }
    static CorrectionExperience Item(string correction,string scope,string method,string keywords) {
        return new CorrectionExperience {
            Text=CorrectionExperienceRules.Draft(correction,scope,method),
            Scope=scope,Method=method,Keywords=CorrectionExperienceRules.ParseKeywords(keywords),
            SourceTaskId="",SourceTaskTitle="付款核对任务",SourceLocation="付款核对结果"
        };
    }
    static string Words(IEnumerable<string> words) { return String.Join("|",words); }

    static void Main(string[] args) {
        try { Console.OutputEncoding=Encoding.UTF8;Run(args); }
        catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; }
    }

    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var app=new Installation(Path.GetFullPath(args[1]));
        var repo=new Repository(Path.Combine(root,"data"));
        var store=new CorrectionExperienceStore(repo.Root);
        string file=Repository.Inside(repo.Root,"experiences.json");

        // 1. 适用词的分隔与去重
        Check(Words(CorrectionExperienceRules.ParseKeywords("设备采购 分次付款"))=="设备采购|分次付款","space separated keywords are split into two words");
        Check(Words(CorrectionExperienceRules.ParseKeywords("设备采购、分次付款"))=="设备采购|分次付款","the ideographic comma separator also yields two words");
        Check(Words(CorrectionExperienceRules.ParseKeywords("设备采购，分次付款"))=="设备采购|分次付款","the full-width comma separator also yields two words");
        Check(Words(CorrectionExperienceRules.ParseKeywords("设备采购;分次付款；设备采购"))=="设备采购|分次付款","semicolons split words and duplicates are removed");
        Check(Words(CorrectionExperienceRules.ParseKeywords("  设备采购   分次付款  "))=="设备采购|分次付款","extra spaces and empty parts are dropped");
        Check(CorrectionExperienceRules.ParseKeywords("").Count==0&&CorrectionExperienceRules.ParseKeywords(null).Count==0&&CorrectionExperienceRules.ParseKeywords(" 、 ， ").Count==0,"blank keyword text produces no words");

        // 2. 全部关键词都出现才算命中
        var sample=Item("设备采购允许分次付款，按累计实付金额与批准金额核对","设备采购 分次付款","按累计实付金额与批准金额核对，不按单笔金额判断。","设备采购 分次付款");
        Check(CorrectionExperienceRules.Matches(sample,"核对本次设备采购的分次付款"),"a request carrying every keyword matches");
        Check(!CorrectionExperienceRules.Matches(sample,"核对本次设备采购"),"a request carrying only one keyword does not match");
        Check(!CorrectionExperienceRules.Matches(sample,"分次付款"),"a request carrying only the other keyword does not match");
        Check(!CorrectionExperienceRules.Matches(sample,""),"an empty request matches nothing");
        Check(!CorrectionExperienceRules.Matches(Item("x","y","z",""),"任意要求"),"an experience without keywords never matches");
        Check(!CorrectionExperienceRules.Matches(null,"设备采购 分次付款"),"a missing experience matches nothing");

        // 3. 新目录（相当于取消保存后）没有任何提醒
        Check(store.Load().Count==0,"a fresh data directory holds no experience");
        Check(!File.Exists(file),"the experience file is not created before anything is saved");
        Check(CorrectionExperienceRules.Reminders(store.Load(),"核对本次设备采购的分次付款").Count==0,"cancelling the record leaves nothing to remind");

        // 4. Add 之后能读回同一条
        var added=store.Add(sample);
        Check(!String.IsNullOrEmpty(added.Id)&&!String.IsNullOrEmpty(added.CreatedAt),"adding an experience fills in its id and confirmation time");
        Check(added.Enabled,"a new experience is enabled by default");
        var loaded=store.Load();
        Check(loaded.Count==1&&loaded[0].Id==added.Id&&loaded[0].Text==sample.Text,"the saved experience is read back unchanged");
        Check(loaded[0].Scope=="设备采购 分次付款"&&loaded[0].Method.Contains("累计实付金额"),"the saved experience keeps its scope and method");
        Check(File.Exists(file),"saving writes experiences.json next to the task history");
        Check(File.ReadAllText(file,Encoding.UTF8).Contains("设备采购"),"experiences.json keeps the Chinese text readable as UTF-8");

        // 5. 保存后按当前要求提醒
        Check(CorrectionExperienceRules.Reminders(store.Load(),"核对本次设备采购的分次付款").Count==1,"a saved experience reminds the matching request");
        Check(CorrectionExperienceRules.Reminders(store.Load(),"核对本次设备采购").Count==0,"a request missing one keyword gets no reminder");

        // 6. 停用只停提醒，不删记录
        store.SetEnabled(added.Id,false);
        Check(CorrectionExperienceRules.Reminders(store.Load(),"核对本次设备采购的分次付款").Count==0,"a disabled experience stops reminding");
        Check(store.Load().Count==1&&store.Load()[0].Id==added.Id,"disabling keeps the record for the task history");
        Check(!store.Load()[0].Enabled,"the disabled state is persisted");

        // 7. 重新启用后恢复提醒
        store.SetEnabled(added.Id,true);
        Check(CorrectionExperienceRules.Reminders(store.Load(),"核对本次设备采购的分次付款").Count==1,"re-enabling the experience restores its reminder");

        // 8. 采用时追加，保留原文字且不叠加
        string original="核对本次设备采购的分次付款";
        string block=CorrectionExperienceRules.Block(added);
        string once=CorrectionExperienceRules.Append(original,block);
        string twice=CorrectionExperienceRules.Append(once,block);
        Check(once.StartsWith(original,StringComparison.Ordinal),"appending keeps the original request text at the front");
        Check(once.Contains("补充要求（来自经验：")&&once.Contains("按累计实付金额与批准金额核对"),"the appended block names the experience and carries the method");
        Check(once==twice,"appending the same block twice does not stack it");
        Check(CorrectionExperienceRules.Append("",block)==block,"appending into an empty request writes the block alone");
        Check(CorrectionExperienceRules.Append(original,"")==original&&CorrectionExperienceRules.Append(original,null)==original,"an empty block leaves the request untouched");
        Check(CorrectionExperienceRules.Append(original,block)==once,"appending is deterministic for the same inputs");

        // 9. 成稿包含三段
        string draft=CorrectionExperienceRules.Draft("设备采购允许分次付款","设备采购 分次付款","按累计实付金额与批准金额核对");
        Check(draft.Contains("经验：设备采购允许分次付款"),"the draft starts with the correction text");
        Check(draft.Contains("适用：设备采购 分次付款"),"the draft states where the experience applies");
        Check(draft.Contains("做法：按累计实付金额与批准金额核对"),"the draft states the checking method");
        Check(draft.Split('\n').Length==3,"the draft is exactly three lines");
        Check(CorrectionExperienceRules.Draft("","","").Contains("未填写"),"an empty draft field is written as an explicit blank instead of disappearing");
        Check(CorrectionExperienceRules.Draft("甲","乙","丙")==CorrectionExperienceRules.Draft("甲","乙","丙"),"the draft template is stable for the same input");
        Check(CorrectionExperienceRules.Summary(added)=="设备采购允许分次付款，按累计实付金额与批准金额核对","the list summary drops the template prefix");
        var longItem=Item(new string('甲',60),"甲 乙","丙","甲 乙");
        Check(CorrectionExperienceRules.Summary(longItem).Length<=35&&CorrectionExperienceRules.Summary(longItem).EndsWith("…",StringComparison.Ordinal),"a long summary is truncated for the list");

        // 10. 损坏的经验文件：报错、不覆盖原件，重建前不写任何东西
        File.WriteAllText(file,"{",new UTF8Encoding(true));
        string broken=File.ReadAllText(file,Encoding.UTF8);int brokenBytes=(int)new FileInfo(file).Length;
        Check(Failure(()=>store.Load()).Contains("经验文件无法解析"),"a corrupted experiences.json reports a clear error instead of reading as an empty list");
        List<CorrectionExperience> ignored;string problem;
        Check(!store.TryLoad(out ignored,out problem)&&problem.Contains("经验文件无法解析")&&ignored.Count==0,"the interface-facing load returns false and the reason without throwing");
        Check(Failure(()=>store.Add(Item("损坏后不该覆盖","设备采购 分次付款","照常核对","设备采购 分次付款"))).Contains("经验文件无法解析"),"adding an experience refuses to run while the file is unreadable");
        Check(File.ReadAllText(file,Encoding.UTF8)==broken&&(int)new FileInfo(file).Length==brokenBytes,"the corrupted file is left byte-for-byte untouched after a refused save");
        Check(Failure(()=>store.SetEnabled("0123456789abcdef0123456789abcdef",false)).Contains("经验文件无法解析"),"disabling an experience also refuses to touch the unreadable file");
        Check(File.ReadAllText(file,Encoding.UTF8)==broken,"the corrupted file is still untouched after a refused disable");
        Check(Failure(()=>store.Find("0123456789abcdef0123456789abcdef")).Contains("经验文件无法解析"),"lookups do not silently return nothing either");
        string backup=store.Quarantine();
        Check(!String.IsNullOrEmpty(backup)&&File.Exists(Repository.Inside(repo.Root,backup)),"quarantine renames the corrupted file to a backup next to it");
        Check(File.ReadAllText(Repository.Inside(repo.Root,backup),Encoding.UTF8)==broken,"the backup keeps the original bytes for recovery");
        Check(!File.Exists(file)&&store.Load().Count==0,"after quarantine the store reads as an empty library again");
        var recovered=store.Add(Item("损坏后仍可继续记录","设备采购 分次付款","照常核对","设备采购 分次付款"));
        Check(store.Load().Count==1&&store.Load()[0].Id==recovered.Id,"recording after the quarantine rebuilds a clean experience file");

        // 11. 旧数据与多条经验
        Repository.WriteAtomic(file,"[{\"Id\":\"0123456789abcdef0123456789abcdef\",\"Text\":\"经验：没有适用词的旧记录\"}]");
        var legacy=store.Load();
        Check(legacy.Count==1&&legacy[0].Keywords!=null&&legacy[0].Keywords.Count==0,"an experience without a keyword list loads with an empty list");
        Check(legacy[0].Enabled,"an experience written without the enabled flag is treated as enabled");
        Check(CorrectionExperienceRules.Reminders(legacy,"任意要求").Count==0,"an experience without keywords reminds nobody");
        Repository.WriteAtomic(file,"[]");
        var first=store.Add(Item("设备采购允许分次付款","设备采购 分次付款","按累计实付金额核对","设备采购 分次付款"));
        var second=store.Add(Item("差旅费按次报销","差旅费 报销","按行程单逐次核对","差旅费 报销"));
        var hits=CorrectionExperienceRules.Reminders(store.Load(),"核对本次设备采购的分次付款");
        Check(hits.Count==1&&hits[0].Id==first.Id,"only the matching experience of two reminds the request");
        var otherHits=CorrectionExperienceRules.Reminders(store.Load(),"核对差旅费报销单");
        Check(otherHits.Count==1&&otherHits[0].Id==second.Id,"the other experience reminds its own request");
        Check(CorrectionExperienceRules.Reminders(null,"任意要求").Count==0,"a missing experience list reminds nobody");
        Check(store.Load().Count==2&&store.Load()[0].Id==first.Id,"experiences keep their save order");

        // 12. 提示出现后文件已恢复正常：重建不得把好文件挪进备份
        string live=File.ReadAllText(file,Encoding.UTF8);
        Check(store.Load().Count==2,"the active library holds the two recorded experiences before the stale rebuild");
        Repository.WriteAtomic(file,"{");
        Check(Failure(()=>store.Load()).Contains("经验文件无法解析"),"the file is broken at the moment the rebuild button appears");
        Repository.WriteAtomic(file,live);
        bool stillBroken;string healthyBackup=store.Quarantine(out stillBroken);
        Check(healthyBackup==null&&!stillBroken,"quarantine refuses to move an experience file that has become readable again");
        Check(File.Exists(file)&&store.Load().Count==2,"the recovered library is still active after the refused rebuild");
        Check(Directory.GetFiles(repo.Root,"experiences.corrupt-*.json").Length==1,"no extra corrupt backup is created for a healthy file");
        bool untouched;string none=store.Quarantine(out untouched);
        Check(none==null&&!untouched&&store.Load().Count==2,"calling quarantine again on the healthy file still changes nothing");

        // 13. 大小写不敏感的字面匹配
        var latin=store.Add(new CorrectionExperience { Text="经验：按编号核对",Scope="PO Qty",Method="按编号核对",Keywords=CorrectionExperienceRules.ParseKeywords("PO Qty") });
        Check(CorrectionExperienceRules.Matches(latin,"核对 po 的 qty 列"),"keyword matching ignores letter case");

        // 13. 来源信息随经验保存
        var sourced=store.Load().First(item=>item.Id==first.Id);
        Check(sourced.SourceTaskTitle=="付款核对任务"&&sourced.SourceLocation=="付款核对结果","the source task and location are stored with the experience");
        Check(CorrectionExperienceRules.Block(sourced).Contains("付款核对任务")==false&&CorrectionExperienceRules.Block(sourced).Contains("设备采购允许分次付款"),"the appended block is identified by the experience content");

        // 14. 付款核对样例仍可支撑演示
        if(args.Length>2&&Directory.Exists(args[2])) {
            string approval=Path.Combine(args[2],"批准单.docx"),payment=Path.Combine(args[2],"付款明细.xlsx");
            Check(File.Exists(approval)&&File.Exists(payment),"the shipped payment example files back the demonstration");
            var reader=new DocumentInput(app,repo);
            var task=new OfficeTask { Feature="文件检查",Title="付款核对" };
            task.Attachments.Add(reader.Read(approval,CancellationToken.None));
            task.Attachments.Add(reader.Read(payment,CancellationToken.None));
            var result=PaymentCheck.Run(task,CancellationToken.None);
            Check(!result.Passed&&result.Judgments.Any(item=>item.Rule=="金额一致性"&&item.Difference==300m),"the payment example still produces the 300.00 difference used by the demo");
            var demo=store.Add(new CorrectionExperience {
                Text=CorrectionExperienceRules.Draft("设备采购允许分次付款，按累计实付金额与批准金额核对","设备采购 分次付款","按累计实付金额与批准金额核对，不按单笔金额判断。"),
                Scope="设备采购 分次付款",Method="按累计实付金额与批准金额核对，不按单笔金额判断。",
                Keywords=CorrectionExperienceRules.ParseKeywords("设备采购 分次付款"),
                SourceTaskId=task.Id,SourceTaskTitle=task.Title,SourceLocation="付款核对结果（采购编号 "+result.OrderId+"）"
            });
            Check(CorrectionExperienceRules.Reminders(store.Load(),"核对本次设备采购的分次付款").Count>=1,"the demonstration request receives the recorded experience");
            Check(store.Load().Any(item=>item.Id==demo.Id&&item.SourceTaskId==task.Id),"the demonstration experience keeps its payment task as the source");
        } else Check(false,"the examples directory argument is present for the shipped sample check");

        Console.WriteLine("PASS ALL "+count);
    }
}
