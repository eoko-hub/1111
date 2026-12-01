using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using OfficeAssistant.Four;

static class ReferenceSearchTests {
    static int count;
    static void Check(bool valid,string name) { if(!valid)throw new Exception("FAIL "+name);count++;Console.WriteLine("PASS "+name); }
    static void Main(string[] args) { Console.OutputEncoding=Encoding.UTF8;try { Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }

    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var repo=new Repository(Path.Combine(root,"data"));
        string examples=Path.GetFullPath(args[2]);
        string paymentPath=Path.Combine(examples,"采购支付规定.txt"),invoicePath=Path.Combine(examples,"发票抬头说明.txt");
        Check(File.Exists(paymentPath)&&File.Exists(invoicePath),"the two synthetic notes ship with the examples");
        string payment=File.ReadAllText(paymentPath).TrimStart('\uFEFF');
        string invoice=File.ReadAllText(invoicePath).TrimStart('\uFEFF');
        string trigger="设备采购允许分次付款。核对时以累计实付金额为准。";
        string[] paymentLines=TextRules.Newlines(payment).Split('\n');
        string[] invoiceLines=TextRules.Newlines(invoice).Split('\n').Where(line=>line.Length>0).ToArray();
        int triggerLine=Array.FindIndex(paymentLines,line=>line==trigger)+1;
        Check(triggerLine>0,"the acceptance sentence exists verbatim in the purchase note");
        Check(paymentLines.Count(line=>line.Length>0)>=4,"the purchase note has at least four real lines");
        Check(invoiceLines.Length>=3&&invoiceLines.All(line=>!line.Contains("分次付款")&&!line.Contains("累计实付")),"the invoice note never mentions instalments or cumulative payments");

        var notes=new List<LearningNote> {
            new LearningNote { Title="采购支付规定",Text=payment },
            new LearningNote { Title="发票抬头说明",Text=invoice }
        };
        repo.SaveLearning(notes);
        Check(repo.Learning().Count==2,"both notes are stored in the learning library");

        string paymentRequest="检查设备采购的分次付款是否超过批准金额";
        var candidates=ReferenceSearch.Terms(paymentRequest);
        Check(candidates.Count==16&&candidates.All(term=>term.Length==4),"a 19-character run yields every 4-character window with step 1");
        Check(candidates.Contains("分次付款")&&candidates.Contains("设备采购")&&candidates.Contains("批准金额"),"the business phrase 分次付款 survives tokenizing as its own window");
        Check(!candidates.Any(term=>term.IndexOf('，')>=0||term.IndexOf('。')>=0),"no window ever crosses a punctuation mark");
        var split=ReferenceSearch.Terms("设备，采购付款");
        Check(split.Count==2&&split[0]=="设备"&&split[1]=="采购付款","punctuation separates runs, and a run of four or less is kept whole");
        Check(ReferenceSearch.Terms("分次付款").Count==1&&ReferenceSearch.Terms("分次付款")[0]=="分次付款","a run of four characters is one whole term");
        Check(ReferenceSearch.Terms("检查 的").Count==0,"stop words are dropped only when the whole run equals one");

        var result=ReferenceSearch.Run(paymentRequest,notes);
        Check(result.Hits.Count==1,"only the strongest line survives the half-score rule");
        Check(result.Hits[0].Text==trigger,"the first result is the purchase rule line");
        Check(result.Hits[0].Location=="第"+triggerLine+"行"&&result.Hits[0].NoteTitle=="采购支付规定","the first result names its note and its real line number");
        Check(result.Hits[0].Matched=="设备采购、分次付款","the matched words are the merged phrases, not window fragments");
        Check(result.Hits[0].Score==10,"the score counts merged characters, including the two-character bridge");
        Check(result.Terms.SequenceEqual(new[]{"设备采购","分次付款"}),"the result lists only the merged words that actually matched");
        Check(result.Message.Length==0,"a successful search carries no placeholder message");
        Check(payment.Contains("批准金额")&&candidates.Contains("批准金额")&&!result.Hits.Any(item=>item.Text.Contains("批准金额以批准单")),"a single four-character fragment on another line is filtered out by the half-score rule");
        Check(payment.Contains("超过批准")&&candidates.Contains("超过批准")&&!result.Hits.Any(item=>item.Text.Contains("超过批准单")),"a fragment from the sanction line is filtered out as well");
        Check(result.Hits.All(item=>item.NoteTitle=="采购支付规定"),"the invoice note is not presented for the payment requirement");

        var invoiceResult=ReferenceSearch.Run("核对发票抬头与合同主体是否一致",notes);
        Check(invoiceResult.Hits.Count>0&&invoiceResult.Hits.All(item=>item.NoteTitle=="发票抬头说明"),"the invoice requirement only retrieves the invoice note");
        Check(invoiceResult.Hits[0].Matched.Contains("发票抬头"),"the invoice requirement keeps the phrase about the invoice title");
        Check(invoiceResult.Hits.All(item=>!item.Text.Contains("分次付款")),"the purchase note stays out of the invoice requirement");
        Check(invoiceResult.Terms.All(term=>invoice.IndexOf(term,StringComparison.Ordinal)>=0)&&invoiceResult.Terms.Contains("发票抬头与合同主体"),"the invoice result also lists merged words instead of raw windows");

        Check(ReferenceSearch.Run("",notes).Message=="请先填写检查要求，再找参考资料。","an empty requirement is refused with the exact prompt");
        Check(ReferenceSearch.Run("   ",notes).Message=="请先填写检查要求，再找参考资料。","a whitespace requirement counts as empty");
        Check(ReferenceSearch.Run(paymentRequest,new List<LearningNote>()).Message=="学习库里还没有资料，请先在“学习库”添加。","an empty library is reported before searching");
        var none=ReferenceSearch.Run("核对差旅报销的住宿标准",notes);
        Check(none.Empty&&none.Hits.Count==0&&none.Terms.Count==0&&none.Message=="没有找到与当前检查要求相关的段落。","an unrelated requirement reports no matching paragraph and no matched word");

        var paged=new List<LearningNote> { new LearningNote { Title="段落资料",Text="段1：总则说明。\n段2：核对付款时以批准单为准。\n普通一行也提核对付款时以批准单为准。" } };
        var pagedResult=ReferenceSearch.Run("核对付款时以批准单为准",paged);
        Check(pagedResult.Hits.Count>0&&pagedResult.Hits[0].Location=="第2段","a line written as 段N：内容 is located as 第N段");
        Check(pagedResult.Hits.Any(item=>item.Location=="第3行"),"other lines keep their real line number");

        var task=new OfficeTask { Feature="文件检查",Title="参考资料",Request=paymentRequest };
        var hit=result.Hits[0];
        Check(ReferenceSearch.Adopt(task,hit),"the retrieved line can be adopted");
        Check(task.ReferencePicks.Count==1&&task.ReferencePicks[0].Location==hit.Location&&task.ReferencePicks[0].Text==trigger,"the adopted pick keeps the note, position and untouched text");
        Check(task.ReferencePicks[0].NoteTitle=="采购支付规定"&&task.ReferencePicks[0].ConfirmedAt.Length>=10,"the pick records the note title and the confirmation time");
        Check(!ReferenceSearch.Adopt(task,hit)&&task.ReferencePicks.Count==1,"adopting the same line twice keeps exactly one entry");
        var duplicate=new ReferenceHit { NoteId=task.ReferencePicks[0].NoteId,NoteTitle="采购支付规定",Location=hit.Location,Text=trigger,Score=1,Matched="设备采购" };
        Check(!ReferenceSearch.Adopt(task,duplicate)&&task.ReferencePicks.Count==1,"a second hit pointing at the same source line is refused as well");
        var second=new ReferenceHit { NoteId="n2",NoteTitle="发票抬头说明",Location="第2行",Text="开具发票时，发票抬头应与合同主体完全一致，不得使用简称或缩写。",Score=10,Matched="发票抬头、与合同主体" };
        Check(ReferenceSearch.Adopt(task,second)&&task.ReferencePicks.Count==2,"a different line adds a second entry");
        Check(ReferenceSearch.Revoke(task,task.ReferencePicks[1])&&task.ReferencePicks.Count==1,"revoking removes just that entry");
        Check(!task.ReferencePicks.Any(item=>item.Text==second.Text),"the revoked text is gone from the task");

        var blocks=ReferenceSearch.Blocks(task);
        Check(blocks.Count==1&&blocks[0].StartsWith("【学习库资料：采购支付规定；位置：第"+triggerLine+"行；片段】\n"),"an adopted pick becomes a labelled library block");
        Check(blocks[0].Contains(trigger),"the library block keeps the original sentence unchanged");
        var batches=ReferenceTools.Batches(task);
        Check(String.Join("\n",batches).Contains("【学习库资料：")&&String.Join("\n",batches).Contains(trigger),"the general review context receives the adopted library sentence");
        Check(!String.Join("\n",batches).Contains(invoiceLines[0]),"an unadopted note never reaches the review context");

        var legacy=new OfficeTask { Feature="文件检查",Title="旧任务",Request="核对付款" };
        legacy.Attachments.Add(new Attachment { Name="依据.txt",PlainText="依据原文",IncludeInCheck=false,UseAsReference=true });
        string expected="【参考文件：依据.txt；用途：事实依据；范围：全文；片段：1/1】\n依据原文"+Environment.NewLine+Environment.NewLine;
        var baseline=ReferenceTools.Batches(legacy);
        Check(baseline.Count==1&&baseline[0]==expected,"a task without picks keeps the reference batches byte-for-byte identical");
        Check(!baseline[0].Contains("学习库资料"),"no library label appears when nothing was adopted");
        var bare=ReferenceTools.Batches(new OfficeTask());
        Check(bare.Count==1&&bare[0]=="","a task without any reference still yields the single empty batch");
        var nullPicks=new OfficeTask { Feature="文件检查",Title="空列表" };
        nullPicks.ReferencePicks=null;
        Check(ReferenceSearch.Batches(nullPicks).Count==0&&ReferenceTools.Batches(nullPicks).Count==1,"a null pick list is treated as empty instead of throwing");
        Check(ReferenceSearch.Batches(null).Count==0&&ReferenceSearch.Blocks(null).Count==0,"a null task never throws");

        repo.Save(task);
        var loaded=repo.Load(task.Id);
        Check(loaded.ReferencePicks!=null&&loaded.ReferencePicks.Count==1,"the adopted pick survives save and load");
        Check(loaded.ReferencePicks[0].NoteTitle=="采购支付规定"&&loaded.ReferencePicks[0].Location==hit.Location&&loaded.ReferencePicks[0].Text==trigger,"title, position and text are unchanged after the round trip");

        var plain=new OfficeTask { Feature="文件检查",Title="旧快照",Request="核对付款" };
        plain.Attachments.Add(new Attachment { Name="依据.txt",PlainText="依据原文",IncludeInCheck=true });
        string plainJson=JsonText.Write(plain);
        // [合入修正] 去掉该字段时必须连同相邻逗号一起处理，否则新加的其他字段会留下断句；
        // 字段位置随声明顺序变化，这里改成与位置无关的写法。
        string oldJson=Regex.Replace(plainJson,"\"ReferencePicks\":\\[\\],?","");
        oldJson=Regex.Replace(oldJson,"\\{,","{");
        oldJson=Regex.Replace(oldJson,",}","}");
        Check(oldJson.IndexOf("ReferencePicks",StringComparison.Ordinal)<0,"the legacy snapshot really lacks the new field");
        Repository.WriteAtomic(Repository.Inside(repo.Root,"history/"+plain.Id+".json"),oldJson);
        var oldTask=repo.Load(plain.Id);
        Check(oldTask.ReferencePicks!=null&&oldTask.ReferencePicks.Count==0,"an old snapshot without the field loads as an empty list");
        Check(ReferenceSearch.Batches(oldTask).Count==0&&ReferenceTools.Batches(oldTask).Count==1,"the old task still yields today's empty reference batches");

        File.WriteAllText(Path.Combine(root,"reference-result.txt"),"PASS "+count+" reference search checks",Encoding.UTF8);
        Console.WriteLine("PASS ALL "+count);
    }
}
