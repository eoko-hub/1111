using System;
using System.Collections.Generic;

namespace OfficeAssistant.Four {
    public enum LocalInferenceMode { Automatic, CudaOnDemand, CpuOnly }

    public sealed class UserOptions {
        public string Accent { get; set; } public string Typeface { get; set; }
        public double TextSize { get; set; } public string ExportFolder { get; set; }
        public string ModelFile { get; set; } public bool Notify { get; set; } public bool Sound { get; set; }
        public LocalInferenceMode InferenceMode { get; set; }
        public string DefaultTextFormat { get; set; }
        // [OCR] 表格识图配置：默认演示模式（不联网、不花钱），服务商与密钥供二期真接。
        public string OcrMode { get; set; }            // "演示" 或 "真实"
        public string OcrProvider { get; set; }        // 百度智能云 / 腾讯云 / 阿里云
        public string OcrAppId { get; set; }
        public string OcrSecret { get; set; }
        public string OcrToken { get; set; }           // 百度 access_token，运行时临时获取，不写日志
        public UserOptions() { Accent="#345D91";Typeface="Noto Sans SC";TextSize=14;ExportFolder="@package/输出";ModelFile="";Notify=true;DefaultTextFormat="DOCX";OcrMode="演示";OcrProvider="百度智能云";OcrAppId="";OcrSecret="";OcrToken=""; }
    }
    public sealed class WorkbookSheet {
        public string Title { get; set; } public List<List<string>> Cells { get; set; }
        public Dictionary<string,string> Formulas { get; set; }
        // 单元格类型：n 数值、s/str/inlineStr 文本、b 布尔、e 错误、d 日期。缺省表示类型未知。
        public Dictionary<string,string> Types { get; set; }
        public WorkbookSheet() { Title="Sheet1";Cells=new List<List<string>>();Formulas=new Dictionary<string,string>();Types=new Dictionary<string,string>(); }
    }
    public sealed class Attachment {
        public string Id { get; set; } public string Name { get; set; } public string OriginalPath { get; set; }
        public string PlainText { get; set; } public bool IncludeInCheck { get; set; }
        public bool UseAsReference { get; set; } public string ReferenceExcerpt { get; set; }
        public string ReferenceRole { get; set; } public string ReferenceNotes { get; set; }
        public List<WorkbookSheet> Sheets { get; set; }
        // Word 的真实段落文本：一段一条，段内换行（Shift+Enter）保留为段内的换行符，不另起段落。
        public List<string> Paragraphs { get; set; }
        public Attachment() { Id=Guid.NewGuid().ToString("N");Name="";OriginalPath="";PlainText="";IncludeInCheck=true;ReferenceExcerpt="";ReferenceRole="事实依据";ReferenceNotes="";Sheets=new List<WorkbookSheet>();Paragraphs=new List<string>(); }
    }
    public sealed class TaskEvent {
        public string Time { get; set; } public string Action { get; set; } public string Input { get; set; }
        public string Output { get; set; } public string Status { get; set; }
        public TaskEvent() { Time=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");Action="";Input="";Output="";Status="完成"; }
    }
    public sealed class OfficeTask {
        public string Id { get; set; } public string Feature { get; set; } public string Title { get; set; }
        public string CreatedAt { get; set; } public string ModelStartedAt { get; set; }
        public string Request { get; set; } public string Original { get; set; } public string Draft { get; set; }
        public PolishRevision LastPolish { get; set; }
        public string PolishSolutionId { get; set; } public string PolishSolutionRules { get; set; }
        public string StylePreferenceId { get; set; } public string StylePreferenceType { get; set; } public string StylePreferenceRules { get; set; } public string StylePreferenceExcerpt { get; set; }
        public string Python { get; set; } public string ErrorFeedback { get; set; }
        public string Format { get; set; } public string WordTarget { get; set; } public string PageTarget { get; set; }
        public List<Attachment> Attachments { get; set; } public List<TaskEvent> Events { get; set; }
        public PaymentCheckResult PaymentCheck { get; set; }
        public DepartmentSummaryResult DepartmentSummary { get; set; }
        public RequiredFieldsResult RequiredFields = null; // [第四单]
        public List<PaymentStatementVersion> PaymentStatements { get; set; }
        public List<string> LearningIds { get; set; } public List<string> ImageNames { get; set; }
        public List<ReferencePick> ReferencePicks = new List<ReferencePick>(); // [第五单]
        public List<List<string>> OcrRows = new List<List<string>>(); // [OCR] 图片转表格识别结果，可编辑
        public OfficeTask() {
            Id=Guid.NewGuid().ToString("N");Feature="文件检查";Title="";CreatedAt=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");ModelStartedAt="";
            Request="";Original="";Draft="";PolishSolutionId="";PolishSolutionRules="";StylePreferenceId="";StylePreferenceType="";StylePreferenceRules="";StylePreferenceExcerpt="";Python="";ErrorFeedback="";Format="DOCX";WordTarget="无";PageTarget="无";
            Attachments=new List<Attachment>();Events=new List<TaskEvent>();PaymentStatements=new List<PaymentStatementVersion>();LearningIds=new List<string>();ImageNames=new List<string>();
        }
    }
    public sealed class PolishRevision {
        public string Before { get; set; }
        public string After { get; set; }
    }
    public sealed class PolishSolution {
        public string Id { get; set; } public string Name { get; set; } public string Rules { get; set; }
        public PolishSolution() { Id=Guid.NewGuid().ToString("N");Name="";Rules=""; }
        public override string ToString() { return Name; }
    }
    public sealed class StylePreference {
        public string Id { get; set; } public string Name { get; set; } public string DocumentType { get; set; }
        public string Rules { get; set; } public string Excerpt { get; set; }
        public StylePreference() { Id=Guid.NewGuid().ToString("N");Name="";DocumentType="";Rules="";Excerpt=""; }
        public override string ToString() { return Name; }
    }
    public sealed class PaymentStatementVersion {
        public string Id { get; set; } public string CreatedAt { get; set; } public string Title { get; set; }
        public string OrderId { get; set; } public string Text { get; set; }
        public List<PaymentCheckJudgment> Findings { get; set; }
        public PaymentStatementVersion() { Id=Guid.NewGuid().ToString("N");CreatedAt=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");Title="情况说明";OrderId="";Text="";Findings=new List<PaymentCheckJudgment>(); }
    }
    public sealed class HistoryRow {
        public string Id { get; set; } public string Feature { get; set; } public string Title { get; set; }
        public string Updated { get; set; } public string State { get; set; } public int Steps { get; set; } public long Bytes { get; set; }
    }
    public sealed class LearningNote {
        public string Id { get; set; } public string Title { get; set; } public string Text { get; set; }
        public LearningNote() { Id=Guid.NewGuid().ToString("N");Title="新的学习资料";Text=""; }
        public override string ToString() { return Title; }
    }
}
