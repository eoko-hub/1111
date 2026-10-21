using System;
using System.Collections.Generic;

namespace OfficeAssistant.Four {
    public sealed class UserOptions {
        public string Accent { get; set; } public string Typeface { get; set; }
        public double TextSize { get; set; } public string ExportFolder { get; set; }
        public string ModelFile { get; set; } public bool Notify { get; set; } public bool Sound { get; set; }
        public UserOptions() { Accent="#2769A5";Typeface="Microsoft YaHei UI";TextSize=14;ExportFolder="@package/输出";ModelFile="";Notify=true; }
    }
    public sealed class WorkbookSheet {
        public string Title { get; set; } public List<List<string>> Cells { get; set; }
        public Dictionary<string,string> Formulas { get; set; }
        public WorkbookSheet() { Title="Sheet1";Cells=new List<List<string>>();Formulas=new Dictionary<string,string>(); }
    }
    public sealed class Attachment {
        public string Id { get; set; } public string Name { get; set; } public string OriginalPath { get; set; }
        public string PlainText { get; set; } public bool IncludeInCheck { get; set; }
        public bool UseAsReference { get; set; } public string ReferenceExcerpt { get; set; }
        public string ReferenceRole { get; set; } public string ReferenceNotes { get; set; }
        public List<WorkbookSheet> Sheets { get; set; }
        public Attachment() { Id=Guid.NewGuid().ToString("N");Name="";OriginalPath="";PlainText="";IncludeInCheck=true;ReferenceExcerpt="";ReferenceRole="事实依据";ReferenceNotes="";Sheets=new List<WorkbookSheet>(); }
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
        public string Python { get; set; } public string ErrorFeedback { get; set; }
        public string Format { get; set; } public string WordTarget { get; set; } public string PageTarget { get; set; }
        public List<Attachment> Attachments { get; set; } public List<TaskEvent> Events { get; set; }
        public List<string> LearningIds { get; set; } public List<string> ImageNames { get; set; }
        public OfficeTask() {
            Id=Guid.NewGuid().ToString("N");Feature="文件检查";Title="";CreatedAt=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");ModelStartedAt="";
            Request="";Original="";Draft="";Python="";ErrorFeedback="";Format="DOCX";WordTarget="无";PageTarget="无";
            Attachments=new List<Attachment>();Events=new List<TaskEvent>();LearningIds=new List<string>();ImageNames=new List<string>();
        }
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
