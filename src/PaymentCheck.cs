using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace OfficeAssistant.Four {
    public sealed class PaymentCheckJudgment {
        public string Rule { get; set; }
        public bool? Passed { get; set; }
        public string Message { get; set; }
        public string ApprovalValue { get; set; }
        public string PaymentValue { get; set; }
        public string ApprovalLocation { get; set; }
        public string PaymentLocation { get; set; }
        public decimal? Difference { get; set; }
        public PaymentCheckJudgment() { Rule="";Message="";ApprovalValue="";PaymentValue="";ApprovalLocation="";PaymentLocation=""; }
    }
    public sealed class PaymentCheckResult {
        public string ApprovalFile { get; set; }
        public string PaymentFile { get; set; }
        public string OrderId { get; set; }
        public bool Passed { get; set; }
        public List<PaymentCheckJudgment> Judgments { get; set; }
        public PaymentCheckResult() { ApprovalFile="";PaymentFile="";OrderId="";Judgments=new List<PaymentCheckJudgment>(); }
    }

    public static class PaymentCheck {
        sealed class FieldValue { public string Value; public string Location; }
        sealed class ColumnValue { public int Index; }
        static string Cell(int row,int column) { return DocumentInput.ColumnName(column)+(row+1); }
        static string Ext(Attachment file) { return System.IO.Path.GetExtension(file.Name??"").ToLowerInvariant(); }
        static PaymentCheckJudgment Finding(string rule,string message,string approvalValue="",string paymentValue="",string approvalLocation="",string paymentLocation="",bool? passed=null) {
            return new PaymentCheckJudgment { Rule=rule,Message=message,ApprovalValue=approvalValue,PaymentValue=paymentValue,ApprovalLocation=approvalLocation,PaymentLocation=paymentLocation,Passed=passed };
        }
        static List<FieldValue> ReadFields(Attachment file,string label) {
            var values=new List<FieldValue>();
            foreach(string line in (file.PlainText??"").Split(new[]{"\r\n","\n"},StringSplitOptions.None)) {
                var match=Regex.Match(line,@"^段(\d+)：(.*)$");if(!match.Success)continue;
                var field=Regex.Match(match.Groups[2].Value,@"^\s*"+Regex.Escape(label)+@"\s*[：:]\s*(.*?)\s*$");
                if(field.Success)values.Add(new FieldValue { Value=field.Groups[1].Value.Trim(),Location="段落"+match.Groups[1].Value });
            }
            return values;
        }
        static FieldValue OneField(Attachment file,string label,PaymentCheckResult result) {
            var values=ReadFields(file,label);
            if(values.Count==0) { result.Judgments.Add(Finding("批准单字段", "批准单缺少字段“"+label+"”。",approvalLocation:file.Name+"（顶层段落）"));return null; }
            if(values.Count>1) { result.Judgments.Add(Finding("批准单字段", "批准单字段“"+label+"”出现多次："+String.Join("、",values.Select(v=>v.Location))+"。",String.Join("；",values.Select(v=>v.Value)),approvalLocation:file.Name+"（"+String.Join("、",values.Select(v=>v.Location))+"）"));return null; }
            var value=values[0];value.Location=file.Name+"（"+value.Location+"）";
            if(String.IsNullOrWhiteSpace(value.Value)) { result.Judgments.Add(Finding("批准单字段", "批准单字段“"+label+"”为空。",value.Value,approvalLocation:value.Location));return null; }
            return value;
        }
        static bool TryDecimal(FieldValue value,out decimal parsed) { return Decimal.TryParse(value.Value,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out parsed)&&parsed>=0; }
        static bool TryDate(FieldValue value,out DateTime parsed) { return DateTime.TryParseExact(value.Value,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out parsed); }
        static string ColumnLocation(Attachment file,WorkbookSheet sheet,int row,int col) { return file.Name+"（工作表“"+sheet.Title+"”，"+Cell(row,col)+"）"; }
        public static PaymentCheckResult Run(OfficeTask task,CancellationToken cancel) {
            if(task==null)throw new ArgumentNullException("task");
            var result=new PaymentCheckResult();
            var approval=task.Attachments.FirstOrDefault(a=>Ext(a)==".docx");var workbook=task.Attachments.FirstOrDefault(a=>Ext(a)==".xlsx");
            if(approval!=null)result.ApprovalFile=approval.Name;if(workbook!=null)result.PaymentFile=workbook.Name;
            if(task.Attachments.Count!=2||approval==null||workbook==null) {
                result.Judgments.Add(Finding("输入格式","请提供且只提供一份 .docx 批准单和一份 .xlsx 付款工作簿。当前附件："+String.Join("、",task.Attachments.Select(a=>a.Name))+"。"));
                return result;
            }
            if(task.Attachments.Any(a=>!a.IncludeInCheck)) {
                result.Judgments.Add(Finding("输入选择","请在文件列表中勾选批准单和付款工作簿后再核对。"));return result;
            }
            if(task.Attachments.Any(a=>a.UseAsReference&&!String.IsNullOrWhiteSpace(a.ReferenceExcerpt))) {
                result.Judgments.Add(Finding("输入范围","当前附件设置了参考节选。付款核对要求使用两份文件的完整内容，请清除节选后再核对。"));return result;
            }
            var id=OneField(approval,"采购编号",result);var approved=OneField(approval,"批准金额",result);var approvedDate=OneField(approval,"批准日期",result);
            result.OrderId=id==null?"":id.Value;
            if(workbook.Sheets==null||workbook.Sheets.Count!=1) {
                result.Judgments.Add(Finding("工作簿结构","付款工作簿必须只有一个工作表；实际为"+(workbook.Sheets==null?0:workbook.Sheets.Count)+"个。",approvalLocation:id==null?"":id.Location,paymentLocation:workbook.Name));
                result.Passed=false;return result;
            }
            var sheet=workbook.Sheets[0];var headers=sheet.Cells.Count==0?new List<string>():sheet.Cells[0];
            var columns=new Dictionary<string,ColumnValue>();
            foreach(string name in new[]{"采购编号","实付金额","付款日期"}) {
                var matching=Enumerable.Range(0,headers.Count).Where(i=>String.Equals(headers[i],name,StringComparison.Ordinal)).ToList();
                if(matching.Count==0) result.Judgments.Add(Finding("付款表字段","付款表第一行缺少列标题“"+name+"”。",approvalLocation:id==null?"":id.Location,paymentLocation:workbook.Name+"（工作表“"+sheet.Title+"”，第1行）"));
                else if(matching.Count>1) {
                    string locations=String.Join("；",matching.Select(i=>ColumnLocation(workbook,sheet,0,i)));
                    result.Judgments.Add(Finding("付款表字段","付款表第一行的列标题“"+name+"”重复，位置："+String.Join("、",matching.Select(i=>Cell(0,i)))+"。",approvalLocation:id==null?"":id.Location,paymentLocation:locations));
                }
                else columns[name]=new ColumnValue { Index=matching[0] };
            }
            FieldValue paid=null,paidDate=null;int matchedRow=-1;
            if(id!=null&&columns.ContainsKey("采购编号")) {
                var rows=new List<int>();for(int r=1;r<sheet.Cells.Count;r++) {
                    if((r&255)==0)cancel.ThrowIfCancellationRequested();
                    var cells=sheet.Cells[r];string cell=columns["采购编号"].Index<cells.Count?cells[columns["采购编号"].Index]:"";
                    if(String.Equals(cell,id.Value,StringComparison.Ordinal))rows.Add(r);
                }
                if(rows.Count==0)result.Judgments.Add(Finding("采购编号匹配","付款表中未找到采购编号“"+id.Value+"”。",id.Value,paymentLocation:workbook.Name+"（工作表“"+sheet.Title+"”，采购编号列）",approvalLocation:id.Location));
                else if(rows.Count>1)result.Judgments.Add(Finding("采购编号匹配","采购编号“"+id.Value+"”匹配到多行，需人工处理："+String.Join("、",rows.Select(r=>Cell(r,columns["采购编号"].Index)))+"。",id.Value,paymentLocation:String.Join("；",rows.Select(r=>ColumnLocation(workbook,sheet,r,columns["采购编号"].Index))),approvalLocation:id.Location));
                else {
                    matchedRow=rows[0];
                    result.Judgments.Add(Finding("采购编号匹配","采购编号在付款表中唯一匹配。",id.Value,id.Value,id.Location,ColumnLocation(workbook,sheet,matchedRow,columns["采购编号"].Index),true));
                    foreach(string name in new[]{"实付金额","付款日期"})if(columns.ContainsKey(name)) {
                        int col=columns[name].Index;string value=col<sheet.Cells[matchedRow].Count?sheet.Cells[matchedRow][col]:"";
                        var fv=new FieldValue { Value=value,Location=ColumnLocation(workbook,sheet,matchedRow,col) };
                        if(String.IsNullOrWhiteSpace(value))result.Judgments.Add(Finding("付款表数据","匹配行的“"+name+"”单元格为空。",approvalLocation:id.Location,paymentLocation:fv.Location));
                        else if(name=="实付金额")paid=fv;else paidDate=fv;
                    }
                }
            }
            decimal approvedAmount=0,paidAmount=0;DateTime approvalDate, paymentDate;
            bool validApproved=approved!=null&&TryDecimal(approved,out approvedAmount);bool validPaid=paid!=null&&TryDecimal(paid,out paidAmount);
            if(approved!=null&&!validApproved)result.Judgments.Add(Finding("金额有效性","批准金额不是有效十进制数。",approved.Value,approvalLocation:approved.Location));
            if(paid!=null&&!validPaid)result.Judgments.Add(Finding("金额有效性","实付金额不是有效十进制数。",paymentValue:paid.Value,paymentLocation:paid.Location));
            if(validApproved&&validPaid) {
                decimal difference=paidAmount-approvedAmount;bool pass=difference==0;
                string differenceText=(difference>0?"+":"")+difference.ToString("0.############################",CultureInfo.InvariantCulture);
                var judgment=Finding("金额一致性",pass?"实付金额与批准金额一致。":"实付金额与批准金额不一致，差额（实付－批准）为"+differenceText+"。",approved.Value,paid.Value,approved.Location,paid.Location,pass);
                judgment.Difference=difference;result.Judgments.Add(judgment);
            }
            approvalDate=DateTime.MinValue;paymentDate=DateTime.MinValue;
            bool validApprovalDate=approvedDate!=null&&TryDate(approvedDate,out approvalDate);bool validPaymentDate=paidDate!=null&&TryDate(paidDate,out paymentDate);
            if(approvedDate!=null&&!validApprovalDate)result.Judgments.Add(Finding("日期有效性","批准日期必须为 yyyy-MM-dd。",approvedDate.Value,approvalLocation:approvedDate.Location));
            if(paidDate!=null&&!validPaymentDate)result.Judgments.Add(Finding("日期有效性","付款日期必须为 yyyy-MM-dd。",paymentValue:paidDate.Value,paymentLocation:paidDate.Location));
            if(validApprovalDate&&validPaymentDate) {
                bool pass=paymentDate.Date>=approvalDate.Date;
                result.Judgments.Add(Finding("付款日期",pass?"付款日期不早于批准日期。":"付款日期早于批准日期。",approvedDate.Value,paidDate.Value,approvedDate.Location,paidDate.Location,pass));
            }
            result.Passed=result.Judgments.All(j=>j.Passed==true);
            return result;
        }
        public static PaymentCheckResult Run(OfficeTask task) { return Run(task,CancellationToken.None); }
        public static string Report(PaymentCheckResult result) {
            var text=new StringBuilder();text.AppendLine(result.Passed?"# 付款核对通过":"# 付款核对结果");
            if(!String.IsNullOrWhiteSpace(result.OrderId))text.AppendLine().Append("采购编号：").AppendLine(result.OrderId);
            text.AppendLine();
            if(result.Judgments.Count==0)text.AppendLine("没有可报告的核对项。");
            foreach(var item in result.Judgments) {
                string state=item.Passed==true?"通过":item.Passed==false?"未通过":"无法核实";
                text.Append("- ").Append(item.Rule).Append("（").Append(state).Append("）：").AppendLine(item.Message);
                if(!String.IsNullOrEmpty(item.ApprovalValue)||!String.IsNullOrEmpty(item.ApprovalLocation))text.Append("  批准单：").Append(item.ApprovalValue).Append("；").AppendLine(item.ApprovalLocation);
                if(!String.IsNullOrEmpty(item.PaymentValue)||!String.IsNullOrEmpty(item.PaymentLocation))text.Append("  付款表：").Append(item.PaymentValue).Append("；").AppendLine(item.PaymentLocation);
            }
            return text.ToString().TrimEnd();
        }
    }
}
