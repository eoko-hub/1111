using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace OfficeAssistant.Four {
    public sealed class DepartmentColumnInfo {
        public int Index { get; set; } public string Letter { get; set; }
        public string Header { get; set; } public string Label { get; set; }
        public DepartmentColumnInfo() { Letter="";Header="";Label=""; }
        public override string ToString() { return Label; }
    }
    public sealed class DepartmentTotal {
        public string Department { get; set; }
        public int Payments { get; set; }
        public decimal Amount { get; set; }
        public bool HasAmount { get; set; }
        public string AmountText { get; set; }
        public DepartmentTotal() { Department="";AmountText=""; }
    }
    public sealed class DepartmentAnomaly {
        public int SheetRow { get; set; }
        public string Cell { get; set; }
        public string Value { get; set; }
        public string ValueText { get; set; }
        public string Reason { get; set; }
        public string Kind { get; set; }
        public DepartmentAnomaly() { Cell="";Value="";ValueText="";Reason="";Kind=""; }
    }
    public sealed class DepartmentSummaryResult {
        public string FileName { get; set; }
        public string SheetTitle { get; set; }
        public int DepartmentColumn { get; set; }
        public int AmountColumn { get; set; }
        public string DepartmentColumnLabel { get; set; }
        public string AmountColumnLabel { get; set; }
        public string AmountBasis { get; set; }
        public int FormulaAmounts { get; set; }
        public List<DepartmentTotal> Totals { get; set; }
        public List<DepartmentAnomaly> Anomalies { get; set; }
        public DepartmentSummaryResult() {
            FileName="";SheetTitle="";DepartmentColumnLabel="";AmountColumnLabel="";AmountBasis=DepartmentSummary.AmountBasis;
            Totals=new List<DepartmentTotal>();Anomalies=new List<DepartmentAnomaly>();
        }
    }

    public static class DepartmentSummary {
        public const string AmountBasis="数值单元格按文件保存的值计入（科学计数法同样识别），普通十进制数字文本按原值计入，零和负数同样计入；公式单元格采用文件已保存的计算结果，不重新计算；布尔值、错误值和日期不作为金额。";
        static readonly Regex PlainDecimal=new Regex(@"^[+-]?(\d+(\.\d*)?|\.\d+)$",RegexOptions.CultureInvariant);
        static string Cell(int column,int row) { return DocumentInput.ColumnName(column)+(row+1); }
        static string Type(WorkbookSheet sheet,string coordinate) {
            if(sheet==null||sheet.Types==null)return null;
            string value;
            return sheet.Types.TryGetValue(coordinate,out value)?value:null;
        }
        static string Text(List<string> cells,int column) { return cells!=null&&column>=0&&column<cells.Count?(cells[column]??""):""; }
        static bool Blank(List<string> cells) {
            if(cells==null)return true;
            foreach(string value in cells)if(!String.IsNullOrWhiteSpace(value))return false;
            return true;
        }
        static DepartmentAnomaly Anomaly(int sheetRow,string cell,string value,string kind,string reason) {
            return new DepartmentAnomaly { SheetRow=sheetRow,Cell=cell,Value=value,ValueText=String.IsNullOrWhiteSpace(value)?"（空）":value,Kind=kind,Reason=reason };
        }
        public static List<DepartmentColumnInfo> Columns(WorkbookSheet sheet) {
            var columns=new List<DepartmentColumnInfo>();
            if(sheet==null||sheet.Cells==null||sheet.Cells.Count==0)return columns;
            var header=sheet.Cells[0];
            if(header==null||!header.Any(value=>!String.IsNullOrWhiteSpace(value)))return columns;
            int width=header.Count;
            foreach(var row in sheet.Cells)if(row!=null)width=Math.Max(width,row.Count);
            for(int index=0;index<width;index++) {
                string title=index<header.Count?(header[index]??"").Trim():"";
                columns.Add(new DepartmentColumnInfo {
                    Index=index,Letter=DocumentInput.ColumnName(index),Header=title,
                    Label=DocumentInput.ColumnName(index)+" · "+(title.Length==0?"（无表头）":title)
                });
            }
            return columns;
        }
        public static bool TryAmount(string text,out decimal value) { return TryAmount(text,null,out value); }
        public static bool TryAmount(string text,string type,out decimal value) {
            value=0;string trimmed=(text??"").Trim();
            if(trimmed.Length==0)return false;
            if(String.Equals(type,"b",StringComparison.Ordinal)||String.Equals(type,"e",StringComparison.Ordinal)||String.Equals(type,"d",StringComparison.Ordinal))return false;
            if(String.Equals(type,"n",StringComparison.Ordinal))
                return Decimal.TryParse(trimmed,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint|NumberStyles.AllowExponent,CultureInfo.InvariantCulture,out value);
            if(!PlainDecimal.IsMatch(trimmed))return false;
            return Decimal.TryParse(trimmed,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out value);
        }
        public static string FormatAmount(decimal value) {
            return value==Decimal.Round(value,2)
                ?value.ToString("0.00",CultureInfo.InvariantCulture)
                :value.ToString("0.############################",CultureInfo.InvariantCulture);
        }
        public static DepartmentSummaryResult Run(Attachment workbook,int departmentColumn,int amountColumn) { return Run(workbook,departmentColumn,amountColumn,CancellationToken.None); }
        public static DepartmentSummaryResult Run(Attachment workbook,int departmentColumn,int amountColumn,CancellationToken cancel) {
            if(workbook==null)throw new InvalidDataException("缺少文件：请导入一份只有一张工作表的 .xlsx 付款表。");
            if(workbook.Sheets==null||workbook.Sheets.Count!=1)
                throw new InvalidDataException("按部门汇总要求工作簿只有一张工作表；当前为 "+(workbook.Sheets==null?0:workbook.Sheets.Count)+" 张。");
            var sheet=workbook.Sheets[0];
            var columns=Columns(sheet);
            if(columns.Count==0)throw new InvalidDataException("首行没有列名，无法选择部门所在列和实付金额所在列。");
            if(departmentColumn<0||amountColumn<0)throw new InvalidDataException("请选择部门所在列和实付金额所在列。");
            if(departmentColumn>=columns.Count||amountColumn>=columns.Count)throw new InvalidDataException("所选列超出首行列名范围。");
            if(departmentColumn==amountColumn)throw new InvalidDataException("部门所在列和实付金额所在列不能是同一列（当前同为 "+columns[departmentColumn].Letter+" 列）。");
            var result=new DepartmentSummaryResult {
                FileName=workbook.Name,SheetTitle=sheet.Title,DepartmentColumn=departmentColumn,AmountColumn=amountColumn,
                DepartmentColumnLabel=columns[departmentColumn].Label,AmountColumnLabel=columns[amountColumn].Label
            };
            var order=new List<string>();
            var totals=new Dictionary<string,DepartmentTotal>(StringComparer.Ordinal);
            for(int index=1;index<sheet.Cells.Count;index++) {
                if((index&255)==0)cancel.ThrowIfCancellationRequested();
                var cells=sheet.Cells[index];
                if(Blank(cells))continue;
                int sheetRow=index+1;
                string department=Text(cells,departmentColumn).Trim();
                if(department.Length==0) {
                    result.Anomalies.Add(Anomaly(sheetRow,Cell(departmentColumn,index),Text(cells,departmentColumn),"部门为空",
                        "部门为空，该行不进入任何部门的付款笔数或金额合计。"));
                    continue;
                }
                DepartmentTotal total;
                if(!totals.TryGetValue(department,out total)) {
                    total=new DepartmentTotal { Department=department };totals.Add(department,total);order.Add(department);
                }
                total.Payments++;
                string rawAmount=Text(cells,amountColumn),coordinate=Cell(amountColumn,index);
                string type=Type(sheet,coordinate);
                bool formula=sheet.Formulas!=null&&sheet.Formulas.ContainsKey(coordinate);
                if(String.IsNullOrWhiteSpace(rawAmount)) {
                    result.Anomalies.Add(Anomaly(sheetRow,coordinate,rawAmount,formula?"金额公式无保存值":"金额为空",
                        formula
                            ?"金额公式没有保存的计算结果，本行仍计一笔，金额不计入合计；请先在 Excel 中重新计算并保存该文件。"
                            :"金额为空，本行仍计一笔，金额不计入合计。"));
                    continue;
                }
                if(String.Equals(type,"b",StringComparison.Ordinal)||String.Equals(type,"e",StringComparison.Ordinal)||String.Equals(type,"d",StringComparison.Ordinal)) {
                    bool boolean=String.Equals(type,"b",StringComparison.Ordinal),error=String.Equals(type,"e",StringComparison.Ordinal);
                    result.Anomalies.Add(Anomaly(sheetRow,coordinate,rawAmount,
                        boolean?"金额为布尔值":error?"金额为错误值":"金额为日期",
                        (boolean?"金额单元格是布尔值（TRUE/FALSE），不能作为金额；"
                            :error?"金额单元格是 Excel 错误值，不能作为金额；"
                            :"金额单元格是日期，不能作为金额；")+"本行仍计一笔，金额不计入合计。"));
                    continue;
                }
                decimal amount;
                if(!TryAmount(rawAmount,type,out amount)) {
                    result.Anomalies.Add(Anomaly(sheetRow,coordinate,rawAmount,"金额无法识别",
                        "金额无法识别为十进制数字，本行仍计一笔，金额不计入合计。"));
                    continue;
                }
                if(formula)result.FormulaAmounts++;
                total.Amount+=amount;total.HasAmount=true;
            }
            foreach(string department in order) {
                var total=totals[department];
                total.AmountText=total.HasAmount?FormatAmount(total.Amount):"无有效金额";
                result.Totals.Add(total);
            }
            return result;
        }
        public static string Report(DepartmentSummaryResult result) {
            if(result==null)throw new ArgumentNullException("result");
            var text=new StringBuilder();
            text.AppendLine("# 按部门汇总");
            text.AppendLine();
            text.Append("文件：").AppendLine(result.FileName);
            text.Append("工作表：").AppendLine(result.SheetTitle);
            text.Append("部门所在列：").AppendLine(result.DepartmentColumnLabel);
            text.Append("实付金额所在列：").AppendLine(result.AmountColumnLabel);
            text.Append("金额取值：").AppendLine(result.AmountBasis??AmountBasis);
            if(result.FormulaAmounts>0)text.Append("公式金额：").Append(result.FormulaAmounts).AppendLine(" 行金额来自公式，采用文件已保存的计算结果。");
            text.AppendLine();
            text.AppendLine("| 部门 | 付款笔数 | 金额合计 |");
            text.AppendLine("| --- | ---: | ---: |");
            foreach(var total in result.Totals)
                text.Append("| ").Append(total.Department).Append(" | ").Append(total.Payments).Append(" | ").Append(total.AmountText).AppendLine(" |");
            text.AppendLine();
            text.AppendLine("## 需要人工检查的行");
            if(result.Anomalies.Count==0)text.AppendLine("没有需要人工检查的行。");
            foreach(var item in result.Anomalies)
                text.Append("- 第 ").Append(item.SheetRow).Append(" 行 ").Append(item.Cell)
                    .Append("：原值「").Append(String.IsNullOrWhiteSpace(item.Value)?"（空）":item.Value)
                    .Append("」；原因：").AppendLine(item.Reason);
            return text.ToString().TrimEnd();
        }
    }
}
