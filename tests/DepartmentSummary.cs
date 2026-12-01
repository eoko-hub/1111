using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using OfficeAssistant.Four;

static class DepartmentSummaryTests {
    static int count;
    static void Check(bool valid,string name) { if(!valid)throw new Exception("FAIL "+name);count++;Console.WriteLine("PASS "+name); }
    static string Cell(int row,int column) { return DocumentInput.ColumnName(column-1)+row; }
    static string Escape(string value) { return System.Security.SecurityElement.Escape(value); }
    static string Text(int row,int column,string value) {
        return "<c r=\""+Cell(row,column)+"\" t=\"inlineStr\"><is><t xml:space=\"preserve\">"+Escape(value)+"</t></is></c>";
    }
    static string Number(int row,int column,string value) {
        return value==null?"":"<c r=\""+Cell(row,column)+"\"><v>"+value+"</v></c>";
    }
    static string Formula(int row,int column,string formula,string cached) {
        return "<c r=\""+Cell(row,column)+"\"><f>"+Escape(formula)+"</f>"+(cached==null?"":"<v>"+cached+"</v>")+"</c>";
    }
    static string Boolean(int row,int column,string value) {
        return "<c r=\""+Cell(row,column)+"\" t=\"b\"><v>"+value+"</v></c>";
    }
    static string Error(int row,int column,string value) {
        return "<c r=\""+Cell(row,column)+"\" t=\"e\"><v>"+Escape(value)+"</v></c>";
    }
    sealed class Book {
        public readonly List<string> Names=new List<string>();
        public readonly List<List<string>> Rows=new List<List<string>>();
        public Book(string name) { Add(name); }
        public Book Add(string name) { Names.Add(name);Rows.Add(new List<string>());return this; }
        public Book Row(int sheet,int row,params string[] cells) { Rows[sheet].Add("<row r=\""+row+"\">"+String.Concat(cells)+"</row>");return this; }
        public void Save(string path) {
            var types=new StringBuilder("<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
            var sheets=new StringBuilder();var rels=new StringBuilder("<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for(int index=0;index<Names.Count;index++) {
                types.Append("<Override PartName=\"/xl/worksheets/sheet"+(index+1)+".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                sheets.Append("<sheet name=\"").Append(Escape(Names[index])).Append("\" sheetId=\"").Append(index+1).Append("\" r:id=\"rId").Append(index+1).Append("\"/>");
                rels.Append("<Relationship Id=\"rId").Append(index+1).Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet").Append(index+1).Append(".xml\"/>");
            }
            types.Append("</Types>");rels.Append("</Relationships>");
            using(var zip=ZipFile.Open(path,ZipArchiveMode.Create)) {
                Entry(zip,"[Content_Types].xml",types.ToString());
                Entry(zip,"_rels/.rels","<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Entry(zip,"xl/workbook.xml","<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>"+sheets+"</sheets></workbook>");
                Entry(zip,"xl/_rels/workbook.xml.rels",rels.ToString());
                for(int index=0;index<Names.Count;index++)
                    Entry(zip,"xl/worksheets/sheet"+(index+1)+".xml","<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"+String.Concat(Rows[index])+"</sheetData></worksheet>");
            }
        }
    }
    static void Entry(ZipArchive zip,string name,string value) { using(var writer=new StreamWriter(zip.CreateEntry(name).Open(),new UTF8Encoding(false)))writer.Write(value); }
    static Book Acceptance() {
        var book=new Book("部门付款");
        book.Row(0,1,Text(1,1,"流水号"),Text(1,2,"实付金额"),Text(1,3,"部门"));
        book.Row(0,2,Text(2,1,"P001"),Number(2,2,"1200.5"),Text(2,3,"财务部"));
        book.Row(0,3,Text(3,1,"P002"),Number(3,2,"800"),Text(3,3,"财务部"));
        book.Row(0,4,Text(4,1,"P003"),Text(4,3,"财务部"));
        book.Row(0,5,Text(5,1,"P004"),Number(5,2,"350"),Text(5,3,"行政部"));
        book.Row(0,6,Text(6,1,"P005"),Text(6,2,"待确认"),Text(6,3,"行政部"));
        book.Row(0,7,Text(7,1,"P006"),Number(7,2,"-50"),Text(7,3," 行政部 "));
        book.Row(0,8,Text(8,1,"P007"),Number(8,2,"100"));
        book.Row(0,10,Text(10,1,"P008"),Number(10,2,"0"),Text(10,3,"行政部"));
        book.Row(0,11,Text(11,1,"P009"),Text(11,3,"采购部"));
        return book;
    }
    static Book Swapped() {
        var book=new Book("部门付款");
        book.Row(0,1,Text(1,1,"流水号"),Text(1,2,"部门"),Text(1,3,"实付金额"));
        book.Row(0,2,Text(2,1,"P001"),Text(2,2,"财务部"),Number(2,3,"1200.5"));
        book.Row(0,3,Text(3,1,"P002"),Text(3,2,"财务部"),Number(3,3,"800"));
        book.Row(0,4,Text(4,1,"P003"),Text(4,2,"财务部"));
        book.Row(0,5,Text(5,1,"P004"),Text(5,2,"行政部"),Number(5,3,"350"));
        book.Row(0,6,Text(6,1,"P005"),Text(6,2,"行政部"),Text(6,3,"待确认"));
        book.Row(0,7,Text(7,1,"P006"),Text(7,2," 行政部 "),Number(7,3,"-50"));
        book.Row(0,8,Text(8,1,"P007"),Number(8,3,"100"));
        book.Row(0,10,Text(10,1,"P008"),Text(10,2,"行政部"),Number(10,3,"0"));
        book.Row(0,11,Text(11,1,"P009"),Text(11,2,"采购部"));
        return book;
    }
    static DepartmentTotal Total(DepartmentSummaryResult result,string department) {
        return result.Totals.SingleOrDefault(total=>total.Department==department);
    }
    static string CellList(DepartmentSummaryResult result) { return String.Join(",",result.Anomalies.Select(item=>item.Cell)); }
    static string Failure(Action action) {
        try { action(); }catch(Exception error) { return error.Message; }return "";
    }
    static void Run(string[] args) {
        string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
        var repo=new Repository(Path.Combine(root,"data"));var app=new Installation(Path.GetFullPath(args[1]));
        var reader=new DocumentInput(app,repo);var token=CancellationToken.None;
        string acceptance=Path.Combine(root,"付款表.xlsx");Acceptance().Save(acceptance);
        var file=reader.Read(acceptance,token);
        var result=DepartmentSummary.Run(file,2,1,token);
        Check(result.FileName==file.Name&&result.SheetTitle=="部门付款"&&result.DepartmentColumnLabel=="C · 部门"&&result.AmountColumnLabel=="B · 实付金额","summary names the file, sheet and both selected columns");
        Check(result.Totals.Select(total=>total.Department).SequenceEqual(new[]{"财务部","行政部","采购部"}),"departments are grouped in first-seen order");
        Check(Total(result,"财务部").Payments==3&&Total(result,"财务部").AmountText=="2000.50","finance department counts 3 payments and 2000.50 including the blank amount row");
        Check(Total(result,"行政部").Payments==4&&Total(result,"行政部").AmountText=="300.00","administration department trims padded names and adds up 350, -50 and 0");
        Check(Total(result,"采购部").Payments==1&&!Total(result,"采购部").HasAmount&&Total(result,"采购部").AmountText=="无有效金额","a department without any valid amount keeps its count and reports no valid amount");
        Check(result.Anomalies.Count==4&&CellList(result)=="B4,B6,C8,B11","the four expected cells are the only anomalies, in worksheet row order");
        Check(result.Anomalies.Select(item=>item.SheetRow).SequenceEqual(new[]{4,6,8,11}),"anomalies keep the original worksheet row numbers");
        Check(result.Anomalies[0].Kind=="金额为空"&&result.Anomalies[1].Kind=="金额无法识别"&&result.Anomalies[2].Kind=="部门为空"&&result.Anomalies[3].Kind=="金额为空","each anomaly carries its own reason kind");
        Check(result.Anomalies[1].Value=="待确认"&&result.Anomalies[2].Value==""&&result.Anomalies[0].Value=="","anomalies keep the original cell value, including empties");
        Check(!result.Anomalies.Any(item=>item.SheetRow==9),"the fully blank worksheet row is ignored instead of reported");
        var report=DepartmentSummary.Report(result);
        Check(report.Contains("文件：")&&report.Contains("工作表：部门付款")&&report.Contains("部门所在列：C · 部门")&&report.Contains("实付金额所在列：B · 实付金额"),"report restates the file, sheet and selected columns");
        Check(report.Contains("| 财务部 | 3 | 2000.50 |")&&report.Contains("| 行政部 | 4 | 300.00 |")&&report.Contains("| 采购部 | 1 | 无有效金额 |"),"report table matches the hand-checked amounts");
        Check(report.Contains("不重新计算")&&report.Contains("零和负数"),"report states how the amounts are taken from the workbook");
        Check(report.Contains("第 4 行 B4")&&report.Contains("第 6 行 B6")&&report.Contains("第 8 行 C8")&&report.Contains("第 11 行 B11")&&!report.Contains("第 9 行"),"report lists every anomaly with row and cell, and skips the blank row");
        var swappedPath=Path.Combine(root,"对调付款表.xlsx");Swapped().Save(swappedPath);
        var swapped=DepartmentSummary.Run(reader.Read(swappedPath,token),1,2,token);
        Check(swapped.Totals.Select(total=>total.Department+"|"+total.Payments+"|"+total.AmountText)
            .SequenceEqual(result.Totals.Select(total=>total.Department+"|"+total.Payments+"|"+total.AmountText)),"reordered columns give identical counts and amounts when reselected by header");
        Check(CellList(swapped)=="C4,C6,B8,C11"&&swapped.DepartmentColumnLabel=="B · 部门"&&swapped.AmountColumnLabel=="C · 实付金额","reordered columns move the reported anomaly cells with the data");
        var zero=new Book("正负相抵");
        zero.Row(0,1,Text(1,1,"部门"),Text(1,2,"金额"));
        zero.Row(0,2,Text(2,1,"甲部门"),Number(2,2,"50"));
        zero.Row(0,3,Text(3,1,"甲部门"),Number(3,2,"-50"));
        zero.Row(0,4,Text(4,1,"乙部门"),Text(4,2,"未定"));
        string zeroPath=Path.Combine(root,"正负相抵.xlsx");zero.Save(zeroPath);
        var zeroed=DepartmentSummary.Run(reader.Read(zeroPath,token),0,1,token);
        Check(Total(zeroed,"甲部门").HasAmount&&Total(zeroed,"甲部门").AmountText=="0.00","valid amounts that add up to zero display as zero rather than no valid amount");
        Check(!Total(zeroed,"乙部门").HasAmount&&Total(zeroed,"乙部门").AmountText=="无有效金额"&&Total(zeroed,"乙部门").Payments==1,"a department with only invalid amounts differs from a real zero total");
        var formula=new Book("公式金额");
        formula.Row(0,1,Text(1,1,"部门"),Text(1,2,"金额"));
        formula.Row(0,2,Text(2,1,"财务部"),Formula(2,2,"100*4","400"));
        formula.Row(0,3,Text(3,1,"财务部"),Formula(3,2,"1+1",null));
        formula.Row(0,4,Text(4,1,"财务部"),Number(4,2,"100"));
        string formulaPath=Path.Combine(root,"公式金额.xlsx");formula.Save(formulaPath);
        var computed=DepartmentSummary.Run(reader.Read(formulaPath,token),0,1,token);
        Check(Total(computed,"财务部").AmountText=="500.00"&&Total(computed,"财务部").Payments==3&&computed.FormulaAmounts==1,"a saved formula result is used at its stored value and the worksheet count still counts the unsaved formula row");
        Check(computed.Anomalies.Count==1&&computed.Anomalies[0].Cell=="B3"&&computed.Anomalies[0].Kind=="金额公式无保存值"&&computed.Anomalies[0].Reason.Contains("重新计算"),"a formula without a saved result is reported instead of being guessed");
        Check(DepartmentSummary.Report(computed).Contains("公式金额：1 行"),"report states how many amounts came from stored formula results");
        var kinds=new Book("类型区分");
        kinds.Row(0,1,Text(1,1,"部门"),Text(1,2,"金额"));
        kinds.Row(0,2,Text(2,1,"财务部"),Boolean(2,2,"1"));
        kinds.Row(0,3,Text(3,1,"财务部"),Number(3,2,"1E-6"));
        kinds.Row(0,4,Text(4,1,"财务部"),Text(4,2,"TRUE"));
        kinds.Row(0,5,Text(5,1,"财务部"),Error(5,2,"#DIV/0!"));
        string kindsPath=Path.Combine(root,"类型区分.xlsx");kinds.Save(kindsPath);
        var typed=DepartmentSummary.Run(reader.Read(kindsPath,token),0,1,token);
        Check(Total(typed,"财务部").Payments==4&&Total(typed,"财务部").HasAmount&&Total(typed,"财务部").AmountText=="0.000001","a real Excel boolean is not counted as money while a scientific-notation number still is");
        Check(!typed.Anomalies.Any(item=>item.Cell=="B3"),"a numeric cell stored in scientific notation is accepted instead of being reported");
        Check(typed.Anomalies.Count==3&&typed.Anomalies[0].Cell=="B2"&&typed.Anomalies[0].Kind=="金额为布尔值"&&typed.Anomalies[1].Cell=="B4"&&typed.Anomalies[2].Cell=="B5"&&typed.Anomalies[2].Kind=="金额为错误值","boolean cells and Excel error cells are reported instead of becoming 1 or 0");
        Check(typed.Anomalies[0].Value=="1"&&typed.Anomalies[1].Value=="TRUE","the anomaly keeps the original cell text, so a boolean is not silently rewritten as an amount");
        decimal scientific,rejected;
        Check(DepartmentSummary.TryAmount("1E-6","n",out scientific)&&scientific==0.000001m,"scientific notation is accepted for numeric cells");
        Check(!DepartmentSummary.TryAmount("1","b",out rejected)&&!DepartmentSummary.TryAmount("#DIV/0!","e",out rejected),"boolean and error cells are never read as amounts");
        Check(!DepartmentSummary.TryAmount("1e5",null,out rejected)&&!DepartmentSummary.TryAmount("1e5","inlineStr",out rejected),"exponent-looking text is still rejected because it is not a plain decimal");
        decimal padded,negative,thousands,word,exponent,blank;
        Check(DepartmentSummary.TryAmount(" 800 ",out padded)&&padded==800m,"plain decimal text with padding is accepted");
        Check(DepartmentSummary.TryAmount("-50.25",out negative)&&negative==-50.25m,"negative decimal text is a valid amount");
        Check(!DepartmentSummary.TryAmount("1,200",out thousands)&&!DepartmentSummary.TryAmount("待确认",out word)&&!DepartmentSummary.TryAmount("1e5",out exponent)&&!DepartmentSummary.TryAmount("",out blank),"thousands separators, words, exponents and empty text are not treated as amounts");
        Check(DepartmentSummary.FormatAmount(2000.5m)=="2000.50"&&DepartmentSummary.FormatAmount(300m)=="300.00"&&DepartmentSummary.FormatAmount(0m)=="0.00"&&DepartmentSummary.FormatAmount(0.123456m)=="0.123456","amounts show two decimals and keep finer values exactly");
        var workbook=reader.Read(acceptance,token);
        Check(Failure(()=>DepartmentSummary.Run(null,2,1,token)).Contains("缺少文件"),"a missing workbook is rejected with a clear message");
        Check(Failure(()=>DepartmentSummary.Run(workbook,-1,1,token)).Contains("请选择部门所在列和实付金额所在列"),"unselected columns are rejected with a clear message");
        Check(Failure(()=>DepartmentSummary.Run(workbook,1,1,token)).Contains("不能是同一列"),"selecting the same column twice is rejected with a clear message");
        Check(Failure(()=>DepartmentSummary.Run(workbook,7,1,token)).Contains("超出首行列名范围"),"a column outside the header row is rejected");
        var multi=new Book("表一");multi.Add("表二");
        multi.Row(0,1,Text(1,1,"部门"),Text(1,2,"金额"));multi.Row(1,1,Text(1,1,"部门"),Text(1,2,"金额"));
        string multiPath=Path.Combine(root,"两个工作表.xlsx");multi.Save(multiPath);
        Check(Failure(()=>DepartmentSummary.Run(reader.Read(multiPath,token),0,1,token)).Contains("只有一张工作表"),"a workbook with two worksheets is rejected");
        var headless=new Book("无表头");headless.Row(0,1,"");headless.Row(0,2,Text(2,1,"财务部"),Number(2,2,"10"));
        string headlessPath=Path.Combine(root,"无表头.xlsx");headless.Save(headlessPath);
        Check(Failure(()=>DepartmentSummary.Run(reader.Read(headlessPath,token),0,1,token)).Contains("首行没有列名"),"an empty first row cannot produce column choices");
        var columns=DepartmentSummary.Columns(workbook.Sheets[0]);
        Check(columns.Count==3&&columns[0].Label=="A · 流水号"&&columns[2].Label=="C · 部门","column choices combine the column letter and the header text");
        var task=new OfficeTask { Feature="表格分析",Title="部门汇总" };
        task.Attachments.Add(workbook);task.DepartmentSummary=result;
        repo.Record(task,"按部门汇总","C · 部门、B · 实付金额",report,"完成");
        var reopened=repo.Load(task.Id);
        Check(reopened.DepartmentSummary!=null&&reopened.DepartmentSummary.Totals.Count==3
            &&Total(reopened.DepartmentSummary,"财务部").AmountText=="2000.50"&&reopened.DepartmentSummary.Anomalies.Count==4,"the structured summary is saved with the task history");
        Check(reopened.Events.Last().Action=="按部门汇总"&&reopened.Events.Last().Output.Contains("2000.50"),"the summary also appears in the task event history");
        Check(JsonText.Read<OfficeTask>("{\"Attachments\":[],\"Events\":[],\"LearningIds\":[],\"ImageNames\":[]}").DepartmentSummary==null,"older task snapshots without a department summary remain readable");
        if(args.Length>2&&Directory.Exists(args[2])) {
            string sample=Path.Combine(args[2],"付款表.xlsx");
            if(File.Exists(sample)) {
                var shipped=DepartmentSummary.Run(reader.Read(sample,token),2,1,token);
                Check(shipped.Totals.Select(total=>total.Department+"|"+total.Payments+"|"+total.AmountText)
                    .SequenceEqual(new[]{"财务部|3|2000.50","行政部|4|300.00","采购部|1|无有效金额"})&&CellList(shipped)=="B4,B6,C8,B11","the shipped example workbook reproduces the hand-checked table");
            } else Check(false,"the shipped example workbook is present in examples");
        }
        Console.WriteLine("PASS ALL "+count);
    }
    static void Main(string[] args) { try { Console.OutputEncoding=Encoding.UTF8;Run(args); }catch(Exception error) { Console.Error.WriteLine(error);Environment.ExitCode=1; } }
}
