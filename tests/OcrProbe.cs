using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using OfficeAssistant.Four;

public static class OcrProbe {
    static void Show(string title,List<OcrWord> words,OcrTableResult result) {
        Console.WriteLine();
        Console.WriteLine("=== "+title+(words!=null?" 词数="+words.Count:"")+" 行数="+result.Rows.Count+" 列数="+result.ColumnCount
            +" 竖线分隔="+result.SeparatorTable+" 倍率="+result.Scale+" 需核对="+result.Suspect.Count);
        foreach(var row in result.Rows)Console.WriteLine("    "+String.Join("  ¦  ",row.ToArray()));
        foreach(var note in result.Notes)Console.WriteLine("    * "+note);
    }

    public static int Main(string[] args) {
        Console.OutputEncoding=System.Text.Encoding.UTF8;
        string run=args.Length>0?args[0]:Directory.GetCurrentDirectory();
        string image=Environment.GetEnvironmentVariable("OCR_TEST_IMAGE");
        if(String.IsNullOrEmpty(image))image=args.Length>1?args[1]:Path.Combine(run,"ocr-input.png");
        Console.WriteLine("中文OCR可用="+TableOcrEngine.ChineseAvailable()+" 语言="+TableOcrEngine.AvailableLanguages());
        if(!File.Exists(image)) { Console.WriteLine("缺少测试图片："+image);return 1; }
        Console.WriteLine("测试图片="+image);

        if(Environment.GetEnvironmentVariable("OCR_DUMP_SCALES")=="1") {
            string minTop=Environment.GetEnvironmentVariable("OCR_DUMP_FROM");
            int from=String.IsNullOrEmpty(minTop)?0:Int32.Parse(minTop);
            foreach(double scale in new double[] { 1,1.5,2,3 }) {
                var words=TableOcrEngine.RecognizeAtScale(image,scale).GetAwaiter().GetResult();
                Console.WriteLine();
                Console.WriteLine("--- scale="+scale+" 词="+words.Count+" ---");
                foreach(var w in words.OrderBy(w=>Math.Round(w.Top/14)).ThenBy(w=>w.Left)) {
                    if(w.Top<from)continue;
                    Console.WriteLine(String.Format("y={0,6:0} x={1,6:0}-{2,6:0} [{3}]",w.Top,w.Left,w.Right,w.Text));
                }
            }
            return 0;
        }

        var auto=TableOcrEngine.RecognizeTable(image,0).GetAwaiter().GetResult();
        Show("自动（放大+交叉核对）",null,auto);

        if(auto.Rows.Count>0) {
            Console.WriteLine();
            Console.WriteLine("--- 需核对单元格 ---");
            foreach(var key in auto.Suspect.Take(60)) {
                var parts=key.Split(',');
                int r=int.Parse(parts[0]),c=int.Parse(parts[1]);
                string text=(r<auto.Rows.Count&&c<auto.Rows[r].Count)?auto.Rows[r][c]:"";
                Console.WriteLine("    ("+r+","+c+") = ["+text+"]");
            }
        }
        return auto.Rows.Count>0?0:1;
    }
}
