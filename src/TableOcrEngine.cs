using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage.Streams;
using System.Runtime.InteropServices.WindowsRuntime;

namespace OfficeAssistant.Four {
    /// <summary>一个识别出的文字块：内容 + 在原图上的位置，供表格还原使用。</summary>
    public sealed class OcrWord {
        public string Text="";
        public double Left,Top,Right,Bottom;
        /// <summary>该词在本次识别结果中属于第几条识别行（仅单次识别内有效）。</summary>
        public int Line;
        /// <summary>另一倍率下同一位置的识别结果与它不同，需要人工核对。</summary>
        public bool Unsure;
    }

    /// <summary>从图片里量出来的表格框线（像素坐标）。竖线给列，横线给行。</summary>
    public sealed class OcrGridLines {
        public List<double> Columns=new List<double>();
        public List<double> Rows=new List<double>();
        public bool Valid { get { return Columns.Count>=3&&Rows.Count>=3; } }
    }

    /// <summary>
    /// 图片的"有墨迹"位图，用来判断某个单元格里有没有 OCR 没认出来的笔画。
    /// </summary>
    public sealed class OcrImageInk {
        public int Width,Height;
        byte[] Mask=new byte[0];

        public static OcrImageInk Empty { get { return new OcrImageInk(); } }

        /// <summary>读图并生成墨迹掩码（亮度低于阈值的像素算墨迹）。读失败返回 null。</summary>
        public static OcrImageInk Load(string imagePath) {
            if(String.IsNullOrEmpty(imagePath)||!File.Exists(imagePath))return null;
            try {
                using(var stream=new FileStream(imagePath,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
                using(var source=Image.FromStream(stream)) {
                    int width=source.Width,height=source.Height;
                    if(width<=0||height<=0)return null;
                    using(var bitmap=new Bitmap(width,height,PixelFormat.Format24bppRgb)) {
                        using(var graphics=Graphics.FromImage(bitmap)) {
                            graphics.DrawImage(source,0,0,width,height);
                        }
                        var ink=new OcrImageInk { Width=width,Height=height,Mask=new byte[width*height] };
                        var data=bitmap.LockBits(new Rectangle(0,0,width,height),ImageLockMode.ReadOnly,PixelFormat.Format24bppRgb);
                        try {
                            int stride=data.Stride;
                            var buffer=new byte[stride*height];
                            System.Runtime.InteropServices.Marshal.Copy(data.Scan0,buffer,0,buffer.Length);
                            for(int y=0;y<height;y++) {
                                int rowOffset=y*stride,inkOffset=y*width;
                                for(int x=0;x<width;x++) {
                                    int b=buffer[rowOffset+x*3],g=buffer[rowOffset+x*3+1],r=buffer[rowOffset+x*3+2];
                                    int luma=(r*299+g*587+b*114)/1000;
                                    if(luma<170)ink.Mask[inkOffset+x]=1;
                                }
                            }
                        } finally { bitmap.UnlockBits(data); }
                        return ink;
                    }
                }
            } catch { return null; }
        }

        public bool IsInk(int x,int y) {
            if(Mask.Length==0||x<0||y<0||x>=Width||y>=Height)return false;
            return Mask[y*Width+x]>0;
        }

        /// <summary>统计单元格里"没有被任何文字块覆盖"的墨迹像素数（说明有笔画没认出来）。</summary>
        public int UncoveredInk(double left,double top,double right,double bottom,List<OcrWord> words) {
            if(Mask.Length==0)return 0;
            int x0=(int)Math.Max(1,Math.Floor(left)+2),y0=(int)Math.Max(1,Math.Floor(top)+2);
            int x1=(int)Math.Min(Width-1,Math.Ceiling(right)-2),y1=(int)Math.Min(Height-1,Math.Ceiling(bottom)-2);
            int width=x1-x0,height=y1-y0;
            if(width<=0||height<=0)return 0;
            if((long)width*height>4000000)return 0;
            var covered=new bool[width*height];
            if(words!=null) {
                foreach(var word in words) {
                    int wx0=(int)Math.Max(x0,Math.Floor(word.Left)-2),wy0=(int)Math.Max(y0,Math.Floor(word.Top)-2);
                    int wx1=(int)Math.Min(x1,Math.Ceiling(word.Right)+2),wy1=(int)Math.Min(y1,Math.Ceiling(word.Bottom)+2);
                    for(int y=wy0;y<wy1;y++) {
                        int rowOffset=(y-y0)*width;
                        for(int x=wx0;x<wx1;x++)covered[rowOffset+(x-x0)]=true;
                    }
                }
            }
            int count=0;
            for(int y=y0;y<y1;y++) {
                int rowOffset=(y-y0)*width;
                for(int x=x0;x<x1;x++) {
                    if(Mask[y*Width+x]>0&&!covered[rowOffset+(x-x0)])count++;
                }
            }
            return count;
        }

        /// <summary>
        /// 量表格框线：真正的框线是"一条连续不断的线"，而文字列只是断断续续的笔画。
        /// 所以按"最长连续墨迹长度"判断，而不是按墨迹总数，避免把一列对齐的 + 号当成竖线。
        /// </summary>
        public static OcrGridLines DetectGrid(OcrImageInk ink) {
            var grid=new OcrGridLines();
            if(ink==null||ink.Mask.Length==0)return grid;
            int width=ink.Width,height=ink.Height;
            var columnRuns=new int[width];
            var rowRuns=new int[height];
            for(int x=0;x<width;x++) {
                int run=0,best=0;
                for(int y=0;y<height;y++) {
                    if(ink.Mask[y*width+x]>0) { run++;if(run>best)best=run; }
                    else run=0;
                }
                columnRuns[x]=best;
            }
            for(int y=0;y<height;y++) {
                int offset=y*width,run=0,best=0;
                for(int x=0;x<width;x++) {
                    if(ink.Mask[offset+x]>0) { run++;if(run>best)best=run; }
                    else run=0;
                }
                rowRuns[y]=best;
            }
            grid.Columns=FindLines(columnRuns,(int)(height*0.35));
            grid.Rows=FindLines(rowRuns,(int)(width*0.30));
            return grid;
        }

        static List<double> FindLines(int[] runs,int threshold) {
            var lines=new List<double>();
            int start=-1;
            for(int i=0;i<runs.Length;i++) {
                if(runs[i]>=threshold) { if(start<0)start=i; }
                else if(start>=0) { lines.Add((start+i-1)/2.0);start=-1; }
            }
            if(start>=0)lines.Add((start+runs.Length-1)/2.0);
            return lines;
        }
    }

    /// <summary>一个需要单独再识别一次的单元格（整页识别时漏了笔画）。</summary>
    public sealed class OcrCellBox {
        public int Row,Column;
        public double Left,Top,Right,Bottom;
    }

    /// <summary>一次表格识别的完整结果（行列、需核对单元格、诊断信息）。</summary>
    public sealed class OcrTableResult {
        public List<List<string>> Rows=new List<List<string>>();
        /// <summary>需人工核对的单元格，键为"行,列"（含表头行，从 0 开始）。</summary>
        public HashSet<string> Suspect=new HashSet<string>();
        public double Scale=1;
        public int WordCount=0;
        public int ColumnCount=0;
        public bool SeparatorTable=false;
        /// <summary>列是按图片里的表格框线取出来的。</summary>
        public bool Grided=false;
        /// <summary>左侧 Excel 行号是否被自动剥离。</summary>
        public bool RowNumbersStripped=false;
        /// <summary>表格框线之外的标题（可能识别不准，仅作参考，不放进表格）。</summary>
        public string Caption="";
        /// <summary>需要单独再识别一次的单元格（整页识别漏了笔画）。</summary>
        public List<OcrCellBox> Recheck=new List<OcrCellBox>();
        public List<string> Notes=new List<string>();
    }

    /// <summary>
    /// 使用 Windows 系统自带 OCR（Windows.Media.Ocr）识别图片中的文字与坐标。
    /// 本地运行、不联网、不产生费用；需要系统安装中文 OCR 语言包。
    ///
    /// 提高准确率与对齐质量的手段（全部是真实计算，没有样例数据）：
    /// 1) 放大后识别：先试算字高，字太小就按 2~4 倍双三次放大再识别，
    ///    小字符和符号（竖线 |、括号、箭头）识别率明显提高；
    /// 2) 双倍率交叉核对：另一倍率的结果只用来判断"这个字认不准"，不改文字；
    /// 3) 字符归一与定点修复：全角转半角、｜丨《 等竖线类误读归一、Ctrl/CtrI 前缀纠错、F 键统一；
    /// 4) 表格还原：先看这一页是不是"竖线分隔"表格——如果是，按每行竖线的序号切列
    ///    （竖线 x 位置逐行不同也能正确切），全表列数恒定，一列一列对得齐；
    ///    不是竖线表格，再用"全表共同空白通道"找列边界。
    /// </summary>
    public static class TableOcrEngine {
        const uint MaxSide=8000;

        public static bool ChineseAvailable() {
            try { return OcrEngine.AvailableRecognizerLanguages.Any(lang=>lang.LanguageTag.StartsWith("zh",StringComparison.OrdinalIgnoreCase)); }
            catch { return false; }
        }

        public static string AvailableLanguages() {
            try { return String.Join("、",OcrEngine.AvailableRecognizerLanguages.Select(lang=>lang.LanguageTag).ToArray()); }
            catch { return "（无法读取）"; }
        }

        static OcrEngine CreateEngine() {
            OcrEngine engine=null;
            try { engine=OcrEngine.TryCreateFromLanguage(new Windows.Globalization.Language("zh-CN")); } catch { }
            if(engine==null) { try { engine=OcrEngine.TryCreateFromLanguage(new Windows.Globalization.Language("zh-Hans-CN")); } catch { } }
            if(engine==null)engine=OcrEngine.TryCreateFromUserProfileLanguages();
            return engine;
        }

        // ---------------------------------------------------------------- 识别

        /// <summary>识别图片：自动放大 + 双倍率交叉核对，返回按原图坐标的文字块。</summary>
        public static async Task<List<OcrWord>> Recognize(string imagePath) {
            return (await RecognizeCore(imagePath,null)).Words;
        }

        /// <summary>识别图片并返回完整表格结果（含倍率、需核对单元格、诊断信息）。</summary>
        public static async Task<OcrTableResult> RecognizeTable(string imagePath,double forcedScale) {
            var page=await RecognizeCore(imagePath,forcedScale>0?(double?)forcedScale:null);
            var ink=OcrImageInk.Load(imagePath);
            var grid=ink!=null?OcrImageInk.DetectGrid(ink):null;
            var result=ToTableResult(page.Words,grid,ink);
            result.Scale=page.Scale;
            await RecheckCells(imagePath,result);
            return result;
        }

        /// <summary>
        /// 对"有笔画没认出来"的单元格单独再识别一次。
        /// 整页识别时个别字（尤其行尾的字、符号）会被漏掉；把那一格单独裁出来放大再认，通常能补回来。
        /// 只有新结果比原结果更完整（包含原文字且更长）时才采用，绝不删字。
        /// </summary>
        static async Task RecheckCells(string imagePath,OcrTableResult result) {
            if(result==null||result.Recheck.Count==0||result.Rows.Count==0)return;
            int improved=0;
            foreach(var box in result.Recheck) {
                if(box.Row<0||box.Row>=result.Rows.Count)continue;
                if(box.Column<0||box.Column>=result.Rows[box.Row].Count)continue;
                string current=result.Rows[box.Row][box.Column];
                string candidate=await RecognizeCell(imagePath,box);
                if(String.IsNullOrEmpty(candidate))continue;
                string cleaned=CleanField(candidate,result.SeparatorTable);
                if(!BetterText(cleaned,current))continue;
                result.Rows[box.Row][box.Column]=cleaned;
                improved++;
                result.Notes.Add("第 "+(box.Row+1)+" 行第 "+(box.Column+1)+" 格整页漏字，单独放大重识别后补成「"+cleaned+"」。");
            }
            if(improved>0)result.Notes.Add("共 "+improved+" 格通过「单元格放大重识别」补回漏掉的字。");
        }

        /// <summary>把一格单独裁出来（四周留白），放大 2 倍识别，返回该格的文字。</summary>
        static async Task<string> RecognizeCell(string imagePath,OcrCellBox box) {
            string temp=null;
            try {
                int padding=10;
                using(var stream=new FileStream(imagePath,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
                using(var source=Image.FromStream(stream)) {
                    int x0=(int)Math.Max(0,Math.Floor(box.Left)-padding),y0=(int)Math.Max(0,Math.Floor(box.Top)-padding);
                    int x1=(int)Math.Min(source.Width,Math.Ceiling(box.Right)+padding),y1=(int)Math.Min(source.Height,Math.Ceiling(box.Bottom)+padding);
                    int width=x1-x0,height=y1-y0;
                    if(width<8||height<8)return null;
                    using(var crop=new Bitmap(width,height,PixelFormat.Format32bppArgb)) {
                        using(var graphics=Graphics.FromImage(crop)) {
                            graphics.DrawImage(source,new Rectangle(0,0,width,height),new Rectangle(x0,y0,width,height),GraphicsUnit.Pixel);
                        }
                        temp=Path.Combine(Path.GetTempPath(),"知策格_"+Guid.NewGuid().ToString("N")+".png");
                        crop.Save(temp,ImageFormat.Png);
                    }
                }
                // 单格文字短、四周有留白，1 倍和 2 倍都可能更准，各认一次取最完整的一版
                string best="";
                foreach(double scale in new double[] { 1,1.5,2,3 }) {
                    var words=await RecognizeAtScale(temp,scale);
                    if(words==null||words.Count==0)continue;
                    var rows=BuildRows(words);
                    if(rows.Count==0)continue;
                    double charWidth=EstimateCharWidth(words);
                    var text=new StringBuilder();
                    foreach(var row in rows) {
                        string piece=JoinRow(row,charWidth);
                        if(piece.Length==0)continue;
                        if(text.Length>0)text.Append(' ');
                        text.Append(piece);
                    }
                    string candidate=text.ToString().Trim();
                    if(candidate.Length>best.Length)best=candidate;
                }
                return best.Length>0?best:null;
            } catch { return null; }
            finally { if(temp!=null) { try { if(File.Exists(temp))File.Delete(temp); } catch { } } }
        }

        /// <summary>新结果是不是"更完整"：包含原文字且更长；空原文字只要有内容就算。</summary>
        static bool BetterText(string candidate,string current) {
            string a=NormalizeBasic(candidate).Replace(" ","");
            string b=NormalizeBasic(current).Replace(" ","");
            if(a.Length==0)return false;
            if(a==b)return false;
            if(b.Length==0)return true;
            return a.IndexOf(b,StringComparison.Ordinal)>=0&&a.Length>b.Length;
        }

        sealed class RawPass { public List<OcrWord> Words=new List<OcrWord>(); public double Scale=1; }

        static async Task<RawPass> RecognizeCore(string imagePath,double? forcedScale) {
            var page=new RawPass();
            if(!File.Exists(imagePath))throw new FileNotFoundException("图片不存在。",imagePath);
            var first=await RecognizeAtScale(imagePath,1);
            page.Words=first;
            if(first.Count==0)return page;
            double scale=forcedScale.HasValue&&forcedScale.Value>0?forcedScale.Value:ChooseScale(first);
            if(scale<=1.05)return page;
            var main=await RecognizeAtScale(imagePath,scale);
            if(main.Count==0)return page;
            page.Words=main;
            page.Scale=scale;
            // 第二个倍率只用来交叉核对，不覆盖任何文字
            double checkScale=Math.Min(5,scale+(scale<2.5?1:0.5));
            if(checkScale>scale+0.2) {
                try {
                    var check=await RecognizeAtScale(imagePath,checkScale);
                    if(check.Count>0)MarkDisagreement(main,check);
                } catch { }
            }
            return page;
        }

        /// <summary>首轮字高太小就放大：目标字高 34 像素，倍率取 0.5 的整数倍，上限 4 倍。</summary>
        static double ChooseScale(List<OcrWord> words) {
            var heights=words.Select(w=>w.Bottom-w.Top).Where(h=>h>0).OrderBy(h=>h).ToList();
            if(heights.Count==0)return 1;
            double median=heights[heights.Count/2];
            if(median>=28)return 1;
            double scale=34.0/Math.Max(4,median);
            scale=Math.Min(4,Math.Max(1.5,Math.Round(scale*2)/2));
            return scale;
        }

        /// <summary>按指定倍率识别一次，返回的坐标已除回原图像素。</summary>
        public static async Task<List<OcrWord>> RecognizeAtScale(string imagePath,double scale) {
            if(!File.Exists(imagePath))throw new FileNotFoundException("图片不存在。",imagePath);
            if(scale<0.2)scale=1;
            var words=new List<OcrWord>();
            byte[] bytes=File.ReadAllBytes(imagePath);
            using(var stream=new InMemoryRandomAccessStream()) {
                await stream.WriteAsync(bytes.AsBuffer());
                stream.Seek(0);
                var decoder=await BitmapDecoder.CreateAsync(stream);
                uint width=decoder.PixelWidth,height=decoder.PixelHeight;
                uint targetW=(uint)Math.Round(width*scale),targetH=(uint)Math.Round(height*scale);
                if(targetW>MaxSide) { scale=MaxSide/(double)width;targetW=MaxSide;targetH=(uint)Math.Round(height*scale); }
                if(targetH>MaxSide) { scale=MaxSide/(double)height;targetH=MaxSide;targetW=(uint)Math.Round(width*scale); }
                if(scale<0.2)scale=0.2;
                SoftwareBitmap bitmap;
                if(Math.Abs(scale-1)<0.01) {
                    bitmap=await decoder.GetSoftwareBitmapAsync(BitmapPixelFormat.Bgra8,BitmapAlphaMode.Premultiplied);
                } else {
                    var transform=new BitmapTransform {
                        ScaledWidth=Math.Max(1,targetW),ScaledHeight=Math.Max(1,targetH),
                        InterpolationMode=BitmapInterpolationMode.Cubic
                    };
                    bitmap=await decoder.GetSoftwareBitmapAsync(BitmapPixelFormat.Bgra8,BitmapAlphaMode.Premultiplied,
                        transform,ExifOrientationMode.IgnoreExifOrientation,ColorManagementMode.DoNotColorManage);
                }
                OcrEngine engine=CreateEngine();
                if(engine==null)throw new InvalidDataException("系统没有可用的 OCR 语言包。可用语言："+AvailableLanguages());
                var result=await engine.RecognizeAsync(bitmap);
                if(result!=null&&result.Lines!=null) {
                    int lineIndex=0;
                    foreach(var line in result.Lines) {
                        if(line.Words!=null) {
                            foreach(var word in line.Words) {
                                var r=word.BoundingRect;
                                words.Add(new OcrWord {
                                    Text=word.Text??"",Line=lineIndex,
                                    Left=r.Left/scale,Top=r.Top/scale,Right=(r.Left+r.Width)/scale,Bottom=(r.Top+r.Height)/scale
                                });
                            }
                        }
                        lineIndex++;
                    }
                }
            }
            return words;
        }

        /// <summary>把另一倍率的结果按位置对上去，文字不一致的标记 Unsure（只标记，不改文字）。</summary>
        static void MarkDisagreement(List<OcrWord> main,List<OcrWord> check) {
            foreach(var word in main) {
                var match=FindSame(check,word);
                if(match==null)continue;
                string a=NormalizeBasic(word.Text),b=NormalizeBasic(match.Text);
                if(a.Length==0||b.Length==0)continue;
                if(!String.Equals(a,b,StringComparison.Ordinal))word.Unsure=true;
            }
        }

        static OcrWord FindSame(List<OcrWord> words,OcrWord target) {
            OcrWord best=null;double bestScore=0;
            double targetWidth=Math.Max(1,target.Right-target.Left),targetHeight=Math.Max(1,target.Bottom-target.Top);
            foreach(var word in words) {
                double wordWidth=Math.Max(1,word.Right-word.Left),wordHeight=Math.Max(1,word.Bottom-word.Top);
                double widthRatio=Math.Min(targetWidth,wordWidth)/Math.Max(targetWidth,wordWidth);
                double heightRatio=Math.Min(targetHeight,wordHeight)/Math.Max(targetHeight,wordHeight);
                if(widthRatio<0.6||heightRatio<0.6)continue;
                double left=Math.Max(target.Left,word.Left),right=Math.Min(target.Right,word.Right);
                double top=Math.Max(target.Top,word.Top),bottom=Math.Min(target.Bottom,word.Bottom);
                if(right<=left||bottom<=top)continue;
                double score=((right-left)*(bottom-top))/(targetWidth*targetHeight);
                if(score>bestScore) { bestScore=score;best=word; }
            }
            return bestScore>=0.6?best:null;
        }

        // ---------------------------------------------------------------- 字符归一

        /// <summary>基础字符归一：全角转半角、去零宽字符、统一易混符号。</summary>
        public static string NormalizeBasic(string text) {
            if(String.IsNullOrEmpty(text))return "";
            var buffer=new StringBuilder(text.Length);
            foreach(char raw in text) {
                char c=raw;
                if(c>='\uFF01'&&c<='\uFF5E')c=(char)(c-0xFEE0);
                if(c=='\u3000')c=' ';
                if(c=='\u00A0'||c=='\u200B'||c=='\u200C'||c=='\u200D'||c=='\uFEFF')continue;
                if(c=='＋'||c=='﹢'||c=='➕')c='+';
                if(c=='\u2013'||c=='\u2014'||c=='\u2212'||c=='﹣'||c=='－')c='-';
                if(c=='｜'||c=='丨'||c=='┃'||c=='‖'||c=='∣'||c=='⏐'||c=='⎪'||c=='❘'||c=='￨')c='|';
                if(c=='／')c='/';
                if(c=='＼')c='\\';
                if(c=='＜')c='<';
                if(c=='＞')c='>';
                buffer.Append(c);
            }
            return buffer.ToString().Trim();
        }

        /// <summary>竖线类符号的常见误识别形态。</summary>
        public static bool IsPipeLike(char c) {
            return c=='|'||c=='｜'||c=='丨'||c=='┃'||c=='‖'||c=='∣'||c=='⏐'||c=='⎪'||c=='く'||c=='《'||c=='〈';
        }

        // ---------------------------------------------------------------- 表格还原

        public static List<List<string>> ToTable(List<OcrWord> words) {
            return ToTableResult(words).Rows;
        }

        /// <summary>
        /// 把带坐标的文字块还原成二维表格。三条路线，按可靠性从高到低：
        /// A. 框线表（截图里有表格边线，如 Excel/Word 表格、带框海报）：
        ///    直接从图片里量出横竖框线，框线之间的格子就是单元格，列宽行高完全按原图，绝不会错列；
        /// B. 竖线分隔表（一行里手打的 | 分隔）：按每行竖线序号切列，
        ///    竖线本身在每行的位置不同也没关系；
        /// C. 普通文字表格（既没有框线也没有竖线）：全表共同空白通道投票出列边界。
        /// 最后统一去掉左侧 Excel 行号、清理边缘竖线、修复快捷键写法、
        /// 用"有墨迹却没认出来"检查出漏识别的单元格并标黄。
        /// </summary>
        public static OcrTableResult ToTableResult(List<OcrWord> words) {
            return ToTableResult(words,null,null);
        }

        public static OcrTableResult ToTableResult(List<OcrWord> words,OcrGridLines grid,OcrImageInk ink) {
            var output=new OcrTableResult();
            if(words==null||words.Count==0)return output;
            var clean=new List<OcrWord>();
            foreach(var word in words) {
                if(String.IsNullOrWhiteSpace(word.Text))continue;
                var copy=new OcrWord { Text=word.Text,Left=word.Left,Top=word.Top,Right=word.Right,Bottom=word.Bottom,Line=word.Line,Unsure=word.Unsure };
                if(copy.Right-copy.Left<1)copy.Right=copy.Left+1;
                if(copy.Bottom-copy.Top<1)copy.Bottom=copy.Top+1;
                clean.Add(copy);
            }
            if(clean.Count==0)return output;
            output.WordCount=clean.Count;

            var rows=BuildRows(clean);
            double charWidth=EstimateCharWidth(clean);
            var badRows=new HashSet<int>();
            var unsureCells=new HashSet<string>();
            List<List<string>> table;

            if(grid!=null&&grid.Valid) {
                table=BuildGridTable(output,clean,rows,charWidth,grid,ink,unsureCells);
                if(table==null) { grid=null; }
            } else {
                table=null;
            }

            int pipeCount=table==null?DetectPipeCount(rows,charWidth):0;
            if(table==null&&pipeCount>=1) {
                output.SeparatorTable=true;
                int width=pipeCount+1;
                table=new List<List<string>>();
                for(int r=0;r<rows.Count;r++) {
                    var row=rows[r];
                    var fields=SplitByPipes(JoinRow(row,charWidth));
                    bool exact=fields.Count==width;
                    if(!exact) {
                        var byGap=SplitByGaps(row,width,charWidth);
                        if(byGap.Count==width)fields=byGap;
                    }
                    while(fields.Count<width)fields.Add("");
                    if(fields.Count>width) {
                        var merged=new StringBuilder(fields[width-1]);
                        for(int i=width;i<fields.Count;i++)merged.Append(" "+fields[i]);
                        fields[width-1]=merged.ToString();
                        fields.RemoveRange(width,fields.Count-width);
                    }
                    for(int c=0;c<width;c++)fields[c]=CleanField(fields[c],true);
                    if(!exact)badRows.Add(r);
                    table.Add(fields);
                }
                output.ColumnCount=width;
                output.Notes.Add("检测到竖线分隔符（|），已按每行竖线的顺序切成 "+width+" 列，全表列数一致。");
            } else if(table==null) {
                var boundaries=BuildBoundaries(rows,charWidth);
                var cells=SplitCells(rows,boundaries);
                int columnCount=boundaries.Count+1;
                var separators=new List<int>();
                for(int c=0;c<columnCount;c++) {
                    int filled=0,pipe=0;
                    foreach(var row in cells) {
                        string text=JoinCell(row[c],charWidth);
                        if(text.Length==0)continue;
                        filled++;
                        string normalized=NormalizeBasic(text);
                        if(normalized.Length==1&&IsPipeLike(normalized[0]))pipe++;
                    }
                    if(filled>=Math.Max(2,(int)Math.Ceiling(rows.Count*0.3))&&pipe>=filled*0.5)separators.Add(c);
                }
                output.SeparatorTable=separators.Count>0;
                var separatorSet=new HashSet<int>(separators);
                table=new List<List<string>>();
                for(int r=0;r<rows.Count;r++) {
                    var fields=new List<string>();
                    if(separators.Count==0) {
                        // 没有"竖线单独成列"的情况：每一列就是一个字段
                        for(int c=0;c<columnCount;c++) {
                            fields.Add(JoinCell(cells[r][c],charWidth));
                            foreach(var word in cells[r][c])if(word.Unsure)unsureCells.Add(r+","+c);
                        }
                    } else {
                        var current=new List<OcrWord>();
                        for(int c=0;c<columnCount;c++) {
                            if(separatorSet.Contains(c)) {
                                fields.Add(JoinCell(current,charWidth));
                                current=new List<OcrWord>();
                                continue;
                            }
                            current.AddRange(cells[r][c]);
                        }
                        fields.Add(JoinCell(current,charWidth));
                    }
                    for(int i=0;i<fields.Count;i++)fields[i]=CleanField(fields[i],output.SeparatorTable);
                    table.Add(fields);
                }
                output.ColumnCount=table.Count>0?table.Max(row=>row.Count):0;
                output.Notes.Add("几何路线：字符宽="+charWidth.ToString("0.0")+" 行="+rows.Count+" 列边界="+boundaries.Count+" 列数="+output.ColumnCount);
            }

            // 列数统一（几何路线可能因个别行多出列）
            int widthFinal=table.Count>0?table.Max(row=>row.Count):0;
            foreach(var row in table)while(row.Count<widthFinal)row.Add("");
            output.Rows=table;

            StripRowNumbers(output);

            // 行号剥离后，第 0 列的文字变短了，可能才露出"Ctrl+..."的写法，再修一遍
            if(output.RowNumbersStripped) {
                foreach(var row in output.Rows) {
                    if(row.Count==0)continue;
                    row[0]=CleanField(row[0],output.SeparatorTable);
                }
            }

            // 需核对单元格：空值、残留竖线类符号、问号、切列不齐的行、交叉核对有分歧
            for(int c=0;c<widthFinal;c++) {
                int filled=output.Rows.Count(r=>c<r.Count&&r[c].Length>0);
                for(int r=0;r<output.Rows.Count;r++) {
                    if(r==0&&output.Grided&&widthFinal>1) {
                        // 框线表的第一行可能是表格上方的标题，不对它做"空值"判断
                        int nonEmpty=output.Rows[0].Count(v=>v.Length>0);
                        if(nonEmpty<=1)continue;
                    }
                    string text=c<output.Rows[r].Count?output.Rows[r][c]:"";
                    bool suspect=false;
                    if(text.Length==0&&filled>=Math.Max(3,(int)Math.Ceiling(output.Rows.Count*0.7)))suspect=true;
                    else if(text.Any(ch=>IsPipeLike(ch)))suspect=true;
                    else if(text.IndexOf('?')>=0||text.IndexOf('\uFFFD')>=0)suspect=true;
                    else if(LooksIncompleteShortcut(text))suspect=true;
                    else if(unsureCells.Contains(r+","+c))suspect=true;
                    else if(badRows.Contains(r))suspect=true;
                    if(suspect)output.Suspect.Add(r+","+c);
                }
            }
            int unsureCount=clean.Count(w=>w.Unsure);
            if(unsureCount>0)output.Notes.Add("有 "+unsureCount+" 个字符在两种放大倍率下识别结果不一致，已按原结果保留，相关单元格标黄。");
            return output;
        }

        /// <summary>
        /// 统计"竖线分隔"的列数：逐行统计竖线类字符个数，取出现最多的个数；
        /// 支持行数达到 35% 才认定这是竖线分隔表。
        /// </summary>
        static int DetectPipeCount(List<List<OcrWord>> rows,double charWidth) {
            var counts=new List<int>();
            foreach(var row in rows) {
                string text=JoinRow(row,charWidth);
                int count=0;
                for(int i=0;i<text.Length;i++)if(IsPipeLike(text[i]))count++;
                if(count>0)counts.Add(count);
            }
            if(counts.Count<2)return 0;
            var mode=counts.GroupBy(n=>n).OrderByDescending(g=>g.Count()).ThenByDescending(g=>g.Key).First();
            if(mode.Count()<Math.Max(2,(int)Math.Ceiling(rows.Count*0.35)))return 0;
            return mode.Key;
        }

        /// <summary>按竖线把一行文字切成若干字段（书名号里的竖线不算分隔符）。</summary>
        static List<string> SplitByPipes(string text) {
            var fields=new List<string>();
            var current=new StringBuilder();
            bool hasBookTitleEnd=text.IndexOf('》')>=0||text.IndexOf('〉')>=0;
            foreach(char c in text) {
                if(IsPipeLike(c)) {
                    bool bookTitle=(c=='《'||c=='〈')&&hasBookTitleEnd;
                    if(!bookTitle) {
                        fields.Add(current.ToString().Trim());
                        current.Length=0;
                        continue;
                    }
                }
                current.Append(c);
            }
            fields.Add(current.ToString().Trim());
            return fields;
        }

        /// <summary>竖线个数不够时，用该行最大的几个间隙兜底切列（保证列数固定）。</summary>
        static List<string> SplitByGaps(List<OcrWord> row,int width,double charWidth) {
            var result=new List<string>();
            if(width<=1) { result.Add(JoinRow(row,charWidth));return result; }
            var gaps=new List<double[]>();
            for(int i=1;i<row.Count;i++) {
                double gap=row[i].Left-row[i-1].Right;
                gaps.Add(new double[] { gap,i });
            }
            if(gaps.Count<width-1)return result;
            var chosen=gaps.OrderByDescending(g=>g[0]).Take(width-1).OrderBy(g=>g[1]).ToList();
            int start=0;
            foreach(var cut in chosen) {
                int index=(int)cut[1];
                var part=new List<OcrWord>();
                for(int i=start;i<index;i++)part.Add(row[i]);
                result.Add(JoinRow(part,charWidth));
                start=index;
            }
            var last=new List<OcrWord>();
            for(int i=start;i<row.Count;i++)last.Add(row[i]);
            result.Add(JoinRow(last,charWidth));
            return result;
        }

        /// <summary>把一行的文字块拼成连续文字：西文之间按间隙补空格，中文之间直接相连。</summary>
        static string JoinRow(List<OcrWord> row,double charWidth) {
            if(row==null||row.Count==0)return "";
            var text=new StringBuilder();
            OcrWord previous=null;
            foreach(var word in row.OrderBy(w=>w.Left)) {
                string piece=NormalizeBasic(word.Text);
                if(piece.Length==0)continue;
                if(previous!=null&&text.Length>0) {
                    double gap=word.Left-previous.Right;
                    char before=text[text.Length-1],next=piece[0];
                    bool latinPair=before<128&&next<128&&before!=' '&&next!=' ';
                    if(latinPair&&gap>charWidth*0.9)text.Append(' ');
                }
                text.Append(piece);
                previous=word;
            }
            return text.ToString().Trim();
        }

        /// <summary>估算一个汉字的宽度，用于判断"多宽的空白才算列间距"。</summary>
        static double EstimateCharWidth(List<OcrWord> words) {
            var single=new List<double>();
            foreach(var word in words) {
                string text=NormalizeBasic(word.Text);
                if(text.Length!=1)continue;
                double width=word.Right-word.Left;
                if(width<2)continue;
                single.Add(width);
            }
            if(single.Count>=3) {
                var sorted=single.OrderBy(v=>v).ToList();
                double q3=sorted[(int)(sorted.Count*0.75)];
                if(q3>4)return q3;
            }
            var perChar=words.Where(w=>NormalizeBasic(w.Text).Length>0)
                .Select(w=>(w.Right-w.Left)/NormalizeBasic(w.Text).Length).OrderBy(v=>v).ToList();
            return perChar.Count>0?Math.Max(4,perChar[perChar.Count/2]):10;
        }

        /// <summary>
        /// 左侧 Excel 行号剥离：第 0 列每行都以 1、2、3… 顺序开头时才剥（顺序校验防止误删真实编号）。
        /// </summary>
        static void StripRowNumbers(OcrTableResult output) {
            if(output.Rows.Count<3)return;
            var numbers=new List<int>();
            var remainders=new List<string>();
            foreach(var row in output.Rows) {
                string text=row.Count>0?row[0]:"";
                int i=0;
                while(i<text.Length&&text[i]>='0'&&text[i]<='9')i++;
                if(i==0||i>3)return;
                int value;
                if(!Int32.TryParse(text.Substring(0,i),out value))return;
                numbers.Add(value);
                remainders.Add(text.Substring(i).Trim());
            }
            for(int j=0;j<numbers.Count;j++)if(numbers[j]!=j+1)return;
            bool anyContent=remainders.Any(t=>t.Length>0);
            if(!anyContent)return;
            for(int j=0;j<output.Rows.Count;j++)output.Rows[j][0]=remainders[j];
            output.RowNumbersStripped=true;
            output.Notes.Add("已自动去掉左侧的 Excel 行号（1、2、3…）。");
        }

        static int BandOf(List<double> lines,double value) {
            if(value<lines[0]||value>lines[lines.Count-1])return -1;
            for(int i=0;i<lines.Count-1;i++)if(value>=lines[i]&&value<lines[i+1])return i;
            return lines.Count-2;
        }

        /// <summary>
        /// 框线路线：用图片里量出来的横竖框线切格子，文字按中心落格子。
        /// 表格上方的标题单独作为第一行（只占第一列），框外的其他零碎文字附在提示里。
        /// </summary>
        static List<List<string>> BuildGridTable(OcrTableResult output,List<OcrWord> words,List<List<OcrWord>> rowGroups,
            double charWidth,OcrGridLines grid,OcrImageInk ink,HashSet<string> unsureCells) {
            var xs=new List<double>(grid.Columns);xs.Sort();
            var ys=new List<double>(grid.Rows);ys.Sort();
            if(ink!=null&&ink.Width>0) {
                // 贴着图片边缘的线是装饰边框，不是表格线
                xs=xs.Where(v=>v>ink.Width*0.02&&v<ink.Width*0.98).ToList();
                ys=ys.Where(v=>v>ink.Height*0.02&&v<ink.Height*0.98).ToList();
            }
            if(xs.Count<3||ys.Count<3)return null;

            int columns=xs.Count-1,rowCount=ys.Count-1;
            var counts=new int[rowCount,columns];
            var inside=new List<OcrWord>();
            var captions=new List<OcrWord>();
            foreach(var word in words) {
                double cx=(word.Left+word.Right)/2,cy=(word.Top+word.Bottom)/2;
                int ci=BandOf(xs,cx),ri=BandOf(ys,cy);
                if(ci<0||ri<0) { captions.Add(word);continue; }
                inside.Add(word);counts[ri,ci]++;
            }
            if(inside.Count<words.Count*0.75)return null;

            int firstColumn=0,lastColumn=columns-1,firstRow=0,lastRow=rowCount-1;
            while(firstColumn<lastColumn&&ColumnEmpty(counts,firstColumn,rowCount))firstColumn++;
            while(lastColumn>firstColumn&&ColumnEmpty(counts,lastColumn,rowCount))lastColumn--;
            while(firstRow<lastRow&&RowEmpty(counts,firstRow,columns))firstRow++;
            while(lastRow>firstRow&&RowEmpty(counts,lastRow,columns))lastRow--;

            var table=new List<List<string>>();
            // 框外的标题不放进表格（大字号标题常被系统 OCR 读错，放进去只会污染表头），
            // 单独记在 Caption 里给界面提示用
            var title=new List<OcrWord>();
            foreach(var word in captions)if(word.Bottom<=ys[0]+2)title.Add(word);
            if(title.Count>0)output.Caption=JoinCell(title.OrderBy(w=>w.Left).ToList(),charWidth);
            int offset=table.Count;
            for(int ri=firstRow;ri<=lastRow;ri++) {
                var fields=new List<string>();
                for(int ci=firstColumn;ci<=lastColumn;ci++) {
                    var cellWords=new List<OcrWord>();
                    foreach(var word in inside) {
                        double cx=(word.Left+word.Right)/2,cy=(word.Top+word.Bottom)/2;
                        if(BandOf(xs,cx)!=ci||BandOf(ys,cy)!=ri)continue;
                        cellWords.Add(word);
                    }
                    string text=CleanField(JoinCell(cellWords,charWidth),false);
                    fields.Add(text);
                    if(ink!=null&&ink.Width>0) {
                        int uncovered=ink.UncoveredInk(xs[ci]+5,ys[ri]+5,xs[ci+1]-5,ys[ri+1]-5,cellWords);
                        if(uncovered>100) {
                            unsureCells.Add((ri-firstRow+offset)+","+ci);
                            output.Recheck.Add(new OcrCellBox { Row=ri-firstRow+offset,Column=ci,
                                Left=xs[ci],Top=ys[ri],Right=xs[ci+1],Bottom=ys[ri+1] });
                        }
                    }
                    if(LooksIncompleteShortcut(text)&&!HasRecheck(output,ri-firstRow+offset,ci)) {
                        // 只剩 Ctrl+ 没内容的格子，也单独再认一次（多半是 I、| 之类的单字符被漏了）
                        output.Recheck.Add(new OcrCellBox { Row=ri-firstRow+offset,Column=ci,
                            Left=xs[ci],Top=ys[ri],Right=xs[ci+1],Bottom=ys[ri+1] });
                    }
                }
                table.Add(fields);
            }
            output.Grided=true;
            output.ColumnCount=table.Count>0?table.Max(row=>row.Count):0;
            output.Notes.Add("按图片里的表格框线切格：原图 "+(lastColumn-firstColumn+1)+" 列 × "+(lastRow-firstRow+1)+" 行，列宽行高完全对齐原图。");
            return table;
        }

        static bool ColumnEmpty(int[,] counts,int column,int rows) {
            for(int r=0;r<rows;r++)if(counts[r,column]>0)return false;
            return true;
        }

        static bool RowEmpty(int[,] counts,int row,int columns) {
            for(int c=0;c<columns;c++)if(counts[row,c]>0)return false;
            return true;
        }

        static bool HasRecheck(OcrTableResult result,int row,int column) {
            foreach(var box in result.Recheck)if(box.Row==row&&box.Column==column)return true;
            return false;
        }

        /// <summary>按行号或纵向位置把文字块聚成行；高度重叠的两段视为同一行。</summary>
        static List<List<OcrWord>> BuildRows(List<OcrWord> words) {
            double medianHeight=Median(words.Select(w=>Math.Max(1,w.Bottom-w.Top)));
            var ordered=words.OrderBy(w=>(w.Top+w.Bottom)/2).ToList();
            var rows=new List<List<OcrWord>>();
            foreach(var word in ordered) {
                double center=(word.Top+word.Bottom)/2;
                List<OcrWord> target=null;
                foreach(var row in rows) {
                    double rowTop=row.Min(w=>w.Top),rowBottom=row.Max(w=>w.Bottom);
                    double overlap=Math.Min(rowBottom,word.Bottom)-Math.Max(rowTop,word.Top);
                    double minHeight=Math.Max(1,Math.Min(rowBottom-rowTop,word.Bottom-word.Top));
                    double distance=Math.Abs((rowTop+rowBottom)/2-center);
                    if((overlap>0&&overlap>=minHeight*0.5)||distance<=medianHeight*0.4) { target=row;break; }
                }
                if(target==null) { target=new List<OcrWord>();rows.Add(target); }
                target.Add(word);
            }
            var sorted=new List<List<OcrWord>>();
            foreach(var row in rows) {
                var copy=new List<OcrWord>(row);
                copy.Sort(new Comparison<OcrWord>((a,b)=>a.Left.CompareTo(b.Left)));
                sorted.Add(copy);
            }
            return sorted.OrderBy(r=>r[0].Top).ToList();
        }

        /// <summary>
        /// 没有竖线时的列边界：逐行收集"明显间隙"的中点，再按位置合并投票。
        /// 间隙阈值取全表间隙中位数的 2.4 倍——字间距远小于列间距，只在真正的列缝处切。
        /// </summary>
        static List<double> BuildBoundaries(List<List<OcrWord>> rows,double charWidth) {
            var allGaps=new List<double>();
            foreach(var row in rows) {
                for(int i=1;i<row.Count;i++) {
                    double gap=row[i].Left-row[i-1].Right;
                    if(gap>0.5)allGaps.Add(gap);
                }
            }
            if(allGaps.Count==0)return new List<double>();
            double gapThreshold=Math.Max(3,Math.Max(Median(allGaps)*2.4,charWidth*0.35));
            var candidates=new List<double>();
            foreach(var row in rows) {
                for(int i=1;i<row.Count;i++) {
                    double gap=row[i].Left-row[i-1].Right;
                    if(gap>gapThreshold)candidates.Add((row[i-1].Right+row[i].Left)/2);
                }
            }
            if(candidates.Count==0)return new List<double>();
            candidates.Sort();
            double tolerance=charWidth*0.9;
            var groups=new List<List<double>>();
            foreach(double value in candidates) {
                if(groups.Count>0&&value-groups[groups.Count-1][groups[groups.Count-1].Count-1]<=tolerance) {
                    groups[groups.Count-1].Add(value);continue;
                }
                groups.Add(new List<double> { value });
            }
            int support=Math.Max(2,(int)Math.Ceiling(rows.Count*0.3));
            var boundaries=new List<double>();
            foreach(var group in groups) {
                if(group.Count<support)continue;
                double center=Median(group);
                if(boundaries.Count>0&&center-boundaries[boundaries.Count-1]<charWidth*1.25)continue;
                boundaries.Add(center);
            }
            return boundaries;
        }

        /// <summary>按列边界把每行切成单元格（每行列数 = 边界数 + 1，恒定）。</summary>
        static List<List<OcrWord>[]> SplitCells(List<List<OcrWord>> rows,List<double> boundaries) {
            int columnCount=boundaries.Count+1;
            var cells=new List<List<OcrWord>[]>();
            foreach(var row in rows) {
                var line=new List<OcrWord>[columnCount];
                for(int c=0;c<columnCount;c++)line[c]=new List<OcrWord>();
                foreach(var word in row) {
                    double center=(word.Left+word.Right)/2;
                    int index=0;
                    while(index<boundaries.Count&&center>boundaries[index])index++;
                    line[index].Add(word);
                }
                cells.Add(line);
            }
            return cells;
        }

        /// <summary>把同一单元格内的多个文字块拼起来：西文之间按间隙补空格，中文直接相连。</summary>
        static string JoinCell(List<OcrWord> cell,double charWidth) {
            if(cell==null||cell.Count==0)return "";
            var ordered=cell.OrderBy(w=>w.Left).ToList();
            var text=new StringBuilder();
            double lastRight=0;
            bool hasPrevious=false;
            foreach(var word in ordered) {
                string piece=NormalizeBasic(word.Text);
                if(piece.Length==0)continue;
                if(hasPrevious) {
                    double gap=word.Left-lastRight;
                    char previous=text.Length>0?text[text.Length-1]:' ';
                    char next=piece[0];
                    bool latinPair=previous<128&&next<128&&previous!=' '&&next!=' ';
                    if(latinPair&&gap>charWidth*0.8)text.Append(' ');
                }
                text.Append(piece);
                lastRight=word.Right;
                hasPrevious=true;
            }
            return text.ToString().Trim();
        }

        /// <summary>单元格清理：分隔表里去掉边缘残留的竖线类字符并做快捷键修复。</summary>
        static string CleanField(string text,bool separatorTable) {
            if(String.IsNullOrEmpty(text))return "";
            string value=text.Trim();
            if(separatorTable&&!IsShortcutPlusBar(value))value=StripSeparatorEdges(value);
            return RepairShortcut(value);
        }

        /// <summary>形如 Ctrl+| / Ctrl+丨：这里的竖线其实是字母 I，不能被当成分隔符删掉。</summary>
        static bool IsShortcutPlusBar(string value) {
            string[] prefixes=new string[] { "Ctrl+","Alt+","Shift+","Win+" };
            foreach(string prefix in prefixes) {
                if(!value.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))continue;
                string rest=value.Substring(prefix.Length).Trim();
                if(rest.Length==1&&(rest[0]=='|'||rest[0]=='丨'||rest[0]=='｜'))return true;
            }
            return false;
        }

        /// <summary>
        /// 去掉单元格首尾残留的"被误认成别的符号的竖线"。
        /// 《 和 〈 只在没有配对的后书名号时才当竖线处理，避免误删真正的书名号。
        /// </summary>
        static string StripSeparatorEdges(string value) {
            if(value.Length==0)return value;
            int start=0,end=value.Length;
            while(start<end&&value[start]==' ')start++;
            while(end>start&&value[end-1]==' ')end--;
            while(start<end) {
                char c=value[start];
                if(c=='|'||c=='｜'||c=='丨'||c=='┃'||c=='‖'||c=='∣'||c=='⏐'||c=='⎪'||c=='く') { start++;continue; }
                if((c=='《'||c=='〈'||c=='＜')&&value.IndexOf('》',start)<0&&value.IndexOf('〉',start)<0) { start++;continue; }
                break;
            }
            while(end>start) {
                char c=value[end-1];
                if(c=='|'||c=='｜'||c=='丨'||c=='┃'||c=='‖'||c=='∣'||c=='⏐'||c=='⎪'||c=='く') { end--;continue; }
                if((c=='》'||c=='〉')&&value.LastIndexOf('《',end-1)<0&&value.LastIndexOf('〈',end-1)<0) { end--;continue; }
                break;
            }
            while(start<end&&value[start]==' ')start++;
            while(end>start&&value[end-1]==' ')end--;
            return value.Substring(start,end-start);
        }

        // ---------------------------------------------------------------- 定点修复

        /// <summary>快捷键类文字修复：Ctrl 前缀误读、F 键、方向键。</summary>
        public static string RepairShortcut(string text) {
            if(String.IsNullOrEmpty(text))return text;
            text=text.Replace(" + ","+").Replace("+ ","+").Replace(" +","+").Trim();
            int plus=text.IndexOf('+');
            if(plus<2||plus>6)return text;
            string prefix=text.Substring(0,plus);
            string suffix=text.Substring(plus+1);
            if(suffix.Length==0||suffix.Length>4)return text;
            if(!prefix.All(IsLatinLetter))return text;
            string canonical=CanonicalPrefix(prefix,suffix);
            if(canonical==null)return text;
            if(canonical=="Ctrl")suffix=FixKeyToken(suffix);
            return canonical+"+"+suffix;
        }

        static string CanonicalPrefix(string prefix,string suffix) {
            string lower=prefix.ToLowerInvariant();
            if(lower=="ctrl")return "Ctrl";
            if(lower=="alt")return "Alt";
            if(lower=="shift")return "Shift";
            if(lower=="win")return "Win";
            if(!LooksLikeKey(suffix))return null;
            // CtrI / Ctrt / Ctri / Ctfl / Ctd → Ctrl（首字母 C，3~5 位纯字母，后面接的是键名）
            if(prefix.Length>=3&&prefix.Length<=5&&char.ToUpperInvariant(prefix[0])=='C')return "Ctrl";
            if(prefix.Length==3&&char.ToUpperInvariant(prefix[0])=='A'&&char.ToUpperInvariant(prefix[2])=='T')return "Alt";
            if(prefix.Length==5&&char.ToUpperInvariant(prefix[0])=='S'&&char.ToUpperInvariant(prefix[4])=='T')return "Shift";
            return null;
        }

        static bool LooksLikeKey(string suffix) {
            if(suffix.Length==0||suffix.Length>4)return false;
            foreach(char c in suffix) {
                bool ok=(c>='A'&&c<='Z')||(c>='a'&&c<='z')||(c>='0'&&c<='9');
                if(!ok&&"+-*/=,.;'[]\\/<>↑↓←→ 忄」』×✕╳|丨｜".IndexOf(c)<0)return false;
            }
            return true;
        }

        static string FixKeyToken(string token) {
            if(token.Length==0)return token;
            if(token.Length==1) {
                char c=token[0];
                if(c=='^'||c=='↑'||c=='〡'||c=='丨'||c=='忄')return "↑";
                if(c=='v'||c=='↓')return "↓";
                // 」/』 是 Ctrl+J 里 J 的常见误读（竖钩被当成右引号）
                if(c=='」'||c=='』')return "J";
                // × ✕ ╳ 是 Ctrl+X 里 X 的常见误读（键盘上没有乘号键）
                if(c=='×'||c=='✕'||c=='╳')return "X";
                // 丨 | 是 Ctrl+I 里 I 的常见误读（大写 I 就是一竖）
                if(c=='丨'||c=='|'||c=='｜')return "I";
                return token;
            }
            if((token[0]=='F'||token[0]=='f')&&token.Substring(1).All(char.IsDigit))return "F"+token.Substring(1);
            if(token[0]=='F'&&token.Length==2&&(token[1]=='I'||token[1]=='l'||token[1]=='|'||token[1]==']'||token[1]=='〕'||token[1]=='】'))return "F1";
            return token;
        }

        static bool IsLatinLetter(char c) { return (c>='A'&&c<='Z')||(c>='a'&&c<='z'); }

        /// <summary>
        /// 判断一个快捷键单元格是不是"缺了按键"：只剩 Ctrl+ 没内容，
        /// 或者 + 后面跟着汉字（键盘上没有汉字键，说明那一格认错了或丢了符号）。
        /// </summary>
        public static bool LooksIncompleteShortcut(string text) {
            if(String.IsNullOrEmpty(text))return false;
            string[] prefixes=new string[] { "Ctrl+","Alt+","Shift+","Win+" };
            foreach(string prefix in prefixes) {
                if(!text.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))continue;
                string rest=text.Substring(prefix.Length).Trim();
                if(rest.Length==0)return true;
                foreach(char c in rest)if(c>=0x4E00&&c<=0x9FFF)return true;
            }
            return false;
        }

        /// <summary>这一格看起来像不像快捷键（Ctrl+A 之类），用于判断首行到底是表头还是数据。</summary>
        public static bool LooksLikeShortcut(string text) {
            if(String.IsNullOrEmpty(text))return false;
            string trimmed=text.Trim();
            string[] prefixes=new string[] { "Ctrl+","Alt+","Shift+","Win+" };
            foreach(string prefix in prefixes)if(trimmed.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))return true;
            return false;
        }

        static double Median(IEnumerable<double> values) {
            var list=values.Where(v=>!double.IsNaN(v)).OrderBy(v=>v).ToList();
            if(list.Count==0)return 0;
            return list[list.Count/2];
        }
    }
}
