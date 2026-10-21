using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;

namespace OfficeAssistant.Four {
    public sealed class PptxOutput {
        static readonly XNamespace p="http://schemas.openxmlformats.org/presentationml/2006/main",a="http://schemas.openxmlformats.org/drawingml/2006/main",r="http://schemas.openxmlformats.org/officeDocument/2006/relationships",rel="http://schemas.openxmlformats.org/package/2006/relationships",ct="http://schemas.openxmlformats.org/package/2006/content-types";
        readonly Repository repository;
        public PptxOutput(Repository data) { repository=data; }
        static long Emu(double inches) { return (long)Math.Round(inches*914400); }
        static XElement Fill(string color) { return new XElement(a+"solidFill",new XElement(a+"srgbClr",new XAttribute("val",color))); }
        static XElement Transform(double x,double y,double width,double height,bool frame=false) { return new XElement((frame?p:a)+"xfrm",new XElement(a+"off",new XAttribute("x",Emu(x)),new XAttribute("y",Emu(y))),new XElement(a+"ext",new XAttribute("cx",Emu(width)),new XAttribute("cy",Emu(height)))); }
        static XElement Group() { return new XElement(p+"spTree",new XElement(p+"nvGrpSpPr",new XElement(p+"cNvPr",new XAttribute("id",1),new XAttribute("name","")),new XElement(p+"cNvGrpSpPr"),new XElement(p+"nvPr")),new XElement(p+"grpSpPr",new XElement(a+"xfrm",new XElement(a+"off",new XAttribute("x",0),new XAttribute("y",0)),new XElement(a+"ext",new XAttribute("cx",0),new XAttribute("cy",0)),new XElement(a+"chOff",new XAttribute("x",0),new XAttribute("y",0)),new XElement(a+"chExt",new XAttribute("cx",0),new XAttribute("cy",0))))); }
        static XElement RunProperties(double size,string color,bool bold) { return new XElement(a+"rPr",new XAttribute("lang","zh-CN"),new XAttribute("sz",(int)(size*100)),new XAttribute("b",bold?1:0),Fill(color),new XElement(a+"latin",new XAttribute("typeface","Arial")),new XElement(a+"ea",new XAttribute("typeface","Microsoft YaHei")),new XElement(a+"cs",new XAttribute("typeface","Arial"))); }
        static XElement Paragraph(string value,double size,string color,bool bold=false,bool bullet=false) {
            var properties=new XElement(a+"pPr",new XAttribute("marL",bullet?Emu(0.24):0),new XAttribute("indent",bullet?-Emu(0.2):0),new XElement(a+"lnSpc",new XElement(a+"spcPct",new XAttribute("val",125000))),new XElement(a+"spcAft",new XElement(a+"spcPts",new XAttribute("val",bullet?900:0))));
            if(bullet)properties.Add(new XElement(a+"buFont",new XAttribute("typeface","Arial")),new XElement(a+"buChar",new XAttribute("char","•")));else properties.Add(new XElement(a+"buNone"));
            var result=new XElement(a+"p",properties);string[] lines=(value??"").Split('\n');
            for(int i=0;i<lines.Length;i++) { if(i>0)result.Add(new XElement(a+"br"));result.Add(new XElement(a+"r",RunProperties(size,color,bold),new XElement(a+"t",new XAttribute(XNamespace.Xml+"space","preserve"),lines[i]))); }
            result.Add(new XElement(a+"endParaRPr",new XAttribute("lang","zh-CN"),new XAttribute("sz",(int)(size*100))));return result;
        }
        static XElement TextBox(int id,string name,double x,double y,double width,double height,IEnumerable<XElement> paragraphs) {
            return new XElement(p+"sp",new XElement(p+"nvSpPr",new XElement(p+"cNvPr",new XAttribute("id",id),new XAttribute("name",name)),new XElement(p+"cNvSpPr",new XAttribute("txBox",1)),new XElement(p+"nvPr")),new XElement(p+"spPr",Transform(x,y,width,height),new XElement(a+"prstGeom",new XAttribute("prst","rect"),new XElement(a+"avLst")),new XElement(a+"noFill"),new XElement(a+"ln",new XElement(a+"noFill"))),new XElement(p+"txBody",new XElement(a+"bodyPr",new XAttribute("wrap","square"),new XAttribute("lIns",0),new XAttribute("rIns",0),new XAttribute("tIns",0),new XAttribute("bIns",0),new XAttribute("anchor","t"),new XElement(a+"noAutofit")),new XElement(a+"lstStyle"),paragraphs));
        }
        static XElement Table(SlidePage page,int id) {
            int count=page.Rows.Max(row=>row.Count);double width=12.1;var table=new XElement(a+"tbl",new XElement(a+"tblPr",new XAttribute("firstRow",1),new XAttribute("bandRow",1)),new XElement(a+"tblGrid",Enumerable.Range(0,count).Select(c=>new XElement(a+"gridCol",new XAttribute("w",Emu(width/count))))));double height=0;
            for(int row=0;row<page.Rows.Count;row++) {
                double rowHeight=SlidePlan.TableRowHeight(page.Rows[row],count);height+=rowHeight;var line=new XElement(a+"tr",new XAttribute("h",Emu(rowHeight)));
                for(int column=0;column<count;column++) {
                    string value=column<page.Rows[row].Count?page.Rows[row][column]:"";var properties=new XElement(a+"tcPr",new XAttribute("marL",Emu(0.08)),new XAttribute("marR",Emu(0.08)),new XAttribute("marT",Emu(0.04)),new XAttribute("marB",Emu(0.04)),new XAttribute("anchor","ctr"));
                    foreach(string edge in new[]{"lnL","lnR","lnT","lnB"})properties.Add(new XElement(a+edge,new XAttribute("w",9525),Fill("D9E0E6"),new XElement(a+"prstDash",new XAttribute("val","solid"))));
                    properties.Add(Fill(row==0?"173D5A":row%2==0?"F0F4F7":"FFFFFF"));
                    line.Add(new XElement(a+"tc",new XElement(a+"txBody",new XElement(a+"bodyPr"),new XElement(a+"lstStyle"),Paragraph(value,15,row==0?"FFFFFF":"243746",row==0)),properties));
                }table.Add(line);
            }
            return new XElement(p+"graphicFrame",new XElement(p+"nvGraphicFramePr",new XElement(p+"cNvPr",new XAttribute("id",id),new XAttribute("name","可编辑数据表")),new XElement(p+"cNvGraphicFramePr"),new XElement(p+"nvPr")),Transform(0.62,1.85,width,height,true),new XElement(a+"graphic",new XElement(a+"graphicData",new XAttribute("uri","http://schemas.openxmlformats.org/drawingml/2006/table"),table)));
        }
        XElement Image(OfficeTask task,int number,int id,string relationship) {
            if(number<0||number>=task.ImageNames.Count)throw new InvalidDataException("演示文稿引用了不存在的图片。");
            double width=12.1,height=4.8;using(var source=System.Drawing.Image.FromFile(repository.AssetFile(task,task.ImageNames[number]))) { double aspect=(double)source.Width/source.Height;if(width/height>aspect)width=height*aspect;else height=width/aspect; }
            return new XElement(p+"pic",new XElement(p+"nvPicPr",new XElement(p+"cNvPr",new XAttribute("id",id),new XAttribute("name","图片"+(number+1))),new XElement(p+"cNvPicPr",new XElement(a+"picLocks",new XAttribute("noChangeAspect",1))),new XElement(p+"nvPr")),new XElement(p+"blipFill",new XElement(a+"blip",new XAttribute(r+"embed",relationship)),new XElement(a+"stretch",new XElement(a+"fillRect"))),new XElement(p+"spPr",Transform((SlidePlan.Width-width)/2,1.85,width,height),new XElement(a+"prstGeom",new XAttribute("prst","rect"),new XElement(a+"avLst"))));
        }
        static XDocument Document(XElement root) { return new XDocument(new XDeclaration("1.0","UTF-8","yes"),root); }
        static XElement Relationship(string id,string type,string target) { return new XElement(rel+"Relationship",new XAttribute("Id",id),new XAttribute("Type","http://schemas.openxmlformats.org/officeDocument/2006/relationships/"+type),new XAttribute("Target",target)); }
        static void Write(ZipArchive zip,string name,XElement root) { using(var stream=zip.CreateEntry(name,CompressionLevel.Optimal).Open())Document(root).Save(stream); }
        static XElement NamespaceRoot(XNamespace space,string name) { return new XElement(space+name,new XAttribute(XNamespace.Xmlns+"a",a),new XAttribute(XNamespace.Xmlns+"r",r),new XAttribute(XNamespace.Xmlns+"p",p)); }
        static XElement ColorMap() { return new XElement(p+"clrMap",new XAttribute("bg1","lt1"),new XAttribute("tx1","dk1"),new XAttribute("bg2","lt2"),new XAttribute("tx2","dk2"),Enumerable.Range(1,6).Select(n=>new XAttribute("accent"+n,"accent"+n)),new XAttribute("hlink","hlink"),new XAttribute("folHlink","folHlink")); }
        static XElement Theme() {
            var colors=new XElement(a+"clrScheme",new XAttribute("name","OfficeAssistant"));string[] names={"dk1","lt1","dk2","lt2","accent1","accent2","accent3","accent4","accent5","accent6","hlink","folHlink"};string[] values={"172B3A","FFFFFF","243746","F2F5F7","2769A5","347B70","8068A0","B16F40","60839A","688654","1657A5","765497"};for(int i=0;i<names.Length;i++)colors.Add(new XElement(a+names[i],new XElement(a+"srgbClr",new XAttribute("val",values[i]))));
            var fonts=new XElement(a+"fontScheme",new XAttribute("name","Windows Office"));foreach(string kind in new[]{"majorFont","minorFont"})fonts.Add(new XElement(a+kind,new XElement(a+"latin",new XAttribute("typeface","Arial")),new XElement(a+"ea",new XAttribute("typeface","Microsoft YaHei")),new XElement(a+"cs",new XAttribute("typeface","Arial"))));
            var format=new XElement(a+"fmtScheme",new XAttribute("name","OfficeAssistant"),new XElement(a+"fillStyleLst",Enumerable.Range(0,3).Select(i=>Fill("FFFFFF"))),new XElement(a+"lnStyleLst",Enumerable.Range(0,3).Select(i=>new XElement(a+"ln",new XAttribute("w",9525),Fill("FFFFFF"),new XElement(a+"prstDash",new XAttribute("val","solid"))))),new XElement(a+"effectStyleLst",Enumerable.Range(0,3).Select(i=>new XElement(a+"effectStyle",new XElement(a+"effectLst")))),new XElement(a+"bgFillStyleLst",Enumerable.Range(0,3).Select(i=>Fill("FFFFFF"))));
            return new XElement(a+"theme",new XAttribute(XNamespace.Xmlns+"a",a),new XAttribute("name","OfficeAssistant"),new XElement(a+"themeElements",colors,fonts,format));
        }
        public void Export(OfficeTask task,string destination) {
            var pages=SlidePlan.Build(task);Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(destination)));
            using(var zip=ZipFile.Open(destination,ZipArchiveMode.Create)) {
                var types=new XElement(ct+"Types",new XElement(ct+"Default",new XAttribute("Extension","rels"),new XAttribute("ContentType","application/vnd.openxmlformats-package.relationships+xml")),new XElement(ct+"Default",new XAttribute("Extension","xml"),new XAttribute("ContentType","application/xml")),new XElement(ct+"Default",new XAttribute("Extension","png"),new XAttribute("ContentType","image/png")));
                Action<string,string> content=(path,type)=>types.Add(new XElement(ct+"Override",new XAttribute("PartName","/"+path),new XAttribute("ContentType",type)));
                content("ppt/presentation.xml","application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml");content("ppt/slideMasters/slideMaster1.xml","application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml");content("ppt/slideLayouts/slideLayout1.xml","application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml");content("ppt/theme/theme1.xml","application/vnd.openxmlformats-officedocument.theme+xml");
                var presentation=NamespaceRoot(p,"presentation");presentation.Add(new XElement(p+"sldMasterIdLst",new XElement(p+"sldMasterId",new XAttribute("id",2147483648L),new XAttribute(r+"id","rId1"))));var slides=new XElement(p+"sldIdLst");var relations=new XElement(rel+"Relationships",Relationship("rId1","slideMaster","slideMasters/slideMaster1.xml"));
                var writtenImages=new HashSet<int>();for(int index=0;index<pages.Count;index++) {
                    var page=pages[index];int number=index+1;slides.Add(new XElement(p+"sldId",new XAttribute("id",256+index),new XAttribute(r+"id","rId"+(index+2))));relations.Add(Relationship("rId"+(index+2),"slide","slides/slide"+number+".xml"));
                    var shapes=Group();double titleSize=page.IsCover?42:32;while(titleSize>24&&SlidePlan.LineCount(page.Title,titleSize)>2)titleSize-=2;
                    shapes.Add(TextBox(2,"页标题",0.62,0.55,12.1,page.IsCover?1.48:1.12,new[]{Paragraph(page.Title,titleSize,"173D5A",true)}));
                    if(page.Rows.Count>0)shapes.Add(Table(page,3));else if(page.Image>=0)shapes.Add(Image(task,page.Image,3,"rIdImage"));
                    else shapes.Add(TextBox(3,"正文要点",0.66,page.IsCover?2.2:1.8,11.98,page.IsCover?4.5:4.9,page.Lines.Select(line=>Paragraph(line,22,"243746",false,true))));
                    shapes.Add(TextBox(4,"页码",11.3,7.02,1.4,0.24,new[]{Paragraph(number+" / "+pages.Count,11,"617687")}));
                    var slide=NamespaceRoot(p,"sld");slide.Add(new XElement(p+"cSld",new XAttribute("name",TextRules.Shorten(page.Title,120)),new XElement(p+"bg",new XElement(p+"bgPr",Fill("FFFFFF"),new XElement(a+"effectLst"))),shapes),new XElement(p+"clrMapOvr",new XElement(a+"masterClrMapping")));
                    string path="ppt/slides/slide"+number+".xml";content(path,"application/vnd.openxmlformats-officedocument.presentationml.slide+xml");Write(zip,path,slide);
                    var slideRels=new XElement(rel+"Relationships",Relationship("rId1","slideLayout","../slideLayouts/slideLayout1.xml"));
                    if(page.Image>=0) { string imageName="image"+(page.Image+1)+".png";slideRels.Add(Relationship("rIdImage","image","../media/"+imageName));if(writtenImages.Add(page.Image))zip.CreateEntryFromFile(repository.AssetFile(task,task.ImageNames[page.Image]),"ppt/media/"+imageName); }
                    Write(zip,"ppt/slides/_rels/slide"+number+".xml.rels",slideRels);
                }
                presentation.Add(slides,new XElement(p+"sldSz",new XAttribute("cx",Emu(SlidePlan.Width)),new XAttribute("cy",Emu(SlidePlan.Height)),new XAttribute("type","screen16x9")),new XElement(p+"notesSz",new XAttribute("cx",6858000),new XAttribute("cy",9144000)));
                Write(zip,"ppt/presentation.xml",presentation);Write(zip,"ppt/_rels/presentation.xml.rels",relations);Write(zip,"_rels/.rels",new XElement(rel+"Relationships",Relationship("rId1","officeDocument","ppt/presentation.xml")));
                var master=NamespaceRoot(p,"sldMaster");master.Add(new XElement(p+"cSld",Group()),ColorMap(),new XElement(p+"sldLayoutIdLst",new XElement(p+"sldLayoutId",new XAttribute("id",2147483649L),new XAttribute(r+"id","rId1"))),new XElement(p+"txStyles",new XElement(p+"titleStyle"),new XElement(p+"bodyStyle"),new XElement(p+"otherStyle")));Write(zip,"ppt/slideMasters/slideMaster1.xml",master);
                Write(zip,"ppt/slideMasters/_rels/slideMaster1.xml.rels",new XElement(rel+"Relationships",Relationship("rId1","slideLayout","../slideLayouts/slideLayout1.xml"),Relationship("rId2","theme","../theme/theme1.xml")));
                var layout=NamespaceRoot(p,"sldLayout");layout.Add(new XAttribute("type","blank"),new XAttribute("preserve",1),new XElement(p+"cSld",new XAttribute("name","空白"),Group()),new XElement(p+"clrMapOvr",new XElement(a+"masterClrMapping")));Write(zip,"ppt/slideLayouts/slideLayout1.xml",layout);
                Write(zip,"ppt/slideLayouts/_rels/slideLayout1.xml.rels",new XElement(rel+"Relationships",Relationship("rId1","slideMaster","../slideMasters/slideMaster1.xml")));Write(zip,"ppt/theme/theme1.xml",Theme());Write(zip,"[Content_Types].xml",types);
            }
        }
    }
}
