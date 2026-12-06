using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Win32;

namespace OfficeAssistant.Four.Desktop {
    public sealed partial class WorkspaceWindow {
        static readonly string[] TextExportFormats={"DOCX","DOC","PDF","TXT"};
        static string TextExportFormat(string value) { return TextExportFormats.Contains(value)?value:"DOCX"; }

        void ShowSettings() {
            var modes=new[]{LocalInferenceMode.Automatic,LocalInferenceMode.CudaOnDemand,LocalInferenceMode.CpuOnly};
            var modeNames=new[]{"自动（优先显卡常驻）","显卡按需","仅 CPU"};
            var descriptions=new[]{
                "优先复用显卡中的模型。常驻服务不可用时，改用显卡按需推理，再尝试 CPU。",
                "每次调用都启动显卡推理，结束后释放显存。显卡不可用时改用 CPU。",
                "推理只使用 CPU，适合需要把显卡留给其他程序时。"
            };
            var mode=Choice(modeNames,modeNames[Math.Max(0,Array.IndexOf(modes,options.InferenceMode))]);
            mode.HorizontalAlignment=HorizontalAlignment.Left;mode.MinWidth=230;
            AutomationProperties.SetName(mode,"推理方式");
            var modeHelp=Note(descriptions[mode.SelectedIndex]);
            var modelResult=Note("");
            modelResult.Visibility=Visibility.Collapsed;
            var chosen=options.ModelFile??"";
            var modelLabel=Note("");
            Action showModel=()=>{
                var selected=new UserOptions { ModelFile=chosen };
                string path=installation.ModelPath(selected);
                modelLabel.Text=(chosen.Length==0?"随包 Qwen3 4B":Path.GetFileName(path))+" · "+(File.Exists(path)?"文件已找到":"文件缺失");
                modelLabel.ToolTip=path;
                modelResult.Visibility=Visibility.Collapsed;
            };
            showModel();
            mode.SelectionChanged+=(sender,args)=>{
                if(mode.SelectedIndex>=0)modeHelp.Text=descriptions[mode.SelectedIndex];
                modelResult.Visibility=Visibility.Collapsed;
            };
            var modelCard=SettingsCard("本地模型与推理",
                SettingsLabel("本地模型"),modelLabel,
                Actions(MakeButton("选择 GGUF 文件",()=>{
                    var picker=new OpenFileDialog { Filter="GGUF 模型|*.gguf",CheckFileExists=true };
                    if(picker.ShowDialog(this)!=true)return;
                    chosen=picker.FileName;showModel();
                }),MakeButton("使用随包模型",()=>{chosen="";showModel();})),
                SettingsLabel("推理方式"),mode,modeHelp,
                Actions(MakeButton("测试模型",()=>TestLocalModel(chosen,modes[mode.SelectedIndex],modelResult))),modelResult);

            var folder=Edit(installation.ExportDirectory(options),false);
            AutomationProperties.SetName(folder,"默认导出目录");
            var format=Choice(TextExportFormats,TextExportFormat(options.DefaultTextFormat));
            AutomationProperties.SetName(format,"默认文档格式");
            var filesCard=SettingsCard("导出与文件",
                SettingsLabel("默认导出目录"),folder,
                Actions(MakeButton("选择文件夹",()=>{
                    using(var picker=new System.Windows.Forms.FolderBrowserDialog { SelectedPath=folder.Text,Description="选择默认导出目录" })
                        if(picker.ShowDialog()==System.Windows.Forms.DialogResult.OK)folder.Text=picker.SelectedPath;
                }),MakeButton("打开导出目录",()=>OpenSettingsPath(Directory.CreateDirectory(Path.GetFullPath(folder.Text.Trim())).FullName)),
                    MakeButton("恢复默认位置",()=>folder.Text=installation.ExportDirectory(new UserOptions()))),
                SettingsLabel("默认文档格式"),Actions(format),Note("用于新建的文本撰写和连续润色任务。"));

            var colors=new[]{"文书蓝 #345D91","蓝色 #2769A5","绿色 #28765B","紫色 #6C5194","暖灰 #796A5D"};
            var currentColor=ColorOf(options.Accent);
            string accent=String.Format("#{0:X2}{1:X2}{2:X2}",currentColor.R,currentColor.G,currentColor.B);
            string selectedColor=colors.FirstOrDefault(item=>item.EndsWith(accent,StringComparison.OrdinalIgnoreCase))??("自定义 "+accent);
            var palette=Choice(colors.Concat(new[]{selectedColor}).Distinct(),selectedColor);
            AutomationProperties.SetName(palette,"界面色调");
            var fontNames=Fonts.SystemFontFamilies.Select(font=>font.Source)
                .Concat(new[]{"Noto Sans SC","Microsoft YaHei UI",options.Typeface})
                .Where(name=>!String.IsNullOrWhiteSpace(name)).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(name=>name);
            var fonts=Choice(fontNames,String.IsNullOrEmpty(options.Typeface)?"Noto Sans SC":options.Typeface);
            fonts.Width=228;
            AutomationProperties.SetName(fonts,"界面字体");
            string textSize=FontSize.ToString(CultureInfo.InvariantCulture);
            var size=Choice(new[]{"12","14","16","18","20","22","24"}.Concat(new[]{textSize}).Distinct(),textSize);
            AutomationProperties.SetName(size,"界面字号");
            var notify=new CheckBox { Content="任务完成后显示系统通知",IsChecked=options.Notify,Margin=new Thickness(6,8,6,2) };
            var sound=new CheckBox { Content="任务完成后播放提示音",IsChecked=options.Sound,Margin=new Thickness(6,8,6,2) };
            var displayCard=SettingsCard("显示与提醒",
                SettingsLabel("整体色调"),Actions(palette,MakeButton("自定义色调",()=>ChooseSettingsColor(palette))),
                SettingsLabel("字体与字号"),Actions(fonts,size),Rule(),notify,sound);
            // [OCR] 图片转表格：识别模式与服务商配置。默认演示不联网；真实模式填密钥后二期可接云端 OCR。
            var ocrMode=Choice(new[]{"演示（不联网）","真实 API（需密钥）"},options.OcrMode=="真实"?"真实 API（需密钥）":"演示（不联网）");
            ocrMode.HorizontalAlignment=HorizontalAlignment.Left;ocrMode.MinWidth=180;
            AutomationProperties.SetName(ocrMode,"图片转表格识别模式");
            var ocrProvider=Choice(new[]{"百度智能云","腾讯云","阿里云"},String.IsNullOrEmpty(options.OcrProvider)?"百度智能云":options.OcrProvider);
            AutomationProperties.SetName(ocrProvider,"OCR 服务商");
            var ocrAppId=Edit(options.OcrAppId??"",false);
            AutomationProperties.SetName(ocrAppId,"OCR AppID");
            var ocrSecret=Edit(options.OcrSecret??"",false);
            AutomationProperties.SetName(ocrSecret,"OCR 密钥");
            var ocrTestResult=Note("");ocrTestResult.Visibility=Visibility.Collapsed;
            var ocrCard=SettingsCard("OCR 识图 · 图片转表格",
                SettingsLabel("识别模式"),ocrMode,
                Note("本机识别用 Windows 系统 OCR：小字图自动放大 2~4 倍，再用两个倍率交叉核对，本地运行、不联网、不产生费用，也没有调用次数上限。"
                    +"符号方面，竖线、括号、加减号、箭头可以识别；emoji 不在系统 OCR 词表里，会丢失。"),
                SettingsLabel("服务商"),Actions(ocrProvider),
                SettingsLabel("AppID / 密钥"),ocrAppId,ocrSecret,
                Actions(MakeButton("测试连通性",()=>TestOcrConnection(ocrProvider.Text,ocrAppId.Text,ocrSecret.Text,ocrTestResult)),ocrTestResult),
                Note("云端表格识别 API（百度/腾讯/阿里）为二期接入：填好密钥后，遇到复杂表格或特殊符号可以在二期切到云端识别。"
                    +"用量按服务商计费，在服务商控制台查看；本地模式没有配额概念。"),
                Note("密钥仅保存在本机配置，不写入日志或导出文件。"));
            var supportCard=SettingsCard("数据与维护",
                SettingsLabel("应用数据目录"),Note(repository.Root),
                Actions(MakeButton("打开数据目录",()=>OpenSettingsPath(repository.Root)),
                    MakeButton("打开操作指南",()=>OpenSettingsPath(Path.Combine(installation.Root,"操作指南.pdf"))),
                    MakeButton("校验交付文件",CheckDeliveryFromSettings)));

            var left=Panel();left.Children.Add(modelCard);left.Children.Add(filesCard);
            var right=Panel();right.Children.Add(displayCard);right.Children.Add(ocrCard);right.Children.Add(supportCard);
            var layout=new DockPanel { Background=Canvas };
            var save=MakeButton("保存并应用设置",()=>{
                string destination=Path.GetFullPath(folder.Text.Trim());
                Directory.CreateDirectory(destination);
                var changed=new UserOptions {
                    Accent=palette.Text.Substring(palette.Text.IndexOf('#')),Typeface=fonts.Text,
                    TextSize=Double.Parse(size.Text,CultureInfo.InvariantCulture),ExportFolder=installation.PortableDirectory(destination),
                    Notify=notify.IsChecked==true,Sound=sound.IsChecked==true,ModelFile=chosen,
                    InferenceMode=modes[mode.SelectedIndex],DefaultTextFormat=TextExportFormat(format.Text),
                    OcrMode=ocrMode.Text.StartsWith("真实")?"真实":"演示",OcrProvider=Convert.ToString(ocrProvider.SelectedItem),
                    OcrAppId=ocrAppId.Text.Trim(),OcrSecret=ocrSecret.Text.Trim(),OcrToken=options.OcrToken
                };
                repository.SaveOptions(changed);
                if(options.InferenceMode!=changed.InferenceMode||!String.Equals(options.ModelFile??"",changed.ModelFile,StringComparison.OrdinalIgnoreCase))
                    LocalModelServer.Reset();
                options=changed;
                LogOperation("保存设置",JsonText.Write(changed));
                OpenPage("设置",null);
                status.Text="设置已保存并应用。";
            });
            save.SetResourceReference(BackgroundProperty,"Brand");
            save.SetResourceReference(ForegroundProperty,"OnBrand");
            var footer=new Border { Background=Brushes.White,BorderBrush=Line,BorderThickness=new Thickness(0,1,0,0),
                Padding=new Thickness(16,6,16,6),Child=new StackPanel { HorizontalAlignment=HorizontalAlignment.Right,Children={save} } };
            DockPanel.SetDock(footer,Dock.Bottom);
            layout.Children.Add(footer);
            var columns=Columns(left,right,830,55);
            columns.Margin=new Thickness(9,6,9,6);
            layout.Children.Add(new ScrollViewer { Content=columns,HorizontalContentAlignment=HorizontalAlignment.Stretch,
                VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled });
            body.Content=layout;
        }

        Border SettingsCard(string title,params UIElement[] children) {
            var content=new StackPanel();
            content.Children.Add(Heading(title));
            foreach(var child in children)content.Children.Add(child);
            return new Border { Child=content,Background=Brushes.White,BorderBrush=Line,BorderThickness=new Thickness(1),
                CornerRadius=new CornerRadius(8),Margin=new Thickness(0,0,0,12),Padding=new Thickness(14,10,14,10) };
        }

        static TextBlock SettingsLabel(string text) {
            return new TextBlock { Text=text,FontWeight=FontWeights.SemiBold,Margin=new Thickness(5,10,5,2) };
        }

        static void ChooseSettingsColor(ComboBox palette) {
            string value=palette.Text.Substring(palette.Text.IndexOf('#'));
            using(var dialog=new System.Windows.Forms.ColorDialog { FullOpen=true,Color=System.Drawing.ColorTranslator.FromHtml(value) }) {
                if(dialog.ShowDialog()!=System.Windows.Forms.DialogResult.OK)return;
                string custom=String.Format("自定义 #{0:X2}{1:X2}{2:X2}",dialog.Color.R,dialog.Color.G,dialog.Color.B);
                if(!palette.Items.Contains(custom))palette.Items.Add(custom);
                palette.SelectedItem=custom;
            }
        }

        static void OpenSettingsPath(string path) {
            if(!File.Exists(path)&&!Directory.Exists(path))throw new FileNotFoundException("此文件或目录尚不存在："+path);
            Process.Start(new ProcessStartInfo(path) { UseShellExecute=true });
        }

        async void TestLocalModel(string modelFile,LocalInferenceMode mode,TextBlock result) {
            if(busy)return;
            var requested=new UserOptions { ModelFile=modelFile,InferenceMode=mode };
            var probe=new CancellationTokenSource(TimeSpan.FromSeconds(75));
            cancellation=probe;
            busy=true;navigation.IsEnabled=false;body.IsEnabled=false;
            cancelButton.IsEnabled=true;cancelButton.Visibility=Visibility.Visible;
            result.Visibility=Visibility.Visible;result.Text="正在测试模型…";status.Text=result.Text;
            var elapsed=Stopwatch.StartNew();
            try {
                var local=new LocalTextModel(installation,repository,requested,null);
                await Task.Run(()=>local.Complete("请用中文简短回复：本地模型已就绪。",24,probe.Token));
                result.Text=String.Format("测试通过 · 实际使用 {0} · {1:F1} 秒",local.LastBackend,elapsed.Elapsed.TotalSeconds);
            } catch(OperationCanceledException) {
                result.Text=elapsed.Elapsed.TotalSeconds>=75?"测试超时。":"模型测试已取消。";
            } catch(Exception error) {
                result.Text="测试失败 · "+TextRules.Shorten(error.Message,240);
            } finally {
                status.Text=result.Text;busy=false;navigation.IsEnabled=true;body.IsEnabled=true;
                cancelButton.IsEnabled=false;cancelButton.Visibility=Visibility.Collapsed;cancellation=null;probe.Dispose();
            }
        }

        // [OCR] 连通性测试：一期演示只校验配置是否填写；真实 API 调用留二期，不在此处联网。
        void TestOcrConnection(string provider,string appId,string secret,TextBlock result) {
            result.Visibility=Visibility.Visible;
            if(String.IsNullOrWhiteSpace(appId)||String.IsNullOrWhiteSpace(secret)) {
                result.Text="未填写 AppID 或密钥；演示模式无需填写。";return;
            }
            result.Text="配置已保存（"+provider+"）。真实 API 调用将在二期接入；当前演示模式可直接使用图片转表格。";
            status.Text=result.Text;
        }

        async void CheckDeliveryFromSettings() {
            busy=true;navigation.IsEnabled=false;body.IsEnabled=false;
            status.Text="正在核对交付文件，包含模型，可能需要片刻……";
            try { status.Text=await Task.Run(()=>VerifyDelivery());MessageBox.Show(this,status.Text,"文件校验"); }
            catch(Exception error) { status.Text="文件校验失败。";MessageBox.Show(this,error.Message,"文件校验"); }
            finally { busy=false;navigation.IsEnabled=true;body.IsEnabled=true; }
        }
    }
}
