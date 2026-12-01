using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;

namespace OfficeAssistant.Four {
    public sealed class Installation {
        public string Root { get; private set; }
        public Installation(string folder) { Root=Path.GetFullPath(folder); }
        public string Runtime(string relative) { return Repository.Inside(Path.Combine(Root,"runtime"),relative); }
        public string ModelPath(UserOptions options) { return String.IsNullOrEmpty(options.ModelFile)?Runtime("models/assistant-qwen3-4b-q4_k_m.gguf"):options.ModelFile; }
        public string ExportDirectory(UserOptions options) { return options.ExportFolder.StartsWith("@package/",StringComparison.Ordinal)?Repository.Inside(Root,options.ExportFolder.Substring(9)):Path.GetFullPath(options.ExportFolder); }
        public string PortableDirectory(string selected) {
            string full=Path.GetFullPath(selected),prefix=Root.TrimEnd('\\')+"\\";return full.StartsWith(prefix,StringComparison.OrdinalIgnoreCase)?"@package/"+full.Substring(prefix.Length):full;
        }
    }
    public sealed class ComponentRunner {
        readonly Repository repository; public ComponentRunner(Repository data) { repository=data; }
        public static string Argument(string value) {
            if(value.IndexOf('\0')>=0)throw new ArgumentException("参数含无效字符。");var output=new StringBuilder("\"");int slash=0;
            foreach(char c in value) { if(c=='\\'){slash++;continue;}if(c=='\"'){output.Append('\\',slash*2+1);output.Append(c);}else{output.Append('\\',slash);output.Append(c);}slash=0; }
            output.Append('\\',slash*2);output.Append('"');return output.ToString();
        }
        public string Execute(string executable,string arguments,string workingDirectory,int timeout,CancellationToken cancel) {
            return Execute(executable,arguments,workingDirectory,timeout,cancel,false);
        }
        internal string Execute(string executable,string arguments,string workingDirectory,int timeout,CancellationToken cancel,bool closeInput) {
            if(!File.Exists(executable))throw new FileNotFoundException("运行组件缺失，请完整解压交付包。",executable);
            var config=new ProcessStartInfo(executable,arguments) { WorkingDirectory=workingDirectory,UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8 };
            config.RedirectStandardInput=closeInput;
            config.EnvironmentVariables["TEMP"]=repository.Temp;config.EnvironmentVariables["TMP"]=repository.Temp;config.EnvironmentVariables["PYTHONDONTWRITEBYTECODE"]="1";
            config.EnvironmentVariables["PYTHONIOENCODING"]="utf-8";config.EnvironmentVariables["PYTHONUTF8"]="1";
            cancel.ThrowIfCancellationRequested();using(var child=new Process { StartInfo=config }) {
                child.Start();if(closeInput)child.StandardInput.Close();
                var normal=child.StandardOutput.ReadToEndAsync();var errors=child.StandardError.ReadToEndAsync();var elapsed=Stopwatch.StartNew();
                while(!child.WaitForExit(150))if(cancel.IsCancellationRequested||elapsed.Elapsed.TotalSeconds>timeout) {
                    try { child.Kill();child.WaitForExit(3000); }catch(InvalidOperationException) { }
                    cancel.ThrowIfCancellationRequested();throw new TimeoutException("本次处理超时，请减少内容后重试。");
                }
                string stdout=normal.Result,stderr=errors.Result;if(child.ExitCode!=0)throw new InvalidOperationException("组件返回错误 "+child.ExitCode+"："+TextRules.Shorten(String.IsNullOrWhiteSpace(stderr)?stdout:stderr,2400));return stdout;
            }
        }
    }
    public interface ITextModel { string Complete(string prompt,int outputTokens,CancellationToken cancel); }
    public sealed class LocalTextModel : ITextModel {
        readonly Installation installation;readonly Repository repository;readonly ComponentRunner runner;readonly string model;readonly Action<string> status;Action firstCall;
        readonly LocalInferenceMode mode;
        public string LastBackend { get; private set; }
        public LocalTextModel(Installation app,Repository data,UserOptions options,Action modelStarting) : this(app,data,options,modelStarting,null) { }
        public LocalTextModel(Installation app,Repository data,UserOptions options,Action modelStarting,Action<string> statusReport) { installation=app;repository=data;runner=new ComponentRunner(data);model=app.ModelPath(options);mode=options.InferenceMode;firstCall=modelStarting;status=statusReport; }
        public string Complete(string prompt,int outputTokens,CancellationToken cancel) {
            LastBackend=null;
            if(!File.Exists(model))throw new FileNotFoundException("本地模型缺失，请检查交付文件。",model);
            if(prompt.Length>15000)throw new InvalidDataException("本轮上下文超过容量，请减少选中的资料或拆分要求。");cancel.ThrowIfCancellationRequested();
            if(firstCall!=null) { var callback=firstCall;firstCall=null;callback(); }
            bool useCuda=mode!=LocalInferenceMode.CpuOnly;
            var server=useCuda&&mode!=LocalInferenceMode.CudaOnDemand?LocalModelServer.Acquire(installation,model,status,cancel):null;
            if(server!=null) {
                try {
                    string result=server.Complete(prompt,outputTokens,cancel);
                    LastBackend="显卡常驻";
                    return result;
                }
                catch(OperationCanceledException) { throw; }
                catch(Exception error) {
                    server.Disable();
                    if(status!=null)status("显卡常驻服务调用失败："+TextRules.Shorten(error.Message,100));
                }
            }
            string scratch=Repository.Inside(repository.Temp,"model-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(scratch);
            try {
                string question=Path.Combine(scratch,"request.txt"),answer=Path.Combine(scratch,"answer.txt");File.WriteAllText(question,prompt,new UTF8Encoding(false));
                // The Windows CLI's prompt/output stream paths do not reliably accept
                // Unicode argv. Keep those arguments ASCII and use the task's private
                // directory as the UTF-16 process working directory instead.
                string common="-m "+ComponentRunner.Argument(model)+" -f request.txt -n "+outputTokens+" -c 16384 -t 4 -tb 4 --seed 19 --temp 0.15 --top-k 20 --repeat-penalty 1.12 --single-turn --no-escape --simple-io --no-display-prompt";
                string cuda=installation.Runtime("inference-cuda/llama-completion.exe");
                if(File.Exists(cuda)) {
                    if(useCuda) {
                        try {
                            if(status!=null)status("正在使用显卡按需推理……");
                            string result=CompleteWithRunner(cuda,common+" --device CUDA0 -ngl 99",scratch,prompt,cancel);
                            LastBackend="显卡按需";
                            return result;
                        } catch(OperationCanceledException) { throw; }
                        catch(Exception error) {
                            if(status!=null)status("显卡按需推理不可用，已切换至 CPU："+TextRules.Shorten(error.Message,100));
                        }
                    }
                    try {
                        if(status!=null)status("正在使用 CPU 推理……");
                        string result=CompleteWithRunner(cuda,common+" --device none -ngl 0",scratch,prompt,cancel);
                        LastBackend="CPU";
                        return result;
                    }
                    catch(OperationCanceledException) { throw; }
                    catch(Exception error) {
                        if(status!=null)status("随包 CPU 推理不可用，正在切换至原推理组件："+TextRules.Shorten(error.Message,100));
                    }
                }
                string engine=installation.Runtime("inference/llama-cli.exe");
                if(!File.Exists(engine))throw new FileNotFoundException("CPU 推理组件缺失，请检查交付文件。",engine);
                string args=common+" --no-show-timings --log-disable -o answer.txt";
                string console=runner.Execute(engine,args,scratch,600,cancel);
                string output=Normalize(File.Exists(answer)?File.ReadAllText(answer,Encoding.UTF8):console,prompt);
                LastBackend="CPU";
                return output;
            } finally { repository.CleanTemporary(scratch); }
        }
        string CompleteWithRunner(string executable,string arguments,string scratch,string prompt,CancellationToken cancel) {
            string result=runner.Execute(executable,arguments+" -cnv --jinja --color off",scratch,600,cancel,true).Trim();
            const string endMarker=" [end of text]";
            if(result.EndsWith(endMarker,StringComparison.Ordinal))result=result.Substring(0,result.Length-endMarker.Length);
            return Normalize(result,prompt);
        }
        static string Normalize(string result,string prompt) {
            result=TextRules.Newlines(result).Trim();
            if(result.StartsWith("User:\n",StringComparison.Ordinal)) {
                string prefix="User:\n"+TextRules.Newlines(prompt).TrimEnd('\n')+"\n\nAssistant:\n";
                if(!result.StartsWith(prefix,StringComparison.Ordinal))throw new InvalidDataException("模型输出格式异常，请重试；原稿已保留。");
                result=result.Substring(prefix.Length).Trim();
            }
            if(result.Length==0)throw new InvalidDataException("模型没有返回有效内容，请调整要求后重试。");
            return result;
        }
    }
    public static class TextRules {
        public static string Newlines(string text) { return (text??"").Replace("\r\n","\n").Replace('\r','\n'); }
        public static string Shorten(string text,int length) { text=text??"";return text.Length<=length?text:text.Substring(0,length)+"…"; }
        public static int Target(string text,string label,int maximum) { int value;if(String.IsNullOrWhiteSpace(text)||text.Trim()=="无")return 0;if(!Int32.TryParse(text.Trim(),out value)||value<1||value>maximum)throw new ArgumentException(label+"请填写1到"+maximum+"之间的整数，或填写“无”。");return value; }
        public static System.Collections.Generic.List<string> Pieces(string value,int maximum) {
            var result=new System.Collections.Generic.List<string>();string remaining=Newlines(value);
            while(remaining.Length>maximum) { int split=remaining.LastIndexOf('\n',maximum-1,maximum);if(split<maximum/2)split=maximum;result.Add(remaining.Substring(0,split));remaining=remaining.Substring(split).TrimStart('\n'); }
            if(remaining.Length>0)result.Add(remaining);return result;
        }
    }
}
