using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;

namespace OfficeAssistant.Four {
    /// <summary>
    /// 常驻本地推理服务。模型只加载一次，后续多轮检查/撰写复用同一进程，
    /// 避免每次调用都重新启动 llama-cli 并重新加载 GGUF 模型。
    /// 当交付包中没有 llama-server.exe 或启动失败时，调用方应回退到 llama-cli。
    /// </summary>
    public sealed class LocalServer : IDisposable {
        static readonly object gate=new object();
        static LocalServer current;
        static bool disabled;

        readonly string model;
        readonly int threads,context,port;
        readonly Action<string> status;
        readonly Process process;
        bool disposed;

        LocalServer(string model,int threads,int context,int port,Process process,Action<string> status) {
            this.model=model;this.threads=threads;this.context=context;this.port=port;this.process=process;this.status=status;
        }

        public static bool ComponentAvailable(Installation app) {
            return File.Exists(app.Runtime("inference/llama-server.exe"));
        }

        /// <summary>返回共享的常驻服务；组件缺失、配置变化时返回 null 或重启实例。</summary>
        public static LocalServer Acquire(Installation app,string model,int threads,int context,Action<string> status,CancellationToken cancel) {
            lock(gate) {
                if(disabled)return null;
                string engine=app.Runtime("inference/llama-server.exe");
                if(!File.Exists(engine)||!File.Exists(model)) { disabled=true;return null; }
                if(current!=null&&!current.disposed&&current.model==model&&current.threads==threads&&current.context==context)return current;
                if(current!=null) { current.Dispose();current=null; }
                int port=FreePort();
                if(status!=null)status("正在加载本地模型，首次启动需要片刻……");
                var config=new ProcessStartInfo(engine,"-m "+ComponentRunner.Argument(model)+" -c "+context+" -t "+threads+" -tb "+threads+" --host 127.0.0.1 --port "+port) {
                    WorkingDirectory=Path.GetDirectoryName(engine),UseShellExecute=false,CreateNoWindow=true,
                    RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8
                };
                var child=new Process { StartInfo=config };
                child.OutputDataReceived+=(s,e)=>{};
                child.ErrorDataReceived+=(s,e)=>{};
                try {
                    child.Start();child.BeginOutputReadLine();child.BeginErrorReadLine();
                    var deadline=DateTime.UtcNow.AddSeconds(180);
                    while(DateTime.UtcNow<deadline) {
                        cancel.ThrowIfCancellationRequested();
                        if(child.HasExited)throw new InvalidOperationException("本地推理服务启动失败（退出码 "+ExitCodeOf(child)+"）。");
                        if(Healthy(port)) { current=new LocalServer(model,threads,context,port,child,status);return current; }
                        Thread.Sleep(300);
                    }
                    throw new TimeoutException("本地模型加载超时，请检查模型文件或内存是否充足。");
                } catch(OperationCanceledException) { Stop(child);throw; }
                catch(Exception) { Stop(child);disabled=true;if(status!=null)status("常驻模型服务不可用，已切换到按需启动模式。");return null; }
            }
        }

        static int ExitCodeOf(Process process) { try { return process.ExitCode; }catch { return -1; } }

        static int FreePort() {
            var listener=new TcpListener(IPAddress.Loopback,0);
            listener.Start();int port=((IPEndPoint)listener.LocalEndpoint).Port;listener.Stop();return port;
        }
        static bool Healthy(int port) {
            try {
                var request=(HttpWebRequest)WebRequest.Create("http://127.0.0.1:"+port+"/health");
                request.Timeout=900;request.ReadWriteTimeout=900;request.KeepAlive=false;
                using(var response=(HttpWebResponse)request.GetResponse())return response.StatusCode==HttpStatusCode.OK;
            }catch(WebException) { return false; }
        }
        static void Stop(Process process) {
            try { if(process!=null&&!process.HasExited) { process.Kill();process.WaitForExit(3000); } }catch(Exception) { }
            try { if(process!=null)process.Dispose(); }catch(Exception) { }
        }
        public static void Shutdown() { lock(gate) { if(current!=null) { current.Dispose();current=null; } } }

        /// <summary>向常驻服务提交一次补全请求，返回模型输出正文。</summary>
        public string Complete(string prompt,int outputTokens,CancellationToken cancel) {
            if(disposed)throw new ObjectDisposedException("LocalServer");
            string body=JsonText.Write(new {
                prompt, n_predict=outputTokens, temperature=0.15, top_k=20, repeat_penalty=1.12, seed=19,
                stop=new[]{"User:","\n\nUser:","\n\nAssistant:"}, stream=false
            });
            var request=(HttpWebRequest)WebRequest.Create("http://127.0.0.1:"+port+"/completion");
            request.Method="POST";request.ContentType="application/json";request.KeepAlive=false;
            request.Timeout=600000;request.ReadWriteTimeout=600000;
            byte[] bytes=Encoding.UTF8.GetBytes(body);request.ContentLength=bytes.Length;
            using(cancel.Register(()=>{try { request.Abort(); }catch(Exception) { } })) {
                try {
                    using(var stream=request.GetRequestStream())stream.Write(bytes,0,bytes.Length);
                    using(var response=(HttpWebResponse)request.GetResponse())
                    using(var reader=new StreamReader(response.GetResponseStream(),Encoding.UTF8)) {
                        var data=JsonText.Read<Dictionary<string,object>>(reader.ReadToEnd());
                        object value;string content=data!=null&&data.TryGetValue("content",out value)?value as string:null;
                        if(String.IsNullOrWhiteSpace(content))throw new InvalidDataException("模型没有返回有效内容，请调整要求后重试。");
                        return TextRules.Newlines(content).Trim();
                    }
                }catch(WebException error) {
                    if(cancel.IsCancellationRequested)throw new OperationCanceledException(cancel);
                    throw new InvalidOperationException("本地推理服务请求失败："+TextRules.Shorten(error.Message,240));
                }
            }
        }
        public void Dispose() { if(disposed)return;disposed=true;Stop(process); }
    }
}
