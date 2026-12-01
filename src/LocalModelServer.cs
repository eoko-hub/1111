using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;

namespace OfficeAssistant.Four {
    public sealed class LocalModelServer {
        static readonly object Gate=new object();
        static LocalModelServer current;
        static string failedEngine,failedModel;

        readonly string engine,model;
        readonly int port;
        readonly Process process;

        LocalModelServer(string engine,string model,int port,Process process) {
            this.engine=engine;
            this.model=model;
            this.port=port;
            this.process=process;
        }

        internal static LocalModelServer Acquire(Installation app,string model,Action<string> status,CancellationToken cancel) {
            string engine=app.Runtime("inference-cuda/llama-server.exe");
            if(!File.Exists(engine))return null;
            lock(Gate) {
                cancel.ThrowIfCancellationRequested();
                if(current!=null && !current.process.HasExited && current.engine==engine && current.model==model)return current;
                Shutdown();
                if(failedEngine==engine && failedModel==model)return null;
                failedEngine=null;
                failedModel=null;
                Process child=null;
                try {
                    int port=ReservePort();
                    if(status!=null)status("正在加载本地模型至显卡……");
                    // A fixed context lets later requests reuse the loaded model.
                    string arguments="-m "+ComponentRunner.Argument(model)+" -c 16384 -np 1 -t 4 -tb 4 --device CUDA0 -ngl 99 --alias officesystem-local --host 127.0.0.1 --port "+port;
                    var start=new ProcessStartInfo(engine,arguments) {
                        WorkingDirectory=Path.GetDirectoryName(engine),
                        UseShellExecute=false,CreateNoWindow=true,
                        RedirectStandardOutput=true,RedirectStandardError=true
                    };
                    child=new Process { StartInfo=start };
                    child.OutputDataReceived+=(sender,args)=>{};
                    child.ErrorDataReceived+=(sender,args)=>{};
                    child.Start();
                    child.BeginOutputReadLine();
                    child.BeginErrorReadLine();
                    var wait=Stopwatch.StartNew();
                    while(wait.Elapsed.TotalSeconds<25) {
                        cancel.ThrowIfCancellationRequested();
                        if(child.HasExited)throw new InvalidOperationException("推理进程已退出（"+child.ExitCode+"）。");
                        if(Healthy(port)) {
                            current=new LocalModelServer(engine,model,port,child);
                            if(status!=null)status("显卡推理已就绪。");
                            return current;
                        }
                        cancel.WaitHandle.WaitOne(250);
                    }
                    throw new TimeoutException("本地推理服务未在限定时间内就绪。");
                } catch(OperationCanceledException) {
                    Stop(child);
                    throw;
                } catch(Exception error) {
                    Stop(child);
                    failedEngine=engine;
                    failedModel=model;
                    if(status!=null)status("显卡常驻服务不可用："+TextRules.Shorten(error.Message,100));
                    return null;
                }
            }
        }

        static int ReservePort() {
            var listener=new TcpListener(IPAddress.Loopback,0);
            try {
                listener.Start();
                return ((IPEndPoint)listener.LocalEndpoint).Port;
            } finally { listener.Stop(); }
        }

        static HttpWebRequest Request(int port,string path,int timeout) {
            var request=(HttpWebRequest)WebRequest.Create("http://127.0.0.1:"+port+path);
            request.Proxy=null;
            request.KeepAlive=false;
            request.Timeout=timeout;
            request.ReadWriteTimeout=timeout;
            return request;
        }

        static bool Healthy(int port) {
            try {
                using(var response=(HttpWebResponse)Request(port,"/health",800).GetResponse())
                    return response.StatusCode==HttpStatusCode.OK;
            } catch(WebException error) {
                if(error.Response!=null)error.Response.Dispose();
                var socket=error.GetBaseException() as SocketException;
                if(socket!=null && socket.SocketErrorCode==SocketError.AccessDenied)throw;
                return false;
            }
        }

        internal string Complete(string prompt,int outputTokens,CancellationToken cancel) {
            cancel.ThrowIfCancellationRequested();
            byte[] bytes=Encoding.UTF8.GetBytes(JsonText.Write(new {
                model="officesystem-local",
                messages=new[] { new { role="user",content=prompt } },
                max_tokens=outputTokens,temperature=0.15,top_k=20,repeat_penalty=1.12,seed=19,stream=false
            }));
            var request=Request(port,"/v1/chat/completions",600000);
            request.Method="POST";
            request.ContentType="application/json";
            request.ContentLength=bytes.Length;
            using(cancel.Register(request.Abort)) {
                try {
                    using(var stream=request.GetRequestStream())stream.Write(bytes,0,bytes.Length);
                    using(var response=(HttpWebResponse)request.GetResponse())
                    using(var reader=new StreamReader(response.GetResponseStream(),Encoding.UTF8)) {
                        var answer=JsonText.Read<ChatResponse>(reader.ReadToEnd());
                        cancel.ThrowIfCancellationRequested();
                        if(answer==null || answer.choices==null || answer.choices.Length==0 ||
                            answer.choices[0]==null || answer.choices[0].message==null ||
                            String.IsNullOrWhiteSpace(answer.choices[0].message.content))
                            throw new InvalidDataException("模型没有返回有效内容，请调整要求后重试。");
                        return TextRules.Newlines(answer.choices[0].message.content).Trim();
                    }
                } catch(WebException error) {
                    if(error.Response!=null)error.Response.Dispose();
                    cancel.ThrowIfCancellationRequested();
                    throw;
                }
            }
        }

        sealed class ChatResponse {
            public ChatResponse() { }
            public ChatChoice[] choices { get; set; }
        }
        sealed class ChatChoice {
            public ChatChoice() { }
            public ChatMessage message { get; set; }
        }
        sealed class ChatMessage {
            public ChatMessage() { }
            public string content { get; set; }
        }

        internal void Disable() {
            lock(Gate) {
                if(current!=this)return;
                failedEngine=engine;
                failedModel=model;
                Shutdown();
            }
        }

        public static void Shutdown() {
            lock(Gate) {
                if(current==null)return;
                Stop(current.process);
                current=null;
            }
        }

        public static void Reset() {
            lock(Gate) {
                Shutdown();
                failedEngine=null;
                failedModel=null;
            }
        }

        static void Stop(Process child) {
            if(child==null)return;
            try { if(!child.HasExited) { child.Kill();child.WaitForExit(3000); } }
            catch(InvalidOperationException) { }
            catch(System.ComponentModel.Win32Exception) { }
            finally { child.Dispose(); }
        }
    }
}
