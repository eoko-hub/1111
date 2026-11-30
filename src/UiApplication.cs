using System;
using System.IO;
using System.Threading;
using System.Windows;

namespace OfficeAssistant.Four.Desktop {
    public static class EntryPoint {
        [STAThread] public static void Main() {
            // Let WPF use GPU rendering when available; it falls back to software in RDP sessions.
            var application=new Application();application.DispatcherUnhandledException+=(sender,error)=>{MessageBox.Show(error.Exception.Message,"办公助手4",MessageBoxButton.OK,MessageBoxImage.Error);error.Handled=true;};
            using(var instance=new Mutex(false,"Local\\OfficeAssistant4.Desktop")) {
                bool acquired=false;try {
                    try { acquired=instance.WaitOne(0,false); }catch(AbandonedMutexException) { acquired=true; }
                    if(!acquired) { MessageBox.Show("第四版已经运行，请使用已打开的窗口。","办公助手4");return; }
                    var install=new Installation(AppDomain.CurrentDomain.BaseDirectory);var data=new Repository(Path.Combine(install.Root,"data"));
                    Environment.SetEnvironmentVariable("TEMP",data.Temp);Environment.SetEnvironmentVariable("TMP",data.Temp);Environment.SetEnvironmentVariable("PYTHONDONTWRITEBYTECODE","1");
                    application.Run(new WorkspaceWindow(install,data));
                }catch(Exception failure) { MessageBox.Show(failure.Message,"办公助手4启动失败",MessageBoxButton.OK,MessageBoxImage.Error); }
                finally { LocalServer.Shutdown();if(acquired)instance.ReleaseMutex(); }
            }
        }
    }
}
