using System;
using System.IO;
using System.Threading;
using System.Windows;

namespace OfficeAssistant.Four.Desktop {
    public static class EntryPoint {
        [STAThread] public static void Main() {
            System.Windows.Media.RenderOptions.ProcessRenderMode=System.Windows.Interop.RenderMode.SoftwareOnly;
            var application=new Application();application.DispatcherUnhandledException+=(sender,error)=>{MessageBox.Show(error.Exception.Message,"知策办公 4",MessageBoxButton.OK,MessageBoxImage.Error);error.Handled=true;};
            using(var instance=new Mutex(false,"Local\\OfficeAssistant4.Desktop")) {
                bool acquired=false;try {
                    try { acquired=instance.WaitOne(0,false); }catch(AbandonedMutexException) { acquired=true; }
                    if(!acquired) { MessageBox.Show("第四版已经运行，请使用已打开的窗口。","知策办公 4");return; }
                    var install=new Installation(AppDomain.CurrentDomain.BaseDirectory);var data=new Repository(Path.Combine(install.Root,"data"));
                    Environment.SetEnvironmentVariable("TEMP",data.Temp);Environment.SetEnvironmentVariable("TMP",data.Temp);Environment.SetEnvironmentVariable("PYTHONDONTWRITEBYTECODE","1");
                    application.Run(new WorkspaceWindow(install,data));
                }catch(Exception failure) { MessageBox.Show(failure.Message,"知策办公 4启动失败",MessageBoxButton.OK,MessageBoxImage.Error); }
                finally { if(acquired) { LocalModelServer.Shutdown();instance.ReleaseMutex(); } }
            }
        }
    }
}
