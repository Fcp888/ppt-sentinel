using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows;
using System.Windows.Threading;

[assembly: AssemblyTitle("PPT Sentinel")]
[assembly: AssemblyProduct("PPT Sentinel")]
[assembly: AssemblyDescription("Live-Show Preflight / 放映预检助手")]
[assembly: AssemblyCompany("PPT Sentinel contributors")]
[assembly: AssemblyCopyright("Copyright © 2026 PPT Sentinel contributors")]
[assembly: AssemblyVersion("0.6.0.0")]
[assembly: AssemblyFileVersion("0.6.0.0")]
[assembly: ComVisible(false)]

namespace Sentinel {
    public static class Program {
        [STAThread]
        public static int Main(string[] args) {
            if(args.Length>0 && args[0]=="--stage") return PowerPointStage.Start(args);
            if(!Lang.Resolve(ref args)) {Console.Error.WriteLine("--lang zh|en|auto");return 2;}
            if(args.Length>0 && (args[0]=="--register-menu" || args[0]=="--unregister-menu" || args[0]=="--cli" || args[0]=="--help" || args[0]=="-h")) return CliRunner.Run(args);
            try {
                var app=new Application { ShutdownMode=ShutdownMode.OnMainWindowClose };
                app.DispatcherUnhandledException+=(o,e)=> {
                    e.Handled=true;
                    MessageBox.Show(Lang.Tr(Util.Explain(e.Exception)),Lang.T("PPT Sentinel · 操作未完成","PPT Sentinel · Operation incomplete"),MessageBoxButton.OK,MessageBoxImage.Warning);
                };
                var w=new MainWindow();
                if(args.Length>=1) w.Loaded+=(o,e)=>{ if(args.Length==1 && args[0]=="--sample") w.Sample(); else w.LoadPaths(args); };
                return app.Run(w);
            } catch(Exception ex) {
                MessageBox.Show(Lang.Tr(Util.Explain(ex)),Lang.T("PPT Sentinel · 启动失败","PPT Sentinel · Startup failed"),MessageBoxButton.OK,MessageBoxImage.Error);return 1;
            }
        }
    }
}
