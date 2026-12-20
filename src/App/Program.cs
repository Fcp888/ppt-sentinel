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
[assembly: AssemblyDescription("放映预检助手")]
[assembly: AssemblyCompany("PPT Sentinel contributors")]
[assembly: AssemblyCopyright("Copyright © 2026 PPT Sentinel contributors")]
[assembly: AssemblyVersion("0.4.0.0")]
[assembly: AssemblyFileVersion("0.4.0.0")]
[assembly: ComVisible(false)]

namespace Sentinel {
    public static class Program {
        [STAThread]
        public static int Main(string[] args) {
            if(args.Length>0 && args[0]=="--stage") return PowerPointStage.Start(args);
            if(args.Length>0 && (args[0]=="--cli" || args[0]=="--help" || args[0]=="-h")) return CliRunner.Run(args);
            try {
                var app=new Application { ShutdownMode=ShutdownMode.OnMainWindowClose };
                app.DispatcherUnhandledException+=(o,e)=> {
                    e.Handled=true;
                    MessageBox.Show(Util.Explain(e.Exception),"PPT Sentinel · 操作未完成",MessageBoxButton.OK,MessageBoxImage.Warning);
                };
                var w=new MainWindow();
                if(args.Length>=1) w.Loaded+=(o,e)=>{ if(args.Length==1 && args[0]=="--sample") w.Sample(); else w.LoadPaths(args); };
                return app.Run(w);
            } catch(Exception ex) {
                MessageBox.Show(Util.Explain(ex),"PPT Sentinel · 启动失败",MessageBoxButton.OK,MessageBoxImage.Error);return 1;
            }
        }
    }
}
