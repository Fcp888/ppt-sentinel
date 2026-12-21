using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace Sentinel {
    internal static class CliRunner {
        internal static List<string> ExpandDeckInputs(IEnumerable<string> inputs) {
            var seen=new HashSet<string>(Path.DirectorySeparatorChar=='/'?StringComparer.Ordinal:StringComparer.OrdinalIgnoreCase);
            var list=new List<string>();
            foreach(string raw in inputs) {
                if(String.IsNullOrWhiteSpace(raw)) continue;
                try {
                    string full=Path.GetFullPath(raw.Trim());
                    if(File.Exists(full) && (File.GetAttributes(full)&FileAttributes.ReparsePoint)==0) {
                        string ext=Path.GetExtension(full).ToLowerInvariant();
                        if((Scanner.Supports(ext)) && !Path.GetFileName(full).StartsWith("~$") && seen.Add(full))
                            list.Add(full);
                    } else if(Directory.Exists(full)) {
                        foreach(string f in EnumerateDeckFiles(full,0))
                            if(seen.Add(f)) list.Add(f);
                    }
                } catch {}
            }
            return list;
        }

        static IEnumerable<string> EnumerateDeckFiles(string dir,int depth) {
            if(depth>3) yield break;
            string[] files=new string[0];
            try {
                if((File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0) yield break;
                files=Directory.GetFiles(dir);
            } catch { yield break; }
            foreach(string f in files.OrderBy(x=>x,StringComparer.OrdinalIgnoreCase)) {
                string name=Path.GetFileName(f);
                string ext=Path.GetExtension(name).ToLowerInvariant();
                if((File.GetAttributes(f)&FileAttributes.ReparsePoint)==0 && !name.StartsWith("~$") && (Scanner.Supports(ext))) yield return f;
            }
            string[] subDirs=new string[0];
            try { subDirs=Directory.GetDirectories(dir); } catch { yield break; }
            foreach(string sub in subDirs.OrderBy(x=>x,StringComparer.OrdinalIgnoreCase)) {
                string subName=Path.GetFileName(sub);
                if(subName.StartsWith(".")) continue;
                foreach(string child in EnumerateDeckFiles(sub,depth+1)) yield return child;
            }
        }

#if !CROSS_PLATFORM
        [DllImport("kernel32.dll")]
        static extern bool AttachConsole(int dwProcessId);

#endif
        public static int Run(string[] args) {
#if !CROSS_PLATFORM
            if(args.Length==1 && (args[0]=="--register-menu" || args[0]=="--unregister-menu")) {
                try {
                    if(args[0]=="--register-menu") ShellMenu.Register(System.Reflection.Assembly.GetExecutingAssembly().Location);
                    else ShellMenu.Unregister();
                    return 0;
                } catch(Exception ex) { Console.Error.WriteLine(ex.Message);return 1; }
            }
            if(!Console.IsOutputRedirected) try { AttachConsole(-1); } catch {}
            if(args.Any(a=>a=="--utf8")) {
                var utf8=new UTF8Encoding(false);
                // A windowed executable with redirected handles may have no console code page.
                if(Console.IsOutputRedirected) Console.SetOut(new StreamWriter(Console.OpenStandardOutput(),utf8){AutoFlush=true});
                else try { Console.OutputEncoding=utf8; } catch(IOException) {}
                if(Console.IsErrorRedirected) Console.SetError(new StreamWriter(Console.OpenStandardError(),utf8){AutoFlush=true});
            }
#endif
            if(args.Length==0 || args.Any(a=>a=="--help" || a=="-h")) {
                Console.WriteLine(Lang.T("PPT Sentinel v0.6.0 命令行预检与打包工具","PPT Sentinel v0.6.0 CLI preflight and packing"));
                Console.WriteLine(Lang.T("用法:","Usage:"));
#if CROSS_PLATFORM
                Console.WriteLine(Lang.T("  ppt-sentinel [--cli] <文件或文件夹路径> [选项]","  ppt-sentinel [--cli] <file or folder> [options]"));
                Console.WriteLine(Lang.T("选项: --password <打开密码>","Options: --password <password>"));
#else
                Console.WriteLine(Lang.T("  \"PPT Sentinel.exe\" --cli <文件或文件夹路径> [选项]","  \"PPT Sentinel.exe\" --cli <file or folder> [options]"));
                Console.WriteLine(Lang.T("选项: --engine auto|powerpoint|wps   --password <打开密码>","Options: --engine auto|powerpoint|wps   --password <password>"));
#endif
                Console.WriteLine(Lang.T("  --lang zh|en|auto   本次启动的界面与输出语言","  --lang zh|en|auto   Language for this run"));
#if CROSS_PLATFORM
                Console.WriteLine(Runner.Limits(null));
#else
                Console.WriteLine(Lang.T("  --rehearse          使用选定引擎执行快速静音彩排","  --rehearse          Quick muted rehearsal"));
                Console.WriteLine(Lang.T("  --media-only        仅对含音视频的可见页执行极速彩排","  --media-only        Rehearse visible media slides only"));
                Console.WriteLine(Lang.T("  --full              执行全长静音彩排（观察至接近片尾）","  --full              Observe playback until near the end"));
#endif
                Console.WriteLine(Lang.T("  --report <out.html> 导出离线 HTML 预检报告（多文件时导出批量汇总报告）","  --report <out.html> Export offline HTML or batch summary"));
                Console.WriteLine(Lang.T("  --pack <outDir>     生成现场放映包目录并执行磁盘回读 SHA-256 校验（单文件）","  --pack <outDir>     Pack one deck and verify SHA-256 hashes"));
                return 0;
            }
            string engine="auto",password=null;
            var inputs=new List<string>();
            string reportOut=null, packOut=null;
            StageMode? stageMode=null;
            for(int i=0;i<args.Length;i++) {
                string a=args[i];
                if(a=="--cli" || a=="--utf8") continue;
                if(a=="--password"&&i+1<args.Length)password=args[++i];
                else if(a=="--engine"&&i+1<args.Length)engine=args[++i];
                else if(a=="--rehearse") stageMode=StageMode.Quick;
                else if(a=="--media-only") stageMode=StageMode.MediaOnly;
                else if(a=="--full") stageMode=StageMode.Full;
                else if(a=="--report" && i+1<args.Length) reportOut=args[++i];
                else if(a=="--pack" && i+1<args.Length) packOut=args[++i];
                else if(a.StartsWith("--",StringComparison.Ordinal)) {
                    Console.Error.WriteLine(Lang.T("未知选项或缺少参数: ","Unknown option or missing argument: ")+a);
                    return 2;
                } else inputs.Add(a);
            }
            if(!new[]{"auto","wps","powerpoint"}.Contains(engine)){Console.Error.WriteLine(Lang.T("未知引擎","Unknown engine"));return 2;}
            var files=ExpandDeckInputs(inputs);
            if(packOut!=null && files.Count!=1) {
                Console.Error.WriteLine(Lang.T("打包需要一份文稿。","Packing requires exactly one deck."));
                return 2;
            }
            if(files.Count==0) {
                Console.Error.WriteLine(Lang.T("未找到可检查的 PowerPoint 文件。","No PowerPoint files found."));
                return 2;
            }
            var decks=new List<Deck>();
            int exitCode=0;
            try {
                foreach(string f in files) {
                    try {
                        var d=Scanner.Check(f,CancellationToken.None,null,engine,password);
#if CROSS_PLATFORM
                        Fingerprint.Compare(d,0);
                        if(stageMode.HasValue) Console.Error.WriteLine(Runner.Limits(d));
#else
                        if(stageMode.HasValue && Runner.Limits(d)=="") {
                            Runner.Run(d,stageMode.Value,0,CancellationToken.None,(p,t)=>{},engine);
                        }
#endif
                        decks.Add(d);
                        Console.WriteLine(String.Format(Lang.T("[{0}] {1} | {2} 页 (可见 {3}) | {4} 媒体 | 故障:{5} 注意:{6} 提示:{7} | 彩排:{8}","[{0}] {1} / {2} slides ({3} visible) / {4} media / Errors:{5} Warnings:{6} Info:{7} / Rehearsal:{8}"),
                            d.Errors>0?"FAIL":d.Warnings>0?"WARN":"PASS",
                            d.Name,d.Slides.Count,d.Visible,d.Media.Count,d.Errors,d.Warnings,d.Notes,d.StageText+" "+d.PowerPointText+" "+d.StageDetailText));
                        foreach(var iss in d.Issues.Where(x=>x.Level!=Level.Note))
                            Console.WriteLine("  - ["+iss.SeverityText+" "+iss.LocationText+"] "+iss.TitleText+": "+iss.EvidenceText);
                        if(d.Errors>0 || (stageMode.HasValue && (!d.Completed || d.Media.Any(m=>!m.Hidden&&!m.Passed)))) exitCode=1;
                    } catch(Exception ex) {
                        Console.Error.WriteLine("[FAIL] "+Path.GetFileName(f)+" | "+Lang.Tr(Util.Explain(ex)));
                        exitCode=1;
                    }
                }
                if(!String.IsNullOrEmpty(reportOut) && decks.Count>0) {
                    if(decks.Count==1) Export.Save(decks[0],reportOut,false,CancellationToken.None,(p,t)=>{});
                    else Export.SaveBatchReport(decks,reportOut,CancellationToken.None);
                    Console.WriteLine(Lang.T("报告已导出: ","Report exported: ")+Path.GetFullPath(reportOut));
                }
                if(!String.IsNullOrEmpty(packOut) && decks.Count==1) {
                    var packed=Export.PackToFolder(decks[0],packOut,CancellationToken.None,(p,t)=>{});
                    Console.WriteLine(Lang.T("现场放映包已就绪 (","Stage kit ready (")+packed.Files+Lang.T(" 个文件已通过磁盘回读 SHA-256 校验): "," files verified by SHA-256 readback): ")+packed.Folder);
                }
            } catch(Exception ex) {
                Console.Error.WriteLine(Lang.Tr(Util.Explain(ex)));return 1;
            } finally {
                foreach(var d in decks) d.Clean();
            }
            return exitCode;
        }
    }
}
