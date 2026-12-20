using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;

namespace Sentinel {
    internal sealed class BatchEntry {
        public string Path, Name, Failure="";
        public Deck Model;
        public bool Protected {get{return Model==null&&Failure.StartsWith("受密码保护");}}
        public bool Broken { get { return Model==null; } }
        public int Errors { get { return Model==null ? (Protected?0:1) : Model.Errors; } }
        public int Warnings { get { return Model==null ? (Protected?1:0) : Model.Warnings; } }
        public string Summary {
            get {
                if(Model==null) return Failure;
                var hot=Model.Issues.Where(i=>i.Level!=Level.Note).OrderByDescending(i=>i.Level).Take(2)
                    .Select(i=>i.Location+" "+i.Title).ToArray();
                if(hot.Length>0) return String.Join("　·　",hot);
                return Model.Notes>0 ? Model.Notes+" 项放映提示，未发现故障" : "未发现明显文件风险";
            }
        }
    }

    internal partial class MainWindow {
        internal int BatchCount { get { return batch.Count; } }

        void ClearBatch() {
            foreach(var item in batch) {
                if(item.Model!=null && item.Model!=deck) item.Model.Clean();
            }
            batch.Clear();
            batchFilter=batchPage=0;batchSearch="";
        }

        public async void LoadBatch(IList<string> files) {
            if(running || files==null || files.Count==0) return;
            var token=Begin("正在批量巡检文稿","准备扫描 "+files.Count+" 份演示文稿","stack");
            var report=Reporter();
            try {
                var results=await Task.Run(()=>{
                    var list=new List<BatchEntry>();
                    try {
                    for(int i=0;i<files.Count;i++) {
                        token.ThrowIfCancellationRequested();
                        string f=files[i];
                        string name=Path.GetFileName(f);
                        int basePct=(int)(100.0*i/files.Count);
                        report(basePct,"检查 ("+(i+1)+" / "+files.Count+")  "+Util.Trim(name,34));
                        var entry=new BatchEntry { Path=f, Name=name };
                        try { entry.Model=Scanner.Check(f,token); }
                        catch(OperationCanceledException) { throw; }
                        catch(PasswordRequiredException ex){entry.Failure=ex.Legacy?ex.Message:"受密码保护（点击打开并输入密码检测）";}
                        catch(Exception ex) { entry.Failure=Util.Explain(ex); }
                        list.Add(entry);
                    }
                    report(100,"已完成 "+list.Count+" 份文稿预检");
                    return list;
                    } catch {foreach(var entry in list) if(entry.Model!=null) entry.Model.Clean();throw;}
                });
                if(!token.IsCancellationRequested) {
                    if(deck!=null) { deck.Clean(); deck=null; }
                    ForgetSample();
                    ClearBatch();
                    batch.AddRange(results);
                    BatchDashboard();
                } else foreach(var entry in results) if(entry.Model!=null) entry.Model.Clean();
                End();
            } catch(Exception ex) {
                Fail("批量检查未完成",ex);
            }
        }

        async void BatchRehearse() {
            if(running || batch.Count==0) return;
            if(!Runner.Available) { Error("未检测到 PowerPoint","未检测到 PowerPoint 或 WPS 演示，仅可导出静态汇总报告。"); return; }
            var candidates=batch.Where(b=>b.Model!=null && Runner.Limits(b.Model)=="").ToList();
            if(candidates.Count==0) { Error("没有可自动彩排的文稿","当前列表中的文稿均处于受限状态或存在损坏，请点开具体文稿查看原因。"); return; }
            var token=Begin("正在批量快速彩排","准备依次静音彩排 "+candidates.Count+" 份文稿","screen");
            var report=Reporter();
            try {
                await Task.Run(()=>{
                    for(int i=0;i<candidates.Count;i++) {
                        token.ThrowIfCancellationRequested();
                        var target=candidates[i].Model;
                        int basePct=(int)(100.0*i/candidates.Count);
                        int span=Math.Max(1,100/candidates.Count);
                        Runner.Run(target,StageMode.Quick,0,token,(p,msg)=>{
                            report(Math.Min(99,basePct+p*span/100),"["+(i+1)+"/"+candidates.Count+"] "+Util.Trim(target.Name,22)+" · "+msg);
                        });
                    }
                    report(100,"批量彩排完成");
                });
                BatchDashboard();
                End();
            } catch(Exception ex) {
                BatchDashboard();
                Fail("批量彩排已中断",ex);
            }
        }

        void SaveBatchReportDialog() {
            var valid=batch.Where(b=>b.Model!=null).Select(b=>b.Model).ToList();
            if(valid.Count==0) { Error("没有可导出的报告","列表中没有成功解析的文稿。"); return; }
            var picker=new SaveFileDialog {
                Title="导出批量放映预检汇总报告",
                FileName="批量放映预检汇总（"+valid.Count+"份）",
                Filter="HTML 网页|*.html",DefaultExt=".html",AddExtension=true,OverwritePrompt=true
            };
            if(picker.ShowDialog(this)==true) SaveBatchReportTo(picker.FileName,valid);
        }

        async void SaveBatchReportTo(string outPath,List<Deck> valid) {
            var token=Begin("正在生成汇总报告","整理 "+valid.Count+" 份文稿的检查结果","download");
            try {
                await Task.Run(()=>Export.SaveBatchReport(valid,outPath,token));
                End();
                if(requestClose) return;
                var reveal=Btn("打开所在文件夹","folder",()=>{
                    try {
                        Process.Start(new ProcessStartInfo {
                            FileName=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),"explorer.exe"),
                            Arguments="/select,\""+outPath+"\"",UseShellExecute=false
                        });
                        HideDialog();
                    } catch(Exception ex) { Error("无法打开目录",Util.Explain(ex)); }
                });
                var finish=Btn("完成","check",HideDialog,"primary");
                var buttons=Horizontal(reveal,MarginOf(finish,10));buttons.HorizontalAlignment=HorizontalAlignment.Right;
                Dialog("汇总报告导出成功",Vertical(Notice(outPath,"circle",Green,Mint),MarginOf(buttons,0,24)),490);
            } catch(Exception ex) { Fail("导出失败",ex); }
        }

        internal void BatchDashboard() {
            Title="批量巡检 ("+batch.Count+" 份)  ·  PPT Sentinel";
            int totalSlides=batch.Where(b=>b.Model!=null).Sum(b=>b.Model.Slides.Count);
            int totalMedia=batch.Where(b=>b.Model!=null).Sum(b=>b.Model.Media.Count);
            int errCount=batch.Count(b=>b.Errors>0);
            int warnCount=batch.Count(b=>b.Errors==0 && b.Warnings>0);
            int okCount=batch.Count(b=>b.Errors==0 && b.Warnings==0);
            int rehearsed=batch.Count(b=>b.Model!=null && b.Model.Completed);
            foot.Text="批量巡检 "+batch.Count+" 份文稿  ·  已彩排 "+rehearsed+" 份";

            var body=MarginOf(Row(0,0,-1),32,21,32);
            body.MaxWidth=1490;

            var top=Col(0,0,-1,0);
            var home=Btn("","home",Home,"bare",38); home.ToolTip="返回首页并清空批量列表";
            System.Windows.Automation.AutomationProperties.SetName(home,"返回首页");
            Put(top,MarginOf(home,0,0,12));
            Put(top,MarginOf(Square("stack",Blue,Light,48),0,0,14),1);
            string subLine=String.Format("共 {0} 份文稿　·　累计 {1} 页　·　{2} 个音视频　·　已完成彩排 {3} 份",
                batch.Count,totalSlides,totalMedia,rehearsed);
            Put(top,MarginOf(Vertical(T("批量巡检工作台",20,Ink,true),MarginOf(T(subLine,12.5,Sub),0,5)),0,0,14),2);

            var pickDir=Btn("重选文件夹","folder",OpenFolder,"bare");
            var exportAll=Btn("导出汇总报告","download",SaveBatchReportDialog,"line");
            var rehearseAll=Btn("批量快速彩排","play",BatchRehearse,"primary");
            rehearseAll.IsEnabled=office && batch.Any(b=>b.Model!=null && Runner.Limits(b.Model)=="");
            var actions=Horizontal(pickDir,MarginOf(exportAll,8),MarginOf(rehearseAll,9));
            actions.VerticalAlignment=VerticalAlignment.Center;
            Put(top,actions,3);
            Put(body,top);

            var counts=Col(-1,12,-1,12,-1,12,-1);
            Put(counts,BatchMetric(0,"全部文稿",batch.Count,"stack",Blue,Light));
            Put(counts,BatchMetric(1,"存在故障",errCount,"error",Red,Rose),2);
            Put(counts,BatchMetric(2,"需注意",warnCount,"warn",Amber,Gold),4);
            Put(counts,BatchMetric(3,"无风险",okCount,"circle",Green,Mint),6);
            Put(body,MarginOf(counts,0,18,0,16),0,1);

            var box=Row(0,1,-1);
            var bar=Col(-1,0);
            Put(bar,T("文稿排雷清单（点击任意文稿进入深度预检、单稿彩排或 U 盘打包）",15.5,Ink,true));
            Put(bar,BatchSearchBox(),1);
            Put(box,MarginOf(bar,20,12,16,12));
            Put(box,Divider(),0,1);

            var filtered=batch.Where(b=>
                (batchFilter==0 || (batchFilter==1 && b.Errors>0) || (batchFilter==2 && b.Errors==0 && b.Warnings>0) || (batchFilter==3 && b.Errors==0 && b.Warnings==0)) &&
                (String.IsNullOrEmpty(batchSearch) || (b.Name+" "+b.Summary).IndexOf(batchSearch,StringComparison.OrdinalIgnoreCase)>=0))
                .OrderByDescending(b=>b.Broken?3:b.Errors>0?2:b.Warnings>0?1:0).ThenBy(b=>b.Name,StringComparer.OrdinalIgnoreCase).ToList();

            if(filtered.Count==0) {
                Put(box,Empty("没有符合筛选条件的文稿","请切换上方状态卡片或清除关键词。","search"),0,2);
            } else {
                var list=Vertical();
                foreach(var entry in filtered.Skip(batchPage*Batch).Take(Batch)) {
                    var item=entry;
                    var line=Col(92,-1,135,112,72);
                    string badgeText=item.Protected?"待解锁":item.Broken?"无法读取":item.Errors>0?("故障 "+item.Errors):item.Warnings>0?("注意 "+item.Warnings):"无风险";
                    string badgeFg=item.Errors>0?Red:item.Warnings>0?Amber:Green;
                    string badgeBg=item.Errors>0?Rose:item.Warnings>0?Gold:Mint;
                    Put(line,Chip(badgeText,badgeFg,badgeBg));

                    var info=Vertical(T(item.Name,14.5,Ink,true),MarginOf(T(item.Summary,12.5,item.Broken?Red:Sub),0,4));
                    info.ToolTip=item.Path+"\n"+item.Summary;
                    Put(line,MarginOf(info,0,0,14),1);

                    string countsText=item.Model==null?"—":(item.Model.Slides.Count+" 页 · "+item.Model.Media.Count+" 媒体");
                    Put(line,T(countsText,13,Sub),2);

                    string stText=item.Model==null?"已跳过":item.Model.Stage;
                    bool stOk=item.Model!=null && item.Model.Completed && !item.Model.Media.Any(m=>!m.Hidden&&!m.Passed);
                    Put(line,Chip(stText,stOk?Green:Muted,stOk?Mint:"#EEF2F9"),3);

                    Put(line,Horizontal(T(item.Protected?"解锁":item.Broken?"原因":"详情",13,Blue,true),MarginOf(Icon("right",15,Blue),5)),4);

                    var btn=BtnElement(line,()=>{
                        if(item.Protected)LoadFile(item.Path);
                        else if(item.Broken) Error(item.Name,item.Failure);
                        else { deck=item.Model; tab=filter=slideFilter=issuePage=slidePage=mediaPage=0; search=""; Dashboard(); }
                    },"查看文稿 "+item.Name);
                    btn.Padding=new Thickness(20,13,18,13);
                    list.Children.Add(btn);
                    list.Children.Add(Divider());
                }
                Put(box,Paged(list,filtered.Count,batchPage,p=>{batchPage=p;BatchDashboard();}),0,2);
            }
            Put(body,PanelOf(box),0,2);
            ShowView(body);
        }

        Button BatchMetric(int k,string name,int value,string glyph,string color,string fill) {
            var r=Col(0,-1,0);
            Put(r,MarginOf(Square(glyph,color,fill,37),0,0,12));
            Put(r,T(name,14,Sub,true),1);
            Put(r,T(value.ToString(),23,value==0?Muted:color,true),2);
            var bt=BtnElement(r,()=>{batchFilter=k;batchPage=0;BatchDashboard();},name+" "+value);
            bt.Padding=new Thickness(17,13,17,13);bt.Background=B(batchFilter==k?"#F0F5FF":White);
            bt.BorderBrush=B(batchFilter==k?"#769CFF":Edge);bt.BorderThickness=new Thickness(1);
            return bt;
        }

        FrameworkElement BatchSearchBox() {
            var g=Col(23,-1,0);
            Put(g,Icon("search",16,Muted)).HorizontalAlignment=HorizontalAlignment.Left;
            var box=new TextBox {Background=System.Windows.Media.Brushes.Transparent,VerticalContentAlignment=VerticalAlignment.Center,
                VerticalAlignment=VerticalAlignment.Center,BorderThickness=new Thickness(0),Text=batchSearch,MinWidth=110,FontSize=13,Padding=new Thickness(1),MaxLength=90};
            var label=Put(g,T("查找文件名或风险  ·  回车",12.5,Muted),1);label.IsHitTestVisible=false;
            label.Visibility=batchSearch==""?Visibility.Visible:Visibility.Hidden;
            Put(g,box,1);
            Action commit=()=>{batchSearch=box.Text.Trim();batchPage=0;BatchDashboard();};
            var control=Btn("","arrow",commit,"link",26);control.Padding=new Thickness(5,0,5,0);
            Put(g,control,2);
            box.TextChanged+=(o,e)=>{label.Visibility=box.Text==""?Visibility.Visible:Visibility.Hidden;};
            box.KeyDown+=(o,e)=>{if(e.Key==Key.Enter){e.Handled=true;commit();}};
            var border=PanelOf(g,Paper,8,Edge);border.Padding=new Thickness(10,3,5,3);border.Width=240;
            return border;
        }
    }

    internal static class CliRunner {
        [DllImport("kernel32.dll")]
        static extern bool AttachConsole(int dwProcessId);

        public static int Run(string[] args) {
            if(!Console.IsOutputRedirected) try { AttachConsole(-1); } catch {}
            if(args.Any(a=>a=="--utf8")) { try { Console.OutputEncoding=new UTF8Encoding(false); } catch {} }
            if(args.Any(a=>a=="--help" || a=="-h")) {
                Console.WriteLine("PPT Sentinel v0.4.0 命令行预检与打包工具");
                Console.WriteLine("用法:");
                Console.WriteLine("  \"PPT Sentinel.exe\" --cli <文件或文件夹路径> [选项]");
                Console.WriteLine("选项: --engine auto|powerpoint|wps   --password <打开密码>");
                Console.WriteLine("  --rehearse          使用选定引擎执行快速静音彩排");
                Console.WriteLine("  --media-only        仅对含音视频的可见页执行极速彩排");
                Console.WriteLine("  --full              执行全长静音彩排（观察至接近片尾）");
                Console.WriteLine("  --report <out.html> 导出离线 HTML 预检报告（多文件时导出批量汇总报告）");
                Console.WriteLine("  --pack <outDir>     生成现场放映包目录并执行磁盘回读 SHA-256 校验（单文件）");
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
                else inputs.Add(a);
            }
            if(!new[]{"auto","wps","powerpoint"}.Contains(engine)){Console.Error.WriteLine("未知引擎");return 2;}
            var files=MainWindow.ExpandDeckInputs(inputs);
            if(files.Count==0) {
                Console.Error.WriteLine("未找到可检查的 PowerPoint 文件。");
                return 2;
            }
            var decks=new List<Deck>();
            int exitCode=0;
            try {
                foreach(string f in files) {
                    try {
                        var d=Scanner.Check(f,CancellationToken.None,null,engine,password);
                        if(stageMode.HasValue && Runner.Limits(d)=="") {
                            Runner.Run(d,stageMode.Value,0,CancellationToken.None,(p,t)=>{},engine);
                        }
                        decks.Add(d);
                        Console.WriteLine(String.Format("[{0}] {1} | {2} 页 (可见 {3}) | {4} 媒体 | 故障:{5} 注意:{6} 提示:{7} | 彩排:{8}",
                            d.Errors>0?"FAIL":d.Warnings>0?"WARN":"PASS",
                            d.Name,d.Slides.Count,d.Visible,d.Media.Count,d.Errors,d.Warnings,d.Notes,d.Stage+" "+d.PowerPoint+" "+d.StageDetail));
                        foreach(var iss in d.Issues.Where(x=>x.Level!=Level.Note))
                            Console.WriteLine("  - ["+iss.Severity+" "+iss.Location+"] "+iss.Title+": "+iss.Evidence);
                        if(d.Errors>0 || (stageMode.HasValue && (!d.Completed || d.Media.Any(m=>!m.Hidden&&!m.Passed)))) exitCode=1;
                    } catch(Exception ex) {
                        Console.Error.WriteLine("[FAIL] "+Path.GetFileName(f)+" | "+Util.Explain(ex));
                        exitCode=1;
                    }
                }
                if(!String.IsNullOrEmpty(reportOut) && decks.Count>0) {
                    if(decks.Count==1) Export.Save(decks[0],reportOut,false,CancellationToken.None,(p,t)=>{});
                    else Export.SaveBatchReport(decks,reportOut,CancellationToken.None);
                    Console.WriteLine("报告已导出: "+Path.GetFullPath(reportOut));
                }
                if(!String.IsNullOrEmpty(packOut) && decks.Count==1) {
                    var packed=Export.PackToFolder(decks[0],packOut,CancellationToken.None,(p,t)=>{});
                    Console.WriteLine("现场放映包已就绪 ("+packed.Files+" 个文件已通过磁盘回读 SHA-256 校验): "+packed.Folder);
                }
            } finally {
                foreach(var d in decks) d.Clean();
            }
            return exitCode;
        }
    }
}
