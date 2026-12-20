using System;
using System.Collections.Generic;
using System.IO;
using System.Diagnostics;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace Sentinel {
    internal partial class MainWindow {
        private TextBlock statusLine, percent;
        private Border progressBar;
        private Grid track;
        private Button cancelButton;
        private Action dismiss=null;

        void Open() {
            if(running)return;
            var picker=new OpenFileDialog {
                Title="选择 PowerPoint 文稿（可多选批量预检）",
                Filter="PowerPoint 演示文稿|*.pptx;*.ppsx;*.pptm;*.ppsm;*.ppt;*.pps",
                CheckFileExists=true,
                Multiselect=true
            };
            if(picker.ShowDialog(this)==true) LoadPaths(picker.FileNames);
        }

        void OpenFolder() {
            if(running)return;
            using(var dlg=new System.Windows.Forms.FolderBrowserDialog {
                Description="选择包含演示文稿的收稿文件夹",
                ShowNewFolderButton=false
            }) {
                if(dlg.ShowDialog()==System.Windows.Forms.DialogResult.OK && !String.IsNullOrWhiteSpace(dlg.SelectedPath))
                    LoadPaths(new[]{dlg.SelectedPath});
            }
        }

        public void LoadPaths(IList<string> rawPaths) {
            if(running || rawPaths==null || rawPaths.Count==0) return;
            var expanded=ExpandDeckInputs(rawPaths);
            if(expanded.Count==0) {
                if(rawPaths.Count==1 && File.Exists(rawPaths[0])) { ClearBatch(); LoadFile(rawPaths[0]); return; }
                Error("未找到演示文稿","所选位置没有可检查的 PowerPoint 文件（已自动忽略 ~$ 临时锁文件）。");
                return;
            }
            if(expanded.Count==1) { ClearBatch(); LoadFile(expanded[0]); }
            else LoadBatch(expanded);
        }

        internal static List<string> ExpandDeckInputs(IEnumerable<string> inputs) {
            var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var list=new List<string>();
            foreach(string raw in inputs) {
                if(String.IsNullOrWhiteSpace(raw)) continue;
                try {
                    string full=Path.GetFullPath(raw.Trim());
                    if(File.Exists(full)) {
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
                if(!name.StartsWith("~$") && (Scanner.Supports(ext))) yield return f;
            }
            string[] subDirs=new string[0];
            try { subDirs=Directory.GetDirectories(dir); } catch { yield break; }
            foreach(string sub in subDirs.OrderBy(x=>x,StringComparer.OrdinalIgnoreCase)) {
                string subName=Path.GetFileName(sub);
                if(subName.StartsWith(".")) continue;
                foreach(string child in EnumerateDeckFiles(sub,depth+1)) yield return child;
            }
        }

        void ForgetSample() {
            if(String.IsNullOrEmpty(samplePath)) return;
            Util.RemoveSession(Path.GetDirectoryName(samplePath));samplePath=null;
        }

        public void Sample() {
            if(running)return;
            try {
                ClearBatch();
                if(samplePath==null || !File.Exists(samplePath)) {
                    samplePath=Path.Combine(Util.Session(),"现场放映测试（示例）.pptx");
                    using(var input=Assembly.GetExecutingAssembly().GetManifestResourceStream("Sample.pptx"))
                    using(var output=File.Create(samplePath)) input.CopyTo(output);
                }
                LoadFile(samplePath);
            } catch(Exception e) {Error("示例无法打开",Util.Explain(e));}
        }

        public async void LoadFile(string path,string password=null) {
            if(running) return;
            var token=Begin("正在检查文稿","读取文件与依赖项","scan");
            try {
                var model=await Task.Run(()=>Scanner.Check(path,token,Reporter(),"auto",password));
                if(!token.IsCancellationRequested) {
                    if(deck!=null && !batch.Any(b=>b.Model==deck)) deck.Clean();
                    if(path!=samplePath) ForgetSample();
                    var existingBatch=batch.FirstOrDefault(b=>String.Equals(b.Path,model.OriginalPath,StringComparison.OrdinalIgnoreCase));
                    if(existingBatch!=null) {
                        if(existingBatch.Model!=null) existingBatch.Model.Clean();
                        existingBatch.Model=model; existingBatch.Failure="";
                    }
                    deck=model;tab=filter=slideFilter=slidePage=issuePage=mediaPage=0;search="";
                    Dashboard();
                } else model.Clean();
                End();
            } catch(PasswordRequiredException ex) {
                End();
                if(ex.Legacy){Error("旧版加密",ex.Message);return;}
                var box=new PasswordBox{Height=36,FontSize=17,Padding=new Thickness(6)};
                Action submit=()=>{var value=box.Password;box.Clear();HideDialog();LoadFile(path,value);};
                box.KeyDown+=(o,e)=>{if(e.Key==Key.Enter){e.Handled=true;submit();}};
                Dialog("需要输入文稿打开密码",Vertical(T(ex.Message,14,password==null?Sub:"#C62828"),MarginOf(box,0,12),
                    Horizontal(Btn("确定","check",submit),Btn("取消","close",()=>HideDialog(),"soft"))),420);
                box.Focus();
            } catch(Exception ex) {Fail("文稿检查未完成",ex);}
        }

        void UnlockCurrentDeck() {
            if(running || deck==null) return;
            HideDialog();
            string target=String.IsNullOrEmpty(deck.OriginalPath)?deck.Path:deck.OriginalPath;
            if(Package.Unblock(target)) LoadFile(target);
            else Error("未能解除锁定","无法移除 Zone.Identifier 标记（文件可能为只读或位于受限位置）。您仍可使用「打包到 U 盘」导出自动解锁的放映副本。");
        }

        void Rehearse(bool full) { Rehearse(full?StageMode.Full:StageMode.Quick,0); }

        async void Rehearse(StageMode mode,int singlePage=0) {
            if(running || deck==null) return;
            string block=Runner.Limits(deck);
            if(block!="") {Error("暂时无法彩排",block);return;}
            string heading=mode==StageMode.Full?"全长静音彩排":mode==StageMode.MediaOnly?"媒体页极速彩排":
                mode==StageMode.SinglePage?("单独彩排第 "+singlePage+" 页"):"快速静音彩排";
            var token=Begin(heading,"正在准备彩排副本","screen");
            try {
                await Task.Run(()=>Runner.Run(deck,mode,singlePage,token,Reporter()));
                if(mode==StageMode.SinglePage) {
                    Dashboard();End();
                    if(singlePage>=1 && singlePage<=deck.Slides.Count) SlideDialog(deck.Slides[singlePage-1]);
                } else {
                    tab=3;mediaPage=0;Dashboard();End();
                }
            } catch(Exception ex) {Dashboard();Fail("彩排未完成",ex);}
        }

        void SaveAs(bool backup) {
            HideDialog();
            var picker=new SaveFileDialog {
                Title=backup?"导出应急备用包":"导出放映报告与控台节目单",
                FileName=Util.Trim(Path.GetFileNameWithoutExtension(deck.Name),85)+(backup?" · 应急备份":" · 放映报告"),
                Filter=backup?"ZIP 压缩文件|*.zip":"HTML 网页|*.html",DefaultExt=backup?".zip":".html",
                AddExtension=true,OverwritePrompt=true,CheckPathExists=true
            };
            if(picker.ShowDialog(this)==true) SaveTo(picker.FileName,backup);
        }

        void PickPackFolder() {
            HideDialog();
            using(var dlg=new System.Windows.Forms.FolderBrowserDialog {
                Description="选择 U 盘或本地目录以生成现场放映包（含无锁文稿、控台节目单、备用音视频与 SHA-256 磁盘回读校验）",
                ShowNewFolderButton=true
            }) {
                if(dlg.ShowDialog()==System.Windows.Forms.DialogResult.OK && !String.IsNullOrWhiteSpace(dlg.SelectedPath))
                    PackTo(dlg.SelectedPath);
            }
        }

        async void PackTo(string targetDir) {
            if(running || deck==null) return;
            var token=Begin("正在打包现场放映目录","校验原稿并准备写入目标磁盘","usb");
            try {
                var res=await Task.Run(()=>Export.PackToFolder(deck,targetDir,token,Reporter()));
                End();
                if(requestClose) return;
                var openDir=Btn("打开放映包目录","folder",()=> {
                    try {
                        Process.Start(new ProcessStartInfo {
                            FileName=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),"explorer.exe"),
                            Arguments="\""+res.Folder+"\"",UseShellExecute=false
                        });
                        HideDialog();
                    } catch(Exception ex) {Error("无法打开目录",Util.Explain(ex));}
                });
                var finish=Btn("完成","check",HideDialog,"primary");
                var buttons=Horizontal(openDir,MarginOf(finish,10));buttons.HorizontalAlignment=HorizontalAlignment.Right;
                string summary=String.Format("目录：{0}\n共写入 {1} 个文件（{2}，含 {3} 个备用音视频、{4} 张逐页预览{5}），全部通过磁盘回读 SHA-256 完整性校验。",
                    res.Folder,res.Files,Util.Bytes(res.TotalBytes),res.MediaCount,res.PreviewCount,
                    res.LinkedCopied>0?"、"+res.LinkedCopied+" 个随包外链":"");
                Dialog("现场放映包已就绪",Vertical(Notice(summary,"circle",Green,Mint),MarginOf(buttons,0,24)),540);
            } catch(Exception ex) {Fail("打包未完成",ex);}
        }

        async void SaveTo(string path,bool zip) {
            var token=Begin(zip?"正在打包备用文件":"正在生成报告","整理检查结果","download");
            try {
                await Task.Run(()=>Export.Save(deck,path,zip,token,Reporter()));
                End();
                if(requestClose)return;
                var reveal=Btn("打开所在文件夹","folder",()=> {
                    try {Process.Start(new ProcessStartInfo {FileName=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),"explorer.exe"),
                            Arguments="/select,\""+path+"\"",UseShellExecute=false});HideDialog();}
                    catch(Exception ex){Error("无法打开目录",Util.Explain(ex));}
                });
                var finish=Btn("完成","check",HideDialog,"primary");
                var buttons=Horizontal(reveal,MarginOf(finish,10));buttons.HorizontalAlignment=HorizontalAlignment.Right;
                Dialog("导出成功",Vertical(Notice(path,"circle",Green,Mint),MarginOf(buttons,0,24)),490);
            } catch(Exception ex) {Fail("导出失败",ex);}
        }

        CancellationToken Begin(string title,string initial,string icon) {
            if(IsDialog)HideDialog();
            running=true;
            cancellation=new CancellationTokenSource();
            var top=Col(-1,0);
            statusLine=Put(top,T(initial,14,Sub));
            percent=Put(top,MarginOf(T("0%",14,Blue,true),14),1);
            track=new Grid {Height=7};
            track.Children.Add(PanelOf(null,Light,6,null));
            progressBar=PanelOf(null,Blue,6,null);
            progressBar.HorizontalAlignment=HorizontalAlignment.Left;progressBar.Width=0;track.Children.Add(progressBar);
            cancelButton=Btn("停止","stop",Stop,"line");cancelButton.HorizontalAlignment=HorizontalAlignment.Right;
            var heading=Horizontal(Square(icon),MarginOf(T(title,19,Ink,true),12));
            Dialog("",Vertical(heading,MarginOf(top,0,24,0,14),track,MarginOf(cancelButton,0,24)),510);
            return cancellation.Token;
        }
        Action<int,string> Reporter() {
            var current=cancellation;
            return (p,msg)=> {
                Dispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>{
                    if(!running || cancellation!=current || current.IsCancellationRequested)return;
                    progressBar.Width=track.ActualWidth*Math.Max(0,Math.Min(100,p))/100;
                    percent.Text=p+"%";statusLine.Text=msg;
                }));
            };
        }
        void Stop() {
            if(cancellation==null || cancellation.IsCancellationRequested)return;
            cancellation.Cancel();cancelButton.IsEnabled=false;statusLine.Text="正在安全停止并清理临时文件…";
        }
        void End() {
            running=false;
            if(cancellation!=null)cancellation.Dispose();cancellation=null;
            HideDialog();
            if(requestClose) Close();
        }
        void Fail(string what,Exception ex) {
            End();
            if(!requestClose && !(ex is OperationCanceledException)) Error(what,Util.Explain(ex));
        }
        void Dialog(string title,UIElement body,double width=550,Action after=null) {
            if(!IsDialog) lastFocus=Keyboard.FocusedElement as UIElement;
            dismiss=after;overlay.Children.Clear();
            var rows=Row(0,-1);
            if(title!="") {
                var top=Col(-1,0);
                Put(top,T(title,20,Ink,true));
                var close=Btn("","close",HideDialog,"bare",34);
                close.ToolTip="关闭  Esc";System.Windows.Automation.AutomationProperties.SetName(close,"关闭对话框");
                Put(top,close,1);Put(rows,MarginOf(top,0,0,0,17));
            }
            Put(rows,Scroll(body),0,1);
            var card=PanelOf(rows,White,20,null,26);
            card.Width=Math.Min(width,Math.Max(360,ActualWidth-60));
            card.HorizontalAlignment=HorizontalAlignment.Center;card.VerticalAlignment=VerticalAlignment.Center;
            card.Margin=new Thickness(0,28,0,28);
            overlay.Children.Add(card);overlay.Visibility=Visibility.Visible;
            KeyboardNavigation.SetTabNavigation(overlay,KeyboardNavigationMode.Cycle);
            frame.IsEnabled=false;
            if(!running) card.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
        }
        void HideDialog() {
            if(running)return;
            overlay.Visibility=Visibility.Collapsed;overlay.Children.Clear();frame.IsEnabled=true;
            if(lastFocus!=null && lastFocus.IsVisible)lastFocus.Focus();
            var callback=dismiss;dismiss=null;
            if(callback!=null)callback();
        }
        void Error(string title,string message) {
            var ok=Btn("知道了","",HideDialog,"primary");ok.HorizontalAlignment=HorizontalAlignment.Right;
            Dialog(title,Vertical(Notice(message,"warn",Amber,Gold),MarginOf(ok,0,22)),460);
        }
        void Help() {
            var body=Vertical();
            string[,] items={
                {"01   单稿深度预检与多稿批量排雷","拖入单份演示文稿（支持 .pptx / .ppsx / .pptm / .ppsm / .ppt / .pps）进入控台深度模式；拖入多个文件或整个收稿文件夹自动进入「批量巡检台」，适合答辩、演讲比赛与大型活动集中收稿排雷。"},
                {"02   跨机差异、乱码排雷与一键解锁","自动筛查私有编码方框乱码（PUA）、非系统标准自带且未内嵌字体、Mac/WPS 跨平台红叉图片（HEIC/PDF/TIFF）与黑屏视频（ProRes/MOV/HEVC/Flash）、4K 高码率卡顿、画布外无法点击的隐形音频及自动换页；支持一键无损解除网络下载锁定。"},
                {"03   PowerPoint 静音自动彩排","支持「快速彩排」「仅测媒体页」「全长彩排」与「单页即时重测」。在只读隔离副本中静音运行（含转场声效自动剥离静音），不改系统音量，区分自动播放与主动试播。"},
                {"04   控台节目单与 U 盘防损打包","一键打包到 U 盘或本地目录：自动生成无锁正式文稿（并随包拷齐同目录外链）、按节目页序命名的备用音视频目录、逐页画面截图与控台节目播放清单，写入后自动从目标磁盘回读校验 SHA-256 防扩容/劣质 U 盘损坏。"},
                {"键盘与命令行","Ctrl + O 打开　Ctrl + R 重检　Ctrl + E 导出　Esc 停止/关闭；命令行支持 --cli <文件或目录> [--rehearse] [--report out.html] [--pack dir]"}
            };
            for(int i=0;i<items.GetLength(0);i++) {
                body.Children.Add(T(items[i,0],15,Ink,true));
                body.Children.Add(MarginOf(T(items[i,1],13.5,Sub,false,true),0,6,0,16));
            }
            body.Children.Add(Notice("全程离线本地处理，不修改原稿内容。离开或更换文稿前请先导出需要留存的报告或现场包。","lock",Green,Mint));
            Dialog("使用指南",body,650);
        }
        void ExportOptions() {
            var list=Vertical();
            bool changed=deck.Changed();
            DriveInfo[] usbs=new DriveInfo[0];
            try { usbs=DriveInfo.GetDrives().Where(d=>d.DriveType==DriveType.Removable && d.IsReady).Take(2).ToArray(); } catch {}
            foreach(var drive in usbs) {
                var target=drive.RootDirectory.FullName;
                string label=String.IsNullOrWhiteSpace(drive.VolumeLabel)?"可移动磁盘":drive.VolumeLabel.Trim();
                var usbBtn=Option("usb","一键打包到 U 盘   ·   "+target+" ("+label+")",
                    "可用空间 "+Util.Bytes(drive.AvailableFreeSpace)+"。写入无锁文稿、节目单、备用媒体与截图，并回读校验 SHA-256。",
                    ()=>{HideDialog();PackTo(target);});
                usbBtn.IsEnabled=!changed;
                usbBtn.BorderBrush=B("#8BD4BE");
                list.Children.Add(MarginOf(usbBtn,0,0,0,11));
            }
            var packFolder=Option("usb","一键打包现场放映目录   ·   选择 U 盘或文件夹",
                "生成无锁文稿（含同目录外链）、按页命名备用音视频目录、逐页截图、控台节目单与 SHA-256 回读校验。",
                PickPackFolder);
            packFolder.IsEnabled=!changed;
            list.Children.Add(packFolder);

            var report=Option("file","离线检查报告与控台节目单   ·   HTML",
                "包含风险诊断、音视频规格时长、控台节目播放流程单与现场确认记录，可直接 A4 打印。",
                ()=>SaveAs(false));
            list.Children.Add(MarginOf(report,0,11,0,0));

            var backup=Option("box","现场备用包   ·   ZIP",
                "按页码与节目名整理可提取的媒体与预览，附上报告（适合聊天软件或网盘发送）。",
                ()=>SaveAs(true));
            backup.IsEnabled=Export.CanBackup(deck) && !changed;
            list.Children.Add(MarginOf(backup,0,11,0,0));

            list.Children.Add(MarginOf(T(
                changed?"文稿已改动或移动，请重新检查后再打包（现有离线报告仅对应上次快照）。":
                "提示：打包到 U 盘会自动对写入后的每个文件执行磁盘回读 SHA-256 校验，防止劣质闪存丢帧损坏。",
                13,Muted,false,true),0,16));
            Dialog("导出与现场打包",list,560);
        }
        Button Option(string icon,string title,string desc,Action action) {
            var row=Col(52,-1,24);
            Put(row,Square(icon));Put(row,Vertical(T(title,15,Ink,true),MarginOf(T(desc,13,Sub,false,true),0,4)),1);
            Put(row,Icon("right",16,Muted),2);
            var b=BtnElement(row,action,title);b.BorderThickness=new Thickness(1);b.BorderBrush=B(Edge);b.Padding=new Thickness(16);
            return b;
        }
    }
}
