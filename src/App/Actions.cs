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
                Title=Lang.T("选择 PowerPoint 文稿（可多选批量预检）","Select PowerPoint decks (multi-select supported)"),
                Filter=Lang.T("PowerPoint 演示文稿|*.pptx;*.ppsx;*.pptm;*.ppsm;*.ppt;*.pps","PowerPoint presentations|*.pptx;*.ppsx;*.pptm;*.ppsm;*.ppt;*.pps"),
                CheckFileExists=true,
                Multiselect=true
            };
            if(picker.ShowDialog(this)==true) LoadPaths(picker.FileNames);
        }

        void OpenFolder() {
            if(running)return;
            using(var dlg=new System.Windows.Forms.FolderBrowserDialog {
                Description=Lang.T("选择包含演示文稿的收稿文件夹","Choose a folder of presentations"),
                ShowNewFolderButton=false
            }) {
                if(dlg.ShowDialog()==System.Windows.Forms.DialogResult.OK && !String.IsNullOrWhiteSpace(dlg.SelectedPath))
                    LoadPaths(new[]{dlg.SelectedPath});
            }
        }

        public void LoadPaths(IList<string> rawPaths) {
            if(running || rawPaths==null || rawPaths.Count==0) return;
            var expanded=CliRunner.ExpandDeckInputs(rawPaths);
            if(expanded.Count==0) {
                if(rawPaths.Count==1 && File.Exists(rawPaths[0])) { ClearBatch(); LoadFile(rawPaths[0]); return; }
                Error(Lang.T("未找到演示文稿","No presentations found"),Lang.T("所选位置没有可检查的 PowerPoint 文件（已自动忽略 ~$ 临时锁文件）。","No PowerPoint files found. Temporary ~$ files are ignored."));
                return;
            }
            if(expanded.Count==1) { ClearBatch(); LoadFile(expanded[0]); }
            else LoadBatch(expanded);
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
                    samplePath=Path.Combine(Util.Session(),Lang.T("现场放映测试（示例）.pptx","Sample.pptx"));
                    using(var input=Assembly.GetExecutingAssembly().GetManifestResourceStream("Sample.pptx"))
                    using(var output=File.Create(samplePath)) input.CopyTo(output);
                }
                LoadFile(samplePath);
            } catch(Exception e) {Error(Lang.T("示例无法打开","Cannot open sample"),Lang.Tr(Util.Explain(e)));}
        }

        public async void LoadFile(string path,string password=null) {
            if(running) return;
            var token=Begin(Lang.T("正在检查文稿","Checking deck"),Lang.T("读取文件与依赖项","Reading files and dependencies"),"scan");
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
                if(ex.Legacy){Error(Lang.T("旧版加密","Legacy encryption"),Lang.Tr(ex.Message));return;}
                var box=new PasswordBox{Height=36,FontSize=17,Padding=new Thickness(6)};
                Action submit=()=>{var value=box.Password;box.Clear();HideDialog();LoadFile(path,value);};
                box.KeyDown+=(o,e)=>{if(e.Key==Key.Enter){e.Handled=true;submit();}};
                Dialog(Lang.T("需要输入文稿打开密码","Password Required"),Vertical(T(Lang.Tr(ex.Message),14,password==null?Sub:"#C62828"),MarginOf(box,0,12),
                    Horizontal(Btn(Lang.T("确定","OK"),"check",submit),Btn(Lang.T("取消","Cancel"),"close",()=>HideDialog(),"soft"))),420);
                box.Focus();
            } catch(Exception ex) {Fail(Lang.T("文稿检查未完成","Inspection incomplete"),ex);}
        }

        void UnlockCurrentDeck() {
            if(running || deck==null) return;
            HideDialog();
            string target=String.IsNullOrEmpty(deck.OriginalPath)?deck.Path:deck.OriginalPath;
            if(Package.Unblock(target)) LoadFile(target);
            else Error(Lang.T("未能解除锁定","Unlock failed"),Lang.T("无法移除 Zone.Identifier 标记（文件可能为只读或位于受限位置）。您仍可使用「打包到 U 盘」导出自动解锁的放映副本。","Could not remove Zone.Identifier. The file may be read-only or restricted. Pack a USB kit to create an unlocked copy."));
        }

        void Rehearse(bool full) { Rehearse(full?StageMode.Full:StageMode.Quick,0); }

        async void Rehearse(StageMode mode,int singlePage=0) {
            if(running || deck==null) return;
            string block=Lang.Tr(Runner.Limits(deck));
            if(block!="") {Error(Lang.T("暂时无法彩排","Cannot rehearse"),block);return;}
            string heading=mode==StageMode.Full?Lang.T("全长静音彩排","Full Muted Rehearsal"):mode==StageMode.MediaOnly?Lang.T("媒体页极速彩排","Media Slides Only"):
                mode==StageMode.SinglePage?(Lang.T("单独彩排第 ","Rehearse slide ")+singlePage+Lang.T(" 页","")):Lang.T("快速静音彩排","Quick Muted Rehearsal");
            var token=Begin(heading,Lang.T("正在准备彩排副本","Preparing rehearsal copy"),"screen");
            try {
                await Task.Run(()=>Runner.Run(deck,mode,singlePage,token,Reporter()));
                if(mode==StageMode.SinglePage) {
                    Dashboard();End();
                    if(singlePage>=1 && singlePage<=deck.Slides.Count) SlideDialog(deck.Slides[singlePage-1]);
                } else {
                    tab=3;mediaPage=0;Dashboard();End();
                }
            } catch(Exception ex) {Dashboard();Fail(Lang.T("彩排未完成","Rehearsal incomplete"),ex);}
        }

        void SaveAs(bool backup) {
            HideDialog();
            var picker=new SaveFileDialog {
                Title=backup?Lang.T("导出应急备用包","Export emergency backup"):Lang.T("导出放映报告与控台节目单","Export report and cue sheet"),
                FileName=Util.Trim(Path.GetFileNameWithoutExtension(deck.Name),85)+(backup?Lang.T(" · 应急备份"," · Emergency backup"):Lang.T(" · 放映报告"," · Report")),
                Filter=backup?Lang.T("ZIP 压缩文件|*.zip","ZIP archive|*.zip"):Lang.T("HTML 网页|*.html","HTML page|*.html"),DefaultExt=backup?".zip":".html",
                AddExtension=true,OverwritePrompt=true,CheckPathExists=true
            };
            if(picker.ShowDialog(this)==true) SaveTo(picker.FileName,backup);
        }

        void PickPackFolder() {
            HideDialog();
            using(var dlg=new System.Windows.Forms.FolderBrowserDialog {
                Description=Lang.T("选择 U 盘或本地目录以生成现场放映包（含无锁文稿、控台节目单、备用音视频与 SHA-256 磁盘回读校验）","Choose a USB drive or folder for the verified stage kit, including an unlocked copy, cue sheet and backup media"),
                ShowNewFolderButton=true
            }) {
                if(dlg.ShowDialog()==System.Windows.Forms.DialogResult.OK && !String.IsNullOrWhiteSpace(dlg.SelectedPath))
                    PackTo(dlg.SelectedPath);
            }
        }

        async void PackTo(string targetDir) {
            if(running || deck==null) return;
            var token=Begin(Lang.T("正在打包现场放映目录","Packing stage kit"),Lang.T("校验原稿并准备写入目标磁盘","Checking source and destination"),"usb");
            try {
                var res=await Task.Run(()=>Export.PackToFolder(deck,targetDir,token,Reporter()));
                End();
                if(requestClose) return;
                var openDir=Btn(Lang.T("打开放映包目录","Open kit folder"),"folder",()=> {
                    try {
                        Process.Start(new ProcessStartInfo {
                            FileName=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),"explorer.exe"),
                            Arguments="\""+res.Folder+"\"",UseShellExecute=false
                        });
                        HideDialog();
                    } catch(Exception ex) {Error(Lang.T("无法打开目录","Cannot open folder"),Lang.Tr(Util.Explain(ex)));}
                });
                var finish=Btn(Lang.T("完成","Done"),"check",HideDialog,"primary");
                var buttons=Horizontal(openDir,MarginOf(finish,10));buttons.HorizontalAlignment=HorizontalAlignment.Right;
                string summary=String.Format(Lang.T("目录：{0}\n共写入 {1} 个文件（{2}，含 {3} 个备用音视频、{4} 张逐页预览{5}），全部通过磁盘回读 SHA-256 完整性校验。","Folder: {0}\nVerified {1} files ({2}, including {3} media files and {4} previews{5}) by reading them back and comparing SHA-256 hashes."),
                    res.Folder,res.Files,Util.Bytes(res.TotalBytes),res.MediaCount,res.PreviewCount,
                    res.LinkedCopied>0?"、"+res.LinkedCopied+Lang.T(" 个随包外链"," linked files"):"");
                Dialog(Lang.T("现场放映包已就绪","Stage kit ready"),Vertical(Notice(summary,"circle",Green,Mint),MarginOf(buttons,0,24)),540);
            } catch(Exception ex) {Fail(Lang.T("打包未完成","Packing incomplete"),ex);}
        }

        async void SaveTo(string path,bool zip) {
            var token=Begin(zip?Lang.T("正在打包备用文件","Packing backups"):Lang.T("正在生成报告","Generating report"),Lang.T("整理检查结果","Collecting results"),"download");
            try {
                await Task.Run(()=>Export.Save(deck,path,zip,token,Reporter()));
                End();
                if(requestClose)return;
                var reveal=Btn(Lang.T("打开所在文件夹","Open folder"),"folder",()=> {
                    try {Process.Start(new ProcessStartInfo {FileName=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),"explorer.exe"),
                            Arguments="/select,\""+path+"\"",UseShellExecute=false});HideDialog();}
                    catch(Exception ex){Error(Lang.T("无法打开目录","Cannot open folder"),Lang.Tr(Util.Explain(ex)));}
                });
                var finish=Btn(Lang.T("完成","Done"),"check",HideDialog,"primary");
                var buttons=Horizontal(reveal,MarginOf(finish,10));buttons.HorizontalAlignment=HorizontalAlignment.Right;
                Dialog(Lang.T("导出成功","Export complete"),Vertical(Notice(path,"circle",Green,Mint),MarginOf(buttons,0,24)),490);
            } catch(Exception ex) {Fail(Lang.T("导出失败","Export failed"),ex);}
        }

        CancellationToken Begin(string title,string initial,string icon) {
            if(IsDialog)HideDialog();
            running=true;
            cancellation=new CancellationTokenSource();
            var top=Col(-1,0);
            statusLine=Put(top,T(initial,14,Sub,false,Lang.IsEn));
            percent=Put(top,MarginOf(T("0%",14,Blue,true),14),1);
            track=new Grid {Height=7};
            track.Children.Add(PanelOf(null,Light,6,null));
            progressBar=PanelOf(null,Blue,6,null);
            progressBar.HorizontalAlignment=HorizontalAlignment.Left;progressBar.Width=0;track.Children.Add(progressBar);
            cancelButton=Btn(Lang.T("停止","Stop"),"stop",Stop,"line");cancelButton.HorizontalAlignment=HorizontalAlignment.Right;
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
                    percent.Text=p+"%";statusLine.Text=Lang.Tr(msg);
                }));
            };
        }
        void Stop() {
            if(cancellation==null || cancellation.IsCancellationRequested)return;
            cancellation.Cancel();cancelButton.IsEnabled=false;statusLine.Text=Lang.T("正在安全停止并清理临时文件…","Stopping and removing temporary files…");
        }
        void End() {
            running=false;
            if(cancellation!=null)cancellation.Dispose();cancellation=null;
            HideDialog();
            if(requestClose) Close();
        }
        void Fail(string what,Exception ex) {
            End();
            if(!requestClose && !(ex is OperationCanceledException)) Error(what,Lang.Tr(Util.Explain(ex)));
        }
        void Dialog(string title,UIElement body,double width=550,Action after=null) {
            if(!IsDialog) lastFocus=Keyboard.FocusedElement as UIElement;
            dismiss=after;overlay.Children.Clear();
            var rows=Row(0,-1);
            if(title!="") {
                var top=Col(-1,0);
                Put(top,T(title,20,Ink,true));
                var close=Btn("","close",HideDialog,"bare",34);
                close.ToolTip=Lang.T("关闭  Esc","Close  Esc");System.Windows.Automation.AutomationProperties.SetName(close,Lang.T("关闭对话框","Close dialog"));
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
            var ok=Btn(Lang.T("知道了","Got it"),"",HideDialog,"primary");ok.HorizontalAlignment=HorizontalAlignment.Right;
            Dialog(title,Vertical(Notice(message,"warn",Amber,Gold),MarginOf(ok,0,22)),460);
        }
        void Help() {
            var body=Vertical();
            var menu=new System.Windows.Controls.Button {Padding=new Thickness(10,5,10,5),Margin=new Thickness(0,0,0,12)};
            Action refresh=()=>menu.Content=ShellMenu.IsRegistered()?Lang.T("已启用 · 移除右键菜单","Enabled · Remove context menu"):Lang.T("未启用 · 添加右键菜单","Disabled · Add context menu");
            refresh();
            menu.Click+=(sender,args)=>{
                try {
                    if(ShellMenu.IsRegistered())ShellMenu.Unregister();
                    else ShellMenu.Register(System.Reflection.Assembly.GetExecutingAssembly().Location);
                } catch(Exception ex) {System.Windows.MessageBox.Show(ex.Message);}
                refresh();
            };
            body.Children.Add(menu);
            string[,] items={
                {Lang.T("01   单稿深度预检与多稿批量排雷","01   Inspect one deck or a whole folder"),Lang.T("拖入单份演示文稿（支持 .pptx / .ppsx / .pptm / .ppsm / .ppt / .pps）进入控台深度模式；拖入多个文件或整个收稿文件夹自动进入「批量巡检台」，适合答辩、演讲比赛与大型活动集中收稿排雷。","Drop a .pptx, .ppsx, .pptm, .ppsm, .ppt or .pps for a detailed inspection. Drop multiple files or a folder to triage all submissions for a competition, conference or defense.")},
                {Lang.T("02   跨机差异、乱码排雷与一键解锁","02   Check compatibility and unlock downloads"),Lang.T("自动筛查私有编码方框乱码（PUA）、非系统标准自带且未内嵌字体、Mac/WPS 跨平台红叉图片（HEIC/PDF/TIFF）与黑屏视频（ProRes/MOV/HEVC/Flash）、4K 高码率卡顿、画布外无法点击的隐形音频及自动换页；支持一键无损解除网络下载锁定。","Check private-use symbols, missing fonts, HEIC/PDF/TIFF images, ProRes/MOV/HEVC/Flash media, high-bitrate 4K video, off-slide audio and automatic transitions. Unlock downloaded files in one click.")},
                {Lang.T("03   PowerPoint 静音自动彩排","03   Muted PowerPoint rehearsal"),Lang.T("支持「快速彩排」「仅测媒体页」「全长彩排」与「单页即时重测」。在只读隔离副本中静音运行（含转场声效自动剥离静音），不改系统音量，区分自动播放与主动试播。","Run a quick, media-only, full or single-slide rehearsal on a read-only copy. Transition sounds are removed from the copy. System volume stays unchanged. Results distinguish autoplay from playback started by the app.")},
                {Lang.T("04   控台节目单与 U 盘防损打包","04   Cue sheet and USB kit"),Lang.T("一键打包到 U 盘或本地目录：自动生成无锁正式文稿（并随包拷齐同目录外链）、按节目页序命名的备用音视频目录、逐页画面截图与控台节目播放清单，写入后自动从目标磁盘回读校验 SHA-256 防扩容/劣质 U 盘损坏。","Pack an unlocked copy, adjacent linked files, backup media in slide order, previews and a cue sheet. Every file is read back from the destination and checked against its SHA-256 hash.")},
                {Lang.T("键盘与命令行","Keyboard and CLI"),Lang.T("Ctrl + O 打开　Ctrl + R 重检　Ctrl + E 导出　Esc 停止/关闭；命令行支持 --cli <文件或目录> [--rehearse] [--report out.html] [--pack dir]","Ctrl + O Open   Ctrl + R Re-check   Ctrl + E Export   Esc Stop/Close   --cli <file or folder> [--rehearse] [--report out.html] [--pack dir]")}
            };
            for(int i=0;i<items.GetLength(0);i++) {
                body.Children.Add(T(items[i,0],15,Ink,true));
                body.Children.Add(MarginOf(T(items[i,1],13.5,Sub,false,true),0,6,0,16));
            }
            body.Children.Add(Notice(Lang.T("全程离线本地处理，不修改原稿内容。离开或更换文稿前请先导出需要留存的报告或现场包。","Processing stays offline. Export any reports or kits you need before leaving or switching decks."),"lock",Green,Mint));
            Dialog(Lang.T("使用指南","Guide"),body,650);
        }
        void ExportOptions() {
            var list=Vertical();
            bool changed=deck.Changed();
            DriveInfo[] usbs=new DriveInfo[0];
            try { usbs=DriveInfo.GetDrives().Where(d=>d.DriveType==DriveType.Removable && d.IsReady).Take(2).ToArray(); } catch {}
            foreach(var drive in usbs) {
                var target=drive.RootDirectory.FullName;
                string label=String.IsNullOrWhiteSpace(drive.VolumeLabel)?Lang.T("可移动磁盘","Removable drive"):drive.VolumeLabel.Trim();
                var usbBtn=Option("usb",Lang.T("一键打包到 U 盘   ·   ","Pack to USB   ·   ")+target+" ("+label+")",
                    Lang.T("可用空间 ","Free space: ")+Util.Bytes(drive.AvailableFreeSpace)+Lang.T("。写入无锁文稿、节目单、备用媒体与截图，并回读校验 SHA-256。",". Write an unlocked copy, cue sheet, media and previews, then verify SHA-256 hashes."),
                    ()=>{HideDialog();PackTo(target);});
                usbBtn.IsEnabled=!changed;
                usbBtn.BorderBrush=B("#8BD4BE");
                list.Children.Add(MarginOf(usbBtn,0,0,0,11));
            }
            var packFolder=Option("usb",Lang.T("一键打包现场放映目录   ·   选择 U 盘或文件夹","USB Stage Kit   ·   Choose drive or folder"),
                Lang.T("生成无锁文稿（含同目录外链）、按页命名备用音视频目录、逐页截图、控台节目单与 SHA-256 回读校验。","Include an unlocked deck, adjacent links, backup media by slide, previews and a cue sheet. Verify each file after writing."),
                PickPackFolder);
            packFolder.IsEnabled=!changed;
            list.Children.Add(packFolder);

            var report=Option("file",Lang.T("离线检查报告与控台节目单   ·   HTML","Offline Report and Cue Sheet   ·   HTML"),
                Lang.T("包含风险诊断、音视频规格时长、控台节目播放流程单与现场确认记录，可直接 A4 打印。","Print findings, media details, running order and venue checks on A4."),
                ()=>SaveAs(false));
            list.Children.Add(MarginOf(report,0,11,0,0));

            var backup=Option("box",Lang.T("现场备用包   ·   ZIP","Emergency Backup   ·   ZIP"),
                Lang.T("按页码与节目名整理可提取的媒体与预览，附上报告（适合聊天软件或网盘发送）。","Share a report, extracted media and previews organized by slide and title."),
                ()=>SaveAs(true));
            backup.IsEnabled=Export.CanBackup(deck) && !changed;
            list.Children.Add(MarginOf(backup,0,11,0,0));

            list.Children.Add(MarginOf(T(
                changed?Lang.T("文稿已改动或移动，请重新检查后再打包（现有离线报告仅对应上次快照）。","The source changed or moved. Re-check before packing. The report covers the last snapshot."):
                Lang.T("提示：打包到 U 盘会自动对写入后的每个文件执行磁盘回读 SHA-256 校验，防止劣质闪存丢帧损坏。","USB kits include SHA-256 readback verification to detect faulty storage."),
                13,Muted,false,true),0,16));
            Dialog(Lang.T("导出与现场打包","Export and Pack"),list,560);
        }
        Button Option(string icon,string title,string desc,Action action) {
            var row=Col(52,-1,24);
            Put(row,Square(icon));Put(row,Vertical(T(title,15,Ink,true,Lang.IsEn),MarginOf(T(desc,13,Sub,false,true),0,4)),1);
            Put(row,Icon("right",16,Muted),2);
            var b=BtnElement(row,action,title);b.BorderThickness=new Thickness(1);b.BorderBrush=B(Edge);b.Padding=new Thickness(16);
            return b;
        }
    }
}
