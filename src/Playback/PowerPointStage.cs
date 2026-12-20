using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace Sentinel {
    [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IOleMessageFilter {
        [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
        [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
        [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
    }

    internal sealed class ComMessageFilter : IOleMessageFilter {
        readonly string stopFile;
        public ComMessageFilter(string stopPath) { stopFile = stopPath; }
        public int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo) { return 0; }
        public int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType) {
            if ((dwRejectType == 1 || dwRejectType == 2) && dwTickCount < 15000 && !File.Exists(stopFile)) return 120;
            return -1;
        }
        public int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType) { return 2; }
    }

    internal sealed class PowerPointStage {
        [DllImport("ole32.dll")]
        static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);

        readonly string folder;
        readonly bool full, mediaOnly;
        readonly int onlyPage;
        readonly JavaScriptSerializer json=new JavaScriptSerializer();
        readonly Dictionary<string,int> lengths=new Dictionary<string,int>();
        dynamic app, doc, window;
        Deck deck;
        bool ownApp,wps;
        string engine;
        PowerPointStage(string directory,string modeSpec) {
            folder=directory;
            full=modeSpec=="full";
            mediaOnly=modeSpec=="media";
            onlyPage=modeSpec!=null && modeSpec.StartsWith("page:") ? Util.Num(modeSpec.Substring(5),0) : 0;
        }
        public static int Start(string[] args) {
            Guid session;
            if(args.Length!=5 || !Guid.TryParseExact(args[1],"N",out session) || !Console.IsOutputRedirected) return 3;
            string dir=Path.Combine(Util.TempRoot,session.ToString("N"));
            var w=new PowerPointStage(dir,args[3]);
            w.engine=args[4];w.wps=Runner.Engine(w.engine)!=Runner.Engine("powerpoint");
            IOleMessageFilter oldFilter=null;
            bool registered=false;
            try {
                registered=CoRegisterMessageFilter(new ComMessageFilter(Path.Combine(dir,"stop")),out oldFilter)==0;
                w.Execute(args[2],args[3]=="convert");w.Send(new Signal {Kind="done"}); return 0;
            } catch(OperationCanceledException) {return 4;}
            catch(Exception ex) {
                w.Send(new Signal{Kind="error",Message="无法完成放映。"+Detail(ex)}); return 2;
            } finally {
                w.Close();
                if(registered) { IOleMessageFilter unused; try { CoRegisterMessageFilter(oldFilter,out unused); } catch {} }
            }
        }
        static bool IsTransientCom(COMException ex) {
            uint hr=(uint)ex.ErrorCode;
            return hr==0x80010001u || hr==0x8001010Au;
        }
        T RetryCom<T>(Func<T> call,int retries=20,int delayMs=140) {
            for(int i=0;;i++) {
                Guard();
                try { return call(); }
                catch(COMException ex) {
                    if(!IsTransientCom(ex) || i>=retries) throw;
                    Wait(delayMs);
                }
            }
        }
        void RetryCom(Action call,int retries=20,int delayMs=140) {
            RetryCom(()=>{call();return 0;},retries,delayMs);
        }
        static string Detail(Exception ex) {
            if(ex is COMException) return Util.Trim(ex.Message,160)+" (0x"+ex.HResult.ToString("X8")+")";
            return Util.Explain(ex);
        }
        void Send(Signal e) {
            Console.WriteLine(Convert.ToBase64String(Encoding.UTF8.GetBytes(json.Serialize(e))));
            Console.Out.Flush();
        }
        void Tick(string text) {Send(new Signal {Kind="tick",Message=text});}
        void Guard() {
            if(File.Exists(Path.Combine(folder,"stop"))) throw new OperationCanceledException();
        }
        void Wait(int ms) {
            for(int i=0;i<ms;i+=90) {Guard();Thread.Sleep(Math.Min(90,ms-i));}
        }
        static void Release(object o) {
            if(o!=null && Marshal.IsComObject(o)) try {Marshal.FinalReleaseComObject(o);}catch{}
        }
        void Close() {
            if(window!=null) {
                try {window.View.Exit();} catch {}
                Release((object)window);window=null;
            }
            if(doc!=null) {
                try {doc.Saved=-1;doc.Close();} catch {}
                Release((object)doc);doc=null;
            }
            if(app!=null) {
                try {
                    if(ownApp && app.Presentations.Count==0 && app.SlideShowWindows.Count==0 && (wps||app.ProtectedViewWindows.Count==0))
                        app.Quit();
                } catch {}
                Release((object)app);app=null;
            }
            GC.Collect();GC.WaitForPendingFinalizers();
            if(ownApp) {
                for(int k=0;k<20 && Process.GetProcessesByName(wps?"wpp":"POWERPNT").Length>0;k++) Thread.Sleep(100);
            }
        }
        void Execute(string digest,bool convert) {
            string path=Path.Combine(folder,convert?"legacy.ppt":"stage.pptx");
            if(!convert && !File.Exists(path)) path=Path.Combine(folder,"stage.ppsx");
            if((File.GetAttributes(folder)&FileAttributes.ReparsePoint)!=0 ||
               (File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0) throw new InvalidOperationException("彩排副本路径异常。");
            Guard();
            if(convert) {
                using(var input=File.OpenRead(path)) if(Util.Hash(input,CancellationToken.None)!=digest) throw new InvalidDataException();
            } else {
            deck=Scanner.Check(path,CancellationToken.None);
            if(deck.Digest!=digest || deck.BlockReason!="" || deck.Issues.Any(i=>i.Group=="动作"||i.Title=="外部资源依赖"||i.Title=="含宏或启用宏的格式"||i.Title=="含 ActiveX 控件")) throw new InvalidDataException("彩排副本校验未通过。"+deck.BlockReason);
            Tick(wps?"正在连接 WPS 演示":"正在连接 PowerPoint 桌面版");
            }
            var existing=Process.GetProcessesByName(wps?"wpp":"POWERPNT");
            ownApp=existing.Length==0;
            var type=Runner.Engine(engine);
            if(type==null) throw new InvalidOperationException("未找到 PowerPoint。");
            app=Activator.CreateInstance(type);
            if(app.SlideShowWindows.Count>0) throw new InvalidOperationException("已有放映正在进行。为避免打断，请结束该放映后重试。");
            if(!ownApp && existing.All(p=>p.HasExited)) ownApp=true;
            if(app.Presentations.Count!=0) ownApp=false;
            Send(new Signal{Kind="version",Value=(wps?"WPS 演示 ":"PowerPoint ")+Convert.ToString(app.Version)});
            Tick("正在打开只读彩排副本");
            int saved=-1;
            try {
                try { saved=RetryCom(()=>(int)app.AutomationSecurity);RetryCom(()=>{app.AutomationSecurity=3;}); } catch {if(!wps||convert) throw;} // msoAutomationSecurityForceDisable
                doc=RetryCom(()=>app.Presentations.Open(path,-1,0,0));
                if(convert) {
                    Guard();
                    RetryCom(()=>{doc.SaveAs(Path.Combine(folder,"converted.pptx"),24);});
                    return;
                }
            } finally {try{if(saved!=-1)app.AutomationSecurity=saved;}catch{}}
            if(RetryCom(()=>(int)doc.Slides.Count)!=deck.Slides.Count) throw new InvalidDataException("PowerPoint 实际页数和文稿索引不同。");
            try {Play();}
            catch(OperationCanceledException){throw;}
            catch(Exception failure){
                if(!wps)throw;
                Send(new Signal{Kind="static",Info=Detail(failure)});
                foreach(var s in deck.Slides.Where(x=>!x.Hidden&&(onlyPage==0||onlyPage==x.Number)&&(!mediaOnly||x.Assets.Count>0))){
                    Guard();
                    doc.Slides.Item(s.Number).Export(Path.Combine(folder,Util.PreviewName(s.Number)),"JPG",960,(int)(960.0*doc.PageSetup.SlideHeight/doc.PageSetup.SlideWidth));
                    Send(new Signal{Kind="page",Page=s.Number});
                    Send(new Signal{Kind="preview",Page=s.Number});
                    foreach(var m in s.Assets) Send(new Signal{Kind="media",Page=s.Number,Shape=m.Shape,Value="未实测",Info="WPS 仅导出静态预览："+Detail(failure)});
                }
                return;
            }
        }
        void Play(){
            Tick("检查原始音量并将副本静音");
            foreach(var s in deck.Slides) {
                Guard();
                dynamic page=RetryCom(()=>doc.Slides.Item(s.Number));
                if((RetryCom(()=>(int)page.SlideShowTransition.Hidden)!=0)!=s.Hidden) throw new InvalidDataException("第 "+s.Number+" 页的隐藏状态不一致。");
                if(RetryCom(()=>(int)page.SlideShowTransition.SoundEffect.Type)>1)
                    throw new InvalidOperationException("第 "+s.Number+" 页存在切换音效，静音彩排已停止。");
                Mute((object)page.Shapes,s,0);
                Release((object)page);
                if(s.Number%15==0) Tick("核对媒体对象  "+s.Number+" / "+deck.Slides.Count);
            }
            Guard();
            var setup=doc.SlideShowSettings;
            RetryCom(()=>{
                setup.ShowType=2; // ppShowTypeWindow
                setup.ShowScrollbar=0;
                setup.ShowPresenterView=0;
                setup.RangeType=1; // ppShowAll
                setup.AdvanceMode=1; // manual. Never run actions or let a timed change cut a sample short.
                setup.LoopUntilStopped=0;
            });
            window=RetryCom(()=>setup.Run());
            try {
                window.Width=480f;window.Height=310f;
                if(deck.Slides.Any(x=>x.Clicks>0)){window.Left=8f;window.Top=8f;}else{window.Left=-16000f;window.Top=-16000f;}
            }catch {}
            dynamic view=RetryCom(()=>window.View);
            var targetSlides=deck.Slides.Where(x=>!x.Hidden && (onlyPage>0 ? x.Number==onlyPage : (!mediaOnly || x.Assets.Count>0))).ToList();
            foreach(var s in targetSlides) {
                Guard();
                Tick("第 "+s.Number+" / "+deck.Slides.Count+" 页  ·  核对放映位置");
                RetryCom(()=>{view.GotoSlide(s.Number,-1);});
                Wait(110);
                int actual=RetryCom(()=>(int)view.Slide.SlideIndex);
                if(actual!=s.Number) {
                    Wait(650);actual=RetryCom(()=>(int)view.Slide.SlideIndex);
                    if(actual!=s.Number) throw new InvalidOperationException("要求进入第 "+s.Number+" 页，实际到达第 "+actual+" 页。");
                }
                Send(new Signal {Kind="page",Page=s.Number});
                bool captured=false;
                if(s.Clicks>0)try{Frame(s,false);captured=true;}catch(Exception ex){Send(new Signal{Kind="note",Page=s.Number,Message="初始帧使用静态预览",Info=Detail(ex)});}
                if(s.Assets.Count==0) Wait(90);
                foreach(var m in s.Assets) {
                    Guard();Tick("第 "+s.Number+" 页  ·  检查"+m.Kind+"「"+Util.Trim(m.Name,24)+"」");
                    var result=new Signal {Kind="media",Page=s.Number,Shape=m.Shape,Message=m.Name};
                    try {
                        // A player can exist before a transition has finished initialising its decoder.
                        for(int attempt=0;;attempt++) {
                            try {TestPlayer((object)view,m,result);break;}
                            catch(COMException) {if(attempt>=9) throw;Wait(240);}
                        }
                    }
                    catch(OperationCanceledException) {throw;}
                    catch(Exception ex) {result.Value="未能读取播放器";result.Info=Detail(ex);}
                    Send(result);
                }
                if(s.Clicks>0)try{
                    for(int i=0;i<Math.Min(s.Clicks,full||onlyPage>0?40:8);i++){
                        Guard();
                        if((int)view.Slide.SlideIndex!=s.Number)throw new InvalidOperationException("页面已切换");
                        Tick("测试点击动画 "+(i+1));
                        int before=(int)view.GetClickIndex();
                        view.Next();Wait(650);
                        if((int)view.GetClickIndex()<=before)throw new InvalidOperationException("点击位置未推进");
                        if((int)view.Slide.SlideIndex!=s.Number)throw new InvalidOperationException("提前换页，已停止");
                    }
                    Wait(400);Frame(s,true);
                }catch(OperationCanceledException){throw;}catch(Exception ex){Send(new Signal{Kind="note",Page=s.Number,Message="动画步进或终帧采集未完成",Info=Detail(ex)});}
                if(!captured) {
                    try {
                        int height=(int)Math.Round(960.0*RetryCom(()=>(double)doc.PageSetup.SlideHeight)/RetryCom(()=>(double)doc.PageSetup.SlideWidth));
                        if(height<40 || height>3800) throw new InvalidOperationException("比例超出预览范围");
                        RetryCom(()=>{doc.Slides.Item(s.Number).Export(Path.Combine(folder,Util.PreviewName(s.Number)),"JPG",960,height);});
                        Send(new Signal{Kind="preview",Page=s.Number});
                    } catch(OperationCanceledException) {throw;}
                    catch(Exception e) {Send(new Signal{Kind="note",Page=s.Number,Message="静态预览生成失败",Info=Detail(e)});}
                }
            }
        }
        [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr hwnd,IntPtr dc,uint flags);
        [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr hwnd,out System.Drawing.Rectangle rect);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr parent,IntPtr after,string cls,string name);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd,out uint pid);
        void Frame(Slide s,bool end) {
            var hwnd=IntPtr.Zero;
            try{hwnd=new IntPtr((int)window.HWND);}catch{
                uint pid;
                var candidate=FindWindowEx(IntPtr.Zero,IntPtr.Zero,"PPTFrameClass",null);
                if(!wps&&ownApp&&candidate!=IntPtr.Zero&&GetWindowThreadProcessId(candidate,out pid)!=0&&
                    Process.GetProcessesByName("POWERPNT").Length==1&&Process.GetProcessById((int)pid).ProcessName.Equals("POWERPNT",StringComparison.OrdinalIgnoreCase)&&
                    (int)app.SlideShowWindows.Count==1)hwnd=candidate;
            }
            System.Drawing.Rectangle bounds;
            if(hwnd==IntPtr.Zero||!GetClientRect(hwnd,out bounds)||bounds.Width<80||bounds.Height<40)throw new InvalidOperationException("放映窗口不可用");
            using(var bmp=new System.Drawing.Bitmap(bounds.Width,bounds.Height)){
                using(var graphics=System.Drawing.Graphics.FromImage(bmp)){
                    var dc=graphics.GetHdc();
                    try {if(!PrintWindow(hwnd,dc,3))throw new InvalidOperationException("无法读取放映帧");}
                    finally {graphics.ReleaseHdc(dc);}
                }
                if(!Enumerable.Range(0,32).Any(i=>bmp.GetPixel(i*bounds.Width/32,bounds.Height/2).ToArgb()!=System.Drawing.Color.Black.ToArgb()))
                    throw new InvalidOperationException("放映窗口帧为空");
                string name=Util.PreviewName(s.Number);
                if(end)name=name.Replace(".jpg","-end.jpg");
                bmp.Save(Path.Combine(folder,name),System.Drawing.Imaging.ImageFormat.Jpeg);
                Send(new Signal{Kind=end?"end":"preview",Page=s.Number});
            }
        }
        static bool IsMediaShape(dynamic sh,int type) {
            if(type==16) return true;
            if(type==14) {
                try { return (int)sh.PlaceholderFormat.ContainedType==16; } catch { return false; }
            }
            return false;
        }
        void Mute(object shapes,Slide s,int depth) {
            if(depth>16) throw new InvalidOperationException("对象分组层级过深。");
            dynamic group=shapes;
            int count=RetryCom(()=>(int)group.Count);
            for(int i=1;i<=count;i++) {
                dynamic sh=RetryCom(()=>group.Item(i));
                try {
                    int type=RetryCom(()=>(int)sh.Type);
                    if(type==6) {Mute((object)sh.GroupItems,s,depth+1);continue;}
                    if(!IsMediaShape(sh,type)) continue;
                    int id=RetryCom(()=>(int)sh.Id);
                    var media=s.Assets.FirstOrDefault(m=>m.Shape==id);
                    dynamic fmt=sh.MediaFormat;
                    if(media!=null && !media.Muted && (RetryCom(()=>(bool)fmt.Muted) || RetryCom(()=>(double)fmt.Volume)<=0))
                        Send(new Signal {Kind="note",Page=s.Number,Message="原始媒体为静音",Info=media.Name});
                    if(media==null) {
                        string extraName="";
                        try { extraName=Util.Trim(Convert.ToString(sh.Name),80); } catch {}
                        Send(new Signal {Kind="note",Page=s.Number,Message="已静音额外媒体对象",Info=extraName==""?"对象 "+id:extraName});
                    }
                    try {
                        int len=RetryCom(()=>(int)fmt.Length);
                        int start=RetryCom(()=>(int)fmt.StartPoint),end=RetryCom(()=>(int)fmt.EndPoint);
                        lengths[s.Number+"/"+id]=end>start ? end-start : len;
                    } catch {}
                    RetryCom(()=>{fmt.Muted=true;});
                    if(!RetryCom(()=>(bool)fmt.Muted)) throw new InvalidOperationException("无法将第 "+s.Number+" 页的媒体静音。");
                } finally {Release((object)sh);}
            }
        }

        static string State(int n) {
            return n==0?"播放":n==1?"暂停":n==2?"停止":n==3?"未就绪":"状态 "+n;
        }
        void TestPlayer(object slideView,Media m,Signal e) {
            dynamic view=slideView;
            dynamic player=null;
            int duration;
            if(!lengths.TryGetValue(m.Page+"/"+m.Shape,out duration)) duration=(int)(m.Seconds*1000);
            try {
                for(int k=0;k<4;k++) {
                    try {player=view.Player(m.Shape);if(player!=null) break;} catch(COMException) { if(k==3) throw; }
                    Wait(160);
                }
                if(player==null) { e.Value="未能读取播放器"; e.Info="未找到媒体对象。";return;}
                int bestStart=-1,bestEnd=0,state=-1;
                for(int pass=0;pass<2;pass++) {
                    Guard();
                    if(pass==1) {
                        try {RetryCom(()=>{player.Play();},8,120);}
                        catch(COMException ex) {e.Value="无法启动播放";e.Info=Detail(ex);e.Alert=true;return;}
                    }
                    Stopwatch watch=Stopwatch.StartNew();
                    int from=-1,peak=-1,stale=0,lastTick=0;
                    bool moved=false;
                    while(true) {
                        Guard();
                        int at=RetryCom(()=>(int)player.CurrentPosition,12,120);
                        state=RetryCom(()=>(int)player.State,12,120);
                        int elapsed=(int)watch.ElapsedMilliseconds;
                        if(at>=0 && from==-1) from=at;
                        if(at>peak) {peak=at;stale=elapsed;}
                        int threshold=duration>0 && duration<1400?Math.Max(25,duration/5):500;
                        if(from>=0 && peak-from>=threshold) moved=true;
                        if(peak>bestEnd) {bestStart=from;bestEnd=peak;}
                        bool nearEnd=duration>0 && peak>=duration-Math.Min(180,Math.Max(50,duration/18));
                        if(moved && (!full || nearEnd)) {
                            e.Value=full?(pass==0?"自动至尾":"试播至尾"):(pass==0?"自动播放":"主动试播");
                            e.Info=from+" → "+peak+" ms"+(duration>0?"  /  "+duration+" ms":"")+" · "+State(state);
                            return;
                        }
                        if(!moved && elapsed>=(pass==0?2050:4300)) break;
                        if(moved && full) {
                            if(duration<=0 || elapsed-stale>4200 || elapsed>duration+12000) {
                                e.Value="未确认播完";
                                e.Info=from+" → "+peak+" ms"+(duration>0?"  /  "+duration+" ms":" · 时长未知");
                                return;
                            }
                            if(elapsed-lastTick>=1000) {
                                lastTick=elapsed;
                                Tick("第 "+m.Page+" 页  ·  "+Util.Trim(m.Name,18)+"   "+Util.Time(peak/1000d)+" / "+Util.Time(duration/1000d));
                            }
                        }
                        Wait(full && duration>10000 && duration-peak>800 && moved?180:55);
                    }
                }
                e.Value="未观察到进度";e.Alert=state!=3;
                e.Info=Math.Max(0,bestStart)+" → "+bestEnd+" ms · "+State(state)+"。自动观察和主动尝试均未确认播放。";
            } finally {
                if(player!=null && !String.IsNullOrEmpty(e.Value)) {try {player.Stop();} catch {} Release((object)player);}
            }
        }
    }
}
