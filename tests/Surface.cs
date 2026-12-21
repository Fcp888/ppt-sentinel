using System;
using System.Linq;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Threading;
using System.Diagnostics;
using System.Collections.Generic;

namespace Sentinel {
    internal partial class MainWindow {
        internal bool Busy {get{return running;}}
        internal Deck Model {get{return deck;}}
        internal Grid Root {get{return (Grid)Content;}}
        internal void TestNavigate(int target) {Go(target);}
        internal void TestCloseDialog(){HideDialog();}
        internal void TestDeck(Deck d) {if(deck!=null)deck.Clean(); deck=d;Go(0);}
        internal void TestSave(string path,bool zip){SaveTo(path,zip);}
    }
    internal static partial class Verify {
        static void Pump(int wait=120) {
            var fr=new DispatcherFrame();
            var timer=new DispatcherTimer(DispatcherPriority.Background){Interval=TimeSpan.FromMilliseconds(wait)};
            timer.Tick+=(o,e)=>{timer.Stop();fr.Continue=false;};timer.Start();Dispatcher.PushFrame(fr);
        }
        static void Wait(MainWindow w,int seconds=30) {
            var clock=Stopwatch.StartNew();
            while(w.Busy && clock.Elapsed.TotalSeconds<seconds) Pump(60);
            if(w.Busy) throw new TimeoutException("UI did not respond");
            Pump();
        }
        static void Capture(MainWindow w,string name) {
            Pump();w.UpdateLayout();Pump(70);
            var v=w.Root;
            var bmp=new RenderTargetBitmap((int)v.ActualWidth,(int)v.ActualHeight,96,96,PixelFormats.Pbgra32);
            bmp.Render(v);
            var png=new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(bmp));
            using(var file=File.Create("qa/"+name+".png"))png.Save(file);
        }
        static IEnumerable<DependencyObject> Tree(DependencyObject e) {
            for(int i=0;i<VisualTreeHelper.GetChildrenCount(e);i++) {
                var node=VisualTreeHelper.GetChild(e,i);
                yield return node;
                foreach(var child in Tree(node))yield return child;
            }
        }
        static void Click(MainWindow w,string label) {
            var button=Tree(w).OfType<Button>().FirstOrDefault(b=>AutomationProperties.GetName(b)==label && b.IsVisible&&b.IsEnabled);
            if(button==null) throw new InvalidOperationException("No active button "+label+" among "+String.Join(", ",Tree(w).OfType<Button>().Select(b=>AutomationProperties.GetName(b))));
            button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Pump();
        }
        static void EnglishScreen(MainWindow w,string name) {
            Capture(w,"en-"+name);
            string labels=w.Title+" "+String.Join(" ",Tree(w).OfType<Button>().Where(b=>b.IsVisible).Select(b=>AutomationProperties.GetName(b)));
            labels+=" "+String.Join(" ",Tree(w).OfType<TextBlock>().Where(t=>t.IsVisible && t.Text!="中文").Select(t=>t.Text));
            foreach(string literal in "现场放映测试|开场短片|音乐提示|计时与换页|备用环节|结束画面|开场动画|现场提示音".Split('|'))
                labels=labels.Replace(literal,"");
            var leak=System.Text.RegularExpressions.Regex.Match(labels,".{0,15}[一-龥].{0,15}");
            Expect(!leak.Success,"English "+name+" "+leak.Value);
        }
        static int UI(string[] args) {
            var a=new Application{ShutdownMode=ShutdownMode.OnExplicitShutdown};
            a.DispatcherUnhandledException+=(o,e)=>{ File.AppendAllText("qa/exception.log",e.Exception.GetType().Name+" "+e.Exception.Message+"\n"+e.Exception.StackTrace+"\n"); Console.Error.WriteLine(e.Exception.Message);e.Handled=true;fails++;};
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(a.Dispatcher));
            Lang.Set(args.Contains("en"));
            var w=new MainWindow();
            try {
                w.WindowStartupLocation=WindowStartupLocation.Manual;w.ShowActivated=false;w.ShowInTaskbar=false;
                w.Left=-5500;w.Top=-8200;w.Width=1190;w.Height=806;
                w.Show();Pump();
                if(args.Contains("en")) {
                    Click(w,"Switch language");Click(w,"切换语言");
                    EnglishScreen(w,"home");
                    Click(w,"Guide");EnglishScreen(w,"help");w.TestCloseDialog();
                    w.Width=902;w.Height=590;EnglishScreen(w,"small-home");
                    w.Width=1190;w.Height=806;
                    Click(w,"Try Sample");Wait(w);
                    EnglishScreen(w,"findings");
                    var model=w.Model;
                    Click(w,"Switch language");
                    Expect(w.Model==model && model!=null,"live language switch retains deck");
                    Click(w,"幻灯片");Click(w,"切换语言");Click(w,"Findings");
                    w.Width=902;w.Height=590;
                    foreach(string tabName in new[]{"Slides","Media","Rehearsal","Checklist"}) {
                        Click(w,tabName);
                        EnglishScreen(w,"small-"+tabName);
                    }
                    w.LoadFile("qa/risk.pptx");Wait(w);EnglishScreen(w,"small-risk");
                    w.Width=1190;w.Height=806;
                    w.LoadBatch(new[]{"assets/Sample.pptx","qa/risk.pptx","qa/uhd-4k.pptx","qa/offscreen-audio.pptx","qa/clean.pptx","qa/standard.pptx"});
                    Wait(w);EnglishScreen(w,"batch");
                    w.Width=902;w.Height=590;
                    EnglishScreen(w,"small-batch");
                    Click(w,"Switch language");
                    Expect(w.BatchCount==6 && w.Title.Contains("批量巡检"),"batch toggle retains list");
                    return fails==0?0:1;
                }
                Capture(w,"home");
                Click(w,"体验示例");Wait(w);
                Expect(w.Model!=null && w.Model.Slides.Count==6,"sample flow");
                Capture(w,"results");
                Click(w,"注意 1");Capture(w,"warnings");Click(w,"第 4 页 设置了自动换页");Capture(w,"issue");
                Click(w,"查看第 4 页");Capture(w,"page");w.TestCloseDialog();
                Click(w,"幻灯片");Capture(w,"slides");
                Click(w,"音视频");Capture(w,"media");
                Click(w,"开始彩排");Capture(w,"stage");
                Click(w,"现场确认");Click(w,"待确认 "+Deck.Checklist[0]);Capture(w,"manual");
                Expect(w.Model.Checked[0],"manual status");
                Click(w,"导出");Capture(w,"export");w.TestCloseDialog();
                w.TestSave("qa/ui-check.html",false);Wait(w);Capture(w,"saved");w.TestCloseDialog();
                Expect(File.ReadAllText("qa/ui-check.html").Contains("☑ 已确认"),"report records checklist");
                Click(w,"使用指南");Capture(w,"help");w.TestCloseDialog();
                w.Width=902;w.Height=590;Pump();
                Click(w,"返回首页");Capture(w,"home-small");
                w.LoadFile("qa/risk.pptx");Wait(w);Capture(w,"risk-small");
                Click(w,"自动彩排");Capture(w,"blocked-small");
                Click(w,"现场确认");Capture(w,"manual-small");
                w.Width=1190;w.Height=806;
                w.LoadFile("qa/standard.pptx");Wait(w);
                Expect(Tree(w.Root).OfType<PasswordBox>().Any(),"password prompt");
                w.TestCloseDialog();
                w.LoadBatch(new[]{"qa/standard.pptx","qa/clean.pptx"});Wait(w);
                Click(w,"查看文稿 standard.pptx");Wait(w);
                Expect(Tree(w.Root).OfType<PasswordBox>().Any(),"batch unlock flow");
                w.TestCloseDialog();
                w.LoadFile("qa/clean.pptx");Wait(w);Capture(w,"clean");
                w.LoadFile("qa/broken.pptx");Wait(w);Capture(w,"bad");w.TestCloseDialog();
                w.LoadBatch(new[]{"assets/Sample.pptx","qa/risk.pptx","qa/uhd-4k.pptx","qa/offscreen-audio.pptx","qa/clean.pptx","qa/broken.pptx"});
                Wait(w);
                Expect(w.BatchCount==6,"batch multi-deck inspection");
                Capture(w,"batch");
                Click(w,"查看文稿 Sample.pptx");
                Expect(w.Model!=null && w.Model.Name=="Sample.pptx","drill down from batch to deck");
                Click(w,"返回批量列表");
                Capture(w,"batch-return");
                if(args.Contains("play")) {
                    Click(w,"返回首页");Click(w,"体验示例");Wait(w);
                    Click(w,"开始彩排");Click(w,"仅测媒体页");Wait(w,90);
                    Expect(w.Model.Completed && w.Model.Viewed==2 && w.Model.Media.All(m=>m.Passed),"media-only fast stage");
                    Click(w,"快速彩排");Pump(950);Capture(w,"loading");
                    Wait(w,90);Capture(w,"played");Expect(w.Model.Completed&&w.Model.Media.All(m=>m.Passed),"media and UI through worker");
                    Click(w,"切换语言");
                    EnglishScreen(w,"stage-played");
                    Click(w,"View Video 开场动画");Capture(w,"en-slide-preview");w.TestCloseDialog();
                    Click(w,"Export");Capture(w,"en-export-usb");w.TestCloseDialog();
                    Click(w,"Switch language");
                    Click(w,"查看视频 开场动画");Capture(w,"preview");
                    Click(w,"单独彩排本页");Wait(w,60);
                    Expect(w.Model.Slides[1].Observed=="已到达" && w.Model.Media[0].Passed,"single-slide instant re-rehearsal");
                    w.TestCloseDialog();
                    Click(w,"幻灯片");Capture(w,"gallery");
                    w.TestSave("qa/ui-pack.zip",true);Wait(w);w.TestCloseDialog();
                    Click(w,"自动彩排");Click(w,"全长彩排");Pump(1700);Click(w,"停止");Wait(w);
                    Expect(!w.Model.Completed&&w.Model.Stage=="彩排已停止","cancel real worker");
                    Capture(w,"cancelled");
                }
            } catch(Exception e) { Console.Error.WriteLine(e.GetType().Name+" "+e.Message+"\n"+e.StackTrace);fails++; } finally {w.Close();a.Shutdown();Lang.Set(false);}
            return fails==0?0:1;
        }
    }
}
