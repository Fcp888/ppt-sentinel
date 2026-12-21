using System;
using System.Threading;
using System.IO;
using System.Linq;
using System.Text;

namespace Sentinel {
    internal static partial class Verify {
        static int fails;
        static void Expect(bool ok,string label) {
            Console.WriteLine((ok?"  PASS ":"  FAIL ")+label);
            if(!ok) fails++;
        }
        [STAThread]
        public static int Main(string[] args) {
            Lang.Set(false);
            Console.OutputEncoding=new UTF8Encoding(false);
            try {
                if(args.Length>0 && args[0]=="guard") {
                    var sample=Scanner.Check("assets/Sample.pptx",CancellationToken.None);
                    try {
                        Runner.Run(sample,false,CancellationToken.None,(p,t)=>{});
                        Expect(!sample.Completed&&sample.StageDetail.Contains("已有放映"),"protect an existing live show");
                        Console.WriteLine(sample.StageDetail);
                    } finally {sample.Clean();}
                    return fails==0?0:1;
                }
                if(args.Length==0 || args[0]=="check") return Regression();
                if(args[0]=="probe"){
                    var d=Scanner.Check("qa/animation.pptx",CancellationToken.None);
                    try{
                        Runner.Run(d,false,CancellationToken.None,(p,t)=>Console.WriteLine(t));
                        var s=d.Slides[0];
                        foreach(var issue in d.Issues)Console.WriteLine(issue.Title+" "+issue.Evidence);
                        
                        Expect(d.Completed&&s.Clicks==2&&File.Exists(s.PreviewEnd)&&!Fingerprint.Grid(s.Preview).SequenceEqual(Fingerprint.Grid(s.PreviewEnd)),"animation frame changed");
                    }finally{d.Clean();}
                    return fails;
                }
                if(args[0]=="legacy") {
                    Expect(Scanner.BinaryDeck("qa/legacy.ppt",CancellationToken.None).Slides.Count==1,"binary static");
                    foreach(string pw in new string[]{null,"incorrect"}){
                        try{Scanner.Check("qa/locked.pptx",CancellationToken.None,null,"auto",pw);Expect(false,"locked");}
                        catch(PasswordRequiredException ex){Expect(ex.Message.Contains(pw==null?"输入":"错误"),"password challenge");}
                    }
                    var decrypted=Scanner.Check("qa/locked.pptx",CancellationToken.None,null,"auto","FixtureOnly");
                    try{
                        Expect(decrypted.Slides.Count==1,"Agile decrypted");
                        Runner.Run(decrypted,false,CancellationToken.None,(p,t)=>{});
                        Expect(decrypted.Completed&&File.Exists(decrypted.Slides[0].Preview),"Agile rehearsal");
                        var kit=Export.PackToFolder(decrypted,"qa",CancellationToken.None,(p,t)=>{});
                        using(var packed=File.OpenRead(Path.Combine(kit.Folder,"01-正式放映文稿",decrypted.Name)))
                            Expect(Util.Hash(packed)==decrypted.OriginalHash,"packed original remains encrypted");
                    }finally{decrypted.Clean();}
                    foreach(string engine in new[]{"powerpoint","wps"}){
                        if(Runner.Engine(engine)==null)continue;
                        var local=Scanner.Check("qa/local.pptm",CancellationToken.None,null,engine);
                        try{
                            Runner.Run(local,false,CancellationToken.None,(p,t)=>Console.WriteLine(t),engine);
                            Console.WriteLine(local.PowerPoint+" media "+local.Media.Count(x=>x.Passed)+"/"+local.Media.Count);
                            Expect((local.Completed||engine=="wps"&&local.Stage=="仅导出预览")&&local.Slides.Count(x=>File.Exists(x.Preview))==5&&(engine=="wps"||local.Media.All(x=>x.Passed)),engine+" offline clone");
                        } finally {local.Clean();}
                        if(engine=="wps"){
                            var converted=Scanner.Check("qa/legacy.ppt",CancellationToken.None,null,engine);
                            try{Expect(converted.Slides.Count==1,"WPS conversion");}finally{converted.Clean();}
                        }
                    }
                    var old=Scanner.Check("qa/legacy.ppt",CancellationToken.None);
                    try {
                        Expect(old.Slides.Count==1&&File.Exists(old.ConvertedPath),"legacy conversion");
                        Runner.Run(old,false,CancellationToken.None,(p,t)=>{});
                        Expect(old.Completed,"legacy rehearsal "+old.StageDetail);
                        var pack=Export.PackToFolder(old,"qa",CancellationToken.None,(p,t)=>{});
                        string dir=Path.Combine(pack.Folder,"01-正式放映文稿");
                        using(var input=File.OpenRead(old.OriginalPath))
                            Expect(File.Exists(Path.Combine(dir,"legacy.pptx"))&&File.Exists(Path.Combine(dir,"legacy.ppt"))&&Util.Hash(input)==old.OriginalHash,"legacy pair and hash");
                    } finally {old.Clean();}
                    return fails;
                }
                if(args[0]=="ui") return UI(args.Skip(1).ToArray());
                if(args[0]=="--stage") return PowerPointStage.Start(args);
                bool run=args[0]=="play" || args[0]=="full";
                foreach(string path in args.Skip(run?1:0)) {
                    var d=Scanner.Check(path,CancellationToken.None);
                    if(run) {
                        Runner.Run(d,args[0]=="full",CancellationToken.None,(p,t)=>Console.WriteLine(p+"% "+t));
                        Console.WriteLine(d.Stage+" "+d.StageDetail+" PP "+d.PowerPoint);
                        foreach(var m in d.Media) Console.WriteLine("P"+m.Page+" "+m.Status+" "+m.Evidence);
                        Expect(d.Completed && d.Media.Where(m=>!m.Hidden).All(m=>m.Passed),"Stage and media");
                        Expect(d.Slides.Where(s=>!s.Hidden).All(s=>File.Exists(s.Preview)),"Slide previews");
                        if(d.Name=="Sample.pptx") {
                            var pack=Export.PackToFolder(d,"qa",CancellationToken.None,(p,t)=>{});
                            var repeat=Scanner.Check(Path.Combine(pack.Folder,"01-正式放映文稿",d.Name),CancellationToken.None);
                            try {
                                Runner.Run(repeat,false,CancellationToken.None,(p,t)=>{});
                                Expect(repeat.Completed&&repeat.StageDetail.Contains("已完成跨机画面基准比对（5 页）")&&!repeat.Issues.Any(i=>i.Title.Contains("渲染画面")),"same machine render repeat");
                            } finally {repeat.Clean();}
                        }
                        d.Clean();
                    }
                    Console.WriteLine("{0} pages={1} visible={2} media={3} errors={4} warnings={5} info={6}",d.Name,d.Slides.Count,d.Visible,d.Media.Count,d.Errors,d.Warnings,d.Notes);
                    foreach(var item in d.Issues.Take(30)) Console.WriteLine("{0} {1} {2} {3}",item.Page,item.Severity,item.Title,item.Evidence);
                    foreach(var m in d.Media.Take(12)) Console.WriteLine("p{0} id={1} {2} {3} {4}",m.Page,m.Shape,m.Kind,m.Format,m.Seconds);
                }
                return fails==0?0:1;
            } catch(Exception e) { Console.Error.WriteLine(e);return 2; }
        }
    }
}
