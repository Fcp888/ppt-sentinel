using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Xml;
using System.Xml.Linq;

namespace Sentinel {
    public class Signal {
        public string Kind, Message="", Value="", Info="";
        public int Page, Shape;
        public bool Alert;
    }
    public static class Runner {
        internal static Type Engine(string name) {
            if(name!="wps"&&name!="auto"&&name!="powerpoint") throw new ArgumentException("未知引擎");
            foreach(string id in new[]{"PowerPoint.Application","KWPP.Application","KWPP.Application.9","WPP.Application"}){
                if(name!="auto"&&(name=="powerpoint")!=id.StartsWith("PowerPoint"))continue;
                var t=Type.GetTypeFromProgID(id);if(t!=null)return t;
            }
            return null;
        }
        public static bool Available {
            get {try {return Engine("auto")!=null;} catch {return false;}}
        }
        public static string Limits(Deck d) {
            if(d.BlockReason!="") return d.BlockReason;
            if(!Available) return "此电脑未检测到 Microsoft PowerPoint 桌面版。可继续检查文件、导出报告。";
            if(d.Changed()) return "原文件发生变更。请重新检查后再彩排。";
            return "";
        }
        // All updates to the inspection model occur on the caller (background) thread.
        public static void Run(Deck d,bool full,CancellationToken token,Action<int,string> progress,string engine="auto") {
            Run(d,full?StageMode.Full:StageMode.Quick,0,token,progress,engine);
        }
        internal static string SanitizeStageClone(Deck deck,string clonePath,CancellationToken token) {
            using(var fs=new FileStream(clonePath,FileMode.Open,FileAccess.ReadWrite,FileShare.None)) {
                using(var zip=new ZipArchive(fs,ZipArchiveMode.Update,true)) {
                    var removed=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var copies=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
                    var types=zip.GetEntry("[Content_Types].xml");
                    var settings=new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=32000000};
                    XDocument manifest;
                    using(var input=types.Open()) using(var reader=XmlReader.Create(input,settings)) manifest=XDocument.Load(reader);
                    foreach(var item in manifest.Root.Elements().ToList()){
                        string mime=Package.Attr(item,"ContentType");
                        if(mime.ToLowerInvariant().Contains("macroenabled.main")){
                            item.SetAttributeValue("ContentType","application/vnd.openxmlformats-officedocument.presentationml."+
                                (mime.ToLowerInvariant().Contains("slideshow")?"slideshow":"presentation")+".main+xml");
                        } else if(Package.Active(mime)||Package.Active(Package.Attr(item,"PartName"))){
                            removed.Add(Package.Attr(item,"PartName").TrimStart('/'));item.Remove();
                        }
                    }
                    foreach(var entry in zip.Entries.ToList()){
                        token.ThrowIfCancellationRequested();
                        string path=entry.FullName;
                        if(removed.Contains(path)||Package.Active(path)){entry.Delete();continue;}
                        if(entry==types||!(path.EndsWith(".rels",StringComparison.OrdinalIgnoreCase)||path.EndsWith(".xml",StringComparison.OrdinalIgnoreCase))) continue;
                        XDocument doc;
                        using(var input=entry.Open()) using(var reader=XmlReader.Create(input,settings)) doc=XDocument.Load(reader);
                        int cut=path.LastIndexOf("_rels/",StringComparison.Ordinal);
                        string owner=cut<0||path=="_rels/.rels"?"":path.Remove(cut,6).Substring(0,path.Length-11);
                        bool changed=false;
                        foreach(var x in doc.Descendants().ToList()){
                            if(x.Document==null) continue;
                            string tag=x.Name.LocalName;
                            if(tag=="Relationship"){
                                string target=Package.Attr(x,"Target"),type=Package.Attr(x,"Type");
                                string kind=type.Split('/').Last();
                                bool external=Package.Attr(x,"TargetMode").Equals("External",StringComparison.OrdinalIgnoreCase);
                                if(external&&Package.Asset(kind)){
                                    string local=Package.LocalPath(deck.OriginalPath??deck.Path,target),part;
                                    if(!File.Exists(local)) throw new InvalidDataException("外链不可用");
                                    if(!copies.TryGetValue(local,out part)){
                                        string ext=Path.GetExtension(local).ToLowerInvariant().TrimStart('.');
                                        if(!System.Text.RegularExpressions.Regex.IsMatch(ext,"^[a-z0-9]{1,8}$")) throw new InvalidDataException("外链后缀无效");
                                        part="ppt/media/"+Guid.NewGuid().ToString("N")+"."+ext;
                                        copies.Add(local,part);
                                        using(var src=File.OpenRead(local)) using(var dest=zip.CreateEntry(part).Open()) src.CopyTo(dest);
                                        string mime=ext=="mp3"?"audio/mpeg":ext=="m4a"?"audio/mp4":ext=="mov"?"video/quicktime":
                                            (kind=="image"?"image/":new[]{"wav","aac","wma","ogg"}.Contains(ext)?"audio/":"video/")+(ext=="jpg"?"jpeg":ext);
                                        manifest.Root.Add(new XElement(manifest.Root.Name.Namespace+"Override",new XAttribute("PartName","/"+part),new XAttribute("ContentType",mime)));
                                    }
                                    x.SetAttributeValue("Target",new Uri("http://local/"+owner).MakeRelativeUri(new Uri("http://local/"+part)).ToString());
                                    x.SetAttributeValue("TargetMode",null);changed=true;continue;
                                }
                                if(!Package.Active(type)&&!Package.Active(target)&&!(external&&kind=="hyperlink")&&!(external&&kind!="hyperlink")&&
                                    (external||!removed.Contains(Package.Resolve(owner,target)))) continue;
                            } else if(tag=="oleObj"){
                                var frame=x.Ancestors().FirstOrDefault(t=>t.Name.LocalName=="graphicFrame");
                                var alt=frame!=null&&frame.Parent!=null&&frame.Parent.Name.LocalName=="Choice"&&frame.Parent.Parent!=null&&frame.Parent.Parent.Name.LocalName=="AlternateContent"?frame.Parent.Parent:null;
                                var pic=x.Descendants().FirstOrDefault(t=>t.Name.LocalName=="pic");
                                if(pic==null&&alt!=null) pic=alt.Elements().Where(e=>e.Name.LocalName=="Fallback").SelectMany(e=>e.Descendants()).FirstOrDefault(t=>t.Name.LocalName=="pic");
                                if(alt!=null&&pic!=null){alt.ReplaceWith(new XElement(pic));changed=true;continue;}
                                if(frame!=null&&pic!=null){frame.ReplaceWith(new XElement(pic));changed=true;continue;}
                                if(alt!=null){alt.Remove();changed=true;continue;}
                                if(frame!=null){frame.Remove();changed=true;continue;}
                            } else if(tag=="hlinkClick"||tag=="hlinkHover"){
                                string action=Package.Attr(x,"action").ToLowerInvariant();
                                if(!action.StartsWith("ppaction://program")&&!action.StartsWith("ppaction://macro")&&Package.Rid(x)=="")continue;
                            } else if(tag=="media"||tag=="blip"){
                                var link=x.Attributes().FirstOrDefault(t=>t.Name.LocalName=="link");
                                if(link!=null){x.SetAttributeValue(link.Name.Namespace+"embed",link.Value);link.Remove();changed=true;}
                                continue;
                            } else if(tag!="controls"&&tag!="sndAc"&&tag!="control")continue;
                            if(x.Parent!=null){x.Remove();changed=true;}
                        }
                        if(!changed)continue;
                        string fullName=entry.FullName;
                        entry.Delete();
                        var replacement=zip.CreateEntry(fullName,CompressionLevel.Fastest);
                        using(var outStream=replacement.Open()) doc.Save(outStream);
                    }
                    types.Delete();using(var output=zip.CreateEntry("[Content_Types].xml").Open()) manifest.Save(output);
                }
                return Util.Hash(fs,token);
            }
        }
        public static void Run(Deck d,StageMode mode,int singlePage,CancellationToken token,Action<int,string> progress,string engine="auto") {
            string block=Limits(d);
            if(!String.IsNullOrEmpty(block)) throw new InvalidOperationException(block);
            if(mode==StageMode.SinglePage) {
                if(singlePage<1 || singlePage>d.Slides.Count || d.Slides[singlePage-1].Hidden)
                    throw new InvalidOperationException("所选页面已隐藏或超出范围，无法单独彩排。");
                d.ResetSlideStage(singlePage);
                if(String.IsNullOrEmpty(d.Scratch) || !Directory.Exists(d.Scratch)) d.Scratch=Util.Session();
                else { try { File.Delete(Path.Combine(d.Scratch,"stop")); } catch {} }
            } else {
                d.ResetStage(); d.Full=(mode==StageMode.Full);
                d.Scratch=Util.Session();
            }
            string folder=d.Scratch;
            string clone=Path.Combine(folder,"stage"+Path.GetExtension(d.Path).ToLowerInvariant().Replace("pptm","pptx").Replace("ppsm","ppsx"));
            try { File.Delete(clone); } catch {}
            var events=new ConcurrentQueue<string>();
            bool done=false,previewOnly=false;
            var serializer=new JavaScriptSerializer();
            using (var proc=new Process()) {
                bool started=false;
                try {
                    progress(1,"正在创建只读彩排副本");
                    token.ThrowIfCancellationRequested();
                    string cloneDigest=d.Digest;
                    using(var src=new FileStream(d.Path,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                        using (var dest=new FileStream(clone,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None)) {
                            byte[] buf=new byte[1024*1024]; int n;
                            while((n=src.Read(buf,0,buf.Length))>0) {
                                token.ThrowIfCancellationRequested(); dest.Write(buf,0,n);
                            }
                            d.Verify(dest,token);
                        }
                    }
                    {
                        progress(2,"正在净化活动内容、转场音效与外链");
                        cloneDigest=SanitizeStageClone(d,clone,token);
                    }
                    token.ThrowIfCancellationRequested();
                    string modeArg=mode==StageMode.Full?"full":mode==StageMode.MediaOnly?"media":mode==StageMode.SinglePage?("page:"+singlePage):"sample";
                    progress(3,"正在启动 PowerPoint，可能短暂出现放映窗口");
                    proc.StartInfo=new ProcessStartInfo {
                        FileName=Assembly.GetExecutingAssembly().Location,
                        Arguments="--stage "+Path.GetFileName(folder)+" "+cloneDigest+" "+modeArg+" "+engine,
                        UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,
                        WorkingDirectory=AppDomain.CurrentDomain.BaseDirectory
                    };
                    proc.OutputDataReceived+=(o,a)=>{if(a.Data!=null) events.Enqueue(a.Data);};
                    proc.Start(); started=true;
                    proc.BeginOutputReadLine();
                    Stopwatch watch=Stopwatch.StartNew();
                    Stopwatch stopping=null;
                    int budget=90000;
                    string failure="";
                    while(true) {
                        bool exited=proc.WaitForExit(80);
                        if(exited) proc.WaitForExit();
                        string line;
                        while(events.TryDequeue(out line)) {
                            var ev=serializer.Deserialize<Signal>(Encoding.UTF8.GetString(Convert.FromBase64String(line)));
                            watch.Restart();budget=90000;
                            if(ev.Kind=="done") done=true;
                            else if(ev.Kind=="error") failure=ev.Message;
                            else if(ev.Kind=="static") {previewOnly=true;progress(5,"WPS 仅导出预览："+ev.Info);}
                            else if(ev.Kind=="version") d.PowerPoint=ev.Value;
                            else if(ev.Kind=="tick") progress(Math.Min(98,5+d.Viewed*93/Math.Max(1,d.Visible)),ev.Message);
                            else if(ev.Page>0 && ev.Page<=d.Slides.Count) Apply(d,ev,folder);
                        }
                        if(exited) break;
                        if(token.IsCancellationRequested || watch.ElapsedMilliseconds>budget || stopping!=null) {
                            if(stopping==null) {
                                stopping=Stopwatch.StartNew();
                                if(!token.IsCancellationRequested) failure="PowerPoint 长时间没有响应。请查看是否有对话框或加载问题。";
                                try {File.WriteAllText(Path.Combine(folder,"stop"),"");}catch{}
                                progress(98,"正在停止并关闭彩排副本");
                            }
                            if(stopping.ElapsedMilliseconds>11000) {
                                // Only our worker can be ended here. Do not terminate POWERPNT or other client processes.
                                try {proc.Kill();proc.WaitForExit(3000);}catch{}
                                failure="彩排助手超时退出。若 PowerPoint 仍在等待操作，请手动关闭 stage 副本。";break;
                            }
                        }
                    }
                    if(failure!="") throw new InvalidOperationException(failure);
                    token.ThrowIfCancellationRequested();
                    if(mode==StageMode.SinglePage) {
                        var sp=d.Slides[singlePage-1];
                        if(!done || sp.Observed!="已到达" || sp.Assets.Any(m=>m.Result==""))
                            throw new InvalidOperationException("未完整获取第 "+singlePage+" 页的实测结果。");
                        if(d.Viewed==d.Visible && !d.Media.Any(m=>!m.Hidden&&m.Result=="")) d.Completed=true;
                        d.Stage=d.Completed?"快速彩排完成":"单页已彩排";
                        d.StageDetail="已重测第 "+singlePage+" 页（累计到达 "+d.Viewed+" / "+d.Visible+" 页，"+d.Media.Count(x=>x.Passed)+" / "+d.Media.Count(x=>!x.Hidden)+" 个媒体通过）。";
                    } else if(mode==StageMode.MediaOnly) {
                        var mediaSlides=d.Slides.Where(s=>!s.Hidden && s.Assets.Count>0).ToList();
                        if(!done || mediaSlides.Any(s=>s.Observed!="已到达") || d.Media.Any(m=>!m.Hidden&&m.Result==""))
                            throw new InvalidOperationException("未获取全部媒体页结果。请在 PowerPoint 中复核未测项。");
                        d.Completed=true; d.Stage="媒体页彩排完成";
                        d.StageDetail="已抽测 "+mediaSlides.Count+" 个媒体页（共 "+d.Visible+" 页可见），"+d.Media.Count(x=>x.Passed)+" / "+d.Media.Count(x=>!x.Hidden)+" 个媒体已观察到进度。";
                    } else {
                        if(!done || d.Viewed!=d.Visible || d.Media.Any(m=>!m.Hidden&&m.Result==""))
                            throw new InvalidOperationException("未获取全部页面或媒体结果。请在 PowerPoint 中复核未测项。");
                        bool full=(mode==StageMode.Full);
                        d.Completed=true;d.Stage=full?"全长彩排完成":"快速彩排完成";
                        d.StageDetail="已到达 "+d.Viewed+" 页，"+d.Media.Count(x=>x.Passed)+" / "+d.Media.Count(x=>!x.Hidden)+" 个媒体已观察到"+(full?"进度接近片尾。":"进度。");
                    }
                    if(previewOnly) {
                        d.Stage="仅导出预览";
                        d.StageDetail="WPS 已导出 "+d.Slides.Count(x=>File.Exists(x.Preview))+" 页静态预览，放映与媒体未实测。";
                        foreach(var slide in d.Slides.Where(x=>File.Exists(x.Preview)))slide.Observed="仅预览";
                        d.Completed=false;
                    }
                    Fingerprint.Compare(d,mode==StageMode.SinglePage?singlePage:0);
                    progress(100,d.StageDetail);
                } catch (OperationCanceledException) {
                    d.Stage="彩排已停止";d.StageDetail="已保留实测记录，其余页面和媒体未验证。";
                } catch (Exception e) {
                    d.Stage="彩排未完成"; d.StageDetail=Util.Explain(e);
                    d.Issue(0,Level.Caution,"实测","彩排未完成",d.StageDetail,"先检查 Office 状态，再重试。未实测项需手动核实。");
                } finally {
                    if(started && !proc.HasExited) {
                        try {File.WriteAllText(Path.Combine(folder,"stop"),""); if(!proc.WaitForExit(4000)) proc.Kill();} catch {}
                    }
                    try {File.Delete(clone);}catch{}
                }
            }
        }

        static void Apply(Deck d,Signal ev,string folder) {
            Slide s=d.Slides[ev.Page-1];
            if(ev.Kind=="page") s.Observed="已到达";
            if(ev.Kind=="end") s.PreviewEnd=Path.Combine(folder,Util.PreviewName(s.Number).Replace(".jpg","-end.jpg"));
            if(ev.Kind=="preview") s.Preview=Path.Combine(folder,Util.PreviewName(s.Number));
            if(ev.Kind=="note") d.Issue(s.Number,Level.Note,"实测",ev.Message,ev.Info,"请在放映模式手动复核。");
            if(ev.Kind=="media") {
                var m=s.Assets.FirstOrDefault(a=>a.Shape==ev.Shape);
                if(m==null) {
                    d.Issue(s.Number,Level.Caution,"实测","检测到额外播放器",ev.Message+" "+ev.Info,"核对分组、图层及隐藏的媒体。");return;
                }
                m.Result=ev.Value;m.Evidence=ev.Info;
                if(!m.Passed) d.Issue(s.Number,ev.Alert?Level.Error:Level.Caution,"实测",ev.Value,m.Name+" · "+ev.Info,
                    "请在放映模式下手动试播，检查音视频编码、触发方式和裁剪范围。");
                else if(ev.Value.StartsWith("主动") || ev.Value.StartsWith("试播"))
                    d.Issue(s.Number,Level.Note,"实测","主动试播成功",m.Name+" · 未在观察期内自动开始，调用播放后进度正常。","如需自动播放，请核对「播放 → 开始」和动画延时。");
            }
        }
    }
}
