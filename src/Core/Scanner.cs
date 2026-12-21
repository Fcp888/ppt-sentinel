using System;
using System.IO;
using System.IO.Compression;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Xml.Linq;

namespace Sentinel {
    public sealed partial class Scanner {
        private readonly Deck d=new Deck();
        private Package pkg;
        private readonly CancellationToken ct;
        private string main;
        private bool useTimings=true;
        private double slideWidth, slideHeight;
        private int mediaCount;
        private Dictionary<string,MediaProbe> probes=new Dictionary<string,MediaProbe>();
        private static string A(XElement e,string n) {return Package.Attr(e,n);}
        private static IEnumerable<XElement> All(XContainer e,string n) {return Package.All(e,n);}
        private static XElement One(XContainer e,string n) {return Package.One(e,n);}
        private Scanner(CancellationToken token) {ct=token;}
        string engine,password,sourcePath;
        public static Deck Check(string path,CancellationToken token,Action<int,string> step=null,string engine="auto",string password=null) {
            return new Scanner(token){engine=engine,password=password}.Read(path,step??delegate{});
        }

        public static bool Supports(string ext) {
            return new[]{".ppt",".pps",".pptx",".ppsx",".pptm",".ppsm"}.Contains(ext,StringComparer.OrdinalIgnoreCase);
        }
        void Flash(int page) {
            d.Issue(page,Level.Error,"媒体","包含已淘汰的 Flash 动画，现代 Windows 无法播放","SWF","将动画导出为 H.264 MP4。");
        }
        readonly Dictionary<string,string> images=new Dictionary<string,string>();
        string ImageType(string part) {
            string cached;
            if(images.TryGetValue(part,out cached)) return cached;
            var entry=pkg.Entries[part];
            byte[] b=new byte[Math.Min(32,entry.Length)];
            using(var input=entry.Open()) {
                for(int i=0;i<b.Length;) {
                    int n=input.Read(b,i,b.Length-i);
                    if(n==0) return images[part]="bad";
                    i+=n;
                }
            }
            string h=System.Text.Encoding.ASCII.GetString(b);
            string t=System.Text.Encoding.UTF8.GetString(b).TrimStart('\ufeff',' ','\t','\r','\n').ToLowerInvariant();
            string kind="other";
            if(b.Length<8||b.All(x=>x==0)||t.StartsWith("<html")||t.StartsWith("<!doctype html")||
                t.StartsWith("<head")||t.StartsWith("<body")||t.StartsWith("<error")||t.StartsWith("http/")||
                t.StartsWith("404")||t.StartsWith("access denied")||t.StartsWith("error")) kind="bad";
            else if(h.StartsWith("%PDF-")) kind="pdf";
            else if(h.StartsWith("II*\0",StringComparison.Ordinal)||h.StartsWith("MM\0*",StringComparison.Ordinal)) kind="tiff";
            else if(h.StartsWith("RIFF")&&h.Substring(8).StartsWith("WEBP")) kind="webp";
            else if(h.Length>=12&&h.Substring(4,4)=="ftyp"&&new[]{"heic","heix","mif1","msf1","avif","avis","hevc"}.Contains(h.Substring(8,4))) kind="heic";
            else if(t.StartsWith("<svg")||t.StartsWith("<?xml")) kind="svg";
            else if(h.StartsWith("BM")||h.StartsWith("GIF87a")||h.StartsWith("GIF89a")||
                (b[0]==137&&h.Substring(1,3)=="PNG")||(b[0]==255&&b[1]==216&&b[2]==255)) kind="bitmap";
            else if(b[0]==1||b[0]==2||b[0]==215) kind="metafile";
            else if(b.All(x=>x>=32&&x<=126||x==10||x==13||x==9)&&!t.StartsWith("<")) kind="bad";
            return images[part]=kind;
        }
        void Picture(int page,string part) {
            string title;Level level=Level.Error;
            switch(ImageType(part)){
                case "bad":title="图片文件损坏或实为网页文本";break;
                case "heic":title="HEIC/AVIF 图像在标准 Windows 现场机上无法显示";break;
                case "pdf":title="PDF 格式图像在 Windows PowerPoint 中可能显示为红叉";break;
                case "tiff":title="TIFF 图像存在跨平台渲染或色域兼容风险";level=Level.Caution;break;
                case "webp":title="WebP 图片在旧版 Office 中可能无法显示";level=Level.Caution;break;
                default:return;
            }
            d.Issue(page,level,"图片",title,part,"从原图导出 PNG/JPG 后重新插入。");
        }
        private Deck Legacy(Action<int,string> step) {
            if(!File.Exists(d.Path)) throw new InvalidDataException("旧版文件不存在。");
#if CROSS_PLATFORM
            return BinaryDeck(d.Path,ct);
#else
            string folder=Util.Session();
            try {
                string copy=Path.Combine(folder,"legacy.ppt");
                using(var stream=File.OpenRead(d.Path)) {
                    foreach(byte b in new byte[]{208,207,17,224,161,177,26,225})
                        if(stream.ReadByte()!=b) throw new InvalidDataException("旧版文稿文件头无效。");
                    if(new Ole2(stream).Locked())throw new PasswordRequiredException(false,true);
                    if(Runner.Engine(engine)==null){Util.RemoveSession(folder);return BinaryDeck(d.Path,ct);}
                    stream.Position=0;
                    using(var output=File.Create(copy)) {
                        var buffer=new byte[131072];int read;
                        while((read=stream.Read(buffer,0,buffer.Length))>0) {
                            ct.ThrowIfCancellationRequested();
                            output.Write(buffer,0,read);
                        }
                    }
                }
                string hash;
                using(var input=File.OpenRead(copy)) hash=Util.Hash(input,ct);
                step(2,"正在转换旧版文稿");
                var start=new System.Diagnostics.ProcessStartInfo(System.Reflection.Assembly.GetExecutingAssembly().Location,
                    "--stage "+Path.GetFileName(folder)+" "+hash+" convert "+engine){
                    UseShellExecute=false,RedirectStandardOutput=true,CreateNoWindow=true};
                using(var child=System.Diagnostics.Process.Start(start)) {
                    child.BeginOutputReadLine();
                    var timer=System.Diagnostics.Stopwatch.StartNew();
                    while(!child.WaitForExit(200)) {
                        if(!ct.IsCancellationRequested && timer.Elapsed.TotalSeconds<90) continue;
                        File.WriteAllText(Path.Combine(folder,"stop"),"");
                        if(!child.WaitForExit(5000)){child.Kill();child.WaitForExit();}
                        ct.ThrowIfCancellationRequested();
                        throw new InvalidDataException("旧版文稿转换超时。");
                    }
                    if(child.ExitCode!=0) throw new InvalidDataException("旧版转换失败，请关闭放映或手动另存为 .pptx。");
                }
                var origInfo=new FileInfo(d.Path);
                long origLen=origInfo.Length, origMod=origInfo.LastWriteTimeUtc.Ticks;
                bool origLocked=Package.Marked(d.Path);
                var result=new Scanner(ct){engine=engine,sourcePath=d.Path}.Read(Path.Combine(folder,"converted.pptx"),step);
                result.OriginalPath=d.Path;result.Name=d.Name;result.OriginalHash=hash;
                result.OriginalSize=origLen;result.OriginalModified=origMod;
                result.ConversionFolder=folder;result.ConvertedPath=result.Path;
                if(origLocked && !result.Locked) {
                    result.Locked=true;
                    result.Issue(0,Level.Caution,"安全","文件带有网络来源锁定标记",
                        "检测到 Zone.Identifier 下载标记。现场直接双击原稿可能卡在 Office「受保护的视图」。",
                        "可在本软件点击「解除锁定」，或使用「打包到 U 盘」自动输出无锁放映副本。");
                }
                result.Issue(0,Level.Note,"兼容","旧版 .ppt 已通过沙箱转换为 .pptx 预检","原稿 SHA-256 "+hash,"建议在现场优先使用打包目录中转换好的 .pptx 副本放映，兼容度更高。");
                return result;
            } catch {Util.RemoveSession(folder);throw;}
#endif
        }
        private Deck Read(string path,Action<int,string> step) {
            d.Path=Path.GetFullPath(path); d.Name=Path.GetFileName(d.Path);
            string ext=Path.GetExtension(d.Path).ToLowerInvariant();
            d.OriginalPath=sourcePath??d.Path;
            if(!Supports(ext)) throw new InvalidDataException("支持 .pptx、.ppsx、.pptm、.ppsm、.ppt 和 .pps。请用 PowerPoint 打开原文件，另存为 .pptx。");
#if !CROSS_PLATFORM
            if(d.Path.StartsWith(@"\\") || new DriveInfo(Path.GetPathRoot(d.Path)).DriveType==DriveType.Network)
                throw new InvalidDataException("请先将文稿复制到本地磁盘再检查。");
#endif
            step(1,"读取本地文稿");
            ct.ThrowIfCancellationRequested();
            if(ext==".ppt" || ext==".pps") return Legacy(step);
            if(ext==".pptm" || ext==".ppsm") Package.Warn(d,"macro");
            using (var f=new FileStream(d.Path, FileMode.Open,FileAccess.Read,FileShare.Read)) {
                d.Size=f.Length; d.OriginalSize=f.Length;
                d.Modified=File.GetLastWriteTimeUtc(d.Path).Ticks; d.OriginalModified=d.Modified;
                if (f.Length==0) throw new InvalidDataException("文件为空，请确认文稿已完整保存。");
                if(f.ReadByte()==208){
                    var ole=new Ole2(f);
                    string folder=Util.Session();
                    try {
                        string plain=Path.Combine(folder,"decrypted"+ext);
                        Crypto.Open(ole,password,plain,ct);
                        var result=new Scanner(ct){engine=engine,sourcePath=d.Path}.Read(plain,step);
                        result.OriginalPath=d.Path;result.Name=d.Name;result.OriginalHash=Util.Hash(f,ct);
                        result.OriginalSize=d.Size;result.OriginalModified=d.Modified;result.ConversionFolder=folder;
                        bool origLocked=Package.Marked(d.Path);
                        if(origLocked && !result.Locked) {
                            result.Locked=true;
                            result.Issue(0,Level.Caution,"安全","文件带有网络来源锁定标记",
                                "检测到 Zone.Identifier 下载标记。现场直接双击原稿可能卡在 Office「受保护的视图」。",
                                "可在本软件点击「解除锁定」，或使用「打包到 U 盘」自动输出无锁放映副本。");
                        }
                        result.Issue(0,Level.Note,"隐私","已解密临时副本","正式文稿保留加密","报告、备用媒体与预览未加密，请谨慎分享。");
                        return result;
                    } catch {Util.RemoveSession(folder);throw;}
                }
                f.Position=0;
                if(f.ReadByte()!=0x50 || f.ReadByte()!=0x4B) throw new InvalidDataException("无法读取文稿。可能设置了打开密码、格式不符或文件受损，请另存为未加密的 .pptx。");
                if (Package.Marked(d.Path)) {
                    d.Locked=true;
                    d.Issue(0,Level.Caution,"安全","文件带有网络来源锁定标记",
                        "检测到 Zone.Identifier 下载标记。现场直接双击打开可能卡在 Office「受保护的视图」，导致按 F5 无反应或媒体无法点击。",
                        "可在本软件点击「解除锁定」，或使用「打包到 U 盘」自动输出无锁放映副本。");
                }
                d.Digest=Util.Hash(f,ct); ct.ThrowIfCancellationRequested();
                step(8,"核对幻灯片与资源关系");
                ZipArchive archive;
                try {archive=new ZipArchive(f,ZipArchiveMode.Read,true);}
                catch(InvalidDataException) {throw new InvalidDataException("文稿包不完整或损坏，请重新复制文件或在 PowerPoint 中修复。");}
                using (archive) {
                    pkg=new Package(d,archive,ct);
                    if(pkg.Entries.Keys.Any(x=>x.EndsWith(".swf",StringComparison.OrdinalIgnoreCase))) Flash(0);
                    main=pkg.Related("","officeDocument");
                    if(main=="") throw new InvalidDataException("文稿缺少主文件。请重新另存为 PowerPoint 演示文稿。");
                    XDocument doc=pkg.Xml(main);
                    if(doc.Root.Name.LocalName!="presentation") throw new InvalidDataException("文件内部格式不是 PowerPoint 演示文稿。");
                    var size=One(doc,"sldSz");
                    double w=Util.Num(A(size,"cx")),h=Util.Num(A(size,"cy"));
                    slideWidth=w; slideHeight=h;
                    d.Aspect=h<=0?"未知比例":Math.Abs(w/h-16d/9)<.01?"16:9":Math.Abs(w/h-4d/3)<.01?"4:3":(w/h).ToString("0.##")+":1";
                    if(d.Aspect=="4:3") d.Issue(0,Level.Note,"放映","传统 4:3 画面比例","在主流 16:9 投影仪或大屏上放映时左右两侧会留有黑边。","请提前核对现场大屏比例，避免控台强行拉伸画面变形。");
                    ShowProps();
                    ReadEmbedded(doc);
                    var list=One(doc,"sldIdLst");
                    var ordered=All(list,"sldId").ToList();
                    if(ordered.Count==0) throw new InvalidDataException("文稿没有可检查的幻灯片。");
                    if(ordered.Count>3000) throw new InvalidDataException("文稿超过 3,000 页，请分段检查。");
                    var visited=new HashSet<string>();
                    foreach (var item in ordered) {
                        ct.ThrowIfCancellationRequested();
                        int n=d.Slides.Count+1;
                        step(12+(int)(80d*(n-1)/ordered.Count),"检查第 "+n+" / "+ordered.Count+" 页");
                        Slide s=new Slide {Number=n,Title="第 "+n+" 页",Transition="单击换页"};
                        d.Slides.Add(s);
                        Rel r;
                        if(!pkg.Links(main).TryGetValue(Package.Rid(item),out r) || r.External || !pkg.Has(r.Part) ||
                            r.Type!="slide" || !visited.Add(r.Part)) {
                            d.Issue(n,Level.Error,"文稿","幻灯片缺失或重复","演示顺序指向了不存在或重复的幻灯片。","请从备份恢复本页，或另存修复后的文稿。");
                            d.Block("幻灯片结构不完整，不能安全彩排。");continue;
                        }
                        try {ScanSlide(r.Part,s);}
                        catch(System.Xml.XmlException) {
                            d.Issue(n,Level.Error,"文稿","页面数据无法解析","幻灯片或引用的 XML 数据损坏。","请尝试 PowerPoint 的打开并修复功能。");
                            d.Block("页面数据损坏，不能安全彩排。");
                        }
                    }
                    if(d.Visible==0) {
                        d.Issue(0,Level.Error,"放映","所有幻灯片均已隐藏","没有可供正常放映的页面。","请取消至少一页的隐藏状态。");
                        d.Block("没有可放映的页面。");
                    }
                    step(95,"与本机字体核对");
                    FinalFonts();
                    foreach(var pair in inherited)
                        d.Issue(0,Level.Caution,"放映",pair.Key,Lang.T("页码 ","Slides ")+String.Join(", ",pair.Value),"母版/版式继承，普通编辑视图不可见");
                    if(d.BlockReason!="") d.Issue(0,Level.Caution,"彩排","仅可进行文稿检查",d.BlockReason,"问题处理后，请用新副本重新检查。");
                }
            }
            ct.ThrowIfCancellationRequested(); step(100,"检查完成"); return d;
        }

        void ShowProps() {
            string extProps=pkg.Related("","extended-properties");
            if(extProps=="" && pkg.Has("docProps/app.xml")) extProps="docProps/app.xml";
            if(extProps!="") {
                try {
                    var appNode=One(pkg.Xml(extProps),"Application");
                    string creator=appNode==null?"":appNode.Value.Trim();
                    if(new[]{"Keynote","LibreOffice","Google Slides"}.Any(x=>creator.IndexOf(x,StringComparison.OrdinalIgnoreCase)>=0))
                        d.Issue(0,Level.Note,"兼容","跨软件排版需核对",Util.Trim(creator,60),"核对换行、动画和图片。");
                    if(creator.IndexOf("WPS",StringComparison.OrdinalIgnoreCase)>=0 || creator.IndexOf("Kingsoft",StringComparison.OrdinalIgnoreCase)>=0)
                        d.Issue(0,Level.Note,"兼容","文稿曾由 WPS 保存",Util.Trim(creator,60)+" · 跨软件打开可能出现文本框换行或间距差异。","建议结合彩排导出的逐页预览核对标题、多行文本和艺术字排版。");
                } catch {}
            }
            string props=pkg.Related(main,"presProps");
            if(props=="") return;
            var show=One(pkg.Xml(props),"showPr");
            if(show==null) return;
            useTimings=!Util.No(A(show,"useTimings"));
            if(Util.Yes(A(show,"loop"))) d.Issue(0,Level.Caution,"放映","开启循环放映","演示结束后可能重新播放。","检查「设置幻灯片放映」中的循环选项。");
            if(One(show,"kiosk")!=null) d.Issue(0,Level.Caution,"放映","展台放映模式","普通翻页键可能不可用。","如需手动控制，请改为演讲者放映模式。");
            if(One(show,"sldRg")!=null || One(show,"custShow")!=null)
                d.Issue(0,Level.Caution,"放映","已设定自定义放映范围","实际放映可能只包含部分页面，彩排会按文件页序检查所有可见页。","核实「设置幻灯片放映」里的范围。");
            if(Util.No(A(show,"showNarration"))) d.Issue(0,Level.Note,"放映","旁白已关闭","放映设置不播放旁白。","如果需要旁白，请在放映选项中启用。");
        }

        readonly Dictionary<string,List<int>> inherited=new Dictionary<string,List<int>>();
        void Inherit(string part,Slide slide) {
            if(part=="")return;
            var xml=pkg.Xml(part);
            bool sound=All(xml,"sndAc").Any(x=>One(x,"stSnd")!=null);
            d.HasTransitionSound|=sound;
            if(slide.Hidden)return;
            Action<string> add=title=>{
                if(!inherited.ContainsKey(title)) inherited[title]=new List<int>();
                var pages=inherited[title];
                if(pages.Count==0 || pages.Last()!=slide.Number) pages.Add(slide.Number);
            };
            if(sound)add("继承转场声音");
            if(All(xml,"transition").Any(x=>A(x,"advTm")!=""))add("继承自动换页");
            if(All(One(xml,"timing"),"cTn").Any(x=>A(x,"repeatCount")=="indefinite" || new[]{"clickEffect","withEffect","afterEffect"}.Contains(A(x,"nodeType"))))add("继承动画");
        }
        void ScanSlide(string part,Slide s) {
            XDocument doc=pkg.Xml(part);
            if(doc.Root.Name.LocalName!="sld") throw new System.Xml.XmlException();
            s.Hidden=Util.No(A(doc.Root,"show"));
            var c=One(doc,"cSld");
            string name=A(c,"name");
            if(String.IsNullOrWhiteSpace(name)) {
                var shapes=All(c,"sp").OrderByDescending(sh=>new[]{"title","ctrTitle"}.Contains(A(One(sh,"ph"),"type")));
                name=shapes.Select(sh=>String.Concat(All(One(sh,"p"),"t").Select(t=>t.Value))).FirstOrDefault(x=>!String.IsNullOrWhiteSpace(x));
            }
            if(!String.IsNullOrWhiteSpace(name)) s.Title=Util.Trim(name,78);
            int n=s.Number;
            if(s.Hidden) d.Issue(n,Level.Note,"放映","隐藏幻灯片",s.Title,"正常放映和本次彩排会跳过本页。如为正式节目，请取消隐藏。");
            s.Clicks=All(doc,"cTn").Count(x=>A(x,"nodeType")=="clickEffect");
            var transition=All(doc,"transition").OrderByDescending(t=>t.Attribute("advTm")!=null).FirstOrDefault();
            int delay=Util.Num(A(transition,"advTm"),-1);
            bool clickable=!Util.No(A(transition,"advClick"));
            if (delay>=0) {
                var seconds=(delay/1000d).ToString("0.###")+" 秒";
                s.Transition=useTimings?seconds+" 自动换页":seconds+" 计时已停用";
                d.Issue(n,useTimings&&!s.Hidden?Level.Caution:Level.Note,"计时",useTimings?"设置了自动换页":"保留了换页计时",
                    seconds+" 后换页"+(useTimings?"。":"，当前未启用计时。"),"如需人工控场，请在「切换」选项卡取消自动换片。");
            }
            if(!clickable) {
                s.Transition+=" · 禁止单击";
                d.Issue(n,Level.Note,"计时","本页关闭鼠标单击换页","点击背景不能切到下一页。","请测试翻页器或键盘方向键。");
            }
            if(One(doc,"sndAc")!=null) {
                bool activeSnd=One(doc,"stSnd")!=null;
                if(activeSnd) d.HasTransitionSound=true;
                d.Issue(n,activeSnd?Level.Caution:Level.Note,"声音","检测到切换声音设置",
                    activeSnd?"本页含翻页转场声效（自动彩排将在临时副本中自动剥离该声效以保持静音）。":"转场声效独立于音视频对象。",
                    "请在现场确认音效音量；若为模板自带杂音，请在「切换 → 声音」改为无声音。");
            }
            if(All(doc,"hlinkClick").Concat(All(doc,"hlinkHover")).Any(x=>A(x,"action").StartsWith("ppaction://program",StringComparison.OrdinalIgnoreCase) ||
                  A(x,"action").StartsWith("ppaction://macro",StringComparison.OrdinalIgnoreCase)))
                d.Issue(n,Level.Caution,"动作","含启动程序或宏的动作","彩排副本将移除该动作","核对原稿的点击行为。");
            if(All(doc,"oleObj").Any()) Package.Warn(d,"oleObject");
            var links=pkg.Links(part);
            var seen=new HashSet<string>();
            foreach (var image in All(doc,"blip").Concat(All(doc,"svgBlip"))) {
                if(image.Ancestors().Any(t=>t.Name.LocalName=="Fallback")) continue;
                if(image.Name.LocalName=="svgBlip") {
                    Rel fallback;
                    var outer=image.Ancestors().FirstOrDefault(x=>x.Name.LocalName=="blip");
                    if(!links.TryGetValue(outer==null?"":Package.Rid(outer),out fallback)||fallback.External||!pkg.Has(fallback.Part)||ImageType(fallback.Part)!="bitmap")
                        d.Issue(n,Level.Note,"图片","纯 SVG 图像缺少兼容位图后备","SVG","旧版 Office 请补充 PNG 后备图。");
                }
                foreach(var attr in image.Attributes().Where(a=>a.Name.LocalName=="embed" || a.Name.LocalName=="link")) {
                    string id=attr.Value;
                    if(id=="" || !seen.Add(id)) continue;
                    s.Pictures++;
                    Rel r;
                    if(!links.TryGetValue(id,out r) || (!r.External && !pkg.Entries.ContainsKey(r.Part))) {
                        d.Issue(n,Level.Error,"图片","图片资源缺失",id+" 未指向可用图片。","重新插入原图，必要时重设视频封面。");
                        d.Block("文稿缺少内部图片。请修复后再彩排。");
                    } else if(r.External) Linked(n,"图片",r,null);
                    else Picture(n,r.Part);
                }
            }
            foreach(var link in links.Values.Where(x=>x.External && x.Type=="hyperlink")) {
                if(link.Target.StartsWith("http:",StringComparison.OrdinalIgnoreCase) || link.Target.StartsWith("https:",StringComparison.OrdinalIgnoreCase) ||
                   link.Target.StartsWith("mailto:",StringComparison.OrdinalIgnoreCase)) {
                    d.Issue(n,Level.Note,"链接","含外部超链接","已记录链接，未访问外部目标。","如需联网演示，请提前准备离线备份。");
                } else Linked(n,"超链接",link,null);
            }
            ScanMedia(s,doc,links);
            ScanFonts(s,part,doc);
            foreach(string child in pkg.Links(part).Values.Where(x=>!x.External && (x.Type=="chart" || x.Type=="diagramData") && pkg.Has(x.Part)).Select(x=>x.Part).Distinct().Take(128)) {
                ct.ThrowIfCancellationRequested();
                ScanFonts(s,part,pkg.Xml(child));
            }
            string layoutPart=pkg.Related(part,"slideLayout");
            if(layoutPart!="") {
                Inherit(layoutPart,s);
                Inherit(pkg.Related(layoutPart,"slideMaster"),s);
            }
            ScanNotes(part,s);
        }
        void ScanNotes(string slidePart,Slide s) {
            string notesPart=pkg.Related(slidePart,"notesSlide");
            if(notesPart=="") return;
            try {
                var ndoc=pkg.Xml(notesPart);
                var lines=All(ndoc,"sp").Where(sp=>{
                    string ph=A(One(sp,"ph"),"type");
                    return ph!="sldNum" && ph!="hdr" && ph!="ftr" && ph!="dt";
                }).SelectMany(sp=>All(sp,"p").Select(p=>String.Concat(All(p,"t").Select(t=>t.Value)).Trim()))
                  .Where(t=>t.Length>0).ToArray();
                if(lines.Length>0) s.Notes=Util.Trim(String.Join(" / ",lines),220);
            } catch {}
        }
        static bool IsOffCanvas(XElement holder,double sw,double sh) {
            if(sw<=0 || sh<=0 || holder.Parent==null || holder.Parent.Name.LocalName!="spTree") return false;
            var xfrm=One(One(holder,"spPr"),"xfrm");
            var off=One(xfrm,"off"); var ext=One(xfrm,"ext");
            if(off==null || ext==null) return false;
            long x,y,cx,cy;
            if(!Int64.TryParse(A(off,"x"),out x) || !Int64.TryParse(A(off,"y"),out y) ||
               !Int64.TryParse(A(ext,"cx"),out cx) || !Int64.TryParse(A(ext,"cy"),out cy)) return false;
            return cx>=0 && cy>=0 && (x+cx<=0 || y+cy<=0 || x>=sw || y>=sh);
        }
        void Linked(int n,string type,Rel rel,Media media) {
            string resolved=Package.LocalPath(d.OriginalPath??d.Path,rel.Target);
            bool absent=resolved!=null && !File.Exists(resolved);
            if(media!=null) {media.Linked=true;media.Link=rel.Target;media.Missing=absent;}
            d.Issue(n,absent?Level.Error:Level.Caution,type,absent?type+"链接失效":type+"依赖外部文件",
                 (resolved==null?"未访问外部或受限路径":absent?"本机找不到链接文件":"本机有此文件，换机可能丢失")+" · "+Util.Trim(PathLabel(rel.Target),95),
                 "请将资源随文稿一同复制，或使用「插入」将文件嵌入文稿。");
        }
        static string PathLabel(string path) {return path.Split('?','#')[0].Replace('\\','/').Split('/').Last();}
        void ScanMedia(Slide s,XDocument doc,Dictionary<string,Rel> links) {
            var used=new HashSet<string>();
            foreach (var e in doc.Descendants().Where(x=>new[]{"videoFile","audioFile","wavAudioFile","media","quickTimeFile"}.Contains(x.Name.LocalName))) {
                var holder=e.Ancestors().FirstOrDefault(t=>new[]{"pic","sp","graphicFrame","cxnSp","contentPart"}.Contains(t.Name.LocalName));
                string id=Package.Rid(e);
                if(holder==null || id=="") continue;
                var nv=One(holder,"cNvPr"); int shape=Util.Num(A(nv,"id"));
                if (!used.Add(shape>0?shape.ToString():id)) continue;
                if (++mediaCount>5000) throw new InvalidDataException("媒体对象超过 5,000 个，请拆分文稿。");
                ct.ThrowIfCancellationRequested();
                var rids=holder.Descendants().Where(x=>new[]{"videoFile","audioFile","wavAudioFile","media","quickTimeFile"}.Contains(x.Name.LocalName))
                    .Select(Package.Rid).Where(links.ContainsKey).Select(k=>links[k]).ToList();
                Rel r=rids.OrderByDescending(link=>!link.External && pkg.Has(link.Part)).ThenByDescending(link=>link.Type=="media").FirstOrDefault();
                string title=Util.Trim(A(nv,"name"),90);
                bool video=One(holder,"videoFile")!=null || One(holder,"quickTimeFile")!=null || rids.Any(v=>v.Type=="video");
                int n=s.Number;
                var m=new Media { Page=n,Shape=shape,Name=title==""?"媒体 "+shape:title,Kind=video?"视频":"音频",Hidden=s.Hidden};
                s.Assets.Add(m);
                bool offCanvas=IsOffCanvas(holder,slideWidth,slideHeight);
                bool hideIcon=false,loopPlay=false,autoStart=false;
                bool inMainSeq=All(doc,"cTn").Where(x=>A(x,"nodeType")=="mainSeq")
                    .SelectMany(seq=>All(seq,"spTgt")).Any(t=>A(t,"spid")==shape.ToString());
                foreach(var mn in All(doc,"cMediaNode").Where(a=>A(One(a,"spTgt"),"spid")==shape.ToString())) {
                    if(Util.No(A(mn,"showWhenStopped"))) hideIcon=true;
                    string volRaw=A(mn,"vol");
                    int volNum;
                    if(Util.Yes(A(mn,"mute")) || volRaw=="0") {
                        m.Muted=true;
                        d.Issue(n,Level.Caution,"声音","媒体已静音",m.Name+" 的音量为零或已静音。","需要声音时，请检查「播放 → 音量」。");
                    } else if(Int32.TryParse(volRaw,out volNum) && volNum>0 && volNum<20000) {
                        d.Issue(n,Level.Caution,"声音","媒体音量过低",m.Name+" 预设音量仅 "+Math.Max(1,volNum/1000)+"%。","现场扩声可能听不清，请检查「播放 → 音量」。");
                    }
                    if(Util.Num(A(mn,"numSld"))>1) d.Issue(n,Level.Caution,"声音","媒体可能跨页播放",m.Name+" · 持续 "+A(mn,"numSld")+" 页","留意下一节目开始时是否仍有背景音乐。");
                    var ctn=One(mn,"cTn");
                    if(A(ctn,"repeatCount")=="indefinite") loopPlay=true;
                    var st=One(ctn,"stCondLst");
                    if(st!=null && st.Elements().Any(c=>c.Name.LocalName=="cond" && A(c,"delay")!="" && A(c,"delay")!="indefinite"))
                        autoStart=true;
                }
                m.Trigger=autoStart?"自动":inMainSeq?"按序":"点击";
                if(loopPlay) d.Issue(n,Level.Note,"播放","媒体开启循环播放",m.Name+" 设为循环播放直至停止。","如非背景氛围音视频，请确认翻页前不会重复播放。");
                if((offCanvas || hideIcon) && !autoStart && !inMainSeq && !s.Hidden)
                    d.Issue(n,Level.Caution,"播放","媒体不可见且可能无法点击触发",
                        m.Name+(offCanvas?" 位于幻灯片画布之外":" 设为放映时隐藏")+"，且未配置自动开始或空格触发序列。",
                        "放映画面中看不到该对象，鼠标无法点击播放。请改为「自动」开始或移回画面内。");
                if(r!=null && r.External) {Linked(n,m.Kind,r,m);continue;}
                if(r==null || !pkg.Has(r.Part)) {
                    m.Missing=true;
                    d.Issue(n,Level.Error,"媒体",m.Kind+"文件缺失或为空",m.Name+" · "+id,"删除损坏的对象，并将原始媒体重新插入。");
                    d.Block("缺少嵌入的音视频文件，请先修复。");continue;
                }
                m.Part=r.Part;
                var entry=pkg.Entries[m.Part];m.Size=entry.Length;
                MediaProbe p;
                if(!probes.TryGetValue(m.Part,out p)) {p=MediaProbe.Inspect(entry,ct);probes.Add(m.Part,p);}
                if(p.Unsupported) d.Issue(m.Page,Level.Error,"媒体","H.264 编码规格过高（10-bit 或 4:2:2/4:4:4），PowerPoint 无法播放",p.Format,"请转为 8-bit 4:2:0 H.264 (Baseline/Main/High)。");
                if(p.Format=="SWF (Flash)") Flash(m.Page);
                if(p.Extension=="mov"||p.Video=="ProRes"||p.Video=="QT RLE"||m.Part.EndsWith(".mov",StringComparison.OrdinalIgnoreCase))
                    d.Issue(m.Page,Level.Caution,"媒体","Mac 视频在 Windows PowerPoint 中可能黑屏",p.Format,"现场机可能缺少解码器，请转码为 H.264 MP4。");
                m.Format=p.Format;m.Seconds=p.Duration;m.Width=p.Width;m.Height=p.Height;
                string ext=m.Part.Split('.').Last().ToLowerInvariant();
                m.Exportable=p.Known && !p.Broken && new[]{"mp4","m4a","mov","m4v","mp3","wav","aac","avi","mpg","wmv","wma","webm","mkv","ogg","flac","mid"}.Contains(ext);
                string info=m.Name+" · "+p.Format;
                if(p.TextMasquerade) {
                    d.Issue(n,Level.Error,"媒体","媒体文件实为网页或文本",m.Name+" 的实际内容是网页/文本而非音视频（常见于素材未成功下载）。","请用播放器检查原始素材文件，重新下载后替换。");
                    d.Block("媒体文件并非有效音视频，请先替换。");
                } else if(p.Broken) {
                    d.Issue(n,Level.Error,"媒体","媒体容器不完整",m.Name+" 的文件结构异常或已截断。","从原始素材重新导出并替换。");
                    d.Block("媒体文件结构受损，请先替换。");
                } else if(!p.Known || (p.Iso&&!p.Inspectable)) {
                    d.Issue(n,Level.Caution,"媒体","未识别媒体编码",m.Name+" · "+ext.ToUpperInvariant(),"请在现场电脑上试播，必要时重新编码。");
                } else {
                    if(p.Iso && !new[]{"mp4","m4v","m4a","mov","3gp","m4b"}.Contains(ext))
                        d.Issue(n,Level.Caution,"媒体","扩展名与容器不符",info+" · ."+ext,"请从源文件重新导出，不要只改扩展名。");
                    if(p.VideoTrack && !video) d.Issue(n,Level.Caution,"媒体","音频文件含视频轨道",info,"仅需音频时请导出为 M4A 或 MP3 再插入。");
                    if(video && p.Iso && p.Video!="" && p.Video!="H.264" || video && !p.Iso || p.Video=="HEVC" || p.Audio=="AC-3" || p.Audio=="E-AC-3")
                        d.Issue(n,Level.Caution,"媒体","存在跨机解码风险",info,"建议转码为 H.264 视频与 AAC 音频的 MP4 后重新插入。");
                    double mbps=p.Duration>=0.5?m.Size*8.0/(p.Duration*1000000.0):0;
                    if(video && (p.Width>2560 || p.Height>1440 || (p.Duration>=2 && mbps>35)))
                        d.Issue(n,Level.Caution,"媒体","超清或高码率视频易掉帧卡顿",
                            info+(m.Resolution!=""?" · "+m.Resolution:"")+(mbps>=1?" · 约 "+mbps.ToString("0.#")+" Mbps":""),
                            "普通办公笔记本外接投影时易卡顿或音画不同步，建议压制为 1920×1080 H.264（8–15 Mbps）。");
                    if(video && p.Iso && p.VideoTrack && !p.AudioTrack)
                        d.Issue(n,Level.Note,"声音","视频没有音轨",info,"如果是无声背景，可忽略。需要声音时请核实源文件。");
                    if(video && p.Iso && !p.VideoTrack && p.AudioTrack)
                        d.Issue(n,Level.Caution,"媒体","视频对象只有音轨",info,"请确认需要播放的内容，必要时改用音频对象。");
                }
            }
        }
    }
}
