using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading;
using System.Text;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace Sentinel {
    internal static partial class Verify {
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern SafeFileHandle CreateFileW(string lpFileName,uint dwDesiredAccess,uint dwShareMode,IntPtr lpSecurityAttributes,uint dwCreationDisposition,uint dwFlagsAndAttributes,IntPtr hTemplateFile);
        static void WriteAds(string path,string content) {
            using(var h=CreateFileW(path,0x40000000u,0,IntPtr.Zero,2,0x80,IntPtr.Zero)) {
                if(h.IsInvalid) return;
                using(var fs=new FileStream(h,FileAccess.Write)) {
                    byte[] bytes=Encoding.ASCII.GetBytes(content);
                    fs.Write(bytes,0,bytes.Length);
                }
            }
        }
        static Deck TestFile(string name) {return Scanner.Check("qa/"+name+".pptx",CancellationToken.None);}
        static void Reject(string name) {
            try {TestFile(name);Expect(false,name+" should be rejected");}
            catch (Exception e) {Expect(e is InvalidDataException || e is System.Xml.XmlException,name+" rejected");}
        }
        static void StandardFixture(){
            var payload=File.ReadAllBytes("qa/payload.zip");
            byte[] salt=Enumerable.Range(1,16).Select(n=>(byte)n).ToArray();
            using(var hash=System.Security.Cryptography.SHA1.Create())
            using(var aes=new System.Security.Cryptography.AesManaged())
            using(var writer=new BinaryWriter(File.OpenWrite("qa/standard.pptx"))){
                var v=hash.ComputeHash(salt.Concat(Encoding.Unicode.GetBytes("FixtureOnly")).ToArray());
                for(int i=0;i<50000;i++)v=hash.ComputeHash(BitConverter.GetBytes(i).Concat(v).ToArray());
                v=hash.ComputeHash(v.Concat(new byte[4]).ToArray());
                var pad=Enumerable.Repeat((byte)54,64).ToArray();
                for(int i=0;i<20;i++)pad[i]^=v[i];
                aes.Key=hash.ComputeHash(pad).Take(16).ToArray();
                aes.Mode=System.Security.Cryptography.CipherMode.ECB;
                aes.Padding=System.Security.Cryptography.PaddingMode.Zeros;
                Func<byte[],byte[]> encrypt=data=>{using(var enc=aes.CreateEncryptor())return enc.TransformFinalBlock(data,0,data.Length);};
                writer.BaseStream.Position=1536;
                foreach(int value in new[]{0x20004,36,32,36,0,0x660e,0x8004,128,24,0,0,16})writer.Write(value);
                writer.Write(salt);writer.Write(encrypt(salt));writer.Write(20);writer.Write(encrypt(hash.ComputeHash(salt)));
                writer.BaseStream.Position=1536+4096;
                writer.Write((long)payload.Length);writer.Write(encrypt(payload));
            }
        }
        static int Regression() {
            StandardFixture();
            var binary=Scanner.BinaryDeck("qa/binary.pps",CancellationToken.None);
            Expect(binary.Slides.Count==1&&binary.Slides[0].Notes.Contains("plain")&&binary.Errors>0&&binary.Issues.Any(x=>x.Group=="外链")&&binary.Issues.Any(x=>x.Group=="链接")&&binary.Issues.Any(x=>x.Evidence=="NoSuchFont"),"binary records and fonts");
            try{Scanner.Check("qa/standard.pptx",CancellationToken.None,null,"auto","wrong");Expect(false,"Standard password");}
            catch(PasswordRequiredException ex){Expect(ex.Message.Contains("错误"),"Standard rejects wrong password");}
            var standard=Scanner.Check("qa/standard.pptx",CancellationToken.None,null,"auto","FixtureOnly");
            try{Expect(standard.Slides.Count==6,"Standard AES opened");}finally{standard.Clean();}
            Expect(VenueEnv.Status(true).Length>0,"venue host probe");
            var linked=Scanner.Check("qa/local.pptm",CancellationToken.None);
            Expect(linked.BlockReason==""&&linked.Issues.Any(x=>x.Title.Contains("OLE"))&&linked.Issues.Any(x=>x.Title.Contains("宏的动作"))&&linked.Issues.Any(x=>x.Title.Contains("ActiveX")),"local links and active objects");
            Expect(TestFile("remote").BlockReason!="","remote still blocked");
            string folder=Util.Session();
            try{
                string clone=Path.Combine(folder,"stage.pptx");
                File.Copy(linked.Path,clone);
                Runner.SanitizeStageClone(linked,clone,CancellationToken.None);
                var cleanClone=Scanner.Check(clone,CancellationToken.None);
                Expect(cleanClone.Media.All(x=>!x.Linked)&&cleanClone.BlockReason==""&&!cleanClone.Issues.Any(i=>i.Title.Contains("宏")||i.Title.Contains("OLE")||i.Title.Contains("ActiveX")),"clean offline stage clone");
                using(var originalFile=File.OpenRead(linked.Path))linked.Verify(originalFile);
            }finally{Util.RemoveSession(folder);}
            var sample=Scanner.Check("assets/Sample.pptx",CancellationToken.None);
            Expect(sample.Errors==0 && sample.Warnings==1 && sample.BlockReason=="" && sample.Notes==1,"one timing warning and hidden note");
            Expect(sample.Media.Count==2&&sample.Media[0].Kind=="视频"&&sample.Media[1].Kind=="音频","video/audio relationship pairs");
            Expect(sample.Slides.Count==6 && sample.Visible==5 && sample.Slides[4].Hidden,"hidden slide");
            Expect(sample.Media.All(m=>m.Exportable),"valid backup entries");
            Expect(Math.Abs(sample.Media[0].Seconds-3.5)<.02 && sample.Media[0].Format.Contains("H.264"),"MP4 metadata");
            Expect(sample.Media[0].Width==640 && sample.Media[0].Height==360 && sample.Media[0].Resolution=="640×360","MP4 pixel resolution");
            Expect(sample.Media[0].Trigger=="自动" && sample.Media[1].Trigger=="点击","media trigger mode detection");
            Expect(Math.Abs(sample.Media[1].Seconds-2.2)<.02,"WAV metadata");
            var reverse=TestFile("reversed");
            Expect(reverse.Media[0].Page==4 && reverse.Media[1].Page==5 && reverse.Slides[1].Hidden,"uses package order instead of filename");
            var risk=TestFile("risk");
            Expect(risk.Errors==1 && risk.Media[0].Linked && risk.Media[0].Missing && !risk.Media[0].Exportable,"broken external relationship");
            Expect(risk.Media[1].Muted,"muted media");
            Expect(risk.Issues.Any(i=>i.Evidence=="PPTSentinel_MissingFont" && i.Advice.Contains("涉及文字")),"font missing with sample text");
            Expect(risk.BlockReason!="" && Runner.Limits(risk)!="","linked deck stage refused");
            var r=Export.Report(risk);
            Expect(!r.Contains("<script>") && r.Contains("&lt;script&gt;") && !r.Contains(Environment.CurrentDirectory),"HTML values escaped and path omitted");
            Expect(TestFile("remote").Media[0].Linked && !TestFile("remote").Media[0].Missing,"network target not probed");
            Expect(Package.LocalPath(risk.Path,@"\\example.invalid\share\x.mp4")==null,"UNC file not probed");
            Expect(Package.LocalPath(risk.Path,"file://example.invalid/share/x.mp4")==null,"UNC URI not probed");
            Expect(Package.LocalPath(risk.Path,"https://example.invalid/")==null,"HTTP not probed");
            Expect(Package.LocalPath(risk.Path,"./risk.pptx")==risk.Path,"local relative files");
            Expect(Package.Resolve("ppt/slides/slide1.xml","../media/sample%20name.mp4")=="ppt/media/sample name.mp4","escaped parts");
            Expect(Package.Resolve("ppt/slides/slide1.xml","../../../media/a")=="","invalid package reference");
            var absent=TestFile("missing");
            Expect(absent.Media[0].Missing && absent.Errors==1 && absent.BlockReason!="","absent media");
            var truncated=TestFile("truncated");
            Expect(truncated.Errors>0 && !truncated.Media[0].Exportable,"truncated media");
            Expect(TestFile("unsafe").Issues.Any(x=>x.Title.Contains("宏")),"active content noted");
            Expect(TestFile("all-hidden").Visible==0 && TestFile("all-hidden").BlockReason!="","all hidden");
            Expect(TestFile("invalid-xml").BlockReason!="","malformed slide blocked");
            Expect(TestFile("short").Media[0].Seconds<.5 && TestFile("short").Issues.Any(f=>f.Title.Contains("音轨")),"short silent video");
            Expect(TestFile("no-risks").Issues.Count==0,"clean deck");
            Expect(TestFile("cross").Issues.Any(f=>f.Title.Contains("跨页")),"cross-page audio");
            Expect(TestFile("wrongext").Issues.Any(f=>f.Title.Contains("扩展名")),"wrong extension");
            Expect(TestFile("orphan-image").Issues.Any(i=>i.Group=="图片" && i.Level==Level.Error),"absent image");
            var transDeck=TestFile("transition");
            Expect(transDeck.HasTransitionSound && transDeck.BlockReason=="" && transDeck.Issues.Any(i=>i.Title.Contains("切换声音")),"transition sound detected and non-blocking via clean clone");
            Expect(TestFile("orphan-slide").Errors>0,"absent slide");
            Expect(TestFile("transition-click").Issues.Any(i=>i.Title.Contains("鼠标")),"click disabled");
            var mp3Deck=TestFile("mp3-cbr-id3");
            Expect(mp3Deck.Media[1].Format=="MP3" && Math.Abs(mp3Deck.Media[1].Seconds-2.5)<0.12,"CBR MP3 with >256KB ID3v2 duration");
            var hevcDeck=TestFile("hevc");
            Expect(hevcDeck.Media[0].Format.Contains("HEVC") && hevcDeck.Issues.Any(i=>i.Title.Contains("跨机解码风险")),"HEVC codec portability warning");
            Expect(TestFile("wps").Issues.Any(i=>i.Group=="兼容" && i.Title.Contains("WPS")),"WPS creator layout note");
            var uhd=TestFile("uhd-4k");
            Expect(uhd.Media[0].Resolution=="3840×2160" && uhd.Issues.Any(i=>i.Title.Contains("超清或高码率")),"4K UHD playback stutter warning");
            Expect(TestFile("offscreen-audio").Issues.Any(i=>i.Title.Contains("不可见且可能无法点击")),"off-canvas unclickable audio warning");
            var fakeWeb=TestFile("html-fake-video");
            Expect(fakeWeb.Errors>0 && fakeWeb.Issues.Any(i=>i.Title.Contains("网页或文本")),"HTML masquerading as MP4 detected");
            var lowLoop=TestFile("lowvol-loop");
            Expect(lowLoop.Issues.Any(i=>i.Title.Contains("音量过低")) && lowLoop.Issues.Any(i=>i.Title.Contains("循环播放")),"low volume (<20%) and loop warnings");
            var noted=TestFile("with-notes");
            Expect(noted.Slides[1].Notes.Contains("灯光渐暗") && Export.Report(noted).Contains("灯光渐暗"),"speaker notes in cue sheet");
            string motwFile=Path.GetFullPath("qa/motw.pptx");
            File.Copy(sample.Path,motwFile,true);
            WriteAds(motwFile+":Zone.Identifier","[ZoneTransfer]\r\nZoneId=3\r\n");
            if(Package.Marked(motwFile)) {
                var motwDeck=Scanner.Check(motwFile,CancellationToken.None);
                Expect(motwDeck.Locked && motwDeck.BlockReason=="" && motwDeck.Issues.Any(i=>i.Title.Contains("网络来源锁定")),"Zone.Identifier warns without blocking stage");
                Expect(Package.Unblock(motwFile) && !Package.Marked(motwFile),"Zone.Identifier safely unblocked");
                using(var mf=File.OpenRead(motwFile)) Expect(Util.Hash(mf)==sample.Digest,"unblocking preserved exact SHA-256");
            }
            Expect(TestFile("multipart").Slides.Count==123,"123 slides");
            Expect(Scanner.Check("qa/sample.ppsx",CancellationToken.None).Media.Count==2,"PPSX package");
            Reject("invalid-package"); Reject("broken");Reject("empty");Reject("broken-main");
            try {Scanner.Check("qa/no.ppt",CancellationToken.None);Expect(false,"legacy");}catch(InvalidDataException){Expect(true,"legacy explicitly refused");}
            var canceled=new CancellationToken(true);
            try {Scanner.Check("qa/risk.pptx",canceled);Expect(false,"scan cancel");}catch(OperationCanceledException){Expect(true,"scan cancel");}
            string output="qa/backup.zip";
            Export.Save(sample,output,true,CancellationToken.None,(a,b)=>{});
            using (var z=ZipFile.OpenRead(output)) {
                Expect(z.Entries.Count==3 && z.Entries.Count(x=>x.FullName.StartsWith("媒体/"))==2,"report and two assets");
                Expect(z.Entries.Any(x=>x.FullName.Contains("开场动画")) && z.Entries.Any(x=>x.FullName.Contains("现场提示音")),"readable backup asset names");
                using(var original=ZipFile.OpenRead(sample.Path)) {
                    foreach(var m in sample.Media) {
                        var part=z.Entries.First(x=>x.FullName.Contains(m.Kind));
                        using(var s=part.Open()) using(var src=original.GetEntry(m.Part).Open())
                        using(var l=new MemoryStream()) using(var h=new MemoryStream()) {
                            src.CopyTo(l);s.CopyTo(h);Expect(Util.Hash(l)==Util.Hash(h),"byte-identical media "+m.Kind);
                        }
                    }
                }
            }
            try{Export.Save(sample,output,true,canceled,(a,b)=>{});Expect(false,"zip cancel");}catch(OperationCanceledException){Expect(true,"zip cancel");}
            using(var z=ZipFile.OpenRead(output))Expect(z.Entries.Count==3,"cancel preserved prior archive");
            File.Copy("qa/risk.pptx","qa/swap.pptx",true);
            var swapped=TestFile("swap");
            File.Copy(sample.Path,"qa/swap.pptx",true);
            Expect(swapped.Changed(),"source version changed");
            try{Export.Save(swapped,output,true,CancellationToken.None,(a,b)=>{});Expect(false,"mismatch");}catch(InvalidDataException){Expect(true,"hash mismatch blocked");}
            using(var f=File.OpenRead(sample.Path))Expect(Util.Hash(f)==sample.Digest,"original intact");
            string packBase=Path.GetFullPath("qa/usb-out");
            if(Directory.Exists(packBase)) Directory.Delete(packBase,true);
            Directory.CreateDirectory(packBase);
            foreach(var pair in new[]{"embedded:内嵌字体缺少粗体","embedded:嵌入字体数据缺失","svg:纯 SVG","heic:HEIC","pdf:PDF","tiff:TIFF","webp:WebP","brokenpic:图片文件损坏","mov:Mac 视频","flash:Flash","swfpart:Flash","damaged:私有编码","damaged:文本包含损坏"}) {
                var bits=pair.Split(':');
                Expect(TestFile(bits[0]).Issues.Any(i=>i.Title.Contains(bits[1])),pair);
            }
            foreach(string id in new[]{"high10","high422","ext422"})
                Expect(TestFile(id).Issues.Any(i=>i.Level==Level.Error && i.Title.StartsWith("H.264")),id);
            Expect(!TestFile("high8").Issues.Any(i=>i.Title.StartsWith("H.264")),"High 8-bit");
            Expect(Scanner.NormalizeFontFamily("Arial Black")=="Arial Black" && Scanner.NormalizeFontFamily("Arial Regular")=="Arial","face names");
            var restricted=TestFile("restricted");
            Expect(restricted.Issues.Any(i=>i.Title.Contains("授权受限")&&i.Level==Level.Caution) && !restricted.Issues.Any(i=>i.Title.Contains("格式异常")),"EOT and sfnt");
            Expect(restricted.Issues.Any(i=>i.Title.Contains("子集")) && !TestFile("nosubset").Issues.Any(i=>i.Title.Contains("子集")),"subset");
            Expect(TestFile("previewfont").Issues.Any(i=>i.Title.Contains("仅限预览")&&i.Level==Level.Note),"preview");
            Expect(TestFile("embedded").Issues.Any(i=>i.Title.Contains("格式异常")),"garbage");
            var related=TestFile("deep");
            foreach(int page in new[]{2,3})Expect(related.Issues.Any(i=>i.Page==page && i.Evidence.Contains("U+E008") && i.Evidence.Contains("Absent"+page)),"related text");
            Expect(related.HasTransitionSound && related.Issues.Count(i=>i.Title.StartsWith("继承") && i.Evidence.Contains("2"))==3,"inherited");
            string stageFolder=Util.Session();
            try {
                string sanitized=Path.Combine(stageFolder,"deep.pptx");
                File.Copy(related.Path,sanitized);
                Runner.SanitizeStageClone(related,sanitized,CancellationToken.None);
                Expect(!Scanner.Check(sanitized,CancellationToken.None).HasTransitionSound,"master sound removed");
            } finally {Util.RemoveSession(stageFolder);}
            string[] paths=".pptx .ppsx .pptm .ppsm .ppt .pps Directory".Split(' ').Select(x=>@"HKEY_CURRENT_USER\Software\Classes\"+(x=="Directory"?x:@"SystemFileAssociations\"+x)+@"\shell\PPTSentinel").ToArray();
            if(paths.All(path=>Microsoft.Win32.Registry.GetValue(path,"",null)==null)) {
                try {
                    string exe=Path.GetFullPath("dist/PPT Sentinel.exe");
                    ShellMenu.Register(exe);
                    Expect(ShellMenu.IsRegistered() && paths.All(path=>(string)Microsoft.Win32.Registry.GetValue(path+@"\command","",null)=="\""+exe+"\" \"%1\""),"menu");
                } finally {ShellMenu.Unregister();}
                Expect(!ShellMenu.IsRegistered(),"menu cleanup");
            }
            Expect(TestFile("mov").Media[0].Format.StartsWith("MOV · ProRes"),"QuickTime ProRes");
            Expect(Scanner.Standard("微软正黑体")&&Scanner.Standard("Microsoft YaHei")&&Scanner.Standard("calibri"),"baseline families");
            Expect(!Scanner.Standard("PingFang SC")&&!Scanner.Standard("Source Han Sans CN"),"custom families");
            foreach(string ext in new[]{"pptm","ppsm"}) {
                var macro=Scanner.Check("qa/macro."+ext,CancellationToken.None);
                Expect(macro.BlockReason==""&&macro.Media.Count==2&&macro.Issues.Any(x=>x.Title.Contains("私有编码")),ext+" static");
            }
            try {Scanner.Check("qa/junk.ppt",CancellationToken.None);Expect(false,"junk");}catch(InvalidDataException){Expect(true,"bad OLE");}
            sample.Slides[0].Preview="qa/grid.jpg";
            using(var bmp=new System.Drawing.Bitmap(320,180))
            using(var g=System.Drawing.Graphics.FromImage(bmp)) {
                g.Clear(System.Drawing.Color.White);
                bmp.Save("qa/grid.jpg",System.Drawing.Imaging.ImageFormat.Jpeg);
                g.FillRectangle(System.Drawing.Brushes.Black,40,40,40,40);
                bmp.Save("qa/change.jpg",System.Drawing.Imaging.ImageFormat.Jpeg);
            }
            var packed=Export.PackToFolder(sample,packBase,CancellationToken.None,(a,b)=>{});
            var check=Scanner.Check(Path.Combine(packed.Folder,"01-正式放映文稿",sample.Name),CancellationToken.None);
            check.Slides[0].Preview="qa/grid.jpg";
            Fingerprint.Compare(check,0);
            Expect(check.StageDetail.Contains("已完成跨机")&&!check.Issues.Any(i=>i.Group=="实测"),"identical baseline");
            check.Slides[0].Preview="qa/change.jpg";
            Fingerprint.Compare(check,0);
            foreach(var mode in new[]{"glyph","color"}){
                using(var image=new System.Drawing.Bitmap(960,540))
                using(var g=System.Drawing.Graphics.FromImage(image)){
                    g.Clear(System.Drawing.Color.White);
                    if(mode=="glyph")g.DrawString("□□",System.Drawing.SystemFonts.DefaultFont,System.Drawing.Brushes.Black,240,200);
                    else {
                        // Equal luminance: 0.299*255 and 0.587*130 both round to 76.
                        g.FillRectangle(System.Drawing.Brushes.Red,240,200,24,20);
                        image.Save("qa/red.png");
                        check.Slides[0].Preview="qa/red.png";
                        File.WriteAllBytes(check.Path+Fingerprint.Suffix,Fingerprint.Create(check));
                        using(var brush=new System.Drawing.SolidBrush(System.Drawing.Color.FromArgb(0,130,0)))
                            g.FillRectangle(brush,240,200,24,20);
                    }
                    image.Save("qa/"+mode+".png");
                }
                var page=check.Slides[0];page.Preview="qa/"+mode+".png";page.PreviewDiff=null;
                Fingerprint.Compare(check,0);
                Expect(File.Exists(page.PreviewDiff),mode+" overlay");
            }
            Expect(File.Exists(check.Slides[0].PreviewDiff),"red overlay");
            File.WriteAllText(check.Path+Fingerprint.Suffix,"{}");
            check.StageDetail="";
            Fingerprint.Compare(check,0);
            Expect(check.StageDetail.Contains("跳过"),"old baseline skipped");
            Expect(check.Issues.Any(i=>i.Page==1&&i.Title.Contains("渲染画面")),"local preview difference");
            Expect(Directory.Exists(packed.Folder) && packed.MediaCount==2,"USB ready folder packed");
            Expect(File.Exists(Path.Combine(packed.Folder,"00-放映预检与控台节目单.html")) &&
                   File.Exists(Path.Combine(packed.Folder,"01-正式放映文稿",sample.Name)) &&
                   File.Exists(Path.Combine(packed.Folder,"02-备用音视频","00-应急播放顺序单.txt")) &&
                   File.Exists(Path.Combine(packed.Folder,"SHA256校验清单.txt")),"USB folder hierarchy & read-back checksum manifest");
            string batchHtml=Export.BatchReport(new[]{sample,risk});
            Expect(batchHtml.Contains("批量放映预检汇总") && !batchHtml.Contains("<script>"),"batch summary HTML escaped and valid");
            Lang.Set(true);
            try {
                Expect(Lang.Tr("第 12 页")=="Slide 12" && Lang.Tr("已到达 5 页，2 / 2 个媒体已观察到进度。")=="Reached 5 slides, 2 / 2 media showed progress.","slide and progress parameters");
                Expect(new Finding{Group="实测",Title="画面",Evidence="平均差异 0.25% · 局部最大 2.50%"}.EvidenceText=="Average difference 0.25% · Local maximum 2.50%","render comparison finding");
                Expect(new Finding{Group="声音",Title="媒体已静音",Evidence="自动播放.wav 的音量为零或已静音。"}.EvidenceText=="自动播放.wav is muted or at zero volume.","preserve localized filenames");
                Expect(Lang.Tr("平均差异 1.23% · 局部最大 4.56%")=="Average difference 1.23% · Local maximum 4.56%","fingerprint percentages");
                Expect(Lang.Tr("涉及文字：「自动播放」。").Contains("自动播放") && Lang.Tr("现场提示音 的音量为零或已静音。").StartsWith("现场提示音 "),"quoted sample and media name");
                Expect(Lang.Tr("第 2 页  ·  检查视频「intro.mp4」").Contains("Checking video") && Lang.Tr("0 → 102 ms · 暂停。自动观察和主动尝试均未确认播放。").Contains("102 ms · Paused"),"player tick and timing");
                string[] options={"--cli","--lang","zh","--password","--lang"};
                Expect(Lang.Resolve(ref options) && !Lang.IsEn && options.Length==3 && options[2]=="--lang","language override preserves password");
                Lang.Set(true);
                foreach(string file in "high10 high422 ext422 deep restricted previewfont risk local.pptm damaged hevc uhd-4k offscreen-audio html-fake-video lowvol-loop with-notes transition embedded heic pdf tiff webp mov flash binary.pps standard".Split(' ')) {
                    var model=file=="binary.pps"?Scanner.BinaryDeck("qa/binary.pps",CancellationToken.None):Scanner.Check("qa/"+file+(file.Contains(".")?"":".pptx"),CancellationToken.None,null,"auto",file=="standard"?"FixtureOnly":null);
                    try {
                        string html=Export.Report(model)+Export.BatchReport(new[]{model})+Lang.Tr(VenueEnv.Status(true));
                        foreach(var f in model.Issues) html+=f.GroupText+f.LocationText+f.SeverityText+f.TitleText+f.EvidenceText+f.AdviceText;
                        foreach(var m in model.Media) html+=m.SourceText+m.StatusText+m.TriggerText;
                        foreach(string literal in "现场放映测试|开场短片|音乐提示|计时与换页|备用环节|结束画面|开场动画|现场提示音|控台提示：灯光渐暗，主持词结束切大屏".Split('|'))
                            html=html.Replace(literal,"");
                        if(System.Text.RegularExpressions.Regex.IsMatch(html,"[一-龥]"))
                            Console.WriteLine(System.Text.RegularExpressions.Regex.Match(html,".{0,25}[一-龥].{0,30}"));
                        Expect(html.Contains("lang=\"en\"")&&!System.Text.RegularExpressions.Regex.IsMatch(html,"[一-龥]"),"English "+file);
                        if(file=="embedded") {
                            Export.Save(model,"qa/en-backup.zip",true,CancellationToken.None,(percent,msg)=>{});
                            using(var zip=ZipFile.OpenRead("qa/en-backup.zip"))
                                Expect(zip.GetEntry("Report.html")!=null && zip.Entries.Any(e=>e.FullName.StartsWith("media/")),"English ZIP entries");
                            var kit=Export.PackToFolder(model,"qa",CancellationToken.None,(percent,msg)=>{});
                            Expect(new[]{"00-Preflight-Cue-Sheet.html","02-Backup-Media/00-Emergency-Playback-Order.txt","SHA256SUMS.txt"}.All(n=>File.Exists(Path.Combine(kit.Folder,n))) && Directory.Exists(Path.Combine(kit.Folder,"01-Presentation")),"English kit");
                        }
                    } finally {model.Clean();}
                }
            } finally {Lang.Set(false);}
            Console.WriteLine("Failures: "+fails);
            return fails==0?0:1;
        }
    }
}
