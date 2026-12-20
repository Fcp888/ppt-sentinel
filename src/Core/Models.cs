using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Globalization;
using System.Text;

namespace Sentinel {
    public enum Level { Note, Caution, Error }

    public class Finding {
        public int Page;
        public Level Level;
        public string Group, Title, Evidence, Advice;
        public string Severity { get { return Level == Level.Error ? "故障" : Level == Level.Caution ? "注意" : "提示"; } }
        public string Location { get { return Page == 0 ? "全局" : "第 " + Page + " 页"; } }
    }

    public class Media {
        public int Page, Shape, Width, Height;
        public string Name, Part, Format = "", Kind, Link, Trigger = "", Result = "", Evidence = "";
        public long Size;
        public double Seconds;
        public bool Linked, Missing, Muted, Hidden, Exportable;
        public string Resolution { get { return Width > 0 && Height > 0 ? Width + "×" + Height : ""; } }
        public string Spec {
            get {
                return String.Join(" · ", new[] { Format, Resolution }.Where(x => !String.IsNullOrEmpty(x)));
            }
        }
        public string Source { get { return Missing ? "缺失" : Linked ? "外链" : "内嵌"; } }
        public string Status { get { return Hidden ? "隐藏跳过" : Missing ? "资源缺失" : Result == "" ? "未实测" : Result; } }
        public bool Passed { get { return Result == "自动播放" || Result == "主动试播" || Result == "自动至尾" || Result == "试播至尾"; } }
    }

    public class Slide {
        public int Number, Clicks, Pictures;
        public bool Hidden;
        public string Title, Transition, PreviewDiff, PreviewEnd, Preview, Observed = "", Notes = "";
        public List<Media> Assets = new List<Media>();
        public List<string> Fonts = new List<string>();
        public Dictionary<string, string> FontSamples = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public string Status { get { return Hidden ? "隐藏跳过" : Observed.Length == 0 ? "未彩排" : Observed; } }
    }

    public enum StageMode { Quick, Full, MediaOnly, SinglePage }

    public class Deck {
        public string OriginalPath, ConvertedPath, OriginalHash, ConversionFolder;
        public string Path, Name, Digest, Aspect, ScanTime = Now(), StageTime = "", Stage = "未彩排", StageDetail = "";
        public string Scratch, PowerPoint = "", BlockReason = "";
        public long Size, Modified, OriginalSize, OriginalModified;
        public bool Full, Completed, Locked, HasTransitionSound;
        public List<Slide> Slides = new List<Slide>();
        public List<Finding> Issues = new List<Finding>();
        public List<Media> Media { get { return Slides.SelectMany(s => s.Assets).ToList(); } }
        public int Errors { get { return Issues.Count(f => f.Level == Level.Error); } }
        public int Warnings { get { return Issues.Count(f => f.Level == Level.Caution); } }
        public int Visible { get { return Slides.Count(s => !s.Hidden); } }
        public int Viewed { get { return Slides.Count(s => s.Observed == "已到达"); } }
        public int Notes { get { return Issues.Count(f => f.Level == Level.Note); } }
        public static string Now() { return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"); }
        public static readonly string[] Checklist = {
            "在实际投影设备上确认画面完整、清晰，演讲者视图没有投反",
            "用现场音箱试听人声与音乐，检查输出设备、音量和杂音",
            "用翻页器测试动画、点击播放、暂停和下一页",
            "对照节目单核实隐藏页、自动换页和跨页音乐",
            "接通电源，确认睡眠、通知和更新不会打断放映",
            "备好离线文稿、关键音视频和备用播放器"
        };
        public bool[] Checked = new bool[Checklist.Length];
        public void Issue(int page, Level severity, string group, string title, string evidence, string advice) {
            if (Issues.Count >= 25000) throw new InvalidDataException("风险条目超过 25,000 条，请拆分演示文稿后检查。");
            Issues.Add(new Finding {Page=page, Level=severity, Group=group, Title=title, Evidence=evidence, Advice=advice});
        }
        public void Block(string reason) { if (BlockReason == "") BlockReason = reason; }
        public void ResetStage() {
            Util.RemoveSession(Scratch); Scratch=null;
            Completed=false; StageDetail=""; PowerPoint=""; StageTime=Now(); Stage="彩排中";
            Issues.RemoveAll(i=>i.Group=="实测");
            foreach (Slide s in Slides) {
                s.Observed=""; s.Preview=s.PreviewDiff=s.PreviewEnd=null;
                foreach (Media m in s.Assets) m.Result=m.Evidence="";
            }
        }
        public void ResetSlideStage(int page) {
            StageTime=Now();
            Issues.RemoveAll(i=>i.Group=="实测" && (i.Page==page || i.Page==0));
            if (page>=1 && page<=Slides.Count) {
                Slide s=Slides[page-1];
                s.Observed="";s.Preview=s.PreviewDiff=s.PreviewEnd=null;
                foreach (Media m in s.Assets) m.Result=m.Evidence="";
            }
        }
        public void Clean() { Util.RemoveSession(ConversionFolder); Util.RemoveSession(Scratch); Scratch=null; }
        public bool Changed() {
            try {
                var f=new FileInfo(Path);
                if (!f.Exists || f.Length!=Size || f.LastWriteTimeUtc.Ticks!=Modified) return true;
                if (!String.IsNullOrEmpty(OriginalPath) && !String.Equals(OriginalPath,Path,StringComparison.OrdinalIgnoreCase)) {
                    var orig=new FileInfo(OriginalPath);
                    if (!orig.Exists || orig.Length!=OriginalSize || orig.LastWriteTimeUtc.Ticks!=OriginalModified) return true;
                }
                return false;
            } catch { return true; }
        }
        public void Verify(Stream source,System.Threading.CancellationToken token=default(System.Threading.CancellationToken)) {
            if (Util.Hash(source,token)!=Digest) throw new InvalidDataException("文件内容已变更，请重新检查。");
        }
    }

    public static class Util {
        public static string TempRoot { get { return System.IO.Path.Combine(System.IO.Path.GetTempPath(), "PptSentinel"); } }
        public static string Session() {
            string dir=Path.Combine(TempRoot, Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir); return dir;
        }
        public static void RemoveSession(string path) {
            if (String.IsNullOrEmpty(path)) return;
            try {
                var d=new DirectoryInfo(path);
                Guid g;
                if (!d.Exists || !Guid.TryParseExact(d.Name,"N",out g) || !String.Equals(d.Parent.FullName,Path.GetFullPath(TempRoot),StringComparison.OrdinalIgnoreCase) ||
                    (d.Attributes & FileAttributes.ReparsePoint)!=0) return;
                foreach (FileInfo file in d.EnumerateFiles()) try { file.Delete(); } catch {}
                d.Delete(false);
            } catch {}
        }
        public static string Hash(Stream stream,System.Threading.CancellationToken token=default(System.Threading.CancellationToken)) {
            using (var hash=SHA256.Create()) {
                stream.Position=0;
                byte[] block=new byte[1024*1024]; int read;
                while((read=stream.Read(block,0,block.Length))!=0) {
                    token.ThrowIfCancellationRequested();hash.TransformBlock(block,0,read,block,0);
                }
                hash.TransformFinalBlock(block,0,0);
                var result=BitConverter.ToString(hash.Hash).Replace("-","");
                stream.Position=0; return result;
            }
        }
        public static string PreviewName(int n) { return "slide-" + n.ToString("000") + ".jpg"; }
        public static string Bytes(long n) {
            if(n<=0) return "—";
            if(n<1024) return n+" B";
            if(n<1048576) return (n/1024d).ToString("0.#")+" KB";
            if(n<1073741824) return (n/1048576d).ToString("0.#")+" MB";
            return (n/1073741824d).ToString("0.##")+" GB";
        }
        public static string Time(double seconds) {
            if (seconds<=0 || seconds>604800) return "—";
            if (seconds<1) return "< 1 秒";
            var time=TimeSpan.FromSeconds(Math.Round(seconds));
            return time.TotalHours>=1?(int)time.TotalHours+":"+time.ToString(@"mm\:ss"):time.ToString(@"mm\:ss");
        }
        public static int Num(string n, int fallback=0) { int v; return Int32.TryParse(n,out v)?v:fallback; }
        public static bool Yes(string s) { return s=="1" || s=="true" || s=="on"; }
        public static bool No(string s) { return s=="0" || s=="false" || s=="off"; }
        public static string Trim(string s,int max) {
            s=(s??"").Trim().Replace('\r',' ').Replace('\n',' ').Replace('\t',' ');
            if (s.Length<=max) return s;
            return s.Substring(0,Char.IsHighSurrogate(s[max-1])?max-1:max)+"…";
        }
        public static string Explain(Exception e) {
            if (e is OperationCanceledException) return "操作已停止。";
            if (e is UnauthorizedAccessException) return "没有读写权限。请选择本地可访问的文件或目录。";
            if (e is PathTooLongException) return "文件路径过长，请把文件复制到较短的本地路径。";
            if (e is FileNotFoundException || e is DirectoryNotFoundException) return "文件或目录已移动，请重新选择。";
            if (e is System.Xml.XmlException) return "文稿中的 XML 无法读取，请用 PowerPoint 修复后另存为 .pptx。";
            return Trim(e.Message,320);
        }
        public static string OfflineNotice="只在本机处理。播放器进度不能证明画面、音响或投影输出正常，请在现场试听并检查画面。";
    }
}
