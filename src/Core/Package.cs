using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace Sentinel {
    internal sealed class Rel {
        public string Type, Target, Part, Id;
        public bool External;
    }
    internal sealed class Package {
        public readonly Dictionary<string,ZipArchiveEntry> Entries=new Dictionary<string,ZipArchiveEntry>(StringComparer.Ordinal);
        private Dictionary<string,Dictionary<string,Rel>> rels=new Dictionary<string,Dictionary<string,Rel>>(StringComparer.Ordinal);
        private Dictionary<string,XDocument> shared=new Dictionary<string,XDocument>();
        private long parsed;
        private Deck d;
        public static string Attr(XElement e,string name) { return e==null?"":((string)e.Attribute(name)??""); }
        public static string Rid(XElement e) {
            var a=e.Attributes().FirstOrDefault(x=>x.Name.NamespaceName.EndsWith("/relationships") &&
                (x.Name.LocalName=="embed" || x.Name.LocalName=="link" || x.Name.LocalName=="id"));
            return a==null?"":a.Value;
        }
        public static IEnumerable<XElement> All(XContainer e,string tag) {
            return e==null?Enumerable.Empty<XElement>():e.Descendants().Where(x=>x.Name.LocalName==tag);
        }
        public static XElement One(XContainer e,string tag) { return All(e,tag).FirstOrDefault(); }
        public static string Resolve(string source,string target) {
            string value=Uri.UnescapeDataString(target.Split('#')[0]).Replace('\\','/');
            if(value.Contains(":") || value.IndexOf('\0')>=0 || value.StartsWith("//")) return "";
            string prefix=source.Substring(0,source.LastIndexOf('/')+1);
            var parts=new List<string>();
            foreach(string s in ((value.StartsWith("/")?"":prefix)+value).Split('/')) {
                if(s=="" || s==".") continue;
                if(s=="..") { if(parts.Count==0) return ""; parts.RemoveAt(parts.Count-1); }
                else parts.Add(s);
            }
            return String.Join("/",parts);
        }
        public XDocument Xml(string name) {
            XDocument cached;
            if(shared.TryGetValue(name,out cached)) return cached;
            ZipArchiveEntry entry;
            if(!Entries.TryGetValue(name,out entry)) throw new InvalidDataException("文稿缺少组件 "+Util.Trim(name,120)+"，请用 PowerPoint 另存为新文件。");
            if(entry.Length>16*1024*1024 || (parsed+=entry.Length)>128L*1024*1024)
                throw new InvalidDataException("文稿中的 XML 数据量超出首版限制，请拆分文件后检查。");
            var settings=new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,
                MaxCharactersInDocument=16777216,IgnoreComments=true,IgnoreWhitespace=true};
            using(var s=entry.Open()) using(var reader=XmlReader.Create(s,settings)) {
                var xml=XDocument.Load(reader,LoadOptions.None);
                if ((name.Contains("/theme/") || name.Contains("/slideMasters/") || name.Contains("/slideLayouts/")) && shared.Count<200)
                    shared[name]=xml;
                return xml;
            }
        }
        public Dictionary<string,Rel> Links(string part) {
            Dictionary<string,Rel> map;
            if(!rels.TryGetValue(part,out map)) {map=new Dictionary<string,Rel>();rels[part]=map;}
            return map;
        }
        public string Related(string part,string type) {
            return Links(part).Values.Where(x=>x.Type==type && !x.External && Entries.ContainsKey(x.Part))
                .Select(x=>x.Part).FirstOrDefault()??"";
        }
        public bool Has(string part) { return Entries.ContainsKey(part) && Entries[part].Length>0; }
        public Package(Deck deck,ZipArchive zip,CancellationToken cancel) {
            d=deck;
            if(zip.Entries.Count>30000) throw new InvalidDataException("文稿内部组件超过 30,000 个，请拆分文件。");
            long bytes=0;
            foreach(var entry in zip.Entries) {
                cancel.ThrowIfCancellationRequested();
                string n=entry.FullName;
                if(n.Length==0 || n.Length>1024 || n.Contains("\\") || n.Split('/').Contains("..") || Entries.ContainsKey(n))
                    throw new InvalidDataException("文稿内部路径重复或无效。请另存为标准 PPTX。");
                if (entry.Length>3L*1024*1024*1024 || (bytes+=entry.Length)>8L*1024*1024*1024)
                    throw new InvalidDataException("单个组件超过 3 GB 或文稿解压后超过 8 GB，请拆分后检查。");
                Entries.Add(n,entry);
                string lower=n.ToLowerInvariant();
                if(Active(lower)) Warn(d,lower);
            }
            if(!Has("[Content_Types].xml")||!Has("_rels/.rels")) throw new InvalidDataException("文稿包标记缺失。");
            foreach(var c in Xml("[Content_Types].xml").Root.Elements()) {
                string ct=Attr(c,"ContentType").ToLowerInvariant();
                if(ct.Contains("macroenabled")||Active(ct)) Warn(d,ct);
            }
            int count=0;
            foreach(var name in Entries.Keys.Where(n=>n.EndsWith(".rels",StringComparison.OrdinalIgnoreCase))) {
                cancel.ThrowIfCancellationRequested();
                string owner="";
                if(name!="_rels/.rels") {
                    int offset=name.LastIndexOf("_rels/",StringComparison.Ordinal);
                    if(offset<0) continue;
                    owner=name.Substring(0,offset)+name.Substring(offset+6,name.Length-offset-11);
                }
                var map=Links(owner);
                foreach(var node in Xml(name).Root.Elements()) {
                    if(++count>150000) throw new InvalidDataException("文稿中的关联数量过多。");
                    var r=new Rel {Id=Attr(node,"Id"),Target=Attr(node,"Target"),Type=Attr(node,"Type").Split('/').Last(),
                        External=Attr(node,"TargetMode").Equals("External",StringComparison.OrdinalIgnoreCase)};
                    if(r.Id=="" || map.ContainsKey(r.Id)) throw new InvalidDataException("文稿内部关系标识缺失或重复。");
                    if(!r.External) r.Part=Resolve(owner,r.Target);
                    if (r.External && r.Type!="hyperlink") {
                        if(Asset(r.Type)) {
                            string file=LocalPath(d.OriginalPath??d.Path,r.Target);
                            if(!File.Exists(file)) d.Block("外部资源不可用或路径受限。");
                            d.Issue(0,Level.Caution,"链接","外部资源依赖",r.Type,"本机可用的资源仅在彩排副本中嵌入。");
                        } else Warn(d,r.Type);
                    }
                    if (!r.External && r.Part=="" && r.Type!="hyperlink") d.Block("存在无法识别的资源路径。");
                    if (r.Type=="control" || r.Type=="oleObject" || r.Type=="vbaProject" || r.Type=="webextension")
                        Warn(d,r.Type);
                    map.Add(r.Id,r);
                }
            }
        }

        internal static bool Asset(string type){return new[]{"audio","video","image","media"}.Contains(type);}
        internal static bool Active(string name){
            string n=name.ToLowerInvariant();
            return new[]{"vbaproject","vbadata","activex","customui","webextension","oleobject","/embeddings/","/control","ui/extensibility"}.Any(n.Contains);
        }
        internal static void Warn(Deck d,string kind){
            string k=kind.ToLowerInvariant();
            bool ole=k.Contains("oleobject")||k.Contains("/embeddings/");
            string title=ole?"含嵌入 OLE 对象（如公式或表格）":k.Contains("activex")||k.Contains("control")?"含 ActiveX 控件":
                k.Contains("macro")||k.Contains("vba")?"含宏或启用宏的格式":"含扩展或外部对象";
            if(!d.Issues.Any(i=>i.Title==title)) d.Issue(0,ole?Level.Note:Level.Caution,"兼容",title,"彩排副本中移除活动内容",ole?"现场请勿双击编辑，核对静态预览。":"彩排中禁用，原稿仍保留，请确认来源。");
        }
        // Do not follow UNC paths, mapped network drives or reparse points when testing a link.
        public static string LocalPath(string file,string target) {
            try {
                string raw=target;
#if CROSS_PLATFORM
                if(raw.StartsWith("file:",StringComparison.OrdinalIgnoreCase)) {
                    Uri uri;
                    if(!Uri.TryCreate(raw,UriKind.Absolute,out uri) || !uri.IsFile || uri.Host!="" || uri.IsUnc) return null;
                    raw=uri.LocalPath;
                } else raw=Uri.UnescapeDataString(raw);
                if(raw.Contains(":") || raw.Contains("\\") || raw.StartsWith("//")) return null;
                string p=Path.GetFullPath(raw,Path.GetDirectoryName(Path.GetFullPath(file)));
                string cur="/";
                foreach(string part in p.Substring(1).Split('/')) {
#else
                if (raw.StartsWith(@"\\") || raw.StartsWith("//") || raw.StartsWith("/") || raw.StartsWith(@"\")) return null;
                Uri uri;
                if (Uri.TryCreate(raw,UriKind.Absolute,out uri)) {
                    if (!uri.IsFile || uri.IsUnc || !String.IsNullOrEmpty(uri.Host)) return null;
                    raw=uri.LocalPath;
                } else {
                    raw=Uri.UnescapeDataString(raw);
                    if (raw.Contains(":") || raw.StartsWith("/") || raw.StartsWith(@"\")) return null;
                }
                string p=Path.GetFullPath(Path.Combine(Path.GetDirectoryName(file),raw));
                if(p.Length<4 || p[1]!=':' || p.IndexOf(':',2)>=0 || p.StartsWith(@"\\")) return null;
                var drive=new DriveInfo(p.Substring(0,3));
                if (drive.DriveType!=DriveType.Fixed && drive.DriveType!=DriveType.Removable) return null;
                string cur=p.Substring(0,3);
                foreach(string part in p.Substring(3).Split('\\')) {
#endif
                    cur=Path.Combine(cur,part);
                    try { if((File.GetAttributes(cur)&FileAttributes.ReparsePoint)!=0) return null; }
                    catch(FileNotFoundException) {break;}
                    catch(DirectoryNotFoundException) {break;}
                }
                return p;
            } catch {return null;}
        }
#if CROSS_PLATFORM
        public static bool Marked(string file) {return false;}
        public static bool Unblock(string file) {return false;}
#else
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern IntPtr FindFirstStreamW(string path, int level, out StreamData rec, int flags);
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern bool FindNextStreamW(IntPtr h,out StreamData rec);
        [DllImport("kernel32.dll")]
        static extern bool FindClose(IntPtr handle);
        [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
        struct StreamData { public long Size; [MarshalAs(UnmanagedType.ByValTStr, SizeConst=296)] public string Name; }
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern bool DeleteFileW(string lpFileName);
        public static bool Unblock(string file) {
            if (String.IsNullOrEmpty(file) || !File.Exists(file)) return false;
            try { DeleteFileW(file+":Zone.Identifier"); } catch {}
            return !Marked(file);
        }
        public static bool Marked(string file) {
            StreamData info;
            IntPtr h=FindFirstStreamW(file,0,out info,0);
            if (h==new IntPtr(-1)) {
                int code=Marshal.GetLastWin32Error();
                return !(code==38 || code==1 || code==50 || code==87);
            }
            try {
                do {if (info.Name.StartsWith(":Zone.Identifier:",StringComparison.OrdinalIgnoreCase)) return true;}
                while(FindNextStreamW(h,out info));
                return Marshal.GetLastWin32Error()!=38;
            } finally {FindClose(h);}
        }
#endif
    }
}
