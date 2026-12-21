using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Collections.Generic;
using System.Threading;
namespace Sentinel {
    internal sealed class Ole2 {
        readonly byte[] data,mini;
        readonly int size;
        readonly List<int> fat=new List<int>(),small=new List<int>();
        readonly Dictionary<string,Tuple<int,long>> streams=new Dictionary<string,Tuple<int,long>>(StringComparer.OrdinalIgnoreCase);
        static int I(byte[] b,int p){return BitConverter.ToInt32(b,p);}
        int Offset(int n){
            if(n<0||n>=data.Length/size-1)throw new InvalidDataException("OLE 扇区越界");
            return (n+1)*size;
        }
        byte[] Chain(int n,long length,bool tiny=false){
            if(length>data.Length)throw new InvalidDataException();
            var table=tiny?small:fat;
            var source=tiny?mini:data;
            int block=tiny?64:size;
            var seen=new HashSet<int>();
            using(var ms=new MemoryStream()){
                while(n!=-2&&ms.Length<length){
                    if(n<0||n>=table.Count||!seen.Add(n)||n>=source.Length/block)throw new InvalidDataException("OLE 链损坏");
                    ms.Write(source,tiny?n*64:Offset(n),(int)Math.Min(block,length-ms.Length));n=table[n];
                }
                return ms.ToArray();
            }
        }
        public Ole2(Stream input){
            if(input.Length<512||input.Length>536870912)throw new InvalidDataException("OLE 文件长度超限");
            input.Position=0;data=new BinaryReader(input).ReadBytes((int)input.Length);
            size=1<<data[30];
            if(BitConverter.ToUInt64(data,0)!=0xe11ab1a1e011cfd0UL||(size!=512&&size!=4096))throw new InvalidDataException();
            int left=I(data,44),next=I(data,68);
            var ids=new HashSet<int>();
            for(int p=76,end=512;left>0;p+=4){
                if(p==end){p=Offset(next);end=p+size-4;next=I(data,end);}
                int id=I(data,p);
                if(!ids.Add(id)||fat.Count>data.Length/size+65536)throw new InvalidDataException();
                int pos=Offset(id);
                for(int j=0;j<size;j+=4)fat.Add(I(data,pos+j));
                left--;
            }
            var dir=Chain(I(data,48),data.Length);
            if(dir.Length<128)throw new InvalidDataException();
            mini=Chain(I(dir,116),BitConverter.ToInt64(dir,120));
            var mf=Chain(I(data,60),(long)I(data,64)*size);
            for(int p=0;p<mf.Length;p+=4)small.Add(I(mf,p));
            for(int p=128;p+128<=dir.Length;p+=128)if(dir[p+66]==2){
                int cb=Math.Max(0,Math.Min(64,(int)BitConverter.ToUInt16(dir,p+64)));
                string name=Encoding.Unicode.GetString(dir,p,cb).Split('\0')[0];
                if(name.Length>0) streams[name]=Tuple.Create(I(dir,p+116),BitConverter.ToInt64(dir,p+120));
            }
        }
        public byte[] Get(string name){
            Tuple<int,long> item;
            if(!streams.TryGetValue(name,out item))return null;
            var b=Chain(item.Item1,item.Item2,item.Item2<4096);
            if(b.Length!=item.Item2)throw new InvalidDataException("OLE 流截断");
            return b;
        }
        public bool Locked(){
            var b=Get("Current User");
            if(b!=null&&b.Length>=16&&BitConverter.ToUInt32(b,12)==0xf3d1c4df)return true;
            var doc=Get("PowerPoint Document");
            if(doc==null)throw new InvalidDataException("不是旧版演示文稿");
            for(int i=0;i<=doc.Length-8;){
                if(BitConverter.ToUInt16(doc,i+2)==12052)return true;
                int length=I(doc,i+4);
                if(length<0||length>doc.Length-i-8)break;
                i+=8+length;
            }
            return false;
        }
    }
    public sealed partial class Scanner {
        static string LegacyFontWarning(string name) {
#if CROSS_PLATFORM
            return "使用了非系统自带字体且未嵌入";
#else
            return installed.Value.Contains(name)?"非标准字体":"本机可能缺少字体";
#endif
        }
        static Encoding LegacyEncoding() {
#if CROSS_PLATFORM
            return CodePagesEncodingProvider.Instance.GetEncoding(1252);
#else
            return Encoding.GetEncoding(1252);
#endif
        }
        internal static Deck BinaryDeck(string path,CancellationToken ct){
            using(var f=File.OpenRead(path)){
                var ole=new Ole2(f);
                var b=ole.Get("PowerPoint Document");
                if(b==null)throw new InvalidDataException("缺少 PowerPoint Document");
                var d=new Deck{Path=Path.GetFullPath(path),Name=Path.GetFileName(path),Size=f.Length,Modified=File.GetLastWriteTimeUtc(path).Ticks,Digest=Util.Hash(f,ct),Aspect="旧版"};
                d.OriginalPath=d.Path;d.OriginalSize=d.Size;d.OriginalModified=d.Modified;
                int page=0;
                if(ole.Locked())throw new PasswordRequiredException(false,true);
                for(int p=0;p+8<=b.Length;){
                    ct.ThrowIfCancellationRequested();
                    int type=BitConverter.ToUInt16(b,p+2),len=BitConverter.ToInt32(b,p+4),ver=b[p]&15;p+=8;
                    if(type==12052)throw new PasswordRequiredException(false,true);
                    if(len<0||len>b.Length-p)break;
                    if(type==1006){if(page>=3000)throw new InvalidDataException("旧版页数超限");page++;d.Slides.Add(new Slide{Number=page,Title="第 "+page+" 页"});}
                    if(ver==15)continue;
                    if(type==4000||type==4008||type==4026){
                        string text=(type==4008?LegacyEncoding():Encoding.Unicode).GetString(b,p,len).Split('\0')[0];
                        if(type==4026&&(text.Contains("://")||text.Contains("\\")||text.Contains("/")))d.Issue(page,Level.Note,"链接","旧版链接或字符串",Util.Trim(text,80),"核对外部引用");
                        else if(text.Any(c=>c==65533||c>=57344&&c<=63743))d.Issue(page,Level.Error,"字体","旧版文本包含损坏或私用区字符",Util.Trim(text,60),"核对原文");
                        if(page>0)d.Slides.Last().Notes=Util.Trim(d.Slides.Last().Notes+" "+text,2000);
                    }
                    if(type==4023&&len>=64){
                        string name=Encoding.Unicode.GetString(b,p,64).Split('\0')[0].Trim();
                        if(name.Length>0 && !name.StartsWith("+") && (!installed.Value.Contains(name)||!Standard(name)) && !d.Issues.Any(i=>i.Group=="字体"&&i.Evidence==name))
                            d.Issue(0,Level.Caution,"字体",LegacyFontWarning(name),name,"核对字体");
                    }
                    if(type==4100||type==4101||type==4102||type==4103||type==4055)d.Issue(page,Level.Note,"外链","旧版媒体或超链接记录",type.ToString(),"核对原文件");
                    p+=len;
                }
                if(page==0)throw new InvalidDataException("未找到旧版幻灯片");
                d.Block("旧版二进制静态初筛，请安装演示引擎后转换彩排。");
                d.Issue(0,Level.Note,"格式","旧版静态初筛","可能包含历史编辑记录","页序、隐藏页和外链请在演示软件中复核");
                return d;
            }
        }
    }
}
