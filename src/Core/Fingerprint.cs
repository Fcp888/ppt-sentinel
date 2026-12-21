#if CROSS_PLATFORM
namespace Sentinel {
    internal static class Fingerprint {
        internal static void Compare(Deck d,int only) {
            if(System.IO.File.Exists(d.OriginalPath+".sentinel-fp.json"))
                d.StageDetail=Lang.T("画面基准比对需在 Windows 桌面版运行。","Visual comparison requires the Windows desktop app.");
        }
    }
}
#else
using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Runtime.Serialization.Json;

namespace Sentinel {
    public sealed class Fingerprint {
        public sealed class Page {
            public int Number;
            public string Title, Hex;
        }
        public int Count;
        public string Digest;
        public Page[] Pages;
        public const string Suffix=".sentinel-fp.json";

        public int Version;
        const int W=64,H=36,N=W*H;
        internal static byte[] Grid(string path) {
            var cells=new byte[N*5];
            using(var source=Image.FromFile(path))
            using(var small=new Bitmap(source,W*10,H*10)){
                for(int i=0;i<N;i++){
                    int r=0,g=0,b=0,l=0,edge=0;
                    for(int y=0;y<10;y++){
                        int previous=0;
                        for(int x=0;x<10;x++){
                            Color c=small.GetPixel(i%W*10+x,i/W*10+y);
                            int v=(299*c.R+587*c.G+114*c.B)/1000;
                            r+=c.R;g+=c.G;b+=c.B;l+=v;
                            if(x>0)edge+=Math.Abs(v-previous);
                            previous=v;
                        }
                    }
                    int j=i*5;
                    cells[j]=(byte)(r/100);cells[j+1]=(byte)(g/100);cells[j+2]=(byte)(b/100);
                    cells[j+3]=(byte)(l/100);cells[j+4]=(byte)(edge/90);
                }
            }
            return cells;
        }
        static void Overlay(Slide s,bool[] hit){
            string path=Path.Combine(Path.GetDirectoryName(s.Preview),Path.GetFileNameWithoutExtension(Util.PreviewName(s.Number))+"-diff.png");
            using(var bmp=new Bitmap(s.Preview))
            using(var g=Graphics.FromImage(bmp))
            using(var pen=new Pen(Color.Red,2))
            using(var brush=new SolidBrush(Color.FromArgb(40,255,0,0))){
                for(int i=0;i<N;i++)if(hit[i]){
                    var q=new System.Collections.Generic.Queue<int>();q.Enqueue(i);hit[i]=false;
                    int left=W,right=0,top=H,bottom=0;
                    while(q.Count>0){
                        int k=q.Dequeue(),x=k%W,y=k/W;
                        left=Math.Min(x,left);right=Math.Max(x+1,right);top=Math.Min(y,top);bottom=Math.Max(y+1,bottom);
                        for(int u=Math.Max(0,y-1);u<=Math.Min(H-1,y+1);u++)
                            for(int v=Math.Max(0,x-1);v<=Math.Min(W-1,x+1);v++)
                                if(hit[u*W+v]){hit[u*W+v]=false;q.Enqueue(u*W+v);}
                    }
                    var rect=Rectangle.FromLTRB(left*bmp.Width/W,top*bmp.Height/H,right*bmp.Width/W-1,bottom*bmp.Height/H-1);
                    g.FillRectangle(brush,rect);g.DrawRectangle(pen,rect);
                }
                bmp.Save(path,System.Drawing.Imaging.ImageFormat.Png);s.PreviewDiff=path;
            }
        }
        static DataContractJsonSerializer Serializer() {
            return new DataContractJsonSerializer(typeof(Fingerprint));
        }
        internal static byte[] Create(Deck d,string digest=null) {
            var fp=new Fingerprint{Version=2,Count=d.Slides.Count,Digest=digest??d.Digest,
                Pages=d.Slides.Where(s=>File.Exists(s.Preview)).Select(s=>new Page{
                    Number=s.Number,Title=s.Title,Hex=BitConverter.ToString(Grid(s.Preview)).Replace("-","")
                }).ToArray()};
            using(var ms=new MemoryStream()){Serializer().WriteObject(ms,fp);return ms.ToArray();}
        }
        internal static void Compare(Deck d,int only) {
            string path=d.OriginalPath+Suffix;
            if(!File.Exists(path)) return;
            try {
                Fingerprint fp;
                using(var stream=File.OpenRead(path)) {
                    if(stream.Length>80000000) throw new InvalidDataException();
                    fp=(Fingerprint)Serializer().ReadObject(stream);
                }
                if(fp.Version!=2||fp.Count!=d.Slides.Count||fp.Digest!=(d.OriginalHash??d.Digest)) throw new InvalidDataException();
                var pages=fp.Pages.ToDictionary(p=>p.Number);
                int count=0;
                foreach(var s in d.Slides.Where(x=>only==0||x.Number==only)) {
                    Page page;
                    if(!File.Exists(s.Preview)||!pages.TryGetValue(s.Number,out page)) continue;
                    if(page.Hex.Length!=N*10) throw new InvalidDataException();
                    var grid=Grid(s.Preview);
                    var delta=new double[N];
                    for(int k=0;k<grid.Length;k++){
                        double diff=Math.Abs(grid[k]-Convert.ToByte(page.Hex.Substring(k*2,2),16));
                        delta[k/5]=Math.Max(delta[k/5],diff/2.55);
                    }
                    count++;
                    if(delta.Average()>2||delta.Max()>8||delta.Count(v=>v>4)>=3){
                        Overlay(s,delta.Select(v=>v>4).ToArray());
                        d.Issue(s.Number,Level.Caution,"实测","第 "+s.Number+" 页渲染画面与原机基准存在差异",
                            String.Format("平均差异 {0:F2}% · 局部最大 {1:F2}%",delta.Average(),delta.Max()),
                            "打开该页预览，核对字体错行、乱码或图像丢失。");
                    }
                }
                d.StageDetail=(count>0?"已完成跨机画面基准比对（"+count+" 页）。":"没有可比对的预览页。")+d.StageDetail;
            } catch(Exception) {d.StageDetail="画面基准损坏或与文稿不匹配，已跳过比对。"+d.StageDetail;}
        }
    }
}

#endif
