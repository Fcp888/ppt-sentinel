using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;

namespace Sentinel {
    // No external codec is loaded. Only read signatures and bounded ISO BMFF metadata.
    internal sealed class MediaProbe {
        public string Format="未知格式", Extension="", Video="", Audio="";
        public int Width, Height;
        public double Duration;
        public bool Broken, Iso, Known, Inspectable, TextMasquerade;
        public bool VideoTrack, AudioTrack;
        static int U16(byte[] b,int i) { return (b[i]<<8) | b[i+1]; }
        static uint U32(byte[] b,int i) {
            return (uint)b[i]<<24 | (uint)b[i+1]<<16 | (uint)b[i+2]<<8 | b[i+3];
        }
        static long U64(byte[] b,int i) { return ((long)U32(b,i)<<32) | U32(b,i+4); }
        static string Four(byte[] b,int i) { return Encoding.ASCII.GetString(b,i,4); }
        static void Read(Stream s,byte[] b,int n,CancellationToken cancel) {
            int p=0;
            while (p<n) {
                cancel.ThrowIfCancellationRequested();
                int len=s.Read(b,p,Math.Min(n-p,65536)); if(len==0) throw new EndOfStreamException();
                p+=len;
            }
        }
        public string Profile="", Chroma="";
        public int BitDepth;
        public bool Unsupported { get { return Video=="H.264" && (Profile=="High 10" || Profile.Contains("4:") || BitDepth>8 || Chroma=="4:2:2" || Chroma=="4:4:4"); } }
        void Configuration(byte[] b,int start,int end) {
            long length=U32(b,start);
            if(length<86 || length>end-start)return;
            end=start+(int)length;
            for(int i=start+86;i+8<=end;) {
                long size=U32(b,i);
                if(size<8 || size>end-i)return;
                string kind=Four(b,i+4);
                int p=i+8;
                i+=(int)size;
                if(kind=="hvcC" && Video=="HEVC" && i-p>=23) BitDepth=8+(b[p+17]&7);
                if(kind!="avcC" || Video!="H.264" || i-p<7 || b[p]!=1)continue;
                switch(b[p+1]) {
                    case 66:Profile="Baseline";return;
                    case 77:Profile="Main";return;
                    case 88:Profile="Extended";return;
                    case 100:Profile="High";break;
                    case 110:Profile="High 10";break;
                    case 122:Profile="High 4:2:2";break;
                    case 244:Profile="High 4:4:4";break;
                    case 44:Profile="CAVLC 4:4:4";break;
                    default:return;
                }
                p+=5;
                for(int group=0;group<2;group++) {
                    if(p>=i)return;
                    int count=b[p++]&(group==0?31:255);
                    while(count-->0) {
                        if(i-p<2)return;
                        int n=U16(b,p);p+=2;
                        if(n>i-p)return;
                        p+=n;
                    }
                }
                if(i-p<3)return;
                Chroma=new[]{"4:0:0","4:2:0","4:2:2","4:4:4"}[b[p]&3];
                BitDepth=8+Math.Max(b[p+1]&7,b[p+2]&7);
            }
        }
        void Boxes(byte[] b,int i,int end,int depth) {
            if(depth>6) return;
            while (i+8<=end) {
                long size=U32(b,i); string type=Four(b,i+4);
                int data=i+8;
                if(size==1 && data+8<=end) {size=U64(b,data);data+=8;}
                if(size==0) size=end-i;
                if(size<data-i || size>end-i) return;
                int next=i+(int)size;
                if (type=="trak" || type=="mdia" || type=="minf" || type=="stbl") Boxes(b,data,next,depth+1);
                if (type=="mvhd" && data+20<=next) {
                    bool wide=b[data]==1; int offset=data+(wide?20:12);
                    if(offset+(wide?12:8)<=next) {
                        uint scale=U32(b,offset);
                        long ticks=wide?U64(b,offset+4):U32(b,offset+4);
                        if (scale!=0 && ticks>0 && ticks/(double)scale<604800) Duration=ticks/(double)scale;
                    }
                }
                if (type=="hdlr" && data+12<=next) {
                    string kind=Four(b,data+8);
                    VideoTrack |= kind=="vide"; AudioTrack |= kind=="soun";
                }
                if(type=="stsd" && data+16<=next) {
                    bool isVid=false;
                    switch (Four(b,data+12)) {
                    case "v210":Video="Uncompressed 10-bit 4:2:2";BitDepth=10;Chroma="4:2:2";isVid=true;break;
                    case "2vuy":Video="Uncompressed 4:2:2";Chroma="4:2:2";isVid=true;break;
                    case "apch":case "apcn":case "apcs":case "apco":case "ap4h":case "ap4x":Video="ProRes";isVid=true;break;
                    case "rle ":Video="QT RLE";isVid=true;break;
                    case "avc1": case "avc3": Video="H.264";isVid=true;break;
                    case "hev1": case "hvc1": Video="HEVC";isVid=true;break;
                    case "dvh1": case "dvhe": Video="Dolby Vision";isVid=true;break;
                    case "av01": Video="AV1";isVid=true;break;
                    case "vp09": Video="VP9";isVid=true;break;
                    case "mp4v": Video="MPEG-4";isVid=true;break;
                    case "mjpa": case "mjpb": case "jpeg": Video="MJPEG";isVid=true;break;
                    case "mp4a": Audio="MP4A";break;
                    case "alac": Audio="ALAC";break;
                    case "ac-3": Audio="AC-3";break;
                    case "ec-3": Audio="E-AC-3";break;
                    case "Opus": case "opus": Audio="Opus";break;
                    }
                    if(isVid) Configuration(b,data+8,next);
                    if(isVid && data+44<=next && Width==0) {
                        int w=U16(b,data+40), h=U16(b,data+42);
                        if(w>0 && h>0) {Width=w;Height=h;}
                    }
                }
                i=next;
            }
        }
        void Container(Stream stream,long length,byte[] header,CancellationToken token,int preRead) {
            Iso=Known=true; Format="MP4"; Extension="mp4";
            long pos=0; bool found=false,mdat=false;
            var scratch = new byte[65536];
            int steps=0;
            while (pos+8<=length && steps++<8192) {
                int extra=0;
                if(pos==0) extra=preRead-8;
                else Read(stream,header,8,token);
                string type=Four(header,4);
                long total=U32(header,0);
                long head=8;
                if(total==1) {
                    if(extra>0) { Read(stream,scratch,8-extra,token); Array.Copy(scratch,0,header,8+extra,8-extra); extra=0; total=U64(header,8); }
                    else { Read(stream,header,8,token); total=U64(header,0); }
                    head=16;
                }
                if(total==0) total=length-pos;
                if(total<head || total>length-pos) {Broken=true;return;}
                long rest=total-head;
                if(rest<extra) {Broken=true;return;}
                if(type=="moov") {
                    if(rest>12*1024*1024) return;
                    var m=new byte[(int)rest];
                    if(extra>0) Array.Copy(header,8,m,0,extra);
                    if(m.Length>extra) {
                        int p=extra;
                        while(p<m.Length) {
                            token.ThrowIfCancellationRequested();
                            int len=stream.Read(m,p,Math.Min(m.Length-p,65536)); if(len==0) throw new EndOfStreamException();
                            p+=len;
                        }
                    }
                    Boxes(m,0,m.Length,0); found=true;
                } else {
                    if(type=="mdat" && rest>0) mdat=true;
                    if(found && mdat) break;
                    if(pos+rest > 1024L*1024*1024) return;
                    long toSkip=rest-extra;
                    while (toSkip>0) {
                        int part=(int)Math.Min(scratch.Length,toSkip);
                        Read(stream,scratch,part,token);toSkip-=part;
                    }
                }
                pos+=total;
            }
            if (steps>=8192) return;
            if (!found || !mdat) { Broken=true;return; }
            Inspectable=VideoTrack || AudioTrack;
            if(!VideoTrack && AudioTrack) {Extension="m4a";Format="M4A";}
            if(Video!="") Format+=" · "+Video;
            if(Unsupported) {
                Format+=" "+Profile;
                if(Chroma!="" && Chroma!="4:2:0" && !Profile.Contains(Chroma)) Format+=" "+Chroma;
            }
            if(BitDepth>8 && (Unsupported || Video=="HEVC")) Format+=" ("+BitDepth+"-bit)";
            if(Audio!="") Format+=" · "+Audio;
        }
        // WAV length comes from data bytes and block rate. MP3 supports ID3v2 skip, Xing/Info/VBRI and CBR frames.
        static readonly int[] Mpeg1L3={0,32,40,48,56,64,80,96,112,128,160,192,224,256,320};
        static readonly int[] Mpeg2L3={0,8,16,24,32,40,48,56,64,80,96,112,128,144,160};
        static double WaveSeconds(Stream s,long size,CancellationToken tok) {
            byte[] buf=new byte[4096];
            long pos=12;
            uint rate=0;
            while (pos+8<=size && pos<1048576) {
                Read(s,buf,8,tok);pos+=8;
                var key=Four(buf,0);
                long n=BitConverter.ToUInt32(buf,4);
                if(n>size-pos) break;
                if(key=="data" && rate!=0) return n/(double)rate;
                if(n>1048576) return 0;
                n+=n%2; pos+=n;
                if(key=="fmt " && n>=12) {Read(s,buf,12,tok);rate=BitConverter.ToUInt32(buf,8);n-=12;}
                while(n>0) {int len=(int)Math.Min(buf.Length,n);Read(s,buf,len,tok);n-=len;}
            }
            return 0;
        }
        static double Mp3Seconds(Stream s,byte[] b,int preRead,long length,CancellationToken token) {
            if(length<96) return 0;
            long audioStart=0;
            byte[] head;
            if(b[0]=='I' && b[1]=='D' && b[2]=='3') {
                long id3=((b[6]&127)<<21) | ((b[7]&127)<<14) | ((b[8]&127)<<7) | (b[9]&127);
                if((b[5]&0x10)!=0) id3+=10;
                audioStart=10+id3;
                if(audioStart>=length || id3>16*1024*1024) return 0;
                int alreadyInTag=preRead-10;
                head=new byte[(int)Math.Min(65536,length-audioStart)];
                int gotTotal=0;
                if(id3>=alreadyInTag) {
                    byte[] skip=new byte[65536];
                    long rem=id3-alreadyInTag;
                    while(rem>0) {
                        int chunk=(int)Math.Min(skip.Length,rem);
                        Read(s,skip,chunk,token); rem-=chunk;
                    }
                } else {
                    int carry=alreadyInTag-(int)id3;
                    int copyLen=Math.Min(carry,head.Length);
                    Array.Copy(b,10+(int)id3,head,0,copyLen);
                    gotTotal=copyLen;
                }
                while(gotTotal<head.Length) {
                    token.ThrowIfCancellationRequested();
                    int got=s.Read(head,gotTotal,head.Length-gotTotal); if(got<=0) break; gotTotal+=got;
                }
                if(gotTotal<54) return 0;
                if(gotTotal<head.Length) Array.Resize(ref head,gotTotal);
            } else {
                head=new byte[(int)Math.Min(65536,length)];
                Array.Copy(b,head,preRead);
                int n=preRead;
                while(n<head.Length) {
                    token.ThrowIfCancellationRequested();
                    int got=s.Read(head,n,head.Length-n); if(got<=0) break; n+=got;
                }
                if(n<54) return 0;
                if(n<head.Length) Array.Resize(ref head,n);
            }
            int limit=Math.Min(head.Length-4,16384);
            for(int offset=0;offset<limit;offset++) {
                if(head[offset]!=255 || (head[offset+1]&0xE6)!=0xE2) continue;
                int v=(head[offset+1]>>3)&3, br=(head[offset+2]>>4)&15, r=(head[offset+2]>>2)&3, pad=(head[offset+2]>>1)&1;
                if(v==1 || br==0 || br==15 || r==3) continue;
                int rate=new[]{44100,48000,32000}[r]/(v==3?1:v==2?2:4);
                int kbps=(v==3?Mpeg1L3:Mpeg2L3)[br];
                int spf=v==3?1152:576;
                int frameLen=(v==3?144000:72000)*kbps/rate+pad;
                if(frameLen<24) continue;
                if(offset+frameLen+2<=head.Length && (head[offset+frameLen]!=255 || (head[offset+frameLen+1]&0xE6)!=0xE2)) continue;
                bool single=((head[offset+3]>>6)&3)==3;
                int tag=offset+4+(v==3?(single?17:32):(single?9:17));
                if(tag+12<=head.Length) {
                    string hdr=Four(head,tag);
                    if((hdr=="Xing" || hdr=="Info") && (U32(head,tag+4)&1)!=0)
                        return U32(head,tag+8)*(double)spf/rate;
                }
                if(offset+54<=head.Length && Four(head,offset+36)=="VBRI")
                    return U32(head,offset+50)*(double)spf/rate;
                long audioBytes=length-(audioStart+offset);
                if(audioBytes<=0) return 0;
                double sec=audioBytes*8.0/(kbps*1000.0);
                return sec>0 && sec<604800 ? sec : 0;
            }
            return 0;
        }
        static bool LooksLikeWebText(byte[] b,int count) {
            int i=0;
            if(count>=3 && b[0]==0xEF && b[1]==0xBB && b[2]==0xBF) i=3;
            while(i<count && (b[i]==0x20 || b[i]==0x09 || b[i]==0x0D || b[i]==0x0A)) i++;
            if(count-i<4) return false;
            string head=Encoding.ASCII.GetString(b,i,Math.Min(10,count-i)).ToLowerInvariant();
            return head.StartsWith("<!doc") || head.StartsWith("<html") || head.StartsWith("<?xml") || head.StartsWith("http/") || head.StartsWith("{\"err");
        }
        public static MediaProbe Inspect(ZipArchiveEntry entry,CancellationToken token) {
            var p=new MediaProbe();
            if(entry.Length>=3) using(var head=entry.Open()) {
                int first=head.ReadByte();
                if((first==70||first==67||first==90)&&head.ReadByte()==87&&head.ReadByte()==83){
                    p.Known=true;p.Format="SWF (Flash)";p.Extension="swf";return p;
                }
            }
            if(entry.Length<12) {p.Broken=true;return p;}
            try {
                using(var s=entry.Open()) {
                    var b=new byte[16]; Read(s,b,12,token);
                    if(LooksLikeWebText(b,12)) {p.Broken=true;p.TextMasquerade=true;return p;}
                    string kind=Four(b,0), box=Four(b,4);
                    if(box=="ftyp" || box=="moov" || box=="wide" || box=="mdat" || box=="free" || box=="skip") {
                        bool mov=box=="ftyp"&&Four(b,8)=="qt  ";
                        p.Container(s,entry.Length,b,token,12);
                        if(mov){p.Format="MOV"+p.Format.Substring(3);p.Extension="mov";}
                        return p;
                    }
                    p.Known=true;
                    if(kind=="RIFF") {
                        if(Four(b,8)=="WAVE") {p.Format="WAV";p.Extension="wav";p.Duration=WaveSeconds(s,entry.Length,token);}
                        else if(Four(b,8)=="AVI ") {p.Format="AVI";p.Extension="avi";}
                        else p.Known=false;
                    }
                    else if(kind.StartsWith("ID3") || (b[0]==255 && (b[1]&0xE0)==0xE0)) {
                        if(b[0]==255 && (b[1]&6)==0) {p.Format="AAC";p.Extension="aac";}
                        else {p.Format="MP3";p.Extension="mp3";p.Duration=Mp3Seconds(s,b,12,entry.Length,token);}
                    }
                    else if(kind=="OggS") {p.Format="OGG";p.Extension="ogg";}
                    else if(kind=="fLaC") {p.Format="FLAC";p.Extension="flac";}
                    else if(U32(b,0)==0x1a45dfa3) {p.Format="Matroska / WebM";p.Extension="mkv";}
                    else if(U32(b,0)==0x3026b275) {p.Format="ASF / WMV";p.Extension="wmv";}
                    else if(kind=="MThd") {p.Format="MIDI";p.Extension="mid";}
                    else p.Known=false;
                }
            } catch(EndOfStreamException) {p.Broken=true;}
            catch(InvalidDataException) {p.Broken=true;}
            return p;
        }
    }
}
