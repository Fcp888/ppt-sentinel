using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace Sentinel {
    public sealed class PackResult {
        public string Folder;
        public int Files, MediaCount, PreviewCount, LinkedCopied;
        public long TotalBytes;
    }

    public static class Export {
        public static bool CanBackup(Deck d) {return d.Media.Any(x=>x.Exportable) || d.Slides.Any(s=>File.Exists(s.Preview));}

        public static void Save(Deck d,string path,bool zip,CancellationToken ct,Action<int,string> step) {
            path=Path.GetFullPath(path);
            if(!Path.GetExtension(path).Equals(zip?".zip":".html",StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请保留推荐的导出文件扩展名。");
            if(String.Equals(path,d.OriginalPath,StringComparison.OrdinalIgnoreCase)||String.Equals(path,d.Path,StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("无法覆盖原始文稿。");
            string temp=Path.Combine(Path.GetDirectoryName(path),".pptsentinel-"+Guid.NewGuid().ToString("N")+".tmp");
            try {
                ct.ThrowIfCancellationRequested();
                string html=Report(d);
                if(!zip) File.WriteAllText(temp,html,new UTF8Encoding(false));
                else {
                    step(2,"校验原文稿和备份文件");
                    using(var src=new FileStream(d.Path,FileMode.Open,FileAccess.Read,FileShare.Read))
                    using(var target=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                    using(var pack=new ZipArchive(target,ZipArchiveMode.Create,false,Encoding.UTF8)) {
                        d.Verify(src,ct);
                        using(var writer=new StreamWriter(pack.CreateEntry("放映报告.html").Open(),new UTF8Encoding(false))) writer.Write(html);
                        using(var deck=new ZipArchive(src,ZipArchiveMode.Read,true)) {
                            var list=d.Media.Where(m=>m.Exportable).ToList();
                            int i=0;
                            long total=list.Aggregate(0L,(sum,m)=>checked(sum+m.Size));
                            if(total>8L*1024*1024*1024) throw new InvalidOperationException("按页备份超过 8 GB。请分段备份。");
                            long copied=0;
                            byte[] buffer=new byte[131072];
                            foreach(var m in list) {
                                string label=SafeLabel(m.Name);
                                string filename=String.Format("媒体/{0:0000}-{1}-{2:000}{3}{4}",m.Page,m.Kind,++i,label==""?"":"-"+label,Path.GetExtension(m.Part).ToLowerInvariant());
                                var part=deck.GetEntry(m.Part);
                                using (var input=part.Open())
                                using (var output=pack.CreateEntry(filename,CompressionLevel.NoCompression).Open()) {
                                    int count; long actual=0;
                                    while((count=input.Read(buffer,0,buffer.Length))!=0) {
                                        ct.ThrowIfCancellationRequested();
                                        actual+=count;if(actual>m.Size) throw new InvalidDataException("媒体长度异常，已停止备份。");
                                        output.Write(buffer,0,count);copied+=count;
                                        if(total>0 && copied%2097152<count) step(5+(int)(80*copied/total),"复制第 "+m.Page+" 页的"+m.Kind);
                                    }
                                    if(actual!=m.Size) throw new InvalidDataException("媒体长度校验失败。");
                                }
                            }
                        }
                        step(88,"整理逐页预览");
                        foreach(var s in d.Slides.Where(s=>File.Exists(s.Preview))) {
                            ct.ThrowIfCancellationRequested();
                            pack.CreateEntryFromFile(s.Preview,"预览/"+Util.PreviewName(s.Number),CompressionLevel.NoCompression);
                        }
                    }
                }
                ct.ThrowIfCancellationRequested();
                if(File.Exists(path)) File.Replace(temp,path,null);
                else File.Move(temp,path);
                step(100,"导出完成");
            } finally {try{File.Delete(temp);}catch{}}
        }

        public static void SaveBatchReport(IList<Deck> decks,string path,CancellationToken ct) {
            path=Path.GetFullPath(path);
            if(!Path.GetExtension(path).Equals(".html",StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请保留 .html 扩展名。");
            string temp=Path.Combine(Path.GetDirectoryName(path),".pptsentinel-"+Guid.NewGuid().ToString("N")+".tmp");
            try {
                ct.ThrowIfCancellationRequested();
                File.WriteAllText(temp,BatchReport(decks),new UTF8Encoding(false));
                if(File.Exists(path)) File.Replace(temp,path,null);
                else File.Move(temp,path);
            } finally {try{File.Delete(temp);}catch{}}
        }

        static string CopyVerified(Stream input,string destPath,CancellationToken ct,Action<long> onChunk=null) {
            Directory.CreateDirectory(Path.GetDirectoryName(destPath));
            byte[] buf=new byte[262144];
            using(var hash=SHA256.Create())
            using(var outFile=new FileStream(destPath,FileMode.CreateNew,FileAccess.Write,FileShare.None)) {
                int read;
                while((read=input.Read(buf,0,buf.Length))>0) {
                    ct.ThrowIfCancellationRequested();
                    hash.TransformBlock(buf,0,read,buf,0);
                    outFile.Write(buf,0,read);
                    if(onChunk!=null) onChunk(read);
                }
                hash.TransformFinalBlock(buf,0,0);
                outFile.Flush(true);
                return BitConverter.ToString(hash.Hash).Replace("-","");
            }
        }

        public static PackResult PackToFolder(Deck d,string baseDir,CancellationToken ct,Action<int,string> step) {
            if(d!=null&&d.ConvertedPath==null&&new[]{".ppt",".pps"}.Contains(Path.GetExtension(d.Path).ToLowerInvariant()))
                throw new InvalidOperationException("旧版静态初筛仅支持导出报告，请安装演示引擎后打包。");
            if(d==null) throw new InvalidOperationException("尚未加载文稿。");
            baseDir=Path.GetFullPath(baseDir);
            if(!Directory.Exists(baseDir)) throw new DirectoryNotFoundException("目标目录不存在。");
            string srcDir=Path.GetDirectoryName(d.OriginalPath);
            string stem=SafeLabel(Path.GetFileNameWithoutExtension(d.Name),40);
            if(stem=="") stem="演示文稿";
            string folderName=stem+"_现场放映包";
            string packDir=Path.Combine(baseDir,folderName);
            for(int suffix=2;Directory.Exists(packDir)||File.Exists(packDir);suffix++)
                packDir=Path.Combine(baseDir,folderName+"_"+suffix);

            var linkedFiles=new List<Tuple<Media,string,string>>();
            foreach(var m in d.Media.Where(x=>x.Linked && !x.Missing)) {
                string local=Package.LocalPath(d.OriginalPath,m.Link);
                if(local!=null && File.Exists(local)) {
                    string rel=null;
                    if(local.StartsWith(srcDir+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))
                        rel=local.Substring(srcDir.Length+1);
                    linkedFiles.Add(Tuple.Create(m,local,rel));
                }
            }

            long requiredBytes=(d.ConvertedPath==null?0L:new FileInfo(d.OriginalPath).Length)+d.Size + d.Media.Where(m=>m.Exportable).Sum(m=>m.Size) +
                linkedFiles.Sum(t=>new FileInfo(t.Item2).Length) + 16L*1024*1024;
            try {
                var drive=new DriveInfo(Path.GetPathRoot(baseDir));
                if(drive.IsReady && drive.AvailableFreeSpace<requiredBytes)
                    throw new IOException("目标磁盘可用空间不足（约需 "+Util.Bytes(requiredBytes)+"，当前可用 "+Util.Bytes(drive.AvailableFreeSpace)+"）。");
            } catch(IOException) { throw; } catch {}

            var manifest=new List<Tuple<string,string,long>>();
            Directory.CreateDirectory(packDir);
            try {
                step(2,"校验原文稿完整性");
                using(var src=new FileStream(d.Path,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                    d.Verify(src,ct);
                    src.Position=0;
                    step(8,"写入无锁正式放映文稿");
                    string originalRel=Path.Combine("01-正式放映文稿",d.Name);
                    string deckRel=d.ConvertedPath==null?originalRel:Path.ChangeExtension(originalRel,"pptx");
                    if(d.ConvertedPath!=null) using(var original=File.OpenRead(d.OriginalPath)) {
                        string sha=CopyVerified(original,Path.Combine(packDir,originalRel),ct);
                        if(sha!=d.OriginalHash) throw new InvalidDataException("旧版原稿已变更。");
                        manifest.Add(Tuple.Create(originalRel.Replace('\\','/'),sha,original.Length));
                    }
                    if(d.Slides.Any(s=>File.Exists(s.Preview))) {
                        byte[] data=Fingerprint.Create(d,d.ConvertedPath==null?d.OriginalHash:null);
                        foreach(string rel in new[]{deckRel+Fingerprint.Suffix,Path.GetFileName(deckRel)+Fingerprint.Suffix})
                            using(var ms=new MemoryStream(data))
                                manifest.Add(Tuple.Create(rel.Replace('\\','/'),CopyVerified(ms,Path.Combine(packDir,rel),ct),ms.Length));
                        if(originalRel!=deckRel) {
                            string rel=originalRel+Fingerprint.Suffix;
                            using(var ms=new MemoryStream(Fingerprint.Create(d,d.OriginalHash)))
                                manifest.Add(Tuple.Create(rel.Replace('\\','/'),CopyVerified(ms,Path.Combine(packDir,rel),ct),ms.Length));
                        }
                    }
                    string deckDest=Path.Combine(packDir,deckRel);
                    bool encrypted=d.OriginalHash!=null&&d.ConvertedPath==null;
                    string deckSha;
                    if(encrypted)using(var original=File.OpenRead(d.OriginalPath))deckSha=CopyVerified(original,deckDest,ct);
                    else deckSha=CopyVerified(src,deckDest,ct);
                    if(deckSha!=(encrypted?d.OriginalHash:d.Digest)) throw new InvalidDataException("正式文稿写入校验不一致。");
                    manifest.Add(Tuple.Create(deckRel.Replace('\\','/'),deckSha,encrypted?d.OriginalSize:d.Size));

                    var copiedRel=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    int linkedCount=0;
                    foreach(var lf in linkedFiles.Where(t=>!String.IsNullOrEmpty(t.Item3))) {
                        if(!copiedRel.Add(lf.Item3)) continue;
                        string relTarget=Path.Combine("01-正式放映文稿",lf.Item3);
                        string absTarget=Path.Combine(packDir,relTarget);
                        if(String.Equals(absTarget,deckDest,StringComparison.OrdinalIgnoreCase)) continue;
                        using(var lfStream=new FileStream(lf.Item2,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                            string sha=CopyVerified(lfStream,absTarget,ct);
                            manifest.Add(Tuple.Create(relTarget.Replace('\\','/'),sha,lfStream.Length));
                            linkedCount++;
                        }
                    }

                    step(22,"生成离线报告与控台节目播放清单");
                    string reportRel="00-放映预检与控台节目单.html";
                    byte[] reportBytes=new UTF8Encoding(false).GetBytes(Report(d));
                    using(var ms=new MemoryStream(reportBytes)) {
                        string rSha=CopyVerified(ms,Path.Combine(packDir,reportRel),ct);
                        manifest.Add(Tuple.Create(reportRel,rSha,(long)reportBytes.Length));
                    }

                    src.Position=0;
                    int exportedMedia=0;
                    var cueLines=new List<string>();
                    cueLines.Add("PPT Sentinel 现场备用音视频播放顺序单");
                    cueLines.Add("原稿名称："+d.Name+"（共 "+d.Slides.Count+" 页，可见 "+d.Visible+" 页）");
                    cueLines.Add("导出时间："+Deck.Now());
                    cueLines.Add(new string('─',60));

                    using(var zip=new ZipArchive(src,ZipArchiveMode.Read,true)) {
                        var exportables=d.Media.Where(m=>m.Exportable || (m.Linked && linkedFiles.Any(l=>l.Item1==m))).ToList();
                        long mediaTotal=Math.Max(1L,exportables.Sum(m=>m.Size));
                        long mediaDone=0;
                        int seq=0;
                        foreach(var m in exportables) {
                            ct.ThrowIfCancellationRequested();
                            Slide slide=d.Slides[m.Page-1];
                            string slideLabel=SafeLabel(slide.Title,20);
                            string mediaLabel=SafeLabel(m.Name,24);
                            string ext=m.Exportable?Path.GetExtension(m.Part).ToLowerInvariant():Path.GetExtension(m.Link.Split('?','#')[0]).ToLowerInvariant();
                            if(String.IsNullOrEmpty(ext)) ext=".bin";
                            string baseName=String.Format("P{0:000}_{1}_{2:00}_{3}{4}{5}",
                                m.Page,slideLabel==""?"页面":slideLabel,++seq,m.Kind,mediaLabel==""?"":"_"+mediaLabel,ext);
                            string mRel=Path.Combine("02-备用音视频",baseName);
                            string mDest=Path.Combine(packDir,mRel);
                            string mSha;
                            long mLen;
                            if(m.Exportable) {
                                var entry=zip.GetEntry(m.Part);
                                using(var es=entry.Open()) {
                                    mSha=CopyVerified(es,mDest,ct,chunk=>{
                                        mediaDone+=chunk;
                                        step(26+(int)(44*Math.Min(mediaDone,mediaTotal)/mediaTotal),"导出备用"+m.Kind+" · 第 "+m.Page+" 页");
                                    });
                                }
                                mLen=m.Size;
                            } else {
                                string localFile=linkedFiles.First(l=>l.Item1==m).Item2;
                                using(var ls=new FileStream(localFile,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                                    mLen=ls.Length;
                                    mSha=CopyVerified(ls,mDest,ct);
                                }
                            }
                            manifest.Add(Tuple.Create(mRel.Replace('\\','/'),mSha,mLen));
                            exportedMedia++;
                            cueLines.Add(String.Format("第 {0:00} 页 | {1} | {2} | 触发:{3} | 时长:{4} | 文件: {5}{6}",
                                m.Page,slide.Title,m.Kind,m.Trigger==""?"—":m.Trigger,Util.Time(m.Seconds),baseName,slide.Hidden?" [原页已隐藏]":""));
                        }
                    }
                    if(exportedMedia>0) {
                        string cueRel=Path.Combine("02-备用音视频","00-应急播放顺序单.txt");
                        byte[] cueBytes=new UTF8Encoding(false).GetBytes(String.Join("\r\n",cueLines)+"\r\n");
                        using(var ms=new MemoryStream(cueBytes)) {
                            string cSha=CopyVerified(ms,Path.Combine(packDir,cueRel),ct);
                            manifest.Add(Tuple.Create(cueRel.Replace('\\','/'),cSha,(long)cueBytes.Length));
                        }
                    }

                    step(74,"导出逐页静态画面预览");
                    int previewCount=0;
                    foreach(var s in d.Slides.Where(s=>File.Exists(s.Preview))) {
                        ct.ThrowIfCancellationRequested();
                        string sTitle=SafeLabel(s.Title,24);
                        string pName=String.Format("P{0:000}{1}.jpg",s.Number,sTitle==""?"":"_"+sTitle);
                        string pRel=Path.Combine("03-逐页画面截图",pName);
                        using(var ps=new FileStream(s.Preview,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                            string pSha=CopyVerified(ps,Path.Combine(packDir,pRel),ct);
                            manifest.Add(Tuple.Create(pRel.Replace('\\','/'),pSha,ps.Length));
                            previewCount++;
                        }
                    }

                    step(86,"从目标磁盘回读全部文件校验 SHA-256");
                    for(int k=0;k<manifest.Count;k++) {
                        ct.ThrowIfCancellationRequested();
                        var item=manifest[k];
                        string fullPath=Path.Combine(packDir,item.Item1.Replace('/',Path.DirectorySeparatorChar));
                        using(var checkStream=new FileStream(fullPath,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                            if(checkStream.Length!=item.Item3 || Util.Hash(checkStream,ct)!=item.Item2)
                                throw new InvalidDataException("目标磁盘回读校验失败（"+item.Item1+"），请更换可靠的 U 盘或存储目录后重试。");
                        }
                        step(86+(int)(12.0*(k+1)/manifest.Count),"回读校验 "+Path.GetFileName(item.Item1));
                    }

                    var sumLines=new List<string> {
                        "# PPT Sentinel 现场放映包 SHA-256 磁盘回读校验清单",
                        "# 导出时间: "+Deck.Now(),
                        "# 原稿指纹: "+(d.OriginalHash??d.Digest)+"  "+d.Name,
                        ""
                    };
                    foreach(var item in manifest) sumLines.Add(item.Item2.ToLowerInvariant()+"  "+item.Item1+"  ("+Util.Bytes(item.Item3)+")");
                    File.WriteAllText(Path.Combine(packDir,"SHA256校验清单.txt"),String.Join("\r\n",sumLines)+"\r\n",new UTF8Encoding(false));

                    step(100,"打包与磁盘回读校验完成");
                    return new PackResult {
                        Folder=packDir,
                        Files=manifest.Count+1,
                        MediaCount=exportedMedia,
                        PreviewCount=previewCount,
                        LinkedCopied=linkedCount,
                        TotalBytes=manifest.Sum(x=>x.Item3)
                    };
                }
            } catch {
                try { if(Directory.Exists(packDir)) Directory.Delete(packDir,true); } catch {}
                throw;
            }
        }

        static string SafeLabel(string text,int maxLen=28) {
            if(String.IsNullOrWhiteSpace(text)) return "";
            var bad=new HashSet<char>(Path.GetInvalidFileNameChars().Concat(new[]{'/','\\',':','*','?','"','<','>','|'}));
            var sb=new StringBuilder();
            foreach(char ch in text.Trim()) {
                if(Char.IsControl(ch) || bad.Contains(ch)) sb.Append('_');
                else sb.Append(ch);
            }
            string clean=Util.Trim(sb.ToString(),maxLen).Trim(' ','.','_','-').Replace("…","");
            return clean;
        }
        static string H(object text) {return WebUtility.HtmlEncode(Convert.ToString(text));}
        static string Cells(params object[] values) {return "<tr>"+String.Join("",values.Select(v=>"<td>"+H(v)+"</td>"))+"</tr>";}

        const string ReportCss=@"*{box-sizing:border-box}body{margin:0;color:#17233e;background:#f1f5fb;font:15px/1.65 'Segoe UI','Microsoft YaHei UI',sans-serif}
main{max-width:1100px;margin:32px auto;background:white;border-radius:18px;padding:38px 4.5%;box-shadow:0 10px 50px #2033590d}
header{display:flex;align-items:center;justify-content:space-between;gap:24px;color:#526581;font-size:13px}
header strong{font-size:17px;color:#2159db;letter-spacing:.2px}h1{font-size:28px;line-height:1.4;margin:24px 0 6px;overflow-wrap:anywhere}h2{font-size:19px;margin:30px 0 10px}
p{color:#526581;margin:5px 0 12px;overflow-wrap:anywhere}.summary{display:grid;grid-template-columns:repeat(auto-fit,minmax(116px,1fr));gap:10px;margin:22px 0}
.summary div{padding:13px 18px;background:#f2f6ff;border-radius:12px;font-size:13px;color:#425573}
b{display:block;font-size:26px;color:#17356e}.Error{color:#bc302e}.Caution{color:#935000}.Note{color:#225bc5}.Ok{color:#087e67}
article{border:1px solid #e2e9f3;border-radius:12px;margin:10px 0;padding:12px 18px;break-inside:avoid}
article p{margin:3px 0}aside{background:#f5f8fd;padding:14px 18px;border-radius:10px;color:#405574;overflow-wrap:anywhere}
table{border-collapse:collapse;width:100%;font-size:14px}thead{background:#edf3fc;color:#435d85}td,th{text-align:left;padding:9px 10px;border-bottom:1px solid #e5ebf5;overflow-wrap:anywhere;vertical-align:top}
td:first-child,th:first-child{white-space:nowrap}tr{break-inside:avoid}.sub{display:block;color:#64748f;font-size:12.5px;margin-top:2px}
footer{border-top:1px solid #dde4f0;color:#596982;font-size:12px;padding-top:16px;margin-top:26px;overflow-wrap:anywhere}
section{overflow:auto}li{list-style:none;padding:5px 0}ul{padding-left:0}
@media(max-width:700px){body{font-size:14px}main{margin:0;padding:20px}h1{font-size:22px}table{min-width:630px}header{flex-wrap:wrap}}
@media print{body,main{background:white;box-shadow:none;margin:0;padding:0}body,table{font-size:10pt}h2{break-after:avoid}section{overflow:visible}table{min-width:0}.summary div,aside{border:1px solid #dae4f5}}";

        public static string Report(Deck d) {
            var b=new StringBuilder();
            b.Append(@"<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width, initial-scale=1'>
<meta http-equiv='Content-Security-Policy' content=""default-src 'none';style-src 'unsafe-inline'""><title>放映预检与节目单 · "+H(d.Name)+"</title><style>"+ReportCss+@"</style></head><body><main><header><strong>▶ &nbsp; PPT Sentinel</strong><span>放映预检报告与控台节目单　"+H(d.ScanTime)+@"</span></header>
<h1>"+H(d.Name)+"</h1><p>"+H(Util.Bytes(d.Size))+"　·　"+H(d.Aspect)+"　·　"+d.Slides.Count+" 页，隐藏 "+(d.Slides.Count-d.Visible)+" 页　·　"+d.Media.Count(x=>x.Kind=="视频")+" 个视频，"+d.Media.Count(x=>x.Kind=="音频")+" 个音频</p>");
            b.Append("<div class='summary'><div><b class='Error'>"+d.Errors+"</b>故障</div><div><b class='Caution'>"+d.Warnings+"</b>注意</div><div><b>"+d.Notes+"</b>提示</div><div><b>"+d.Viewed+" / "+d.Visible+"</b>彩排到达页</div><div><b>"+d.Checked.Count(x=>x)+" / "+d.Checked.Length+"</b>现场确认</div></div>");
            if(d.Changed()) b.Append("<p class='Caution'>文稿已更改或移动。本报告对应检查时的版本，请重新检查。</p>");
            b.Append("<h2>"+H(String.IsNullOrEmpty(d.PowerPoint)?"放映检查":d.PowerPoint)+" · "+H(d.Stage)+"</h2>");
            b.Append("<aside>"+(d.StageTime==""?"未进行实际放映。"+H(d.BlockReason):H(d.StageTime+"　"+(d.Full?"全长":"快速")+"　"+d.StageDetail))+"<br>彩排按文件页序定位可见页，静音取样。主动试播表示调用播放后才观察到进度。全长模式观察至接近片尾，不能验证每一帧。"+H(Util.OfflineNotice)+"</aside>");
            b.Append("<h2>检查发现</h2>");
            if(d.Issues.Count==0) b.Append("<p>本次检查范围内未发现明显问题，仍需现场核实。</p>");
            foreach(var issue in d.Issues.OrderByDescending(f=>f.Level).ThenBy(f=>f.Page)) {
                b.Append("<article><strong class='"+issue.Level+"'>"+H(issue.Severity)+"　"+H(issue.Location)+"　"+H(issue.Title)+"</strong><p>"+H(issue.Evidence)+"</p>"+H(issue.Advice)+"</article>");
            }
            if(d.Media.Count>0) {
                b.Append("<h2>音视频清单</h2><section><table><thead>"+Cells("页","对象","来源 / 触发","规格 / 时长","实测","播放器记录")+"</thead><tbody>");
                foreach(var m in d.Media) {
                    string srcTrig=m.Source+(m.Trigger!=""?" · "+m.Trigger:"");
                    string spec=String.Join(" · ",new[]{m.Spec,m.Seconds>0?Util.Time(m.Seconds):"",m.Size>0?Util.Bytes(m.Size):""}.Where(x=>!String.IsNullOrEmpty(x)));
                    b.Append(Cells(m.Page,m.Kind+" · "+m.Name,srcTrig,spec==""?"—":spec,m.Status,m.Evidence));
                }
                b.Append("</tbody></table></section>");
            }
            b.Append("<h2>控台节目播放清单（放映顺序）</h2><section><table><thead>"+Cells("页","节目标题 / 控台备注","换页 / 动画","本页音视频","彩排状态")+"</thead><tbody>");
            foreach(var s in d.Slides) {
                string cueMedia=s.Assets.Count==0?"—":String.Join("；",s.Assets.Select(m=>m.Kind+":"+Util.Trim(m.Name,18)+(m.Seconds>0?" ("+Util.Time(m.Seconds)+")":"")));
                string stepInfo=s.Transition+(s.Clicks>0?" · "+s.Clicks+" 次点击":"");
                b.Append("<tr><td>"+H(s.Number)+"</td><td>"+H(s.Title)+(s.Notes!=""?"<span class='sub'>备注："+H(Util.Trim(s.Notes,90))+"</span>":"")+"</td><td>"+H(stepInfo)+"</td><td>"+H(cueMedia)+"</td><td>"+H(s.Status)+"</td></tr>");
            }
            b.Append("</tbody></table></section><h2>现场确认</h2><ul>");
            for(int i=0;i<Deck.Checklist.Length;i++)
                b.Append("<li>"+(d.Checked[i]?"☑ 已确认　":"☐ 待确认　")+H(Deck.Checklist[i])+"</li>");
            b.Append("</ul><footer>PPT Sentinel 0.4.0 · 离线报告与控台节目单　/　导出于 "+H(Deck.Now())+"<br>文件 SHA-256　"+H(d.OriginalHash??d.Digest)+"<br>字体依据显式声明和主题进行初筛。图片检查核对引用和文件头。未测项不代表通过，复杂动画、输出效果请手动确认。</footer></main></body></html>");
            return b.ToString();
        }

        public static string BatchReport(IList<Deck> decks) {
            var b=new StringBuilder();
            int errDecks=decks.Count(x=>x.Errors>0);
            int warnDecks=decks.Count(x=>x.Errors==0 && x.Warnings>0);
            int cleanDecks=decks.Count(x=>x.Errors==0 && x.Warnings==0);
            int stagedDecks=decks.Count(x=>x.Completed);
            b.Append(@"<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width, initial-scale=1'>
<meta http-equiv='Content-Security-Policy' content=""default-src 'none';style-src 'unsafe-inline'""><title>批量放映预检汇总 · "+decks.Count+" 份文稿</title><style>"+ReportCss+@"</style></head><body><main><header><strong>▶ &nbsp; PPT Sentinel</strong><span>批量放映预检汇总报告　"+H(Deck.Now())+@"</span></header>
<h1>批量放映预检汇总</h1><p>共检查 "+decks.Count+" 份演示文稿　·　累计 "+decks.Sum(x=>x.Slides.Count)+" 页　·　"+decks.Sum(x=>x.Media.Count)+" 个音视频对象</p>");
            b.Append("<div class='summary'><div><b>"+decks.Count+"</b>文稿总数</div><div><b class='Error'>"+errDecks+"</b>含故障文稿</div><div><b class='Caution'>"+warnDecks+"</b>需注意文稿</div><div><b class='Ok'>"+cleanDecks+"</b>无风险文稿</div><div><b>"+stagedDecks+" / "+decks.Count+"</b>已完成彩排</div></div>");
            b.Append("<h2>总览清单</h2><section><table><thead>"+Cells("#","文稿名称","页数","音视频","检查状态","彩排状态","关键风险摘要")+"</thead><tbody>");
            for(int i=0;i<decks.Count;i++) {
                var d=decks[i];
                string badge=d.Errors>0?("故障 "+d.Errors):d.Warnings>0?("注意 "+d.Warnings):"通过";
                var topIssues=d.Issues.Where(x=>x.Level!=Level.Note).OrderByDescending(x=>x.Level).Take(2).Select(x=>x.Location+x.Title).ToArray();
                string summary=topIssues.Length>0?String.Join("；",topIssues):(d.Notes>0?d.Notes+" 项提示":"未发现明显风险");
                b.Append(Cells(i+1,d.Name,d.Visible+"/"+d.Slides.Count,d.Media.Count,badge,d.Stage,summary));
            }
            b.Append("</tbody></table></section>");
            var attention=decks.Where(x=>x.Errors>0 || x.Warnings>0).ToList();
            b.Append("<h2>需处理文稿明细</h2>");
            if(attention.Count==0) b.Append("<p>所有文稿均未检出故障或注意项，仍建议在现场核实投影与音响输出。</p>");
            foreach(var d in attention) {
                b.Append("<article><strong>"+H(d.Name)+"</strong><p>"+d.Slides.Count+" 页 · "+d.Media.Count+" 个媒体 · SHA-256 "+H((d.OriginalHash??d.Digest).Substring(0,16))+"…</p>");
                foreach(var iss in d.Issues.Where(x=>x.Level!=Level.Note).OrderByDescending(x=>x.Level).ThenBy(x=>x.Page).Take(12))
                    b.Append("<p><span class='"+iss.Level+"'>["+H(iss.Severity)+" · "+H(iss.Location)+"]</span> "+H(iss.Title)+" — "+H(iss.Evidence)+"（"+H(iss.Advice)+"）</p>");
                b.Append("</article>");
            }
            b.Append("<footer>PPT Sentinel 0.4.0 · 批量预检汇总报告　/　导出于 "+H(Deck.Now())+"<br>"+H(Util.OfflineNotice)+"</footer></main></body></html>");
            return b.ToString();
        }
    }
}
