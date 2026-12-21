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
                throw new InvalidOperationException(Lang.T("请保留推荐的导出文件扩展名。","Keep the suggested file extension."));
            if(String.Equals(path,d.OriginalPath,StringComparison.OrdinalIgnoreCase)||String.Equals(path,d.Path,StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException(Lang.T("无法覆盖原始文稿。","Cannot overwrite the original deck."));
            string temp=Path.Combine(Path.GetDirectoryName(path),".pptsentinel-"+Guid.NewGuid().ToString("N")+".tmp");
            try {
                ct.ThrowIfCancellationRequested();
                string html=Report(d);
                if(!zip) File.WriteAllText(temp,html,new UTF8Encoding(false));
                else {
                    step(2,Lang.T("校验原文稿和备份文件","Checking deck and backups"));
                    using(var src=new FileStream(d.Path,FileMode.Open,FileAccess.Read,FileShare.Read))
                    using(var target=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                    using(var pack=new ZipArchive(target,ZipArchiveMode.Create,false,Encoding.UTF8)) {
                        d.Verify(src,ct);
                        using(var writer=new StreamWriter(pack.CreateEntry(Lang.T("放映报告.html","Report.html")).Open(),new UTF8Encoding(false))) writer.Write(html);
                        using(var deck=new ZipArchive(src,ZipArchiveMode.Read,true)) {
                            var list=d.Media.Where(m=>m.Exportable).ToList();
                            int i=0;
                            long total=list.Aggregate(0L,(sum,m)=>checked(sum+m.Size));
                            if(total>8L*1024*1024*1024) throw new InvalidOperationException(Lang.T("按页备份超过 8 GB。请分段备份。","Slide backups exceed 8 GB. Split the deck."));
                            long copied=0;
                            byte[] buffer=new byte[131072];
                            foreach(var m in list) {
                                string label=SafeLabel(m.NameText);
                                string filename=String.Format(Lang.T("媒体/{0:0000}-{1}-{2:000}{3}{4}","media/{0:0000}-{1}-{2:000}{3}{4}"),m.Page,m.KindText,++i,label==""?"":"-"+label,Path.GetExtension(m.Part).ToLowerInvariant());
                                var part=deck.GetEntry(m.Part);
                                using (var input=part.Open())
                                using (var output=pack.CreateEntry(filename,CompressionLevel.NoCompression).Open()) {
                                    int count; long actual=0;
                                    while((count=input.Read(buffer,0,buffer.Length))!=0) {
                                        ct.ThrowIfCancellationRequested();
                                        actual+=count;if(actual>m.Size) throw new InvalidDataException(Lang.T("媒体长度异常，已停止备份。","Invalid media length. Backup stopped."));
                                        output.Write(buffer,0,count);copied+=count;
                                        if(total>0 && copied%2097152<count) step(5+(int)(80*copied/total),Lang.T("复制第 ","Copying slide ")+m.Page+Lang.T(" 页的"," media: ")+m.KindText);
                                    }
                                    if(actual!=m.Size) throw new InvalidDataException(Lang.T("媒体长度校验失败。","Media length mismatch."));
                                }
                            }
                        }
                        step(88,Lang.T("整理逐页预览","Collecting previews"));
                        foreach(var s in d.Slides.Where(s=>File.Exists(s.Preview))) {
                            ct.ThrowIfCancellationRequested();
                            pack.CreateEntryFromFile(s.Preview,Lang.T("预览/","previews/")+Util.PreviewName(s.Number),CompressionLevel.NoCompression);
                        }
                    }
                }
                ct.ThrowIfCancellationRequested();
                if(File.Exists(path)) File.Replace(temp,path,null);
                else File.Move(temp,path);
                step(100,Lang.T("导出完成","Export complete"));
            } finally {try{File.Delete(temp);}catch{}}
        }

        public static void SaveBatchReport(IList<Deck> decks,string path,CancellationToken ct) {
            path=Path.GetFullPath(path);
            if(!Path.GetExtension(path).Equals(".html",StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException(Lang.T("请保留 .html 扩展名。","Keep the .html extension."));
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
                throw new InvalidOperationException(Lang.T("旧版静态初筛仅支持导出报告，请安装演示引擎后打包。","Legacy static checks support reports only. Install a presentation engine to pack."));
            if(d==null) throw new InvalidOperationException(Lang.T("尚未加载文稿。","No deck loaded."));
            baseDir=Path.GetFullPath(baseDir);
            if(!Directory.Exists(baseDir)) throw new DirectoryNotFoundException(Lang.T("目标目录不存在。","Destination folder missing."));
            string srcDir=Path.GetDirectoryName(d.OriginalPath);
            string stem=SafeLabel(Path.GetFileNameWithoutExtension(d.Name),40);
            if(stem=="") stem=Lang.T("演示文稿","Presentation");
            string folderName=stem+Lang.T("_现场放映包","_Stage-Kit");
            string packDir=Path.Combine(baseDir,folderName);
            for(int suffix=2;Directory.Exists(packDir)||File.Exists(packDir);suffix++)
                packDir=Path.Combine(baseDir,folderName+"_"+suffix);

            var linkedFiles=new List<Tuple<Media,string,string>>();
            foreach(var m in d.Media.Where(x=>x.Linked && !x.Missing)) {
                string local=Package.LocalPath(d.OriginalPath,m.Link);
                if(local!=null && File.Exists(local)) {
                    string rel=null;
                    if(local.StartsWith(srcDir+Path.DirectorySeparatorChar,Path.DirectorySeparatorChar=='/'?StringComparison.Ordinal:StringComparison.OrdinalIgnoreCase))
                        rel=local.Substring(srcDir.Length+1);
                    linkedFiles.Add(Tuple.Create(m,local,rel));
                }
            }

            long requiredBytes=(d.ConvertedPath==null?0L:new FileInfo(d.OriginalPath).Length)+d.Size + d.Media.Where(m=>m.Exportable).Sum(m=>m.Size) +
                linkedFiles.Sum(t=>new FileInfo(t.Item2).Length) + 16L*1024*1024;
            try {
                var drive=new DriveInfo(Path.GetPathRoot(baseDir));
                if(drive.IsReady && drive.AvailableFreeSpace<requiredBytes)
                    throw new IOException(Lang.T("目标磁盘可用空间不足（约需 ","Insufficient space (required: ")+Util.Bytes(requiredBytes)+Lang.T("，当前可用 ",", available: ")+Util.Bytes(drive.AvailableFreeSpace)+"）。");
            } catch(IOException) { throw; } catch {}

            var manifest=new List<Tuple<string,string,long>>();
            Directory.CreateDirectory(packDir);
            try {
                step(2,Lang.T("校验原文稿完整性","Checking source integrity"));
                using(var src=new FileStream(d.Path,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                    d.Verify(src,ct);
                    src.Position=0;
                    step(8,Lang.T("写入无锁正式放映文稿","Writing unlocked presentation"));
                    string originalRel=Path.Combine(Lang.T("01-正式放映文稿","01-Presentation"),d.Name);
                    string deckRel=d.ConvertedPath==null?originalRel:Path.ChangeExtension(originalRel,"pptx");
                    if(d.ConvertedPath!=null) using(var original=File.OpenRead(d.OriginalPath)) {
                        string sha=CopyVerified(original,Path.Combine(packDir,originalRel),ct);
                        if(sha!=d.OriginalHash) throw new InvalidDataException(Lang.T("旧版原稿已变更。","Legacy source changed."));
                        manifest.Add(Tuple.Create(originalRel.Replace('\\','/'),sha,original.Length));
                    }
#if !CROSS_PLATFORM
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
#endif
                    string deckDest=Path.Combine(packDir,deckRel);
                    bool encrypted=d.OriginalHash!=null&&d.ConvertedPath==null;
                    string deckSha;
                    if(encrypted)using(var original=File.OpenRead(d.OriginalPath))deckSha=CopyVerified(original,deckDest,ct);
                    else deckSha=CopyVerified(src,deckDest,ct);
                    if(deckSha!=(encrypted?d.OriginalHash:d.Digest)) throw new InvalidDataException(Lang.T("正式文稿写入校验不一致。","Presentation verification failed."));
                    manifest.Add(Tuple.Create(deckRel.Replace('\\','/'),deckSha,encrypted?d.OriginalSize:d.Size));

                    var copiedRel=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    int linkedCount=0;
                    foreach(var lf in linkedFiles.Where(t=>!String.IsNullOrEmpty(t.Item3))) {
                        if(!copiedRel.Add(lf.Item3)) continue;
                        string relTarget=Path.Combine(Lang.T("01-正式放映文稿","01-Presentation"),lf.Item3);
                        string absTarget=Path.Combine(packDir,relTarget);
                        if(String.Equals(absTarget,deckDest,StringComparison.OrdinalIgnoreCase)) continue;
                        using(var lfStream=new FileStream(lf.Item2,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                            string sha=CopyVerified(lfStream,absTarget,ct);
                            manifest.Add(Tuple.Create(relTarget.Replace('\\','/'),sha,lfStream.Length));
                            linkedCount++;
                        }
                    }

                    step(22,Lang.T("生成离线报告与控台节目播放清单","Generating offline report and cue sheet"));
                    string reportRel=Lang.T("00-放映预检与控台节目单.html","00-Preflight-Cue-Sheet.html");
                    byte[] reportBytes=new UTF8Encoding(false).GetBytes(Report(d));
                    using(var ms=new MemoryStream(reportBytes)) {
                        string rSha=CopyVerified(ms,Path.Combine(packDir,reportRel),ct);
                        manifest.Add(Tuple.Create(reportRel,rSha,(long)reportBytes.Length));
                    }

                    src.Position=0;
                    int exportedMedia=0;
                    var cueLines=new List<string>();
                    cueLines.Add(Lang.T("PPT Sentinel 现场备用音视频播放顺序单","PPT Sentinel emergency playback order"));
                    cueLines.Add(Lang.T("原稿名称：","Source: ")+d.Name+Lang.T("（共 "," (total: ")+d.Slides.Count+Lang.T(" 页，可见 "," slides, visible: ")+d.Visible+Lang.T(" 页）"," slides)"));
                    cueLines.Add(Lang.T("导出时间：","Exported: ")+Deck.Now());
                    cueLines.Add(new string('─',60));

                    using(var zip=new ZipArchive(src,ZipArchiveMode.Read,true)) {
                        var exportables=d.Media.Where(m=>m.Exportable || (m.Linked && linkedFiles.Any(l=>l.Item1==m))).ToList();
                        long mediaTotal=Math.Max(1L,exportables.Sum(m=>m.Size));
                        long mediaDone=0;
                        int seq=0;
                        foreach(var m in exportables) {
                            ct.ThrowIfCancellationRequested();
                            Slide slide=d.Slides[m.Page-1];
                            string slideLabel=SafeLabel(slide.TitleText,20);
                            string mediaLabel=SafeLabel(m.NameText,24);
                            string ext=m.Exportable?Path.GetExtension(m.Part).ToLowerInvariant():Path.GetExtension(m.Link.Split('?','#')[0]).ToLowerInvariant();
                            if(String.IsNullOrEmpty(ext)) ext=".bin";
                            string baseName=String.Format("P{0:000}_{1}_{2:00}_{3}{4}{5}",
                                m.Page,slideLabel==""?Lang.T("页面","Slide"):slideLabel,++seq,m.KindText,mediaLabel==""?"":"_"+mediaLabel,ext);
                            string mRel=Path.Combine(Lang.T("02-备用音视频","02-Backup-Media"),baseName);
                            string mDest=Path.Combine(packDir,mRel);
                            string mSha;
                            long mLen;
                            if(m.Exportable) {
                                var entry=zip.GetEntry(m.Part);
                                using(var es=entry.Open()) {
                                    mSha=CopyVerified(es,mDest,ct,chunk=>{
                                        mediaDone+=chunk;
                                        step(26+(int)(44*Math.Min(mediaDone,mediaTotal)/mediaTotal),Lang.T("导出备用","Exporting backup ")+m.KindText+Lang.T(" · 第 "," · Slide ")+m.Page+Lang.T(" 页",""));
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
                            cueLines.Add(String.Format(Lang.T("第 {0:00} 页 | {1} | {2} | 触发:{3} | 时长:{4} | 文件: {5}{6}","Slide {0:00} / {1} / {2} / Trigger: {3} / Duration: {4} / File: {5}{6}"),
                                m.Page,slide.TitleText,m.KindText,m.Trigger==""?"—":m.TriggerText,Lang.Tr(Util.Time(m.Seconds)),baseName,slide.Hidden?Lang.T(" [原页已隐藏]"," [hidden]"):""));
                        }
                    }
                    if(exportedMedia>0) {
                        string cueRel=Path.Combine(Lang.T("02-备用音视频","02-Backup-Media"),Lang.T("00-应急播放顺序单.txt","00-Emergency-Playback-Order.txt"));
                        byte[] cueBytes=new UTF8Encoding(false).GetBytes(String.Join("\r\n",cueLines)+"\r\n");
                        using(var ms=new MemoryStream(cueBytes)) {
                            string cSha=CopyVerified(ms,Path.Combine(packDir,cueRel),ct);
                            manifest.Add(Tuple.Create(cueRel.Replace('\\','/'),cSha,(long)cueBytes.Length));
                        }
                    }

                    step(74,Lang.T("导出逐页静态画面预览","Exporting slide previews"));
                    int previewCount=0;
                    foreach(var s in d.Slides.Where(s=>File.Exists(s.Preview))) {
                        ct.ThrowIfCancellationRequested();
                        string sTitle=SafeLabel(s.TitleText,24);
                        string pName=String.Format("P{0:000}{1}.jpg",s.Number,sTitle==""?"":"_"+sTitle);
                        string pRel=Path.Combine(Lang.T("03-逐页画面截图","03-Slide-Previews"),pName);
                        using(var ps=new FileStream(s.Preview,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                            string pSha=CopyVerified(ps,Path.Combine(packDir,pRel),ct);
                            manifest.Add(Tuple.Create(pRel.Replace('\\','/'),pSha,ps.Length));
                            previewCount++;
                        }
                    }

                    step(86,Lang.T("从目标磁盘回读全部文件校验 SHA-256","Reading files back to verify SHA-256 hashes"));
                    for(int k=0;k<manifest.Count;k++) {
                        ct.ThrowIfCancellationRequested();
                        var item=manifest[k];
                        string fullPath=Path.Combine(packDir,item.Item1.Replace('/',Path.DirectorySeparatorChar));
                        using(var checkStream=new FileStream(fullPath,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                            if(checkStream.Length!=item.Item3 || Util.Hash(checkStream,ct)!=item.Item2)
                                throw new InvalidDataException(Lang.T("目标磁盘回读校验失败（","Readback failed (")+item.Item1+Lang.T("），请更换可靠的 U 盘或存储目录后重试。","). Try another USB drive or folder."));
                        }
                        step(86+(int)(12.0*(k+1)/manifest.Count),Lang.T("回读校验 ","Verifying ")+Path.GetFileName(item.Item1));
                    }

                    var sumLines=new List<string> {
                        Lang.T("# PPT Sentinel 现场放映包 SHA-256 磁盘回读校验清单","# PPT Sentinel stage kit SHA-256 readback manifest"),
                        Lang.T("# 导出时间: ","# Exported: ")+Deck.Now(),
                        Lang.T("# 原稿指纹: ","# Source hash: ")+(d.OriginalHash??d.Digest)+"  "+d.Name,
                        ""
                    };
                    foreach(var item in manifest) sumLines.Add(item.Item2.ToLowerInvariant()+"  "+item.Item1+"  ("+Util.Bytes(item.Item3)+")");
                    File.WriteAllText(Path.Combine(packDir,Lang.T("SHA256校验清单.txt","SHA256SUMS.txt")),String.Join("\r\n",sumLines)+"\r\n",new UTF8Encoding(false));

                    step(100,Lang.T("打包与磁盘回读校验完成","Packing and verification complete"));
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
            b.Append(@"<!doctype html><html lang="""+Lang.HtmlLang+@"""><head><meta charset='utf-8'><meta name='viewport' content='width=device-width, initial-scale=1'>
<meta http-equiv='Content-Security-Policy' content=""default-src 'none';style-src 'unsafe-inline'""><title>"+Lang.T("放映预检与节目单","Preflight and cue sheet")+" · "+H(d.Name)+"</title><style>"+ReportCss+@"</style></head><body><main><header><strong>▶ &nbsp; PPT Sentinel</strong><span>"+Lang.T("放映预检报告与控台节目单","Preflight report and cue sheet")+"　"+H(d.ScanTime)+@"</span></header>
<h1>"+H(d.Name)+"</h1><p>"+H(Util.Bytes(d.Size))+"　·　"+H(d.AspectText)+"　·　"+d.Slides.Count+Lang.T(" 页，隐藏 "," slides, hidden: ")+(d.Slides.Count-d.Visible)+Lang.T(" 页　·　","   ·   ")+d.Media.Count(x=>x.Kind=="视频")+Lang.T(" 个视频，"," video, ")+d.Media.Count(x=>x.Kind=="音频")+Lang.T(" 个音频</p>"," audio</p>"));
            b.Append("<div class='summary'><div><b class='Error'>"+d.Errors+Lang.T("</b>故障</div><div><b class='Caution'>","</b>Errors</div><div><b class='Caution'>")+d.Warnings+Lang.T("</b>注意</div><div><b>","</b>Warnings</div><div><b>")+d.Notes+Lang.T("</b>提示</div><div><b>","</b>Info</div><div><b>")+d.Viewed+" / "+d.Visible+Lang.T("</b>彩排到达页</div><div><b>","</b>Slides reached</div><div><b>")+d.Checked.Count(x=>x)+" / "+d.Checked.Length+Lang.T("</b>现场确认</div></div>","</b>Confirmed</div></div>"));
            if(d.Changed()) b.Append(Lang.T("<p class='Caution'>文稿已更改或移动。本报告对应检查时的版本，请重新检查。</p>","<p class='Caution'>Source changed or moved. Re-check to update this snapshot.</p>"));
            b.Append("<h2>"+H(String.IsNullOrEmpty(d.PowerPointText)?Lang.T("放映检查","Playback check"):d.PowerPointText)+" · "+H(d.StageText)+"</h2>");
            b.Append("<aside>"+(d.StageTime==""?Lang.T("未进行实际放映。","Playback not tested.")+H(d.BlockReasonText)+H(d.StageDetailText):H(d.StageTime+"　"+(d.Full?Lang.T("全长","Full"):Lang.T("快速","Quick"))+"　"+d.StageDetailText))+Lang.T("<br>彩排按文件页序定位可见页，静音取样。主动试播表示调用播放后才观察到进度。全长模式观察至接近片尾，不能验证每一帧。","<br>Visible slides are sampled silently in file order. Manual start means progress was detected only after a play request. Full mode observes playback until near the end and cannot verify every frame.")+H(Lang.Tr(Util.OfflineNotice))+"</aside>");
            b.Append(Lang.T("<h2>检查发现</h2>","<h2>Findings</h2>"));
            if(d.Issues.Count==0) b.Append(Lang.T("<p>本次检查范围内未发现明显问题，仍需现场核实。</p>","<p>No obvious issues in the checks performed. Verify at the venue.</p>"));
            foreach(var issue in d.Issues.OrderByDescending(f=>f.Level).ThenBy(f=>f.Page)) {
                b.Append("<article><strong class='"+issue.Level+"'>"+H(issue.SeverityText)+"　"+H(issue.LocationText)+"　"+H(issue.TitleText)+"</strong><p>"+H(issue.EvidenceText)+"</p>"+H(issue.AdviceText)+"</article>");
            }
            if(d.Media.Count>0) {
                b.Append(Lang.T("<h2>音视频清单</h2><section><table><thead>","<h2>Media</h2><section><table><thead>")+Cells(Lang.T("页","Slide"),Lang.T("对象","Object"),Lang.T("来源 / 触发","Source / Trigger"),Lang.T("规格 / 时长","Specs / Duration"),Lang.T("实测","Result"),Lang.T("播放器记录","Player log"))+"</thead><tbody>");
                foreach(var m in d.Media) {
                    string srcTrig=m.SourceText+(m.Trigger!=""?" · "+m.TriggerText:"");
                    string spec=String.Join(" · ",new[]{m.SpecText,m.Seconds>0?Lang.Tr(Util.Time(m.Seconds)):"",m.Size>0?Util.Bytes(m.Size):""}.Where(x=>!String.IsNullOrEmpty(x)));
                    b.Append(Cells(m.Page,m.KindText+" · "+m.NameText,srcTrig,spec==""?"—":spec,m.StatusText,m.EvidenceText));
                }
                b.Append("</tbody></table></section>");
            }
            b.Append(Lang.T("<h2>控台节目播放清单（放映顺序）</h2><section><table><thead>","<h2>Cue sheet (show order)</h2><section><table><thead>")+Cells(Lang.T("页","Slide"),Lang.T("节目标题 / 控台备注","Title / Notes"),Lang.T("换页 / 动画","Transition / Animation"),Lang.T("本页音视频","Media"),Lang.T("彩排状态","Rehearsal"))+"</thead><tbody>");
            foreach(var s in d.Slides) {
                string cueMedia=s.Assets.Count==0?"—":String.Join(Lang.T("；"," / "),s.Assets.Select(m=>m.KindText+":"+Util.Trim(m.NameText,18)+(m.Seconds>0?" ("+Lang.Tr(Util.Time(m.Seconds))+")":"")));
                string stepInfo=s.TransitionText+(s.Clicks>0?" · "+s.Clicks+Lang.T(" 次点击"," clicks"):"");
                b.Append("<tr><td>"+H(s.Number)+"</td><td>"+H(s.TitleText)+(s.Notes!=""?Lang.T("<span class='sub'>备注：","<span class='sub'>Notes: ")+H(Util.Trim(s.Notes,90))+"</span>":"")+"</td><td>"+H(stepInfo)+"</td><td>"+H(cueMedia)+"</td><td>"+H(s.StatusText)+"</td></tr>");
            }
            b.Append(Lang.T("</tbody></table></section><h2>现场确认</h2><ul>","</tbody></table></section><h2>Checklist</h2><ul>"));
            for(int i=0;i<Deck.Checklist.Length;i++)
                b.Append("<li>"+(d.Checked[i]?Lang.T("☑ 已确认　","☑ Confirmed   "):Lang.T("☐ 待确认　","☐ Pending   "))+H(Lang.Tr(Deck.Checklist[i]))+"</li>");
            b.Append(Lang.T("</ul><footer>PPT Sentinel 0.6.0 · 离线报告与控台节目单　/　导出于 ","</ul><footer>PPT Sentinel 0.6.0 · Offline report and cue sheet / Exported ")+H(Deck.Now())+Lang.T("<br>文件 SHA-256　","<br>File SHA-256   ")+H(d.OriginalHash??d.Digest)+Lang.T("<br>字体依据显式声明和主题进行初筛。图片检查核对引用和文件头。未测项不代表通过，复杂动画、输出效果请手动确认。</footer></main></body></html>","<br>Font checks use explicit declarations and themes. Image checks cover references and headers. Untested items require review. Check complex animations and output manually.</footer></main></body></html>"));
            return b.ToString();
        }

        public static string BatchReport(IList<Deck> decks) {
            var b=new StringBuilder();
            int errDecks=decks.Count(x=>x.Errors>0);
            int warnDecks=decks.Count(x=>x.Errors==0 && x.Warnings>0);
            int cleanDecks=decks.Count(x=>x.Errors==0 && x.Warnings==0);
            int stagedDecks=decks.Count(x=>x.Completed);
            b.Append(@"<!doctype html><html lang="""+Lang.HtmlLang+@"""><head><meta charset='utf-8'><meta name='viewport' content='width=device-width, initial-scale=1'>
<meta http-equiv='Content-Security-Policy' content=""default-src 'none';style-src 'unsafe-inline'""><title>"+Lang.T("批量放映预检汇总","Batch preflight")+" · "+decks.Count+Lang.T(" 份文稿</title><style>"," decks</title><style>")+ReportCss+@"</style></head><body><main><header><strong>▶ &nbsp; PPT Sentinel</strong><span>"+Lang.T("批量放映预检汇总报告","Batch preflight report")+"　"+H(Deck.Now())+@"</span></header>
<h1>"+Lang.T("批量放映预检汇总</h1><p>共检查","Batch preflight</h1><p>Checked")+" "+decks.Count+Lang.T(" 份演示文稿　·　累计 "," decks   ·   ")+decks.Sum(x=>x.Slides.Count)+Lang.T(" 页　·　","   ·   ")+decks.Sum(x=>x.Media.Count)+Lang.T(" 个音视频对象</p>"," media</p>"));
            b.Append("<div class='summary'><div><b>"+decks.Count+Lang.T("</b>文稿总数</div><div><b class='Error'>","</b>Decks</div><div><b class='Error'>")+errDecks+Lang.T("</b>含故障文稿</div><div><b class='Caution'>","</b>With errors</div><div><b class='Caution'>")+warnDecks+Lang.T("</b>需注意文稿</div><div><b class='Ok'>","</b>With warnings</div><div><b class='Ok'>")+cleanDecks+Lang.T("</b>无风险文稿</div><div><b>","</b>Clean</div><div><b>")+stagedDecks+" / "+decks.Count+Lang.T("</b>已完成彩排</div></div>","</b>Rehearsed</div></div>"));
            b.Append(Lang.T("<h2>总览清单</h2><section><table><thead>","<h2>Overview</h2><section><table><thead>")+Cells("#",Lang.T("文稿名称","Deck"),Lang.T("页数","Slides"),Lang.T("音视频","Media"),Lang.T("检查状态","Status"),Lang.T("彩排状态","Rehearsal"),Lang.T("关键风险摘要","Key risks"))+"</thead><tbody>");
            for(int i=0;i<decks.Count;i++) {
                var d=decks[i];
                string badge=d.Errors>0?(Lang.T("故障 ","Errors: ")+d.Errors):d.Warnings>0?(Lang.T("注意 ","Warnings: ")+d.Warnings):Lang.T("通过","Passed");
                var topIssues=d.Issues.Where(x=>x.Level!=Level.Note).OrderByDescending(x=>x.Level).Take(2).Select(x=>x.LocationText+Lang.T(""," · ")+x.TitleText).ToArray();
                string summary=topIssues.Length>0?String.Join(Lang.T("；"," / "),topIssues):(d.Notes>0?d.Notes+Lang.T(" 项提示"," tips"):Lang.T("未发现明显风险","No obvious risks"));
                b.Append(Cells(i+1,d.Name,d.Visible+"/"+d.Slides.Count,d.Media.Count,badge,d.StageText,summary));
            }
            b.Append("</tbody></table></section>");
            var attention=decks.Where(x=>x.Errors>0 || x.Warnings>0).ToList();
            b.Append(Lang.T("<h2>需处理文稿明细</h2>","<h2>Decks requiring attention</h2>"));
            if(attention.Count==0) b.Append(Lang.T("<p>所有文稿均未检出故障或注意项，仍建议在现场核实投影与音响输出。</p>","<p>No errors or warnings. Check projection and sound at the venue.</p>"));
            foreach(var d in attention) {
                b.Append("<article><strong>"+H(d.Name)+"</strong><p>"+d.Slides.Count+Lang.T(" 页 · "," slides · ")+d.Media.Count+Lang.T(" 个媒体 · SHA-256 "," media · SHA-256 ")+H((d.OriginalHash??d.Digest).Substring(0,16))+"…</p>");
                foreach(var iss in d.Issues.Where(x=>x.Level!=Level.Note).OrderByDescending(x=>x.Level).ThenBy(x=>x.Page).Take(12))
                    b.Append("<p><span class='"+iss.Level+"'>["+H(iss.SeverityText)+" · "+H(iss.LocationText)+"]</span> "+H(iss.TitleText)+" — "+H(iss.EvidenceText)+Lang.T("（"," (")+H(iss.AdviceText)+Lang.T("）",")")+"</p>");
                b.Append("</article>");
            }
            b.Append(Lang.T("<footer>PPT Sentinel 0.6.0 · 批量预检汇总报告　/　导出于 ","<footer>PPT Sentinel 0.6.0 · Batch summary / Exported ")+H(Deck.Now())+"<br>"+H(Lang.Tr(Util.OfflineNotice))+"</footer></main></body></html>");
            return b.ToString();
        }
    }
}
