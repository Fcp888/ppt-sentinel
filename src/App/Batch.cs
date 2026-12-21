using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;

namespace Sentinel {
    internal sealed class BatchEntry {
        public string Path, Name, Failure="";
        public Deck Model;
        public bool Protected {get{return Model==null&&Failure.StartsWith("受密码保护");}}
        public bool Broken { get { return Model==null; } }
        public int Errors { get { return Model==null ? (Protected?0:1) : Model.Errors; } }
        public int Warnings { get { return Model==null ? (Protected?1:0) : Model.Warnings; } }
        public string Summary {
            get {
                if(Model==null) return Lang.Tr(Failure);
                var hot=Model.Issues.Where(i=>i.Level!=Level.Note).OrderByDescending(i=>i.Level).Take(2)
                    .Select(i=>i.LocationText+" "+i.TitleText).ToArray();
                if(hot.Length>0) return String.Join("　·　",hot);
                return Model.Notes>0 ? Model.Notes+Lang.T(" 项放映提示，未发现故障",Model.Notes==1?" tip, no errors":" tips, no errors") : Lang.T("未发现明显文件风险","No obvious file risks");
            }
        }
    }

    internal partial class MainWindow {
        internal int BatchCount { get { return batch.Count; } }

        void ClearBatch() {
            foreach(var item in batch) {
                if(item.Model!=null && item.Model!=deck) item.Model.Clean();
            }
            batch.Clear();
            batchFilter=batchPage=0;batchSearch="";
        }

        public async void LoadBatch(IList<string> files) {
            if(running || files==null || files.Count==0) return;
            var token=Begin(Lang.T("正在批量巡检文稿","Inspecting decks"),Lang.T("准备扫描 ","Preparing to scan ")+files.Count+Lang.T(" 份演示文稿"," decks"),"stack");
            var report=Reporter();
            try {
                var results=await Task.Run(()=>{
                    var list=new List<BatchEntry>();
                    try {
                    for(int i=0;i<files.Count;i++) {
                        token.ThrowIfCancellationRequested();
                        string f=files[i];
                        string name=Path.GetFileName(f);
                        int basePct=(int)(100.0*i/files.Count);
                        report(basePct,Lang.T("检查 (","Checking (")+(i+1)+" / "+files.Count+")  "+Util.Trim(name,34));
                        var entry=new BatchEntry { Path=f, Name=name };
                        try { entry.Model=Scanner.Check(f,token); }
                        catch(OperationCanceledException) { throw; }
                        catch(PasswordRequiredException ex){entry.Failure=ex.Legacy?ex.Message:"受密码保护（点击打开并输入密码检测）";}
                        catch(Exception ex) { entry.Failure=Util.Explain(ex); }
                        list.Add(entry);
                    }
                    report(100,Lang.T("已完成 ","Checked ")+list.Count+Lang.T(" 份文稿预检"," decks"));
                    return list;
                    } catch {foreach(var entry in list) if(entry.Model!=null) entry.Model.Clean();throw;}
                });
                if(!token.IsCancellationRequested) {
                    if(deck!=null) { deck.Clean(); deck=null; }
                    ForgetSample();
                    ClearBatch();
                    batch.AddRange(results);
                    BatchDashboard();
                } else foreach(var entry in results) if(entry.Model!=null) entry.Model.Clean();
                End();
            } catch(Exception ex) {
                Fail(Lang.T("批量检查未完成","Batch inspection incomplete"),ex);
            }
        }

        async void BatchRehearse() {
            if(running || batch.Count==0) return;
            if(!Runner.Available) { Error(Lang.T("未检测到 PowerPoint","PowerPoint unavailable"),Lang.T("未检测到 PowerPoint 或 WPS 演示，仅可导出静态汇总报告。","PowerPoint and WPS unavailable. Only static reports can be exported.")); return; }
            var candidates=batch.Where(b=>b.Model!=null && Runner.Limits(b.Model)=="").ToList();
            if(candidates.Count==0) { Error(Lang.T("没有可自动彩排的文稿","No decks available for rehearsal"),Lang.T("当前列表中的文稿均处于受限状态或存在损坏，请点开具体文稿查看原因。","All decks are restricted or damaged. Open a deck for details.")); return; }
            var token=Begin(Lang.T("正在批量快速彩排","Quick batch rehearsal"),Lang.T("准备依次静音彩排 ","Preparing muted rehearsals for ")+candidates.Count+Lang.T(" 份文稿"," decks"),"screen");
            var report=Reporter();
            try {
                await Task.Run(()=>{
                    for(int i=0;i<candidates.Count;i++) {
                        token.ThrowIfCancellationRequested();
                        var target=candidates[i].Model;
                        int basePct=(int)(100.0*i/candidates.Count);
                        int span=Math.Max(1,100/candidates.Count);
                        Runner.Run(target,StageMode.Quick,0,token,(p,msg)=>{
                            report(Math.Min(99,basePct+p*span/100),"["+(i+1)+"/"+candidates.Count+"] "+Util.Trim(target.Name,22)+" · "+msg);
                        });
                    }
                    report(100,Lang.T("批量彩排完成","Batch rehearsal complete"));
                });
                BatchDashboard();
                End();
            } catch(Exception ex) {
                BatchDashboard();
                Fail(Lang.T("批量彩排已中断","Batch rehearsal interrupted"),ex);
            }
        }

        void SaveBatchReportDialog() {
            var valid=batch.Where(b=>b.Model!=null).Select(b=>b.Model).ToList();
            if(valid.Count==0) { Error(Lang.T("没有可导出的报告","No reports to export"),Lang.T("列表中没有成功解析的文稿。","No decks were parsed successfully.")); return; }
            var picker=new SaveFileDialog {
                Title=Lang.T("导出批量放映预检汇总报告","Export batch summary"),
                FileName=Lang.T("批量放映预检汇总（","Batch summary (")+valid.Count+Lang.T("份）"," decks)"),
                Filter=Lang.T("HTML 网页|*.html","HTML page|*.html"),DefaultExt=".html",AddExtension=true,OverwritePrompt=true
            };
            if(picker.ShowDialog(this)==true) SaveBatchReportTo(picker.FileName,valid);
        }

        async void SaveBatchReportTo(string outPath,List<Deck> valid) {
            var token=Begin(Lang.T("正在生成汇总报告","Generating summary"),Lang.T("整理 ","Collecting results for ")+valid.Count+Lang.T(" 份文稿的检查结果"," decks"),"download");
            try {
                await Task.Run(()=>Export.SaveBatchReport(valid,outPath,token));
                End();
                if(requestClose) return;
                var reveal=Btn(Lang.T("打开所在文件夹","Open folder"),"folder",()=>{
                    try {
                        Process.Start(new ProcessStartInfo {
                            FileName=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),"explorer.exe"),
                            Arguments="/select,\""+outPath+"\"",UseShellExecute=false
                        });
                        HideDialog();
                    } catch(Exception ex) { Error(Lang.T("无法打开目录","Cannot open folder"),Lang.Tr(Util.Explain(ex))); }
                });
                var finish=Btn(Lang.T("完成","Done"),"check",HideDialog,"primary");
                var buttons=Horizontal(reveal,MarginOf(finish,10));buttons.HorizontalAlignment=HorizontalAlignment.Right;
                Dialog(Lang.T("汇总报告导出成功","Summary exported"),Vertical(Notice(outPath,"circle",Green,Mint),MarginOf(buttons,0,24)),490);
            } catch(Exception ex) { Fail(Lang.T("导出失败","Export failed"),ex); }
        }

        internal void BatchDashboard() {
            batchView=true;
            Title=Lang.T("批量巡检 (","Batch (")+batch.Count+Lang.T(" 份)  ·  PPT Sentinel"," decks)  ·  PPT Sentinel");
            int totalSlides=batch.Where(b=>b.Model!=null).Sum(b=>b.Model.Slides.Count);
            int totalMedia=batch.Where(b=>b.Model!=null).Sum(b=>b.Model.Media.Count);
            int errCount=batch.Count(b=>b.Errors>0);
            int warnCount=batch.Count(b=>b.Errors==0 && b.Warnings>0);
            int okCount=batch.Count(b=>b.Errors==0 && b.Warnings==0);
            int rehearsed=batch.Count(b=>b.Model!=null && b.Model.Completed);
            foot.Text=Lang.T("批量巡检 ","Batch of ")+batch.Count+Lang.T(" 份文稿  ·  已彩排 "," decks  ·  Rehearsed ")+rehearsed+Lang.T(" 份"," decks");

            var body=MarginOf(Row(0,0,-1),32,21,32);
            body.MaxWidth=1490;

            var top=Col(0,0,-1,0);
            var home=Btn("","home",Home,"bare",38); home.ToolTip=Lang.T("返回首页并清空批量列表","Return home and clear batch");
            System.Windows.Automation.AutomationProperties.SetName(home,Lang.T("返回首页","Home"));
            Put(top,MarginOf(home,0,0,12));
            Put(top,MarginOf(Square("stack",Blue,Light,48),0,0,14),1);
            string subLine=String.Format(Lang.T("共 {0} 份文稿　·　累计 {1} 页　·　{2} 个音视频　·　已完成彩排 {3} 份","{0} decks   ·   {1} slides   ·   {2} media   ·   {3} rehearsed"),
                batch.Count,totalSlides,totalMedia,rehearsed);
            Put(top,MarginOf(Vertical(T(Lang.T("批量巡检工作台","Batch Overview"),20,Ink,true),MarginOf(T(subLine,12.5,Sub),0,5)),0,0,14),2);

            var pickDir=Btn(Lang.T("重选文件夹","Change Folder"),"folder",OpenFolder,"bare");
            var exportAll=Btn(Lang.T("导出汇总报告","Export Summary"),"download",SaveBatchReportDialog,"line");
            var rehearseAll=Btn(Lang.T("批量快速彩排","Rehearse All"),"play",BatchRehearse,"primary");
            rehearseAll.IsEnabled=office && batch.Any(b=>b.Model!=null && Runner.Limits(b.Model)=="");
            if(Lang.IsEn) foreach(var button in new[]{pickDir,exportAll,rehearseAll}) button.Padding=new Thickness(9,0,9,0);
            var actions=Horizontal(pickDir,MarginOf(exportAll,8),MarginOf(rehearseAll,9));
            actions.VerticalAlignment=VerticalAlignment.Center;
            Put(top,actions,3);
            Put(body,top);

            var counts=Col(-1,12,-1,12,-1,12,-1);
            Put(counts,BatchMetric(0,Lang.T("全部文稿","All Decks"),batch.Count,"stack",Blue,Light));
            Put(counts,BatchMetric(1,Lang.T("存在故障","Errors"),errCount,"error",Red,Rose),2);
            Put(counts,BatchMetric(2,Lang.T("需注意","Warnings"),warnCount,"warn",Amber,Gold),4);
            Put(counts,BatchMetric(3,Lang.T("无风险","Clean"),okCount,"circle",Green,Mint),6);
            Put(body,MarginOf(counts,0,18,0,16),0,1);

            var box=Row(0,1,-1);
            var bar=Col(-1,0);
            Put(bar,T(Lang.T("文稿排雷清单（点击任意文稿进入深度预检、单稿彩排或 U 盘打包）","Open a deck to inspect, rehearse or pack a USB kit"),15.5,Ink,true));
            Put(bar,BatchSearchBox(),1);
            Put(box,MarginOf(bar,20,12,16,12));
            Put(box,Divider(),0,1);

            var filtered=batch.Where(b=>
                (batchFilter==0 || (batchFilter==1 && b.Errors>0) || (batchFilter==2 && b.Errors==0 && b.Warnings>0) || (batchFilter==3 && b.Errors==0 && b.Warnings==0)) &&
                (String.IsNullOrEmpty(batchSearch) || (b.Name+" "+b.Summary).IndexOf(batchSearch,StringComparison.OrdinalIgnoreCase)>=0))
                .OrderByDescending(b=>b.Broken?3:b.Errors>0?2:b.Warnings>0?1:0).ThenBy(b=>b.Name,StringComparer.OrdinalIgnoreCase).ToList();

            if(filtered.Count==0) {
                Put(box,Empty(Lang.T("没有符合筛选条件的文稿","No matching decks"),Lang.T("请切换上方状态卡片或清除关键词。","Change the filter or clear your search."),"search"),0,2);
            } else {
                var list=Vertical();
                foreach(var entry in filtered.Skip(batchPage*Batch).Take(Batch)) {
                    var item=entry;
                    var line=Lang.IsEn?Col(112,-1,152,175,78):Col(92,-1,135,112,72);
                    string badgeText=item.Protected?Lang.T("待解锁","Locked"):item.Broken?Lang.T("无法读取","Unreadable"):item.Errors>0?Lang.T("故障 "+item.Errors,item.Errors+(item.Errors==1?" Error":" Errors")):item.Warnings>0?Lang.T("注意 "+item.Warnings,item.Warnings+(item.Warnings==1?" Warning":" Warnings")):Lang.T("无风险","Clean");
                    string badgeFg=item.Errors>0?Red:item.Warnings>0?Amber:Green;
                    string badgeBg=item.Errors>0?Rose:item.Warnings>0?Gold:Mint;
                    Put(line,Chip(badgeText,badgeFg,badgeBg));

                    var info=Vertical(T(item.Name,14.5,Ink,true,Lang.IsEn),MarginOf(T(item.Summary,12.5,item.Broken?Red:Sub,false,Lang.IsEn),0,4));
                    info.ToolTip=item.Path+"\n"+item.Summary;
                    Put(line,MarginOf(info,0,0,14),1);

                    string countsText=item.Model==null?"—":(item.Model.Slides.Count+Lang.T(" 页 · "," slides · ")+item.Model.Media.Count+Lang.T(" 媒体"," media"));
                    Put(line,T(countsText,13,Sub,false,Lang.IsEn),2);

                    string stText=item.Model==null?Lang.T("已跳过","Skipped"):item.Model.StageText;
                    bool stOk=item.Model!=null && item.Model.Completed && !item.Model.Media.Any(m=>!m.Hidden&&!m.Passed);
                    Put(line,Chip(stText,stOk?Green:Muted,stOk?Mint:"#EEF2F9"),3);

                    Put(line,Horizontal(T(item.Protected?Lang.T("解锁","Unlock"):item.Broken?Lang.T("原因","Reason"):Lang.T("详情","Details"),13,Blue,true),MarginOf(Icon("right",15,Blue),5)),4);

                    var btn=BtnElement(line,()=>{
                        if(item.Protected)LoadFile(item.Path);
                        else if(item.Broken) Error(item.Name,Lang.Tr(item.Failure));
                        else { deck=item.Model; tab=filter=slideFilter=issuePage=slidePage=mediaPage=0; search=""; Dashboard(); }
                    },Lang.T("查看文稿 ","View deck ")+item.Name);
                    btn.Padding=new Thickness(20,13,18,13);
                    list.Children.Add(btn);
                    list.Children.Add(Divider());
                }
                Put(box,Paged(list,filtered.Count,batchPage,p=>{batchPage=p;BatchDashboard();}),0,2);
            }
            Put(body,PanelOf(box),0,2);
            ShowView(body);
        }

        Button BatchMetric(int k,string name,int value,string glyph,string color,string fill) {
            var r=Col(0,-1,0);
            Put(r,MarginOf(Square(glyph,color,fill,37),0,0,12));
            Put(r,T(name,14,Sub,true),1);
            Put(r,T(value.ToString(),23,value==0?Muted:color,true),2);
            var bt=BtnElement(r,()=>{batchFilter=k;batchPage=0;BatchDashboard();},name+" "+value);
            bt.Padding=new Thickness(17,13,17,13);bt.Background=B(batchFilter==k?"#F0F5FF":White);
            bt.BorderBrush=B(batchFilter==k?"#769CFF":Edge);bt.BorderThickness=new Thickness(1);
            return bt;
        }

        FrameworkElement BatchSearchBox() {
            var g=Col(23,-1,0);
            Put(g,Icon("search",16,Muted)).HorizontalAlignment=HorizontalAlignment.Left;
            var box=new TextBox {Background=System.Windows.Media.Brushes.Transparent,VerticalContentAlignment=VerticalAlignment.Center,
                VerticalAlignment=VerticalAlignment.Center,BorderThickness=new Thickness(0),Text=batchSearch,MinWidth=110,FontSize=13,Padding=new Thickness(1),MaxLength=90};
            var label=Put(g,T(Lang.T("查找文件名或风险  ·  回车","Search decks or risks · Enter"),12.5,Muted),1);label.IsHitTestVisible=false;
            label.Visibility=batchSearch==""?Visibility.Visible:Visibility.Hidden;
            Put(g,box,1);
            Action commit=()=>{batchSearch=box.Text.Trim();batchPage=0;BatchDashboard();};
            var control=Btn("","arrow",commit,"link",26);control.Padding=new Thickness(5,0,5,0);
            control.ToolTip=Lang.T("应用搜索","Search");
            System.Windows.Automation.AutomationProperties.SetName(control,(string)control.ToolTip);
            Put(g,control,2);
            searchInput=box;
            box.TextChanged+=(o,e)=>{label.Visibility=box.Text==""?Visibility.Visible:Visibility.Hidden;};
            box.KeyDown+=(o,e)=>{if(e.Key==Key.Enter){e.Handled=true;commit();}};
            var border=PanelOf(g,Paper,8,Edge);border.Padding=new Thickness(10,3,5,3);border.Width=240;
            return border;
        }
    }
}
