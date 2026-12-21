using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Sentinel {
    internal partial class MainWindow {
        FrameworkElement SlidesView() {
            var body=Row(0,1,-1);
            var top=Col(-1,0,0);
            Put(top,T(Lang.T("放映顺序与节目单　·　","Order · ")+deck.Visible+Lang.T(" 页可见",deck.Visible==1?" visible slide":" visible slides"),16,Ink,true));
            var pills=Horizontal();
            string[] filterNames={Lang.T("全部","All"),Lang.T("含风险","At Risk"),Lang.T("含媒体","Has Media"),Lang.T("隐藏","Hidden")};
            for(int fi=0;fi<filterNames.Length;fi++) {
                int idx=fi;
                var pill=Btn(filterNames[fi],"",()=>{slideFilter=idx;slidePage=0;Dashboard();},slideFilter==fi?"soft":"bare",28);
                pill.Padding=new Thickness(10,0,10,0);
                pills.Children.Add(MarginOf(pill,0,0,4,0));
            }
            Put(top,MarginOf(pills,0,0,12,0),1);
            Put(top,SearchBox(Lang.T("查找标题或页码","Title or slide")),2);
            Put(body,MarginOf(top,20,12,16,12));
            Put(body,Divider(),0,1);
            var issues=deck.Issues.ToLookup(f=>f.Page);
            var slides=deck.Slides.Where(s=>
                (slideFilter==0 || (slideFilter==1 && issues[s.Number].Any(i=>i.Level!=Level.Note)) ||
                 (slideFilter==2 && s.Assets.Count>0) || (slideFilter==3 && s.Hidden)) &&
                Match(Lang.T("第 ","Slide ")+s.Number+Lang.T(" 页 "," ")+s.TitleText+" "+s.StatusText+" "+s.TransitionText+" "+s.Notes+" "+String.Join(" ",s.Fonts))).ToList();
            if(slides.Count==0) Put(body,Empty(Lang.T("未找到符合条件的页面","No matching slides"),Lang.T("请切换上方筛选条件或尝试其他关键词。","Try another filter or keyword."),"search"),0,2);
            else {
                var list=Vertical();
                foreach(var item in slides.Skip(slidePage*Batch).Take(Batch)) {
                    var s=item;
                    var row=Col(55,110,-1,100,Lang.IsEn?146:124,22);
                    Put(row,T(s.Number.ToString("00"),16,Muted,true));
                    var preview=Photo(s.Preview,210);
                    var thumb=PanelOf(preview==null?Icon("image",20,"#91A4C8"):(UIElement)preview,Paper,5,Edge);
                    thumb.Height=53;thumb.Width=94;thumb.ClipToBounds=true;thumb.HorizontalAlignment=HorizontalAlignment.Left;
                    Put(row,thumb,1);
                    string summary=s.TransitionText+(s.Clicks>0?"　·　"+s.Clicks+Lang.T(" 次点击",s.Clicks==1?" click":" clicks"):"")+"　·　"+s.Assets.Count+Lang.T(" 个媒体",s.Assets.Count==1?" media item":" media items")+(s.Notes!=""?Lang.T("　·　含控台备注","   ·   Notes"):"");
                    var text=Vertical(T(s.TitleText,14.5,Ink,true),MarginOf(T(summary,13,Sub,false,Lang.IsEn),0,5));
                    text.VerticalAlignment=VerticalAlignment.Center;
                    Put(row,MarginOf(text,0,0,12),2);
                    int n=issues[s.Number].Count(i=>i.Level!=Level.Note);
                    if(n>0) Put(row,Chip(n+Lang.T(" 项风险",n==1?" risk":" risks"),issues[s.Number].Any(f=>f.Level==Level.Error)?Red:Amber,issues[s.Number].Any(f=>f.Level==Level.Error)?Rose:Gold),3);
                    Put(row,Chip(s.StatusText,s.Hidden?Muted:s.Observed!=""?Green:Blue,s.Hidden?"#EEF1F8":s.Observed!=""?Mint:Light),4);
                    Put(row,Icon("right",16,Muted),5);
                    var btn=BtnElement(row,()=>SlideDialog(s),Lang.T("第 ","Slide ")+s.Number+Lang.T(" 页 "," ")+s.TitleText);
                    btn.Padding=new Thickness(20,11,18,11);list.Children.Add(btn);list.Children.Add(Divider());
                }
                Put(body,Paged(list,slides.Count,slidePage,p=>{slidePage=p;Dashboard();}),0,2);
            }
            return PanelOf(body);
        }

        void SlideDialog(Slide s) {
            var panel=Vertical();
            var preview=Photo(File.Exists(s.PreviewDiff)?s.PreviewDiff:s.Preview,960);
            if(preview!=null) {
                preview.MaxHeight=Math.Min(315,ActualHeight*.39);
                if(File.Exists(s.PreviewDiff)||File.Exists(s.PreviewEnd)){
                    var choices=Horizontal();
                    Action<string,string> option=(label,path)=>{
                        if(File.Exists(path))choices.Children.Add(Btn(label,"image",()=>preview.Source=Photo(path,960).Source,"soft",32));
                    };
                    option(Lang.T("初始帧","Initial Frame"),s.Preview);option(Lang.T("动画终帧","End Frame"),s.PreviewEnd);option(Lang.T("差异红框","Diff Overlay"),s.PreviewDiff);
                    panel.Children.Add(choices);
                }
                panel.Children.Add(PanelOf(preview,Paper,8,Edge));
                panel.Children.Add(MarginOf(T(Lang.T("页面预览，长动画与视频请核对实际放映效果。","Preview only. Check long animations and videos during playback."),12,Muted),0,6));
            } else panel.Children.Add(Notice(s.Hidden?Lang.T("此页已隐藏，彩排不包含此页。","Hidden slide excluded from rehearsal."):Lang.T("尚无页面预览。完成彩排或点击下方「单独彩排本页」即可查看 PowerPoint 导出的静态画面。","No preview yet. Rehearse the deck or re-test this slide to generate a PowerPoint preview."),"image"));
            panel.Children.Add(MarginOf(T(s.StatusText+"　·　"+s.TransitionText+"　·　"+s.Pictures+Lang.T(" 个图像引用　·　",s.Pictures==1?" image reference   ·   ":" image references   ·   ")+s.Assets.Count+Lang.T(" 个媒体",s.Assets.Count==1?" media item":" media items"),14,Ink,true,true),0,15,0,6));
            if(s.Fonts.Count>0) panel.Children.Add(T(Lang.T("字体初筛　","Font check   ")+String.Join("、",s.Fonts),13,Sub,false,true));
            if(s.Clicks>0) panel.Children.Add(T(Lang.T("发现 ","Found ")+s.Clicks+Lang.T(" 个点击效果。彩排不会重演所有动画，请测试实际点击顺序。",(s.Clicks==1?" click effect.":" click effects.")+" Test the actual sequence manually. Rehearsal skips some animations."),13,Sub,false,true));
            if(s.Notes!="") panel.Children.Add(MarginOf(Notice(Lang.T("控台 / 演讲者备注：","Speaker notes: ")+s.Notes,"details",Sub,Paper),0,10,0,0));
            foreach(var m in s.Assets) {
                string meta=(m.Spec!=""?" ["+m.SpecText+"]":"")+(m.Trigger!=""?" · "+m.TriggerText+Lang.T("触发"," trigger"):"");
                panel.Children.Add(MarginOf(Notice(m.KindText+" · "+m.NameText+meta+"　"+m.StatusText+"　"+m.EvidenceText,m.Kind=="视频"?"video":"audio",
                    m.Passed?Green:Sub,m.Passed?Mint:Paper),0,10));
            }
            foreach(var issue in deck.Issues.Where(i=>i.Page==s.Number)) {
                panel.Children.Add(MarginOf(T(issue.TitleText,14,ColorOf(issue.Level),true),0,14,0,4));
                panel.Children.Add(T(issue.EvidenceText+"  "+issue.AdviceText,13,Sub,false,true));
            }
            var prev=Btn(Lang.T("上一页","Prev Slide"),"left",()=>SlideDialog(deck.Slides[s.Number-2]),"bare");prev.IsEnabled=s.Number>1;
            var next=Btn(Lang.T("下一页","Next Slide"),"right",()=>SlideDialog(deck.Slides[s.Number]),"bare");next.IsEnabled=s.Number<deck.Slides.Count;
            var retest=Btn(Lang.T("单独彩排本页","Re-test Slide"),"play",()=>{HideDialog();Rehearse(StageMode.SinglePage,s.Number);},"soft",34);
            retest.IsEnabled=!s.Hidden && Lang.Tr(Runner.Limits(deck))=="";
            retest.ToolTip=s.Hidden?Lang.T("隐藏页在放映中跳过","Hidden slides are skipped"):Lang.Tr(Runner.Limits(deck))!=""?Lang.Tr(Runner.Limits(deck)):Lang.T("仅对本页启动 PowerPoint 试播媒体并更新静态预览","Test media and update the PowerPoint preview for this slide");
            var centerBar=Horizontal(T(s.Number+" / "+deck.Slides.Count,13,Muted),MarginOf(retest,14));
            centerBar.HorizontalAlignment=HorizontalAlignment.Center;
            var footer=Col(0,-1,0);
            Put(footer,prev);Put(footer,centerBar,1);Put(footer,next,2);
            panel.Children.Add(MarginOf(footer,0,20));
            Dialog(Lang.T("第 ","Slide ")+s.Number+Lang.T(" 页   /   ","   /   ")+s.TitleText,panel,710);
        }

        FrameworkElement MediaView(bool stage) {
            var box=Row(0,1,-1);
            var media=deck.Media;
            var top=Col(-1,0);
            int tested=media.Count(m=>m.Passed);
            int available=media.Count(m=>!m.Hidden);
            string title=stage?Lang.T("媒体实测　·　","Media test   ·   ")+tested+" / "+available+Lang.T(" 已观察到进度"," showed progress"):
                Lang.T("音视频清单　·　","Media   ·   ")+media.Count(x=>x.Kind=="视频")+Lang.T(" 个视频，"," video, ")+media.Count(x=>x.Kind=="音频")+Lang.T(" 个音频"," audio");
            Put(top,T(title,16,Ink,true));
            if(!stage) Put(top,SearchBox(Lang.T("查找媒体或页码","Media or slide")),1);
            else Put(top,T(Lang.T("已到达 ","Reached ")+deck.Viewed+" / "+deck.Visible+Lang.T(" 页",""),13,Sub),1);
            Put(box,MarginOf(top,20,stage?15:12,16,stage?15:12));Put(box,Divider(),0,1);
            var items=media.Where(m=>stage || Match(Lang.T("第 ","Slide ")+m.Page+Lang.T(" 页 "," ")+m.KindText+" "+m.StatusText+" "+m.NameText+" "+m.SourceText+" "+m.SpecText+" "+m.TriggerText)).ToList();
            if(items.Count==0) Put(box,Empty(media.Count==0?Lang.T("未发现音视频对象","No media objects"):Lang.T("没有找到相关媒体","No matching media"),media.Count==0?Lang.T("仍可以彩排，核对放映页序并生成预览。","Rehearse to check slide order and generate previews."):Lang.T("请更换关键词。","Try another keyword."),"video"),0,2);
            else {
                var list=Vertical();
                foreach(var item in items.Skip(mediaPage*Batch).Take(Batch)) {
                    var m=item;
                    var row=Col(75,52,-1,stage?0:Lang.IsEn?94:84,Lang.IsEn?147:113,stage?-1.08:-.8,20);
                    Put(row,T(Lang.T("第 ","Slide ")+m.Page+Lang.T(" 页",""),13,Sub,true));
                    bool v=m.Kind=="视频";
                    Put(row,Square(v?"video":"audio",v?Blue:"#724EC8",v?Light:"#F2ECFF",36),1);
                    string specLine=m.KindText+" · "+(m.Spec==""?m.SourceText:m.SpecText)+(m.Trigger!=""?" · "+m.TriggerText:"")+" · "+Util.Bytes(m.Size);
                    var desc=Vertical(T(m.NameText,14,Ink,true,Lang.IsEn),MarginOf(T(specLine,12,Sub,false,Lang.IsEn),0,4));
                    desc.ToolTip=m.NameText+" ("+specLine+")";Put(row,MarginOf(desc,0,0,10),2);
                    if(!stage) Put(row,T(m.SourceText,13,m.Missing?Red:m.Linked?Amber:Sub),3);
                    bool bad=m.Missing || (!m.Passed && m.Result!="");
                    Put(row,Chip(m.StatusText,m.Passed?Green:bad?Red:Sub,m.Passed?Mint:bad?Rose:Paper),4);
                    var obs=T(m.Evidence!=""?m.EvidenceText:m.Muted?Lang.T("文稿已静音","Muted in deck"):m.Seconds>0?Lang.T("时长 ","Duration ")+Lang.Tr(Util.Time(m.Seconds)):"—",12.5,Sub);
                    obs.ToolTip=obs.Text;Put(row,MarginOf(obs,0,0,9),5);
                    Put(row,Icon("right",16,Muted),6);
                    var b=BtnElement(row,()=>SlideDialog(deck.Slides[m.Page-1]),Lang.T("查看","View ")+m.KindText+" "+m.NameText);
                    b.Padding=new Thickness(20,13,16,13);
                    list.Children.Add(b);list.Children.Add(Divider());
                }
                Put(box,Paged(list,items.Count,mediaPage,p=>{mediaPage=p;Dashboard();}),0,2);
            }
            return PanelOf(box);
        }

        FrameworkElement StageView() {
            var main=Row(0,0,-1);
            string block=Lang.Tr(Runner.Limits(deck));
            var active=deck.Media.Where(m=>!m.Hidden).ToList();
            int mediaSlides=deck.Slides.Count(s=>!s.Hidden && s.Assets.Count>0);
            bool canMediaOnly=active.Count>0 && mediaSlides>0 && mediaSlides<deck.Visible;
            double length=active.Sum(m=>m.Seconds);
            string extra=(length>0?Lang.T("已知时长 ","Known duration ")+Lang.Tr(Util.Time(length))+Lang.T("，另需翻页加载。"," plus slide loading time."):Lang.T("逐个观察至接近片尾。","Observe each item until near the end."));
            Grid options;
            if(active.Count==0) {
                options=Col(-1);
                var walk=Option("screen",Lang.T("逐页彩排","Walk Slides"),Lang.T("没有可见的音视频。逐页打开放映副本，核对可见页并生成静态预览。","No visible media. Visit visible slides and generate previews."),()=>Rehearse(StageMode.Quick));
                walk.IsEnabled=block==""; walk.Background=B(White); walk.BorderBrush=B(block==""?"#9CB8FF":Edge);
                Put(options,walk);
            } else if(canMediaOnly) {
                options=Col(-1,12,-1,12,-1);
                var quick=Option("play",Lang.T("快速彩排","Quick Rehearsal"),Lang.T("巡检全部 ","Visit all ")+deck.Visible+Lang.T(" 页并抽测媒体起始进度。"," slides and sample playback."),()=>Rehearse(StageMode.Quick));
                var fastMedia=Option("flash",Lang.T("仅测媒体页","Media Slides Only"),Lang.T("只定位含音视频的 ","Jump directly to ")+mediaSlides+Lang.T(" 页，极速排雷。",mediaSlides==1?" media slide.":" media slides."),()=>Rehearse(StageMode.MediaOnly));
                var full=Option("clock",Lang.T("全长彩排","Full Rehearsal"),extra,()=>Rehearse(StageMode.Full));
                System.Windows.Automation.AutomationProperties.SetName(quick,Lang.T("快速彩排","Quick Rehearsal"));
                System.Windows.Automation.AutomationProperties.SetName(fastMedia,Lang.T("仅测媒体页","Media Slides Only"));
                System.Windows.Automation.AutomationProperties.SetName(full,Lang.T("全长彩排","Full Rehearsal"));
                foreach(var opt in new[]{quick,fastMedia,full}) { opt.IsEnabled=block==""; opt.Background=B(White); }
                quick.BorderBrush=B(block==""?"#9CB8FF":Edge);
                Put(options,quick); Put(options,fastMedia,2); Put(options,full,4);
            } else {
                options=Col(-1,16,-1);
                var quick=Option("play",Lang.T("快速彩排","Quick Rehearsal"),Lang.T("静音抽测每个媒体的播放进度，适合开场前排查。","Sample muted playback before the show."),()=>Rehearse(StageMode.Quick));
                var full=Option("clock",Lang.T("全长彩排","Full Rehearsal"),extra,()=>Rehearse(StageMode.Full));
                System.Windows.Automation.AutomationProperties.SetName(quick,Lang.T("快速彩排","Quick Rehearsal"));
                System.Windows.Automation.AutomationProperties.SetName(full,Lang.T("全长彩排","Full Rehearsal"));
                quick.IsEnabled=full.IsEnabled=block=="";
                quick.Background=full.Background=B(White);
                quick.BorderBrush=B(block==""?"#9CB8FF":Edge);
                Put(options,quick); Put(options,full,2);
            }
            Put(main,options);
            string tip=Lang.T("只对信任的文件启动。PowerPoint 将在隔离副本中静音定位、跳过隐藏页（若含转场声效将在副本中自动剥离）。未自动开始时会主动试播。","Only rehearse trusted files. PowerPoint uses a muted copy without transition sounds, skips hidden slides and tries starting media if autoplay is not observed.");
            string message=block!=""?block:deck.StageDetail!=""?deck.StageDetailText+Lang.T("  请现场确认声音、画面与实际点击顺序。","  Check sound, picture and click order at the venue."):tip;
            bool caution=block!="" || (deck.StageDetail!="" && (!deck.Completed || deck.Media.Any(m=>!m.Hidden&&!m.Passed)));
            Put(main,MarginOf(Notice(message,caution?"warn":deck.Completed?"circle":"info",caution?Amber:deck.Completed?Green:Blue,caution?Gold:deck.Completed?Mint:Light),0,13,0,14),0,1);
            Put(main,MediaView(true),0,2);
            return main;
        }

        FrameworkElement Manual() {
            var body=Row(0,1,-1);
            var header=Col(-1,0,0,0);
            Put(header,T(Lang.T("现场确认　·　","Checklist   ·   ")+deck.Checked.Count(x=>x)+" / "+deck.Checked.Length,16,Ink,true));
            Put(header,Btn(Lang.T("清空勾选","Clear Checks"),"refresh",()=>{Array.Clear(deck.Checked,0,deck.Checked.Length);Dashboard();},"bare"),1);
            Put(header,MarginOf(Btn(Lang.T("打包到 U 盘 / 目录","Pack USB / Folder"),"usb",PickPackFolder,"soft"),8),2);
            Put(header,MarginOf(Btn(Lang.T("导出检查报告","Export Report"),"download",()=>SaveAs(false),"primary"),8),3);
            Put(body,MarginOf(header,22,10,18,10));Put(body,Divider(),0,1);
            var rows=Vertical();
            var env=VenueEnv.Status(deck.Media.Count>0);
            rows.Children.Add(MarginOf(Notice(Lang.Tr(env),"shield",env.Contains("静音")?Amber:Green,env.Contains("静音")?Gold:Mint),20,16,20,8));
            for(int i=0;i<Deck.Checklist.Length;i++) {
                int index=i;bool tick=deck.Checked[i];
                var line=Col(35,-1,85);
                var mark=PanelOf(tick?Icon("check",15,White):null,tick?Blue:White,6,tick?Blue:"#ABC0DE");
                mark.Height=mark.Width=21;mark.HorizontalAlignment=HorizontalAlignment.Left;mark.VerticalAlignment=VerticalAlignment.Center;
                Put(line,mark);Put(line,T(Lang.Tr(Deck.Checklist[i]),14.5,tick?Green:Ink,false,true),1);
                var status=Put(line,T(tick?Lang.T("已确认","Confirmed"):Lang.T("待确认","Pending"),13,tick?Green:Muted,tick),2);status.HorizontalAlignment=HorizontalAlignment.Right;
                var b=BtnElement(line,()=>{deck.Checked[index]=!deck.Checked[index];Dashboard();},(tick?Lang.T("已确认 ","Confirmed "):Lang.T("待确认 ","Pending "))+Lang.Tr(Deck.Checklist[i]));
                b.Padding=new Thickness(24,14,24,14);
                rows.Children.Add(b);
                if(i!=Deck.Checklist.Length-1) rows.Children.Add(MarginOf(Divider(),20,0,20));
            }
            Put(body,Scroll(rows),0,2);
            return PanelOf(body);
        }
    }
}
