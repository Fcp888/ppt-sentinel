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
            Put(top,T("放映顺序与节目单　·　"+deck.Visible+" 页可见",16,Ink,true));
            var pills=Horizontal();
            string[] filterNames={"全部","含风险","含媒体","隐藏"};
            for(int fi=0;fi<filterNames.Length;fi++) {
                int idx=fi;
                var pill=Btn(filterNames[fi],"",()=>{slideFilter=idx;slidePage=0;Dashboard();},slideFilter==fi?"soft":"bare",28);
                pill.Padding=new Thickness(10,0,10,0);
                pills.Children.Add(MarginOf(pill,0,0,4,0));
            }
            Put(top,MarginOf(pills,0,0,12,0),1);
            Put(top,SearchBox("查找标题或页码"),2);
            Put(body,MarginOf(top,20,12,16,12));
            Put(body,Divider(),0,1);
            var issues=deck.Issues.ToLookup(f=>f.Page);
            var slides=deck.Slides.Where(s=>
                (slideFilter==0 || (slideFilter==1 && issues[s.Number].Any(i=>i.Level!=Level.Note)) ||
                 (slideFilter==2 && s.Assets.Count>0) || (slideFilter==3 && s.Hidden)) &&
                Match("第 "+s.Number+" 页 "+s.Title+" "+s.Status+" "+s.Transition+" "+s.Notes+" "+String.Join(" ",s.Fonts))).ToList();
            if(slides.Count==0) Put(body,Empty("未找到符合条件的页面","请切换上方筛选条件或尝试其他关键词。","search"),0,2);
            else {
                var list=Vertical();
                foreach(var item in slides.Skip(slidePage*Batch).Take(Batch)) {
                    var s=item;
                    var row=Col(55,110,-1,100,124,22);
                    Put(row,T(s.Number.ToString("00"),16,Muted,true));
                    var preview=Photo(s.Preview,210);
                    var thumb=PanelOf(preview==null?Icon("image",20,"#91A4C8"):(UIElement)preview,Paper,5,Edge);
                    thumb.Height=53;thumb.Width=94;thumb.ClipToBounds=true;thumb.HorizontalAlignment=HorizontalAlignment.Left;
                    Put(row,thumb,1);
                    string summary=s.Transition+(s.Clicks>0?"　·　"+s.Clicks+" 次点击":"")+"　·　"+s.Assets.Count+" 个媒体"+(s.Notes!=""?"　·　含控台备注":"");
                    var text=Vertical(T(s.Title,14.5,Ink,true),MarginOf(T(summary,13,Sub),0,5));
                    text.VerticalAlignment=VerticalAlignment.Center;
                    Put(row,MarginOf(text,0,0,12),2);
                    int n=issues[s.Number].Count(i=>i.Level!=Level.Note);
                    if(n>0) Put(row,Chip(n+" 项风险",issues[s.Number].Any(f=>f.Level==Level.Error)?Red:Amber,issues[s.Number].Any(f=>f.Level==Level.Error)?Rose:Gold),3);
                    Put(row,Chip(s.Status,s.Hidden?Muted:s.Observed!=""?Green:Blue,s.Hidden?"#EEF1F8":s.Observed!=""?Mint:Light),4);
                    Put(row,Icon("right",16,Muted),5);
                    var btn=BtnElement(row,()=>SlideDialog(s),"第 "+s.Number+" 页 "+s.Title);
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
                    option("初始帧",s.Preview);option("动画终帧",s.PreviewEnd);option("差异红框",s.PreviewDiff);
                    panel.Children.Add(choices);
                }
                panel.Children.Add(PanelOf(preview,Paper,8,Edge));
                panel.Children.Add(MarginOf(T("页面预览，长动画与视频请核对实际放映效果。",12,Muted),0,6));
            } else panel.Children.Add(Notice(s.Hidden?"此页已隐藏，彩排不包含此页。":"尚无页面预览。完成彩排或点击下方「单独彩排本页」即可查看 PowerPoint 导出的静态画面。","image"));
            panel.Children.Add(MarginOf(T(s.Status+"　·　"+s.Transition+"　·　"+s.Pictures+" 个图像引用　·　"+s.Assets.Count+" 个媒体",14,Ink,true,true),0,15,0,6));
            if(s.Fonts.Count>0) panel.Children.Add(T("字体初筛　"+String.Join("、",s.Fonts),13,Sub,false,true));
            if(s.Clicks>0) panel.Children.Add(T("发现 "+s.Clicks+" 个点击效果。彩排不会重演所有动画，请测试实际点击顺序。",13,Sub,false,true));
            if(s.Notes!="") panel.Children.Add(MarginOf(Notice("控台 / 演讲者备注："+s.Notes,"details",Sub,Paper),0,10,0,0));
            foreach(var m in s.Assets) {
                string meta=(m.Spec!=""?" ["+m.Spec+"]":"")+(m.Trigger!=""?" · "+m.Trigger+"触发":"");
                panel.Children.Add(MarginOf(Notice(m.Kind+" · "+m.Name+meta+"　"+m.Status+"　"+m.Evidence,m.Kind=="视频"?"video":"audio",
                    m.Passed?Green:Sub,m.Passed?Mint:Paper),0,10));
            }
            foreach(var issue in deck.Issues.Where(i=>i.Page==s.Number)) {
                panel.Children.Add(MarginOf(T(issue.Title,14,ColorOf(issue.Level),true),0,14,0,4));
                panel.Children.Add(T(issue.Evidence+"  "+issue.Advice,13,Sub,false,true));
            }
            var prev=Btn("上一页","left",()=>SlideDialog(deck.Slides[s.Number-2]),"bare");prev.IsEnabled=s.Number>1;
            var next=Btn("下一页","right",()=>SlideDialog(deck.Slides[s.Number]),"bare");next.IsEnabled=s.Number<deck.Slides.Count;
            var retest=Btn("单独彩排本页","play",()=>{HideDialog();Rehearse(StageMode.SinglePage,s.Number);},"soft",34);
            retest.IsEnabled=!s.Hidden && Runner.Limits(deck)=="";
            retest.ToolTip=s.Hidden?"隐藏页在放映中跳过":Runner.Limits(deck)!=""?Runner.Limits(deck):"仅对本页启动 PowerPoint 试播媒体并更新静态预览";
            var centerBar=Horizontal(T(s.Number+" / "+deck.Slides.Count,13,Muted),MarginOf(retest,14));
            centerBar.HorizontalAlignment=HorizontalAlignment.Center;
            var footer=Col(0,-1,0);
            Put(footer,prev);Put(footer,centerBar,1);Put(footer,next,2);
            panel.Children.Add(MarginOf(footer,0,20));
            Dialog("第 "+s.Number+" 页   /   "+s.Title,panel,710);
        }

        FrameworkElement MediaView(bool stage) {
            var box=Row(0,1,-1);
            var media=deck.Media;
            var top=Col(-1,0);
            int tested=media.Count(m=>m.Passed);
            int available=media.Count(m=>!m.Hidden);
            string title=stage?"媒体实测　·　"+tested+" / "+available+" 已观察到进度":
                "音视频清单　·　"+media.Count(x=>x.Kind=="视频")+" 个视频，"+media.Count(x=>x.Kind=="音频")+" 个音频";
            Put(top,T(title,16,Ink,true));
            if(!stage) Put(top,SearchBox("查找媒体或页码"),1);
            else Put(top,T("已到达 "+deck.Viewed+" / "+deck.Visible+" 页",13,Sub),1);
            Put(box,MarginOf(top,20,stage?15:12,16,stage?15:12));Put(box,Divider(),0,1);
            var items=media.Where(m=>stage || Match("第 "+m.Page+" 页 "+m.Kind+" "+m.Status+" "+m.Name+" "+m.Source+" "+m.Spec+" "+m.Trigger)).ToList();
            if(items.Count==0) Put(box,Empty(media.Count==0?"未发现音视频对象":"没有找到相关媒体",media.Count==0?"仍可以彩排，核对放映页序并生成预览。":"请更换关键词。","video"),0,2);
            else {
                var list=Vertical();
                foreach(var item in items.Skip(mediaPage*Batch).Take(Batch)) {
                    var m=item;
                    var row=Col(75,52,-1,stage?0:84,113,stage?-1.08:-.8,20);
                    Put(row,T("第 "+m.Page+" 页",13,Sub,true));
                    bool v=m.Kind=="视频";
                    Put(row,Square(v?"video":"audio",v?Blue:"#724EC8",v?Light:"#F2ECFF",36),1);
                    string specLine=m.Kind+" · "+(m.Spec==""?m.Source:m.Spec)+(m.Trigger!=""?" · "+m.Trigger:"")+" · "+Util.Bytes(m.Size);
                    var desc=Vertical(T(m.Name,14,Ink,true),MarginOf(T(specLine,12,Sub),0,4));
                    desc.ToolTip=m.Name+" ("+specLine+")";Put(row,MarginOf(desc,0,0,10),2);
                    if(!stage) Put(row,T(m.Source,13,m.Missing?Red:m.Linked?Amber:Sub),3);
                    bool bad=m.Missing || (!m.Passed && m.Result!="");
                    Put(row,Chip(m.Status,m.Passed?Green:bad?Red:Sub,m.Passed?Mint:bad?Rose:Paper),4);
                    var obs=T(m.Evidence!=""?m.Evidence:m.Muted?"文稿已静音":m.Seconds>0?"时长 "+Util.Time(m.Seconds):"—",12.5,Sub);
                    obs.ToolTip=obs.Text;Put(row,MarginOf(obs,0,0,9),5);
                    Put(row,Icon("right",16,Muted),6);
                    var b=BtnElement(row,()=>SlideDialog(deck.Slides[m.Page-1]),"查看"+m.Kind+" "+m.Name);
                    b.Padding=new Thickness(20,13,16,13);
                    list.Children.Add(b);list.Children.Add(Divider());
                }
                Put(box,Paged(list,items.Count,mediaPage,p=>{mediaPage=p;Dashboard();}),0,2);
            }
            return PanelOf(box);
        }

        FrameworkElement StageView() {
            var main=Row(0,0,-1);
            string block=Runner.Limits(deck);
            var active=deck.Media.Where(m=>!m.Hidden).ToList();
            int mediaSlides=deck.Slides.Count(s=>!s.Hidden && s.Assets.Count>0);
            bool canMediaOnly=active.Count>0 && mediaSlides>0 && mediaSlides<deck.Visible;
            double length=active.Sum(m=>m.Seconds);
            string extra=(length>0?"已知时长 "+Util.Time(length)+"，另需翻页加载。":"逐个观察至接近片尾。");
            Grid options;
            if(active.Count==0) {
                options=Col(-1);
                var walk=Option("screen","逐页彩排","没有可见的音视频。逐页打开放映副本，核对可见页并生成静态预览。",()=>Rehearse(StageMode.Quick));
                walk.IsEnabled=block==""; walk.Background=B(White); walk.BorderBrush=B(block==""?"#9CB8FF":Edge);
                Put(options,walk);
            } else if(canMediaOnly) {
                options=Col(-1,12,-1,12,-1);
                var quick=Option("play","快速彩排","巡检全部 "+deck.Visible+" 页并抽测媒体起始进度。",()=>Rehearse(StageMode.Quick));
                var fastMedia=Option("flash","仅测媒体页","只定位含音视频的 "+mediaSlides+" 页，极速排雷。",()=>Rehearse(StageMode.MediaOnly));
                var full=Option("clock","全长彩排",extra,()=>Rehearse(StageMode.Full));
                System.Windows.Automation.AutomationProperties.SetName(quick,"快速彩排");
                System.Windows.Automation.AutomationProperties.SetName(fastMedia,"仅测媒体页");
                System.Windows.Automation.AutomationProperties.SetName(full,"全长彩排");
                foreach(var opt in new[]{quick,fastMedia,full}) { opt.IsEnabled=block==""; opt.Background=B(White); }
                quick.BorderBrush=B(block==""?"#9CB8FF":Edge);
                Put(options,quick); Put(options,fastMedia,2); Put(options,full,4);
            } else {
                options=Col(-1,16,-1);
                var quick=Option("play","快速彩排","静音抽测每个媒体的播放进度，适合开场前排查。",()=>Rehearse(StageMode.Quick));
                var full=Option("clock","全长彩排",extra,()=>Rehearse(StageMode.Full));
                System.Windows.Automation.AutomationProperties.SetName(quick,"快速彩排");
                System.Windows.Automation.AutomationProperties.SetName(full,"全长彩排");
                quick.IsEnabled=full.IsEnabled=block=="";
                quick.Background=full.Background=B(White);
                quick.BorderBrush=B(block==""?"#9CB8FF":Edge);
                Put(options,quick); Put(options,full,2);
            }
            Put(main,options);
            string tip="只对信任的文件启动。PowerPoint 将在隔离副本中静音定位、跳过隐藏页（若含转场声效将在副本中自动剥离）。未自动开始时会主动试播。";
            string message=block!=""?block:deck.StageDetail!=""?deck.StageDetail+"  请现场确认声音、画面与实际点击顺序。":tip;
            bool caution=block!="" || (deck.StageDetail!="" && (!deck.Completed || deck.Media.Any(m=>!m.Hidden&&!m.Passed)));
            Put(main,MarginOf(Notice(message,caution?"warn":deck.Completed?"circle":"info",caution?Amber:deck.Completed?Green:Blue,caution?Gold:deck.Completed?Mint:Light),0,13,0,14),0,1);
            Put(main,MediaView(true),0,2);
            return main;
        }

        FrameworkElement Manual() {
            var body=Row(0,1,-1);
            var header=Col(-1,0,0,0);
            Put(header,T("现场确认　·　"+deck.Checked.Count(x=>x)+" / "+deck.Checked.Length,16,Ink,true));
            Put(header,Btn("清空勾选","refresh",()=>{Array.Clear(deck.Checked,0,deck.Checked.Length);Dashboard();},"bare"),1);
            Put(header,MarginOf(Btn("打包到 U 盘 / 目录","usb",PickPackFolder,"soft"),8),2);
            Put(header,MarginOf(Btn("导出检查报告","download",()=>SaveAs(false),"primary"),8),3);
            Put(body,MarginOf(header,22,10,18,10));Put(body,Divider(),0,1);
            var rows=Vertical();
            var env=VenueEnv.Status(deck.Media.Count>0);
            rows.Children.Add(MarginOf(Notice(env,"shield",env.Contains("静音")?Amber:Green,env.Contains("静音")?Gold:Mint),20,16,20,8));
            for(int i=0;i<Deck.Checklist.Length;i++) {
                int index=i;bool tick=deck.Checked[i];
                var line=Col(35,-1,85);
                var mark=PanelOf(tick?Icon("check",15,White):null,tick?Blue:White,6,tick?Blue:"#ABC0DE");
                mark.Height=mark.Width=21;mark.HorizontalAlignment=HorizontalAlignment.Left;mark.VerticalAlignment=VerticalAlignment.Center;
                Put(line,mark);Put(line,T(Deck.Checklist[i],14.5,tick?Green:Ink,false,true),1);
                var status=Put(line,T(tick?"已确认":"待确认",13,tick?Green:Muted,tick),2);status.HorizontalAlignment=HorizontalAlignment.Right;
                var b=BtnElement(line,()=>{deck.Checked[index]=!deck.Checked[index];Dashboard();},(tick?"已确认 ":"待确认 ")+Deck.Checklist[i]);
                b.Padding=new Thickness(24,14,24,14);
                rows.Children.Add(b);
                if(i!=Deck.Checklist.Length-1) rows.Children.Add(MarginOf(Divider(),20,0,20));
            }
            Put(body,Scroll(rows),0,2);
            return PanelOf(body);
        }
    }
}
