using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Input;

namespace Sentinel {
    internal partial class MainWindow {
        const int Batch=40;
        string StatusColor {get{return deck.Errors>0?Red:deck.Warnings>0?Amber:Green;}}
        void Dashboard() {
            batchView=false;
            string displayName=deck.OriginalPath==samplePath?Lang.T("现场放映测试（示例）.pptx","Sample.pptx"):deck.Name;
            Title=displayName+"  ·  PPT Sentinel";
            foot.Text=Lang.T("检查于  ","Checked at  ")+deck.ScanTime.Substring(11)+(deck.Changed()?Lang.T("    文件已变动，请重新检查","    File changed. Re-check."):"");
            var body=MarginOf(Row(0,0,-1),32,21,32);
            body.MaxWidth=1490;
            var top=Col(0,0,0,-1,0);
            var home=Btn("","home",Home,"bare",38); home.ToolTip=Lang.T("返回首页，清除此份结果","Return home and clear results");
            System.Windows.Automation.AutomationProperties.SetName(home,Lang.T("返回首页","Home"));
            Put(top,MarginOf(home,0,0,batch.Count>1?6:12));
            if(batch.Count>1) {
                var backBatch=Btn(Lang.T("批量 (","Batch (")+batch.Count+")","left",BatchDashboard,"soft",36);
                backBatch.ToolTip=Lang.T("返回多文稿批量巡检列表","Return to batch list");
                System.Windows.Automation.AutomationProperties.SetName(backBatch,Lang.T("返回批量列表","Back to Batch"));
                Put(top,MarginOf(backBatch,0,0,12),1);
            }
            Put(top,MarginOf(Square("file","#CB5432","#FFEBE2",48),0,0,14),2);
            var title=T(displayName,20,Ink,true);
            title.ToolTip=deck.OriginalPath==samplePath?Lang.T("内置示例","Built-in sample"):deck.OriginalPath;
            string detail=String.Format(Lang.T("{0}　·　{1}　·　{2} 页（隐藏 {3} 页）　·　{4} 视频 / {5} 音频","{0}   ·   {1}   ·   {2} slides ({3} hidden)   ·   {4} video / {5} audio"),
                Util.Bytes(deck.Size),deck.AspectText,deck.Slides.Count,deck.Slides.Count-deck.Visible,
                deck.Media.Count(x=>x.Kind=="视频"),deck.Media.Count(x=>x.Kind=="音频"));
            var meta=T(detail,12.5,Sub);meta.ToolTip=detail;
            Put(top,MarginOf(Vertical(title,MarginOf(meta,0,5)),0,0,14),3);
            var change=Btn(Lang.T("更换文稿","Change Deck"),"folder",Open,"bare");
            var again=Btn(Lang.T("重新检查","Re-check"),"refresh",()=>LoadFile(deck.OriginalPath));
            change.ToolTip=Lang.T("打开或重选文稿  Ctrl + O","Open decks  Ctrl + O");again.ToolTip=Lang.T("重新检查  Ctrl + R","Re-check  Ctrl + R");
            var actions=Horizontal(change,MarginOf(again,7));
            if(deck.Locked) {
                var unlockBtn=Btn(Lang.T("解除锁定","Unlock"),"unlock",UnlockCurrentDeck,"soft");
                unlockBtn.ToolTip=Lang.T("移除 Windows 网络来源锁定标记（Zone.Identifier），避免现场触发受保护的视图","Remove the Windows Zone.Identifier download marker to avoid Protected View");
                actions.Children.Add(MarginOf(unlockBtn,7));
            }
            actions.Children.Add(MarginOf(Btn(Lang.T("导出","Export"),"download",ExportOptions,tab==3?"primary":"line"),9));
            if(tab!=3) actions.Children.Add(MarginOf(Btn(Lang.T("开始彩排","Rehearse"),"play",()=>Go(3),"primary"),9));
            actions.VerticalAlignment=VerticalAlignment.Center;
            Put(top,actions,4);Put(body,top);
            top.SizeChanged+=(o,e)=>{
                bool small=e.NewSize.Width<(Lang.IsEn?1110:970);
                foreach(var button in new[] {change,again}) {
                    ((StackPanel)button.Content).Children[1].Visibility=small?Visibility.Collapsed:Visibility.Visible;
                    button.Width=small?38:Double.NaN;
                    button.Padding=new Thickness(small?8:12,0,small?8:12,0);
                }
                meta.Text=small?detail.Replace("　·　","  ·  "):detail;
            };
            var navigation=Col(-1,0);
            var tabs=Horizontal();
            string[] labels={Lang.T("检查结果","Findings"),Lang.T("幻灯片","Slides"),Lang.T("音视频","Media"),Lang.T("自动彩排","Rehearsal"),Lang.T("现场确认","Checklist")};
            string[] glyphs={"scan","slides","video","screen","details"};
            for(int i=0;i<labels.Length;i++) {
                int k=i;
                var strip=Row(42,3);string fg=i==tab?Blue:Sub;
                var icon=Horizontal(Icon(glyphs[i],18,fg),MarginOf(T(labels[i],14,fg,true),8));
                if(i==1||i==2) icon.Children.Add(MarginOf(T((i==1?deck.Slides.Count:deck.Media.Count).ToString(),12.5,fg,true),6));
                if(i==4) icon.Children.Add(MarginOf(T(deck.Checked.Count(x=>x)+"/"+deck.Checked.Length,12.5,fg,true),6));
                Put(strip,MarginOf(icon,8,0,8,1));
                if(i==tab) Put(strip,PanelOf(null,Blue,2,null),0,1);
                var b=BtnElement(strip,()=>Go(k),labels[i]);tabs.Children.Add(MarginOf(b,0,0,Lang.IsEn?8:17));
            }
            Put(navigation,tabs);
            bool needsReview=deck.Completed && deck.Media.Any(m=>!m.Hidden&&!m.Passed);
            var stage=Chip(needsReview?Lang.T("彩排需复核","Review rehearsal"):deck.StageText,needsReview?Amber:deck.Completed?Green:Muted,needsReview?Gold:deck.Completed?Mint:"#E8EEF7");
            stage.ToolTip=deck.StageDetail==""?Lang.T("静态检查与实际放映分开记录。","File checks and playback are recorded separately."):deck.StageDetailText;
            Put(navigation,stage,1);
            var bar=Row(0,1);Put(bar,navigation);Put(bar,Divider(),0,1);
            Put(body,MarginOf(bar,0,17,0,19),0,1);
            FrameworkElement detailView;
            if(tab==1) detailView=SlidesView();
            else if(tab==2) detailView=MediaView(false);
            else if(tab==3) detailView=StageView();
            else if(tab==4) detailView=Manual();
            else detailView=Findings();
            Put(body,detailView,0,2);
            ShowView(body);
        }
        void Go(int target) {
            if(tab!=target) {search="";mediaPage=slidePage=issuePage=filter=slideFilter=0;}
            tab=target;Dashboard();
        }
        void Filter(int value) {
            filter=value;issuePage=0;search="";Dashboard();
        }
        static FrameworkElement Empty(string title,string body,string glyph="circle",bool success=false) {
            var badge=Square(glyph,success?Green:Blue,success?Mint:Light,51);badge.HorizontalAlignment=HorizontalAlignment.Center;
            var t=T(title,17,Ink,true);t.TextAlignment=TextAlignment.Center;
            var sub=T(body,13.5,Sub,false,true);sub.TextAlignment=TextAlignment.Center;
            var v=Vertical(badge,MarginOf(t,0,14,0,7),sub);
            v.HorizontalAlignment=HorizontalAlignment.Center;v.VerticalAlignment=VerticalAlignment.Center;
            v.MaxWidth=480;v.Margin=new Thickness(12);
            return v;
        }
        Button Metric(int k,string name,int value,string glyph,string color,string fill) {
            var r=Col(0,-1,0);
            Put(r,MarginOf(Square(glyph,color,fill,37),0,0,12));
            Put(r,T(name,14,Sub,true),1);
            var num=T(value.ToString(),23,value==0?Muted:color,true);
            Put(r,num,2);
            var bt=BtnElement(r,()=>Filter(k),name+" "+value);
            bt.Padding=new Thickness(17,13,17,13);bt.Background=B(filter==k?"#F0F5FF":White);
            bt.BorderBrush=B(filter==k?"#769CFF":Edge);bt.BorderThickness=new Thickness(1);
            return bt;
        }
        FrameworkElement Findings() {
            var g=Row(0,-1);
            var counts=Col(-1,12,-1,12,-1,12,-1);
            int total=deck.Issues.Count;
            Put(counts,Metric(0,Lang.T("全部发现","All"),total,"list",Blue,Light));
            Put(counts,Metric(1,Lang.T("故障","Errors"),deck.Errors,"error",Red,Rose),2);
            Put(counts,Metric(2,Lang.T("注意","Warnings"),deck.Warnings,"warn",Amber,Gold),4);
            Put(counts,Metric(3,Lang.T("提示","Info"),deck.Notes,"info",Blue,Light),6);
            Put(g,MarginOf(counts,0,0,0,16));
            var box=Row(0,1,-1);
            var severity=filter==1?Level.Error:filter==2?Level.Caution:Level.Note;
            var rows=deck.Issues.Where(i=>(filter==0 || i.Level==severity)&&
                Match(i.LocationText+" "+i.TitleText+" "+i.GroupText+" "+i.AdviceText+" "+i.EvidenceText)).OrderByDescending(i=>i.Level).ThenBy(i=>i.Page).ToList();
            var section=Col(-1,0);
            Put(section,T(filter==0?Lang.T("检查发现","Findings"):filter==1?Lang.T("需优先处理","Fix first"):filter==2?Lang.T("需留意的设置","Settings to review"):Lang.T("放映提示","Show tips"),16,Ink,true));
            Put(section,SearchBox(Lang.T("查找问题或页码","Issue or slide")),1);
            Put(box,MarginOf(section,20,12,16,12));Put(box,Divider(),0,1);
            if(rows.Count==0) {
                Put(box,total==0?Empty(Lang.T("未发现明显的文件问题","No obvious file issues"),Lang.T("建议再运行一次静音彩排，确认这台电脑可以播放媒体。","Run a muted rehearsal to test playback on this computer."),"circle",true):
                    Empty(Lang.T("没有符合条件的记录","No matching records"),Lang.T("请切换分类或清除搜索条件。","Change the category or clear your search."),"search"),0,2);
            } else {
                var list=Vertical();
                foreach(var item in rows.Skip(issuePage*Batch).Take(Batch)) {
                    var f=item;string fg=ColorOf(f.Level);
                    var line=Col(Lang.IsEn?98:76,Lang.IsEn?96:84,-1,0);
                    Put(line,Chip(f.SeverityText,fg,BackOf(f.Level)));
                    Put(line,T(f.LocationText,13,Sub,true),1);
                    var text=Vertical(T(f.TitleText,14.5,Ink,true,Lang.IsEn),MarginOf(T(f.EvidenceText,13,Sub,false,Lang.IsEn),0,4));text.ToolTip=f.EvidenceText;
                    Put(line,MarginOf(text,0,0,14),2);
                    Put(line,Horizontal(T(Lang.T("查看","View"),13,Blue,true),MarginOf(Icon("right",15,Blue),6)),3);
                    var b=BtnElement(line,()=>IssueDialog(f),f.LocationText+" "+f.TitleText);
                    b.Padding=new Thickness(20,13,20,13);list.Children.Add(b);list.Children.Add(Divider());
                }
                Put(box,Paged(list,rows.Count,issuePage,p=>{issuePage=p;Dashboard();}),0,2);
            }
            Put(g,PanelOf(box),0,1);
            return g;
        }
        bool Match(string text) {return String.IsNullOrEmpty(search) || text.IndexOf(search,StringComparison.OrdinalIgnoreCase)>=0;}
        FrameworkElement SearchBox(string hint) {
            var g=Col(23,-1,0);
            Put(g,Icon("search",16,Muted)).HorizontalAlignment=HorizontalAlignment.Left;
            var box=new TextBox {Background=System.Windows.Media.Brushes.Transparent,VerticalContentAlignment=VerticalAlignment.Center,
                VerticalAlignment=VerticalAlignment.Center,BorderThickness=new Thickness(0),Text=search,MinWidth=110,FontSize=13,Padding=new Thickness(1),MaxLength=90};
            var label=Put(g,T(hint+Lang.T("  ·  回车","  ·  Enter"),12.5,Muted),1);label.IsHitTestVisible=false;
            label.Visibility=search==""?Visibility.Visible:Visibility.Hidden;
            Put(g,box,1);System.Windows.Automation.AutomationProperties.SetName(box,hint);
            Action commit=()=>{search=box.Text.Trim();issuePage=mediaPage=slidePage=0;Dashboard();};
            var control=Btn("","arrow",commit,"link",26);
            control.Padding=new Thickness(5,0,5,0);
            control.ToolTip=Lang.T("应用搜索","Search"); System.Windows.Automation.AutomationProperties.SetName(control,Lang.T("应用搜索","Search"));
            Put(g,control,2);
            if(search!="") {
                var clear=Btn("","close",()=>{box.Text="";commit();},"bare",26);
                clear.Padding=new Thickness(5,0,5,0);clear.ToolTip=Lang.T("清除搜索","Clear search");System.Windows.Automation.AutomationProperties.SetName(clear,Lang.T("清除搜索","Clear search"));
                control.Visibility=Visibility.Collapsed;
                Put(g,clear,2);
                searchInput=box;
            box.TextChanged+=(o,e)=>{clear.Visibility=Visibility.Collapsed;control.Visibility=Visibility.Visible;};
            }
            searchInput=box;
            box.TextChanged+=(o,e)=>{label.Visibility=box.Text==""?Visibility.Visible:Visibility.Hidden;};
            box.KeyDown+=(o,e)=>{if(e.Key==Key.Enter) {e.Handled=true;commit();}};
            var border=PanelOf(g,Paper,8,Edge);border.Padding=new Thickness(10,3,5,3);border.Width=235;
            return border;
        }
        FrameworkElement Paged(FrameworkElement list,int count,int page,Action<int> change) {
            var g=Row(-1,0);Put(g,Scroll(list));
            if(count>Batch) {
                var back=Btn(Lang.T("上一组","Prev"),"left",()=>change(page-1),"bare",30);back.IsEnabled=page>0;
                var next=Btn(Lang.T("下一组","Next"),"right",()=>change(page+1),"bare",30);next.IsEnabled=(page+1)*Batch<count;
                var bar=Horizontal(back,MarginOf(T((page*Batch+1)+" – "+Math.Min(count,(page+1)*Batch)+" / "+count,13,Sub),14,0,14),next);
                bar.HorizontalAlignment=HorizontalAlignment.Center;
                Put(g,MarginOf(bar,0,5,0,5),0,1);
            }
            return g;
        }
        void IssueDialog(Finding f) {
            var body=Vertical(Horizontal(Chip(f.SeverityText,ColorOf(f.Level),BackOf(f.Level)),MarginOf(T(f.LocationText+"   /   "+f.GroupText,14,Sub,true),12)),
                MarginOf(T(f.EvidenceText,15,Ink,false,true),0,17,0,18),Notice(f.AdviceText,"info"));
            var actions=Horizontal();actions.HorizontalAlignment=HorizontalAlignment.Right;
            if(deck.Locked && f.Group=="安全")
                actions.Children.Add(Btn(Lang.T("一键解除锁定","Unlock Now"),"unlock",UnlockCurrentDeck,"primary"));
            if(f.Page>0) {
                var page=deck.Slides[f.Page-1];
                actions.Children.Add(MarginOf(Btn(Lang.T("查看第 ","View Slide ")+f.Page+Lang.T(" 页",""),"slides",()=>{HideDialog();SlideDialog(page);},"primary"),actions.Children.Count>0?10:0));
            }
            if(actions.Children.Count>0) body.Children.Add(MarginOf(actions,0,19));
            Dialog(f.TitleText,body,530);
        }
    }
}
