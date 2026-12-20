using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shell;
using System.Windows.Shapes;
using System.Windows.Threading;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace Sentinel {
    internal partial class MainWindow : Window {
        readonly Grid frame=Row(66,-1,42);
        readonly Grid content=new Grid();
        readonly Grid overlay=new Grid{Visibility=Visibility.Collapsed,Background=B("#7020304D")};
        readonly Border drop=PanelOf(null,"#F3F6FAFF",20,"#6991FB");
        readonly TextBlock foot=T("",12,Muted);
        readonly Button restore;
        readonly bool office=Runner.Available;
        Deck deck;
        readonly List<BatchEntry> batch=new List<BatchEntry>();
        string samplePath;
        bool running,requestClose;
        CancellationTokenSource cancellation;
        int tab,filter,slideFilter,issuePage,slidePage,mediaPage,batchFilter,batchPage;
        string search="",batchSearch="";
        UIElement lastFocus;
        bool IsDialog {get{return overlay.Visibility==Visibility.Visible;}}
        public MainWindow() {
            Resources=Asset<ResourceDictionary>("Theme.xaml");
            Title="PPT Sentinel  ·  放映预检助手";
            Width=Math.Min(1190,SystemParameters.WorkArea.Width*.94);
            Height=Math.Min(806,SystemParameters.WorkArea.Height*.93);
            MinWidth=Math.Min(902,SystemParameters.WorkArea.Width);
            MinHeight=Math.Min(590,SystemParameters.WorkArea.Height);
            WindowStartupLocation=WindowStartupLocation.CenterScreen;
            ResizeMode=ResizeMode.CanResize;
            Background=B(Paper);Foreground=B(Ink);
            UseLayoutRounding=true;
            FontFamily=new FontFamily("Segoe UI, Microsoft YaHei UI");FontSize=14;
            TextOptions.SetTextFormattingMode(this,TextFormattingMode.Display);
            TextOptions.SetTextRenderingMode(this,TextRenderingMode.ClearType);
            SnapsToDevicePixels=true;
            WindowChrome.SetWindowChrome(this,new WindowChrome {CaptionHeight=0,CornerRadius=new CornerRadius(0),
                GlassFrameThickness=new Thickness(0),UseAeroCaptionButtons=false,ResizeBorderThickness=new Thickness(6)});
            var root=new Grid{Background=B(Paper)};
            Content=root;
            root.Children.Add(frame);
            var head=Col(-1,0);
            var logo=Asset<Viewbox>("Logo.xaml");logo.Width=logo.Height=35;
            var brand=Horizontal(logo,MarginOf(T("PPT Sentinel",20,Ink,true),10),MarginOf(Divider(true),17,0,16),T("放映预检助手",13,Sub));
            brand.VerticalAlignment=VerticalAlignment.Center;
            Put(head,MarginOf(brand,26));
            head.Background=B(White);
            head.MouseLeftButtonDown+=(o,e)=>{
                if(e.ChangedButton!=MouseButton.Left || running&&IsDialog) return;
                if(e.ClickCount==2) ToggleWindow();
                else if(e.LeftButton==MouseButtonState.Pressed) try {DragMove();}catch(InvalidOperationException){}
            };
            restore=Btn("","max",ToggleWindow,"bare",34);
            var minimize=Btn("","min",()=>WindowState=WindowState.Minimized,"bare",34);
            var close=Btn("","close",Close,"bare",34);
            var controls=new[]{minimize,restore,close};int id=0;
            foreach(var b in controls) {
                b.Width=40;b.ToolTip=new[]{"最小化","最大化或还原","关闭"}[id++];
                AutomationProperties.SetName(b,(string)b.ToolTip);
                b.HorizontalContentAlignment=HorizontalAlignment.Center;b.VerticalContentAlignment=VerticalAlignment.Center;
            }
            StateChanged+=(o,e)=>{
                bool max=WindowState==WindowState.Maximized;
                root.Margin=new Thickness(max?7:0);
                restore.Content=Icon(max?"restore":"max",17,Sub);
            };
            var ppStatus=Horizontal(new Ellipse{Width=7,Height=7,Fill=B(office?"#19AF84":Amber)},
                MarginOf(T(office?(Runner.Engine("powerpoint")==null?"WPS 演示已就绪":"PowerPoint 已就绪"):"未检测到演示引擎",12.5,Sub),8));
            ppStatus.ToolTip=office?"已检测到演示自动化组件，实际启动以彩排为准。":"静态文稿检查不依赖 Office。";
            var actions=Horizontal(ppStatus,MarginOf(Divider(true),19,0,10),Btn("使用指南","help",Help,"bare",34),
                MarginOf(Divider(true),10,0,10),minimize,restore,close);
            actions.VerticalAlignment=VerticalAlignment.Center;
            Put(head,MarginOf(actions,0,0,12),1);
            Put(frame,head);Put(frame,Divider()).VerticalAlignment=VerticalAlignment.Bottom;
            Put(frame,content,0,1);
            var bottom=Col(-1,0);
            Put(bottom,Horizontal(Icon("lock",14,Muted),MarginOf(T("本地处理  ·  不修改原稿",12,Muted),6),MarginOf(foot,20)));
            Put(bottom,T("PPT Sentinel    v0.4.0",12,Muted),1);
            Put(frame,MarginOf(bottom,28,0,28),0,2);
            var dropContents=Vertical(Icon("cloud",52,Blue),MarginOf(T("松开以检查文稿",24,Blue,true),0,15));
            dropContents.HorizontalAlignment=HorizontalAlignment.Center;dropContents.VerticalAlignment=VerticalAlignment.Center;
            drop.Child=dropContents;drop.BorderThickness=new Thickness(2);drop.Margin=new Thickness(15);
            drop.Visibility=Visibility.Collapsed;drop.IsHitTestVisible=false;
            root.Children.Add(drop);root.Children.Add(overlay);
            AllowDrop=true;
            DragOver+=(o,e)=>{
                bool okay=!running && !IsDialog && e.Data.GetDataPresent(DataFormats.FileDrop);
                drop.Visibility=okay?Visibility.Visible:Visibility.Collapsed;
                e.Effects=okay?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;
            };
            DragLeave+=(o,e)=>drop.Visibility=Visibility.Collapsed;
            Drop+=(o,e)=>{
                drop.Visibility=Visibility.Collapsed;e.Handled=true;
                if(running || IsDialog) return;
                var paths=e.Data.GetData(DataFormats.FileDrop) as string[];
                if(paths==null || paths.Length==0) return;
                LoadPaths(paths);
            };
            PreviewKeyDown+=Hotkeys;
            Closing+=(o,e)=>{
                if(running) {requestClose=true;e.Cancel=true;Stop();}
            };
            Closed+=(o,e)=>{if(deck!=null) deck.Clean(); ClearBatch(); ForgetSample();};
            Home();
        }
        void ToggleWindow() {WindowState=WindowState==WindowState.Maximized?WindowState.Normal:WindowState.Maximized;}
        void Hotkeys(object sender,KeyEventArgs e) {
            if(e.Key==Key.Escape && IsDialog) {if(running) Stop();else HideDialog();e.Handled=true;return;}
            if(IsDialog || running) return;
            if(e.Key==Key.F1) {Help();e.Handled=true;}
            if(Keyboard.Modifiers==ModifierKeys.Control) {
                if(e.Key==Key.O) {Open();e.Handled=true;}
                if(deck!=null) {
                    if(e.Key==Key.R) {LoadFile(deck.OriginalPath);e.Handled=true;}
                    if(e.Key==Key.E) {ExportOptions();e.Handled=true;}
                }
            }
        }
        void ShowView(UIElement page) {
            content.Children.Clear();content.Children.Add(page);
        }
        void Home() {
            if(running)return;
            if(deck!=null && !batch.Any(b=>b.Model==deck)) deck.Clean();
            deck=null;
            ClearBatch();
            ForgetSample();
            Title="PPT Sentinel  ·  放映预检助手";
            foot.Text="";
            var wrap=Vertical();
            wrap.MaxWidth=1100;
            wrap.VerticalAlignment=VerticalAlignment.Center;
            wrap.Margin=new Thickness(40,22,40,22);
            var hero=Col(-1.26,-1);
            var headline=T("放映前，先做一次预检",34,Ink,true);
            headline.TextTrimming=TextTrimming.None;
            var subtitle=T("排查外链、编码、字体与换页隐患，用 PowerPoint 静音彩排并一键打包到 U 盘。",15,Sub,false,true);
            var tag=Horizontal(Icon("shield",18,Blue),MarginOf(T("PowerPoint 放映预检与控台助手",13.5,Blue,true),7));
            var open=Btn("选择文稿","folder",Open,"primary",48);
            open.ToolTip="打开单个或多个本地文稿  Ctrl + O";
            var folderBtn=Btn("查文件夹","stack",OpenFolder,"line",48);
            folderBtn.ToolTip="选择整个收稿文件夹批量排雷（适合答辩、比赛、年会收稿）";
            var demo=Btn("体验示例","play",Sample,"soft",48);
            var btnRow=new WrapPanel{Orientation=Orientation.Horizontal};
            btnRow.Children.Add(MarginOf(open,0,0,10,8));
            btnRow.Children.Add(MarginOf(folderBtn,0,0,10,8));
            btnRow.Children.Add(MarginOf(demo,0,0,0,8));
            var note=Horizontal(Icon("file",15,Muted),MarginOf(T("支持直接拖入单份或多份 PowerPoint 文稿 或整个收稿文件夹",13,Muted),6));
            var intro=Vertical(tag,MarginOf(headline,0,16,0,10),subtitle,MarginOf(btnRow,0,27,0,7),note);
            intro.VerticalAlignment=VerticalAlignment.Center;
            Put(hero,MarginOf(intro,42,34,0,34));
            var art=Asset<Viewbox>("Artwork.xaml");
            Put(hero,MarginOf(art,0,10,12,10),1);
            var feature=PanelOf(hero,null,22,"#D2E1FC");
            feature.Background=Gradient("#F6FAFF","#DCEAFF",18);
            feature.MinHeight=307;
            wrap.Children.Add(feature);
            var title=Col(-1,0);
            Put(title,T("检查流程",18,Ink,true));
            Put(title,T("兼顾晚会单稿深度彩排与答辩比赛多稿批量排雷",13,Muted),1);
            wrap.Children.Add(MarginOf(title,1,32,1,16));
            var cards=Col(-1,16,-1,16,-1);
            Put(cards,Feature("01","scan","深度预检","定位失效外链、4K/HEVC 编码、画布外隐形音频、缺字与计时隐患。",Blue,Light));
            Put(cards,Feature("02","screen","静音彩排","用 PowerPoint 隔离副本抽测或全长试播，记录毫秒级播放器进度。","#744EC7","#F1EBFF"),2);
            Put(cards,Feature("03","usb","控台打包","生成控台节目播放清单，一键打包无锁文稿与备用音视频到 U 盘并回读校验。",Green,Mint),4);
            wrap.Children.Add(cards);
            var sc=Scroll(wrap);sc.VerticalContentAlignment=VerticalAlignment.Center;
            sc.SizeChanged+=(o,e)=>{
                bool compact=e.NewSize.Height<580;
                wrap.Margin=new Thickness(compact?28:40,compact?10:22,compact?28:40,compact?10:22);
                feature.MinHeight=compact?235:307;
                intro.Margin=compact?new Thickness(30,16,0,16):new Thickness(42,34,0,34);
                headline.FontSize=compact?27:34;
                headline.Margin=compact?new Thickness(0,10,0,7):new Thickness(0,16,0,10);
                btnRow.Margin=compact?new Thickness(0,16,0,4):new Thickness(0,27,0,7);
                title.Margin=new Thickness(1,compact?14:32,1,compact?10:16);
                foreach(Border card in cards.Children) card.Padding=new Thickness(compact?15:22);
            };
            ShowView(sc);
        }
        static Border Feature(string n,string glyph,string title,string body,string color,string fill) {
            var row=Col(0,-1,0);
            Put(row,Square(glyph,color,fill,40));
            Put(row,MarginOf(T(title,16,Ink,true),12),1);
            Put(row,T(n,18,"#B5C2D9",true),2);
            return PanelOf(Vertical(row,MarginOf(T(body,14,Sub,false,true),0,15)),White,15,Edge,22);
        }
    }
}
