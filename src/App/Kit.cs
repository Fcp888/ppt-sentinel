using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using IOPath=System.IO.Path;

namespace Sentinel {
    internal partial class MainWindow : Window {
        const string Ink="#172746",Sub="#4E607E",Muted="#64748F",Edge="#DFE6F1",White="#FFFFFF",Paper="#F5F8FD",
            Blue="#295CE5",Light="#EAF1FF",Green="#087E67",Mint="#E1F8F1",Amber="#A85A0B",Gold="#FFF3DB",Red="#C33E43",Rose="#FDEBED";
        static readonly Dictionary<string,Brush> colors=new Dictionary<string,Brush>();
        static readonly Dictionary<string,string> icons=new Dictionary<string,string> {
            {"folder","M2 8 V5 Q2 4 4 4 H9 L12 7 H20 Q22 7 22 9 V10 M2 8 V18 Q2 20 4 20 H19 Q20 20 21 18 L23 11 H6 L4 18"},
            {"plus","M5 12 H19 M12 5 V19"},
            {"scan","M3 8 V5 Q3 3 5 3 H9 M15 3 H19 Q21 3 21 5 V8 M3 16 V19 Q3 21 5 21 H9 M15 21 H19 Q21 21 21 19 V16 M3 12 H21 M8 8 H15 M8 16 H12"},
            {"screen","M3 4 H21 V17 H3 Z M12 17 V21 M8 21 H16 M10 8 L15 10.5 L10 13 Z"},
            {"shield","M12 2 L21 5 V11 Q21 18 12 22 Q3 18 3 11 V5 Z M8 12 L11 15 L16 9"},
            {"play","M6 4 Q6 2 8 3 L21 11 Q22.5 12 21 13 L8 21 Q6 22 6 20 Z"},
            {"pause","M7 5 V19 M17 5 V19"},
            {"stop","M5 5 H19 V19 H5 Z"},
            {"file","M14 2 H5 V22 H19 V7Z M14 2 V7 H19 M8 12 H16 M8 16 H13"},
            {"details","M5 4 H19 V21 H5 Z M9 4 V2 H15 V4 M8 10 L11 13 L16 8 M9 17 H15"},
            {"check","M4 12 L10 18 L20 6"},
            {"circle","M22 12 A10 10 0 1 1 2 12 A10 10 0 1 1 22 12 M7.5 12 L10.5 15 L16.5 9"},
            {"error","M22 12 A10 10 0 1 1 2 12 A10 10 0 1 1 22 12 M12 6.8 V12.7 M12 16.7 V17"},
            {"warn","M10 4 Q12 1 14 4 L22 18 Q23 21 20 21 H4 Q1 21 2 18 Z M12 9 V13 M12 16.7 V17"},
            {"info","M22 12 A10 10 0 1 1 2 12 A10 10 0 1 1 22 12 M12 16.5 V11 M12 7 V7.3"},
            {"help","M22 12 A10 10 0 1 1 2 12 A10 10 0 1 1 22 12 M8.7 9 C9 5 15.5 5 15.5 9 Q15.5 11 13 12 Q12 12.5 12 14 M12 17 V17.2"},
            {"audio","M10 17 V5 L21 3 V15 M10 9 L21 7 M10 17 A4 3 0 1 1 2 17 A4 3 0 1 1 10 17 M21 15 A4 3 0 1 1 13 15 A4 3 0 1 1 21 15"},
            {"video","M4 5 H14 Q16 5 16 7 V17 Q16 19 14 19 H4 Q2 19 2 17 V7 Q2 5 4 5 M16 10 L22 6 V18 L16 14"},
            {"download","M12 2 V15 M6 9 L12 15 L18 9 M3 15 V20 Q3 21 5 21 H19 Q21 21 21 20 V15"},
            {"refresh","M20 9 A8.5 8.5 0 1 0 20 16 M20 3 V9 H14"},
            {"home","M3 11 L12 3 L21 11 V21 H15 V14 H9 V21 H3Z"},
            {"list","M9 5 H21 M9 12 H21 M9 19 H21 M3 5 H4 M3 12 H4 M3 19 H4"},
            {"slides","M3 3 H10 V10 H3 Z M14 3 H21 V10 H14 Z M3 14 H10 V21 H3 Z M14 14 H21 V21 H14 Z"},
            {"box","M2 7 L12 2 L22 7 V17 L12 22 L2 17 Z M2 7 L12 12 L22 7 M12 12 V22 M7 4.5 L17 9.5"},
            {"cloud","M8 18 H6 A5 5 0 0 1 6 8 A7 7 0 0 1 19 10 A4 4 0 0 1 19 18 H16 M12 21 V12 M8 16 L12 12 L16 16"},
            {"right","M9 5 L16 12 L9 19"},{"left","M15 5 L8 12 L15 19"},
            {"arrow","M3 12 H21 M14 5 L21 12 L14 19"},
            {"close","M5 5 L19 19 M19 5 L5 19"},
            {"min","M4 12 H20"},{"max","M4 4 H20 V20 H4 Z"},
            {"restore","M8 8 V4 H20 V16 H16 M4 8 H16 V20 H4 Z"},
            {"lock","M6 10 H18 Q20 10 20 12 V19 Q20 21 18 21 H6 Q4 21 4 19 V12 Q4 10 6 10 M7 10 V7 A5 5 0 1 1 17 7 V10 M12 14 V17"},
            {"clock","M22 12 A10 10 0 1 1 2 12 A10 10 0 1 1 22 12 M12 6 V12 L16 15"},
            {"image","M3 4 H21 V20 H3 Z M3 17 L10 10 L15 15 L18 12 L21 15 M17 8 A1 1 0 1 1 15 8 A1 1 0 1 1 17 8"},
            {"search","M18 10 A8 8 0 1 1 2 10 A8 8 0 1 1 18 10 M16 16 L22 22"},
            {"open","M13 4 H20 V11 M20 4 L10 14 M9 5 H4 V20 H19 V15"},
            {"usb","M7 3 H17 V9 H7 Z M10 6 V7 M14 6 V7 M5 9 H19 V16 Q19 21 12 21 Q5 21 5 16 Z"},
            {"unlock","M6 11 H18 Q20 11 20 13 V19 Q20 21 18 21 H6 Q4 21 4 19 V13 Q4 11 6 11 M8 11 V7 A4.5 4.5 0 0 1 16.5 5.5 M12 15 V17.5"},
            {"stack","M12 3 L21 7.5 L12 12 L3 7.5 Z M3 12.5 L12 17 L21 12.5 M3 17 L12 21.5 L21 17"},
            {"flash","M13 2 L4 14 H12 L11 22 L20 10 H12 Z"}
        };
        static Brush B(string value) {
            Brush b;
            if(!colors.TryGetValue(value,out b)) {
                b=(Brush)new BrushConverter().ConvertFromInvariantString(value);b.Freeze();colors[value]=b;
            }
            return b;
        }
        static string ColorOf(Level level) {return level==Level.Error?Red:level==Level.Caution?Amber:Blue;}
        static string BackOf(Level level) {return level==Level.Error?Rose:level==Level.Caution?Gold:Light;}
        static string IconOf(Level level) {return level==Level.Error?"error":level==Level.Caution?"warn":"info";}
        static Brush Gradient(string c1,string c2,double angle=0) {
            return new LinearGradientBrush(((SolidColorBrush)B(c1)).Color,((SolidColorBrush)B(c2)).Color,angle);
        }
        static T Asset<T>(string name) where T:class {
            using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream(name)) return XamlReader.Load(stream) as T;
        }
        static new FrameworkElement Icon(string name,double size=18,string color=Sub) {
            var shape=new System.Windows.Shapes.Path{Data=Geometry.Parse(icons[name]),Stroke=B(color),StrokeThickness=(name=="check"?2.5:name=="max"||name=="min"||name=="close"?1.45:1.8),
                StrokeLineJoin=PenLineJoin.Round,StrokeStartLineCap=PenLineCap.Round,StrokeEndLineCap=PenLineCap.Round,
                Fill=name=="play"||name=="stop"?B(color):null};
            var canvas=new Canvas{Width=24,Height=24};canvas.Children.Add(shape);
            return new Viewbox{Child=canvas,Width=size,Height=size,VerticalAlignment=VerticalAlignment.Center};
        }
        static T MarginOf<T>(T element,double l,double t=0,double r=0,double b=0) where T:FrameworkElement {
            element.Margin=new Thickness(l,t,r,b);return element;
        }
        static StackPanel Horizontal(params UIElement[] elements) {return Stack(Orientation.Horizontal,elements);}
        static StackPanel Vertical(params UIElement[] elements) {return Stack(Orientation.Vertical,elements);}
        static StackPanel Stack(Orientation o,params UIElement[] elements) {
            var panel=new StackPanel{Orientation=o};
            foreach(var e in elements) if(e!=null) panel.Children.Add(e);
            return panel;
        }
        static TextBlock T(string value,double size=14,string color=Ink,bool semibold=false,bool wrap=false) {
            var t=new TextBlock{Text=value,FontSize=size,Foreground=B(color),FontWeight=semibold?FontWeights.SemiBold:FontWeights.Normal,
                VerticalAlignment=VerticalAlignment.Center,TextWrapping=wrap?TextWrapping.Wrap:TextWrapping.NoWrap,
                TextTrimming=wrap?TextTrimming.None:TextTrimming.CharacterEllipsis};
            if(wrap) {t.LineHeight=Math.Round(size*1.62);t.LineStackingStrategy=LineStackingStrategy.BlockLineHeight;}
            return t;
        }
        static GridLength MeasureOf(double v) {return v==0?GridLength.Auto:v>0?new GridLength(v):new GridLength(-v,GridUnitType.Star);}
        static Grid Col(params double[] sizes) {
            var g=new Grid();foreach(double v in sizes)g.ColumnDefinitions.Add(new ColumnDefinition {Width=MeasureOf(v)});return g;
        }
        static Grid Row(params double[] sizes) {
            var g=new Grid();foreach(double v in sizes)g.RowDefinitions.Add(new RowDefinition {Height=MeasureOf(v)});return g;
        }
        static T Put<T>(Grid g,T elem,int col=0,int row=0) where T:UIElement {
            Grid.SetColumn(elem,col);Grid.SetRow(elem,row);g.Children.Add(elem);return elem;
        }
        static Border PanelOf(UIElement child,string color=White,double radius=14,string line=Edge,double pad=0) {
            return new Border{Child=child,Background=color==null?null:B(color),BorderThickness=new Thickness(line==null?0:1),
                BorderBrush=line==null?null:B(line),CornerRadius=new CornerRadius(radius),Padding=new Thickness(pad)};
        }
        static Border Divider(bool tall=false) {return tall?new Border{Background=B(Edge),Width=1,Height=18}:new Border{Background=B(Edge),Height=1};}
        static FrameworkElement Chip(string text,string color=Blue,string fill=Light) {
            var b=PanelOf(T(text,12,color,true,Lang.IsEn),fill,6,null);
            b.Padding=new Thickness(9,4,9,4);b.HorizontalAlignment=HorizontalAlignment.Left;b.VerticalAlignment=VerticalAlignment.Center;return b;
        }
        static Border Square(string name,string color=Blue,string background=Light,double side=40) {
            var b=PanelOf(Icon(name,side*.52,color),background,side*.28,null);
            b.Width=b.Height=side;b.VerticalAlignment=VerticalAlignment.Center;return b;
        }
        Button Btn(string title,string icon,Action action,string kind="line",double height=38) {
            string text=kind=="primary"?White:kind=="link"||kind=="soft"?Blue:kind=="danger"?Red:kind=="bare"?Sub:Ink;
            var pieces=Horizontal();
            if(icon!="") pieces.Children.Add(Icon(icon,height>=44?20:17,text));
            if(title!="") pieces.Children.Add(MarginOf(T(title,height>=44?15:13.5,text,true),icon==""?0:8));
            var bt=BtnElement(pieces,action,title);
            bt.HorizontalContentAlignment=HorizontalAlignment.Center;bt.VerticalContentAlignment=VerticalAlignment.Center;
            bt.Height=height;bt.VerticalAlignment=VerticalAlignment.Center;
            double pad=title==""?8:kind=="link"||kind=="bare"?10:height>=44?21:15;
            bt.Padding=new Thickness(pad,0,pad,0);
            if(kind=="primary" || kind=="soft" || kind=="danger") bt.Background=B(kind=="primary"?Blue:kind=="soft"?Light:Rose);
            if(kind=="line") {bt.Background=B(White);bt.BorderBrush=B("#D4DEED");bt.BorderThickness=new Thickness(1);}
            return bt;
        }
        Button BtnElement(UIElement e,Action action,string name) {
            var b=new Button {Content=e,Style=(Style)FindResource("Action"),Padding=new Thickness(0),
                HorizontalContentAlignment=HorizontalAlignment.Stretch,VerticalContentAlignment=VerticalAlignment.Stretch};
            AutomationProperties.SetName(b,name);
            b.Click+=(o,a)=> {a.Handled=true;action();};
            return b;
        }
        static ScrollViewer Scroll(UIElement child) {
            return new ScrollViewer{Content=child,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,PanningMode=PanningMode.VerticalOnly,Focusable=false};
        }
        static Image Photo(string path,int width) {
            if(!File.Exists(path)) return null;
            try {
                var image=new BitmapImage();
                using(var src=File.OpenRead(path)) {
                    image.BeginInit();image.StreamSource=src;image.CacheOption=BitmapCacheOption.OnLoad;
                    image.DecodePixelWidth=width;image.EndInit();image.Freeze();
                }
                return new Image{Source=image,Stretch=Stretch.Uniform};
            } catch {return null;}
        }
        static Border Notice(string text,string glyph="info",string color=Blue,string fill=Light) {
            var r=Col(30,-1);
            Put(r,Icon(glyph,18,color)).HorizontalAlignment=HorizontalAlignment.Left;
            Put(r,T(text,13,color,false,true),1);
            var box=PanelOf(r,fill,10,null);
            box.Padding=new Thickness(15,11,15,11);
            return box;
        }
    }
}
