using System;
using System.Collections.Generic;
using System.Linq;
#if !CROSS_PLATFORM
using System.Windows.Media;
#endif
using System.Xml.Linq;

namespace Sentinel {
    public sealed partial class Scanner {
        readonly HashSet<string> embedded=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        static readonly Lazy<HashSet<string>> installed=new Lazy<HashSet<string>>(() => {
            var result=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
#if !CROSS_PLATFORM
            foreach(var family in Fonts.SystemFontFamilies) {
                result.Add(family.Source);
                try {foreach(string name in family.FamilyNames.Values) result.Add(name);} catch {}
            }
#else
            result.UnionWith(common);
            result.UnionWith(symbols);
#endif
            return result;
        });
        static readonly HashSet<string> symbols=new HashSet<string>("Wingdings|Wingdings 2|Wingdings 3|Webdings|Symbol|Segoe MDL2 Assets|Segoe Fluent Icons|Marlett".Split('|'),StringComparer.OrdinalIgnoreCase);
        static readonly HashSet<string> common=new HashSet<string>(("Microsoft YaHei|微软雅黑|Microsoft YaHei UI|微软雅黑 UI|Microsoft JhengHei|微软正黑体|微軟正黑體|SimSun|宋体|NSimSun|新宋体|SimHei|黑体|KaiTi|楷体|FangSong|仿宋|DengXian|等线|DengXian Light|等线 Light|YouYuan|幼圆|LiSu|隶书|"+
            "Calibri|Calibri Light|Cambria|Cambria Math|Candara|Consolas|Constantia|Corbel|Arial|Arial Black|Arial Narrow|Times New Roman|Segoe UI|Segoe UI Semibold|Segoe UI Light|Segoe UI Symbol|Segoe UI Emoji|Courier New|Tahoma|Verdana|Georgia|Impact|Trebuchet MS|Comic Sans MS|Franklin Gothic Medium|Palatino Linotype|Lucida Console|Lucida Sans Unicode|Garamond|Book Antiqua|Century Gothic|MS PGothic|MS Mincho|Malgun Gothic").Split('|'),StringComparer.OrdinalIgnoreCase);
        internal static bool Standard(string name){return common.Contains(name)||symbols.Contains(name);}
        readonly HashSet<string> weights=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void ReadEmbedded(XDocument doc) {
            foreach(var font in All(doc,"embeddedFont")) {
                string name=A(One(font,"font"),"typeface");
                Rel r;
                bool broken=true,invalid=false;
                foreach(var t in font.Elements().Where(x=>new[]{"regular","bold","italic","boldItalic"}.Contains(x.Name.LocalName))) {
                    if(!pkg.Links(main).TryGetValue(Package.Rid(t),out r)||r.External||r.Type!="font"||!pkg.Has(r.Part)){invalid=true;continue;}
                    broken=false; embedded.Add(name); weights.Add(name+"/"+t.Name.LocalName);
                }
                if(broken||invalid) d.Issue(0,Level.Caution,"字体","嵌入字体数据缺失或损坏",name,"重新嵌入完整字体。");
            }
        }
        static string ResolveFont(string value,XElement theme,bool asian) {
            if(value=="" || value[0]!='+') return value;
            var group=One(theme,value.StartsWith("+mj")?"majorFont":"minorFont");
            string result=A(One(group,asian?"ea":"latin"),"typeface");
            if(asian && result=="") result=A(All(group,"font").FirstOrDefault(x=>A(x,"script")=="Hans"),"typeface");
            return result;
        }
        void ScanFonts(Slide slide,string part,XDocument doc) {
            string layout=pkg.Related(part,"slideLayout"), master=pkg.Related(layout,"slideMaster"), theme=pkg.Related(master,"theme");
            var source=theme==""?null:One(pkg.Xml(theme),"fontScheme");
            var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var warned=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Action<string,string> symbol=(name,example)=>{
                name=ResolveFont(name,source,false).TrimStart('@').Trim();
                if(name=="") name="未声明符号字体";
                if(symbols.Contains(name)||embedded.Contains(name)||!warned.Add("sym/"+name)) return;
                bool local=installed.Value.Contains(name);
                d.Issue(slide.Number,local?Level.Caution:Level.Error,"字体",local?"含未嵌入特殊符号字体（换机易变方框乱码）":"存在私有编码符号乱码风险",
                    name+" · "+example,"核对符号是否显示为方框，建议转为图片。");
            };
            foreach(var node in All(doc,"sym")) symbol(A(node,"typeface"),A(node,"char"));
            foreach(var run in All(doc,"r").Concat(All(doc,"fld"))) {
                string text=One(run,"t")==null?"":One(run,"t").Value;
                int bad=text.IndexOfAny(new[]{'\uFFFD','\u007f'});
                if(bad<0) bad=Array.FindIndex(text.ToCharArray(),c=>Char.IsControl(c)&&c!='\r'&&c!='\n'&&c!='\t');
                if(bad>=0) d.Issue(slide.Number,Level.Error,"字体","文本包含损坏或乱码字符",Util.Trim(text.Substring(Math.Max(0,bad-10)),30)+" U+"+((int)text[bad]).ToString("X4"),"从原文重新粘贴。");
                if(String.IsNullOrWhiteSpace(text)) continue;
                var props=One(run,"rPr");
                var paragraph=run.Parent;
                var defaults=One(One(paragraph,"pPr"),"defRPr");
                var shape=run.Ancestors().FirstOrDefault(t=>t.Name.LocalName=="sp");
                var role=A(One(shape,"ph"),"type");
                bool title=role=="title" || role=="ctrTitle";
                char pua=text.FirstOrDefault(c=>c>=0xe000&&c<=0xf8ff);
                if(pua!=0) {
                    string face=new[]{props,defaults}.SelectMany(x=>new[]{"sym","latin","ea"}.Select(k=>A(One(x,k),"typeface"))).FirstOrDefault(x=>x!="");
                    symbol(face??(title?"+mj":"+mn"),"U+"+((int)pua).ToString("X4")+" "+Util.Trim(text,24));
                }
                foreach (bool east in new[]{true,false}) {
                    if(east?!text.Any(c=>c>=0x2e80 && c<0xd800 || c>=0xf900):!text.Any(c=>c<0x2e80 && Char.IsLetterOrDigit(c))) continue;
                    string name=A(One(props,east?"ea":"latin"),"typeface");
                    if(name=="") name=A(One(defaults,east?"ea":"latin"),"typeface");
                    if(name=="") name=title?"+mj":"+mn";
                    name=ResolveFont(name,source,east).TrimStart('@').Trim();
                    if(name!="" && !name.StartsWith("+")) {
                        string clean=Util.Trim(name,100);
                        names.Add(clean);
                        var bold=A(props,"b"); if(bold=="") bold=A(defaults,"b");
                        if((bold=="1"||bold=="true")&&!Standard(clean)&&embedded.Contains(clean)&&!installed.Value.Contains(clean)&&!weights.Contains(clean+"/bold")&&warned.Add("bold/"+clean))
                            d.Issue(slide.Number,Level.Note,"字体","内嵌字体缺少粗体字重",clean,"补嵌粗体并核对字宽。");
                        if(!slide.FontSamples.ContainsKey(clean)) slide.FontSamples[clean]=Util.Trim(text,18);
                    }
                }
            }
            slide.Fonts=names.OrderBy(n=>n).ToList();
        }
        void FinalFonts() {
            foreach(var s in d.Slides) {
#if CROSS_PLATFORM
                var custom=s.Fonts.Where(x=>!embedded.Contains(x)&&!Standard(x)).ToArray();
                if(custom.Length>0)
                    d.Issue(s.Number,s.Hidden?Level.Note:Level.Caution,"字体","使用了非系统自带字体且未嵌入",String.Join("、",custom),"建议嵌入字体、改用通用字体或转为图片。");
#else
                var custom=s.Fonts.Where(x=>!embedded.Contains(x)&&!Standard(x)&&installed.Value.Contains(x)).ToArray();
                if(custom.Length>0) {
                    var cSamples=custom.Where(m=>s.FontSamples.ContainsKey(m) && s.FontSamples[m]!="")
                        .Take(2).Select(m=>"「"+s.FontSamples[m]+"」").ToArray();
                    string cWhere=cSamples.Length>0?"涉及文字："+String.Join("、",cSamples)+"。":"";
                    d.Issue(s.Number,s.Hidden?Level.Note:Level.Caution,"字体","使用了非系统自带字体且未嵌入",String.Join("、",custom),
                        "本机虽已安装，但标准 Windows 现场机通常无此字体，换电脑放映易发生字体回退和换行错位。"+cWhere+"建议嵌入字体、改用通用字体或转为图片。");
                }
                var missing=s.Fonts.Where(name=>!embedded.Contains(name) && !installed.Value.Contains(name)).ToArray();
                if(missing.Length>0) {
                    var samples=missing.Where(m=>s.FontSamples.ContainsKey(m) && s.FontSamples[m]!="")
                        .Take(2).Select(m=>"「"+s.FontSamples[m]+"」").ToArray();
                    string where=samples.Length>0?"涉及文字："+String.Join("、",samples)+"。":"";
                    d.Issue(s.Number,s.Hidden?Level.Note:Level.Caution,"字体","本机可能缺少字体",String.Join("、",missing),
                        where+"请核对字体替代和换行。可换用通用字体，或在许可允许时嵌入字体。");
                }
#endif
            }
        }
    }
}
