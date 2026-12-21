"""Produce original, synthetic PowerPoint fixtures. No user files or downloads."""
import subprocess
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

ROOT=Path(__file__).resolve().parents[1]
qa=ROOT/'qa'
qa.mkdir(exist_ok=True)
assets=ROOT/'assets'
video=qa/'pulse.mp4'
audio=qa/'sound.wav'
def ff(*args):
    subprocess.run(['ffmpeg','-hide_banner','-loglevel','error','-y',*args],check=True)

ff('-f','lavfi','-i','color=c=0x122358:s=640x360:r=24:d=3.5',
   '-f','lavfi','-i','sine=frequency=440:duration=3.5:sample_rate=44100',
   '-vf',"drawgrid=w=40:h=40:t=1:c=0x20397B,drawbox=x=0:y=270:w=640:h=4:c=0x4165FF:t=fill,drawtext=fontfile='C\\:/Windows/Fonts/arialbd.ttf':text='PLAYBACK':fontsize=56:fontcolor=white:x=152:y=142,drawtext=fontfile='C\\:/Windows/Fonts/arial.ttf':text='PPT SENTINEL    /    MEDIA TEST':fontsize=16:fontcolor=0x98B5FF:x=188:y=90,drawtext=fontfile='C\\:/Windows/Fonts/arialbd.ttf':text='>':fontsize=56:fontcolor=0x60F8C5:x=10+t*153:y=230",
   '-af','volume=0.1','-c:v','libx264','-pix_fmt','yuv420p','-preset','fast','-movflags','+faststart','-c:a','aac',str(video))
ff('-f','lavfi','-i','sine=frequency=330:sample_rate=44100:duration=2.2','-af','volume=0.12','-c:a','pcm_s16le',str(audio))
ff('-i',str(video),'-frames:v','1',str(qa/'frame.png'))
ff('-f','lavfi','-i','color=c=0x287EEA:s=100x100:r=25:d=0.4','-c:v','libx264','-pix_fmt','yuv420p',str(qa/'short.mp4'))
ff('-f','lavfi','-i','sine=frequency=520:sample_rate=44100:duration=2.5','-c:a','libmp3lame','-b:a','128k','-write_xing','0','-id3v2_version','0',str(qa/'cbr.mp3'))

P='http://schemas.openxmlformats.org/presentationml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
def slide_xml(i):return f'ppt/slides/slide{i}.xml'
def rels(i):return f'ppt/slides/_rels/slide{i}.xml.rels'
def xml(x):return E.tostring(x,xml_declaration=True,encoding='UTF-8',standalone=True)
def save(parts,name):
    with ZipFile(name,'w',ZIP_DEFLATED,compresslevel=6) as z:
        for key,val in parts.items():z.writestr(key,val)
def box(slide,x,y,w,h,color,kind=MSO_SHAPE.RECTANGLE):
    sh=slide.shapes.add_shape(kind,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid();sh.fill.fore_color.rgb=RGBColor.from_string(color);sh.line.fill.background()
    return sh
def text(slide,x,y,w,h,line,size,color,bold=False):
    tb=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=tb.text_frame;tf.word_wrap=False
    para=tf.paragraphs[0]
    run=para.add_run();run.text=line
    run.font.name='Microsoft YaHei';run.font.size=Pt(size);run.font.bold=bold
    run.font.color.rgb=RGBColor.from_string(color)
    return tb
def deck():
    prs=Presentation()
    prs.slide_width=Inches(40/3);prs.slide_height=Inches(7.5)
    pages=[
        ('现场放映测试','在这台电脑上，走一遍正式流程。'),
        ('开场短片','观察视频画面与进度。'),
        ('音乐提示','手动播放一段短音频。'),
        ('计时与换页','此页设置了 8 秒自动换页。'),
        ('备用环节','已隐藏，正常放映时应跳过本页。'),
        ('结束画面','请到现场确认投影与音响。')]
    for i,(title,sub) in enumerate(pages,1):
        s=prs.slides.add_slide(prs.slide_layouts[6])
        s._element.cSld.set('name',title)
        s.background.fill.solid();s.background.fill.fore_color.rgb=RGBColor.from_string('102041' if i%2 else 'F0F5FE')
        dark=i%2;accent='7DE4CD' if dark else '2E60E1'
        text(s,.77,.64,9,.5,'PPT   /   SENTINEL      +      SOUND CHECK',13,accent,True)
        text(s,.76,2.32,7,.92,title,40,'FFFFFF' if dark else '152951',True)
        text(s,.8,3.5,8,.8,sub,18,'BCCFE9' if dark else '516584')
        box(s,.9,6.38,11.6,.015,'34436A' if dark else 'D6E1F9')
        box(s,.9,6.35,11.6*i/6,.065,accent)
        text(s,.79,6.57,6,.45,f'STAGE TEST     /     0{i}   —   06',11,accent)
        if i in (2,3):
            sh=s.shapes.add_movie(str(video if i==2 else audio),Inches(7.2),Inches(2.04),Inches(5.3),Inches(2.98),str(qa/'frame.png'),mime_type='video/mp4' if i==2 else 'audio/wav')
            sh.name='开场动画' if i==2 else '现场提示音'
        else:
            for j,ht in enumerate([1,1.8,2.65,1.8,3.2,2.6,1.35,.76]):
                box(s,7.75+j*.55,3.37-ht/2,.31,ht,accent if j%3==0 else ('3C6BED' if dark else 'B7CFFC'),MSO_SHAPE.ROUNDED_RECTANGLE)
    prs.save(qa/'base.pptx')
    with ZipFile(qa/'base.pptx') as f:parts={k:f.read(k) for k in f.namelist()}
    parts[slide_xml(2)]=parts[slide_xml(2)].replace(b'delay="indefinite"',b'delay="0"')
    parts[slide_xml(3)]=parts[slide_xml(3)].replace(b'a:videoFile',b'a:audioFile').replace(b'p:video',b'p:audio')
    parts[rels(3)]=parts[rels(3)].replace(b'/video"',b'/audio"')
    root=E.fromstring(parts[slide_xml(4)])
    E.SubElement(root,'{'+P+'}transition',advTm='8000')
    parts[slide_xml(4)]=xml(root)
    root=E.fromstring(parts[slide_xml(5)]);root.set('show','0')
    parts[slide_xml(5)]=xml(root)
    return parts

parts=deck()
save(parts,assets/'Sample.pptx')
v=next(k for k in parts if k.endswith('.mp4'))
def variant(label,change):
    p=dict(parts);change(p);save(p,qa/(label+'.pptx'))
def link(p):
    root=E.fromstring(p[rels(2)])
    for rel in root:
        if rel.get('Target').endswith('.mp4'):
            rel.set('Target','./definitely-missing-clip.mp4')
            rel.set('TargetMode','External')
    p[rels(2)]=xml(root)
def badfont(p):
    p[slide_xml(1)]=p[slide_xml(1)].replace(b'Microsoft YaHei',b'PPTSentinel_MissingFont')
def badmix(p):
    badfont(p);link(p)
    p[slide_xml(3)]=p[slide_xml(3)].replace(b'vol="80000"',b'vol="0"')
    p[slide_xml(1)]=p[slide_xml(1)].replace('现场放映测试'.encode(),b'&lt;script&gt;alert(37)&lt;/script&gt;')
def reverse(p):
    root=E.fromstring(p['ppt/presentation.xml'])
    ids=root.find('{'+P+'}sldIdLst')
    ids[:]=list(reversed(list(ids)))
    p['ppt/presentation.xml']=xml(root)
def hide(p):
    for i in range(1,7):
        x=E.fromstring(p[slide_xml(i)]);x.set("show","0");p[slide_xml(i)]=xml(x)
variant('risk',badmix)
variant('missing',lambda p:p.pop(v))
variant('truncated',lambda p:p.update({v:p[v][:128]}))
variant('short',lambda p:p.update({v:(qa/'short.mp4').read_bytes()}))
variant('all-hidden',hide)
variant('reversed',reverse)
variant('unsafe',lambda p:p.update({'ppt/vbaProject.bin':b'placeholder'}))
variant('invalid-xml',lambda p:p.update({slide_xml(2):b'<!DOCTYPE abc><sld/>'}))
variant('clean',lambda p:p.update({slide_xml(4):p[slide_xml(4)].replace(b' advTm="8000"',b'')}))
(qa/'broken.pptx').write_bytes(b'PK\x00\x00')
(qa/'empty.pptx').write_bytes(b'')
save({'note.txt':b'x'},qa/'invalid-package.pptx')
def cross(p):
    p[slide_xml(3)]=p[slide_xml(3)].replace(b'<p:cMediaNode ',b'<p:cMediaNode numSld="4" ')
def noimages(p):
    key=next(k for k in p if k.startswith('ppt/media/') and k.endswith('.png'))
    p.pop(key)
def pps(p):
    key='[Content_Types].xml'
    p[key]=p[key].replace(b'presentationml.presentation.main',b'presentationml.slideshow.main')
def remote(p):
    link(p)
    p[rels(2)]=p[rels(2)].replace(b'./definitely-missing-clip.mp4',b'https://example.invalid/test-video.mp4?x=1')
def no_risks(p):
    p[slide_xml(4)]=p[slide_xml(4)].replace(b' advTm="8000"',b'')
    p[slide_xml(5)]=p[slide_xml(5)].replace(b' show="0"',b'')
def fake_extension(p):
    p['ppt/media/test.mp3']=p.pop(v)
    p[rels(2)]=p[rels(2)].replace(v[4:].encode(),b'media/test.mp3')
def addsound(p):
    p[slide_xml(4)]=p[slide_xml(4)].replace(b'<p:transition advTm="8000"/>',b'<p:transition advTm="8000"><p:sndAc><p:stSnd/></p:sndAc></p:transition>')
def nofirst(p):
    p.pop(slide_xml(1))
def breakmain(p):
    p['ppt/presentation.xml']=b'<!DOCTYPE abc><sld/>'
def alternate(p):
    p[slide_xml(4)]=p[slide_xml(4)].replace(b'advTm="8000"',b'advTm="700" advClick="0"')
def many(p):
    root=E.fromstring(p['ppt/presentation.xml'])
    lst=root.find('{'+P+'}sldIdLst')
    links=E.fromstring(p['ppt/_rels/presentation.xml.rels'])
    ct=E.fromstring(p['[Content_Types].xml'])
    for i in range(7,124):
        p[slide_xml(i)]=p[slide_xml(4)].replace('计时与换页'.encode(),('分页测试 '+str(i)).encode())
        p[rels(i)]=p[rels(4)]
        E.SubElement(lst,'{'+P+'}sldId',id=str(i+400)).set('{'+R+'}id','rTest'+str(i))
        E.SubElement(links,links[0].tag,Id='rTest'+str(i),Type=R+'/slide',Target='slides/slide%d.xml'%i)
        E.SubElement(ct,ct[-1].tag,ContentType='application/vnd.openxmlformats-officedocument.presentationml.slide+xml',PartName='/'+slide_xml(i))
    p['ppt/presentation.xml']=xml(root)
    p['ppt/_rels/presentation.xml.rels']=xml(links)
    p['[Content_Types].xml']=xml(ct)
variant('multipart',many)
variant('cross',cross)
variant('orphan-image',noimages)
variant('remote',remote)
variant('wrongext',fake_extension)
variant('transition',addsound)
variant('no-risks',no_risks)
variant('broken-main',breakmain)
variant('orphan-slide',nofirst)
variant('transition-click',alternate)
def mp3_large_id3(p):
    a_part=next(k for k in p if k.endswith('.wav'))
    raw_mp3=(qa/'cbr.mp3').read_bytes()
    tag_len=320*1024
    synch=bytes([(tag_len>>21)&0x7F,(tag_len>>14)&0x7F,(tag_len>>7)&0x7F,tag_len&0x7F])
    id3_blob=b'ID3\x03\x00\x00'+synch+(b'\x00'*tag_len)+raw_mp3
    p.pop(a_part)
    p['ppt/media/theme_cbr.mp3']=id3_blob
    p[rels(3)]=p[rels(3)].replace(a_part[4:].encode(),b'media/theme_cbr.mp3')
    ct=E.fromstring(p['[Content_Types].xml'])
    if not any(el.get('Extension')=='mp3' for el in ct):
        E.SubElement(ct,ct[0].tag,Extension='mp3',ContentType='audio/mpeg')
        p['[Content_Types].xml']=xml(ct)
def hevc_track(p):
    p[v]=p[v].replace(b'avc1',b'hvc1')
def wps_saved(p):
    root=E.fromstring(p['docProps/app.xml'])
    for node in root.iter():
        if node.tag.endswith('Application'):
            node.text='WPS Presentation'
    p['docProps/app.xml']=xml(root)
def uhd_4k(p):
    blob=bytearray(p[v])
    idx=blob.find(b'avc1',32)
    entry_start=idx-4
    blob[entry_start+32:entry_start+34]=(3840).to_bytes(2,'big')
    blob[entry_start+34:entry_start+36]=(2160).to_bytes(2,'big')
    p[v]=bytes(blob)
def offscreen_audio(p):
    p[slide_xml(3)]=p[slide_xml(3)].replace(b'x="6583680" y="1865376"',b'x="-9500000" y="1865376"')
def html_fake_video(p):
    p[v]=b'<!DOCTYPE html><html><body>403 Forbidden - Download failed</body></html>'
def lowvol_loop(p):
    p[slide_xml(3)]=p[slide_xml(3)].replace(b'vol="80000"',b'vol="12000"').replace(b'<p:cTn id="2" ',b'<p:cTn id="2" repeatCount="indefinite" ')
def with_notes(p):
    p['ppt/notesSlides/notesSlide2.xml']=(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="'+A+'" xmlns:p="'+P+'"><p:cSld><p:spTree>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        '<p:txBody><a:bodyPr/><a:p><a:r><a:t>控台提示：灯光渐暗，主持词结束切大屏</a:t></a:r></a:p></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Num"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="10"/></p:nvPr></p:nvSpPr>'
        '<p:txBody><a:bodyPr/><a:p><a:r><a:t>2</a:t></a:r></a:p></p:txBody></p:sp>'
        '</p:spTree></p:cSld></p:notes>'
    ).encode('utf-8')
    r2=E.fromstring(p[rels(2)])
    E.SubElement(r2,r2[0].tag,Id='rNote2',Type=R+'/notesSlide',Target='../notesSlides/notesSlide2.xml')
    p[rels(2)]=xml(r2)
variant('mp3-cbr-id3',mp3_large_id3)
variant('hevc',hevc_track)
variant('wps',wps_saved)
variant('uhd-4k',uhd_4k)
variant('offscreen-audio',offscreen_audio)
variant('html-fake-video',html_fake_video)
variant('lowvol-loop',lowvol_loop)
variant('with-notes',with_notes)
auto=dict(parts);pps(auto);save(auto,qa/'sample.ppsx')
print('Synthetic deck',v,'•', (assets/'Sample.pptx').stat().st_size,'bytes')

# Cross-platform payloads intentionally retain misleading extensions.
pic=next(k for k in parts if k.startswith('ppt/media/') and k.endswith('.png'))
for label,head in [('heic',b'\0\0\0\x18ftypheic'),('pdf',b'%PDF-1.5'),('tiff',b'II*\0'),('webp',b'RIFF1234WEBP'),('brokenpic',b'<html>')]:
    variant(label,lambda p:p.update({pic:head+b'\0'*24}))
variant('mov',lambda p:p.update({v:p[v][:8]+b'qt  '+p[v][12:].replace(b'avc1',b'apch')}))
variant('flash',lambda p:p.update({v:b'FWS'+bytes(32)}))
variant('swfpart',lambda p:p.update({'ppt/activeX/movie.swf':b'CWS'+bytes(32)}))
def damaged(p):
    badfont(p)
    root=E.fromstring(p[slide_xml(1)])
    node=next(x for x in root.iter() if E.QName(x).localname=='t')
    node.text+=' \ue008\uf0fc\ufffd'
    p[slide_xml(1)]=xml(root)
variant('damaged',damaged)
p=dict(parts)
damaged(p)
for ext,kind in [('pptm','presentation'),('ppsm','slideshow')]:
    p['[Content_Types].xml']=parts['[Content_Types].xml'].replace(b'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',('application/vnd.ms-powerpoint.'+kind+'.macroEnabled.main+xml').encode())
    save(p,qa/('macro.'+ext))
(qa/'junk.ppt').write_bytes(b'garbage!')

def embed(p):
    badfont(p)
    key='ppt/presentation.xml'
    root=E.fromstring(p[key])
    ns='{'+root.nsmap['p']+'}'
    item=E.SubElement(E.SubElement(root,ns+'embeddedFontLst'),ns+'embeddedFont')
    E.SubElement(item,ns+'font',typeface='PPTSentinel_MissingFont')
    for weight in ('regular','italic'):
        E.SubElement(item,ns+weight).set('{'+root.nsmap['r']+'}id','test'+weight)
    p[key]=xml(root)
    key='ppt/_rels/presentation.xml.rels'
    root=E.fromstring(p[key])
    for weight in ('regular','italic'):
        E.SubElement(root,root[0].tag,Id='test'+weight,Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/font',Target='fonts/'+weight+'.fntdata')
    p[key]=xml(root)
    p['ppt/fonts/regular.fntdata']=bytes(range(64))
    p['ppt/fonts/italic.fntdata']=b''
variant('embedded',embed)
def svg(p):
    key=slide_xml(2)
    root=E.fromstring(p[key])
    outer=next(x for x in root.iter() if E.QName(x).localname=='blip')
    child=E.SubElement(outer,'{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip')
    child.attrib.update(outer.attrib)
    outer.attrib.clear()
    p[key]=xml(root)
variant('svg',svg)

def active_local(p):
    link(p)
    p[rels(2)]=p[rels(2)].replace(b'definitely-missing-clip.mp4',b'pulse.mp4')
    p['ppt/vbaProject.bin']=b'inert'
    p['ppt/activeX/activeX1.bin']=b'inert'
    p['ppt/embeddings/oleObject1.bin']=b'inert'
    root=E.fromstring(p[slide_xml(1)])
    node=next(x for x in root.iter() if E.QName(x).localname=='cNvPr')
    E.SubElement(node,'{'+root.nsmap['a']+'}hlinkClick',action='ppaction://macro?name=fixture')
    p[slide_xml(1)]=xml(root)
p=dict(parts)
active_local(p)
p['[Content_Types].xml']=p['[Content_Types].xml'].replace(b'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',b'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml')
save(p,qa/'local.pptm')

# Small CFB v3 with a regular FAT and directory. The test fills both streams.
import struct
def compound(name,streams):
    buf=bytearray(1536)
    buf[:8]=bytes.fromhex('d0cf11e0a1b11ae1')
    struct.pack_into('<5H',buf,24,62,3,65534,9,6)
    struct.pack_into('<9I',buf,40,0,1,1,0,4096,0xfffffffe,0,0xfffffffe,0)
    buf[76:512]=struct.pack('<109i',0,*([-1]*108))
    fat=[-3,-2]
    def entry(i,title,start,length):
        off=1024+i*128
        raw=(title+'\0').encode('utf-16le')
        buf[off:off+len(raw)]=raw
        struct.pack_into('<HBBiii',buf,off+64,len(raw),2 if i else 5,1,-1,2 if i==1 and len(streams)>1 else -1,-1 if i else 1)
        struct.pack_into('<iQ',buf,off+116,start,length)
    entry(0,'Root Entry',-2,0)
    for i,(title,data) in enumerate(streams,1):
        n=(len(data)+511)//512
        entry(i,title,len(fat),len(data))
        fat.extend(list(range(len(fat)+1,len(fat)+n))+[-2])
        buf.extend(data.ljust(n*512,b'\0'))
    buf[512:1024]=struct.pack('<128i',*(fat+[-1]*(128-len(fat))))
    (qa/name).write_bytes(buf)
def atom(kind,data=b'',version=0):
    return struct.pack('<HHI',version,kind,len(data))+data
slide=atom(1006,atom(4000,'Test\ue008\ufffd'.encode('utf-16le'))+atom(4008,b'plain')+atom(4026,'https://example.invalid/clip.avi'.encode('utf-16le'))+atom(4055),15)
compound('binary.pps',[('PowerPoint Document',(atom(4023,'NoSuchFont'.encode('utf-16le').ljust(64,b'\0')+b'\0\0\0\0')+slide).ljust(4096,b'\0'))])
small={k:v for k,v in parts.items() if not k.startswith('ppt/media/')}
save(small,qa/'payload.zip')
payload=(qa/'payload.zip').read_bytes()
compound('standard.pptx',[('EncryptionInfo',bytes(4096)),('EncryptedPackage',bytes(8+((len(payload)+15)//16)*16))])

# Replace only the visual sample entry inside a synthetic moov box.
import struct
def codec(p,profile,chroma,depth):
    def box(kind,data):return struct.pack('>I',len(data)+8)+kind+data
    avcc=bytes([1,profile,0,30,255,225,0,1,103,1,0,1,104,252+chroma,248+depth,248+depth,0])
    entry=box(b'avc1',bytes(78)+box(b'avcC',avcc))
    track=box(b'hdlr',bytes(8)+b'vide')+box(b'stsd',bytes(7)+b'\1'+entry)
    p[v]=box(b'ftyp',b'isom0000')+box(b'moov',box(b'trak',track))+box(b'mdat',bytes(4096))
for label,profile,chroma,depth in [('high10',110,1,2),('high422',122,2,0),('high8',100,1,0),('ext422',100,2,0)]:
    variant(label,lambda p:codec(p,profile,chroma,depth))
def fontcase(p,rights):
    if rights is not None:
        embed(p)
        p['ppt/fonts/italic.fntdata']=b'OTTO'+bytes(100)
        header=bytearray(100)
        struct.pack_into('<II',header,0,100,18)
        struct.pack_into('<HH',header,32,rights,0x504c)
        p['ppt/fonts/regular.fntdata']=header
    key='ppt/presentation.xml'
    root=E.fromstring(p[key])
    root.set('saveSubsetFonts','1')
    root.set('embedTrueTypeFonts','true')
    p[key]=xml(root)
for label,rights in [('restricted',2),('previewfont',4),('nosubset',None)]:
    variant(label,lambda p:fontcase(p,rights))
def deep(p):
    for page,kind,path,tag in [(2,'chart','charts/chart1','chartSpace'),(3,'diagramData','diagrams/data1','dataModel')]:
        root=E.fromstring(p[rels(page)])
        E.SubElement(root,root[0].tag,Id='extra',Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'+kind,Target='../'+path+'.xml')
        p[rels(page)]=xml(root)
        p['ppt/'+path+'.xml']=f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr><a:latin typeface="Absent{page}"/></a:rPr><a:t>x\ue008</a:t></a:r></{tag}>'.encode()
    for key in list(p):
        if key.startswith(('ppt/slideMasters/slideMaster','ppt/slideLayouts/slideLayout')) and key.endswith('.xml'):
            root=E.fromstring(p[key])
            ns='{'+root.nsmap['p']+'}'
            if 'Masters' in key:
                E.SubElement(E.SubElement(E.SubElement(root,ns+'transition',advTm='100'),ns+'sndAc'),ns+'stSnd')
            else:E.SubElement(E.SubElement(root,ns+'timing'),ns+'cTn',nodeType='clickEffect')
            p[key]=xml(root)
variant('deep',deep)
