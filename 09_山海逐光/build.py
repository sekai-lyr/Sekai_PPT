"""Portable deterministic PPT authoring. Python 3.10+, python-pptx, Pillow, lxml, imageio-ffmpeg.
Usage: python engine.py content.json output.pptx
No API key, model invocation, web request, or machine-specific asset path is required.
"""
from pathlib import Path
from io import BytesIO
from functools import lru_cache
from copy import deepcopy
import argparse,json,math,subprocess,zipfile
from PIL import Image,ImageDraw,ImageFont,ImageOps,ImageFilter,ImageChops
from lxml import etree
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
import imageio_ffmpeg

A='http://schemas.openxmlformats.org/drawingml/2006/main'
P='http://schemas.openxmlformats.org/presentationml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
W,H=1920,1080
SW,SH=13.333333,7.5
FONT='Microsoft YaHei'

def xml(s):return etree.fromstring(s.encode('utf8'))
def stream(im,fmt='PNG'):
    b=BytesIO();im.save(b,format=fmt,**({'quality':94} if fmt=='JPEG' else {}));b.seek(0);return b
@lru_cache(maxsize=32)
def photo(path):
    with Image.open(path) as im:return ImageOps.fit(ImageOps.exif_transpose(im).convert('RGB'),(W,H))
def crop_photo(path,z=1):
    im=photo(str(path));w,h=round(W/z),round(H/z)
    return im.crop(((W-w)//2,(H-h)//2,(W+w)//2,(H+h)//2)).resize((W,H),Image.Resampling.BICUBIC)
def ease(t):return (1-math.cos(math.pi*max(0,min(1,t))))/2
def alpha(shape,opacity):
    shape._element.xpath('./p:spPr/a:solidFill/a:srgbClr')[0].append(xml(f'<a:alpha xmlns:a="{A}" val="{round(opacity*100000)}"/>'))
def rect(slide,name,x,y,w,h,color,opacity=1,radius=False):
    s=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,*[Inches(v) for v in (x,y,w,h)])
    s.name=name;s.fill.solid();s.fill.fore_color.rgb=RGBColor.from_string(color);s.line.fill.background()
    if opacity<1:alpha(s,opacity)
    if radius:s.adjustments[0]=.08
    return s
def poly(slide,name,pts,color,opacity=1):
    b=slide.shapes.build_freeform(round(pts[0][0]*100),round(pts[0][1]*100),scale=Inches(.01));b.add_line_segments([(round(x*100),round(y*100)) for x,y in pts[1:]],close=True)
    s=b.convert_to_shape();s.name=name;s.fill.solid();s.fill.fore_color.rgb=RGBColor.from_string(color);s.line.fill.background()
    if opacity<1:alpha(s,opacity)
    return s
def txt(slide,name,value,x,y,w,h,size=24,color='F6F4EE',bold=False,align=None,font=FONT):
    s=slide.shapes.add_textbox(*[Inches(v) for v in (x,y,w,h)]);s.name=name
    f=s.text_frame;f.word_wrap=True;f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0
    for i,line in enumerate(str(value).split('\n')):
        p=f.paragraphs[0] if i==0 else f.add_paragraph();p.text=line;p.font.name=font;p.font.size=Pt(size);p.font.bold=bold;p.font.color.rgb=RGBColor.from_string(color);p.line_spacing=1.22;p.space_after=Pt(5)
        if align is not None:p.alignment=align
        for r in p.runs:r._r.get_or_add_rPr().append(xml(f'<a:ea xmlns:a="{A}" typeface="{font}"/>'))
    return s
def pic(slide,name,path,x=0,y=0,w=SW,h=SH,zoom=1):
    s=slide.shapes.add_picture(str(path) if isinstance(path,(str,Path)) else path,*[Inches(v) for v in (x,y,w,h)]);s.name=name
    iw,ih=s.image.size;ratio=iw/ih;target=w/h
    if ratio>target:s.crop_left=s.crop_right=(1-target/ratio)/2
    else:s.crop_top=s.crop_bottom=(1-ratio/target)/2
    if zoom!=1:
        s.crop_left+=(1-s.crop_left-s.crop_right)*(1-1/zoom)/2;s.crop_right=s.crop_left
        s.crop_top+=(1-s.crop_top-s.crop_bottom)*(1-1/zoom)/2;s.crop_bottom=s.crop_top
    return s
def contain(slide,name,path,x,y,w,h):
    with Image.open(path) as im:iw,ih=im.size
    scale=min(w/iw,h/ih);nw,nh=iw*scale,ih*scale
    return pic(slide,name,path,x+(w-nw)/2,y+h-nh,nw,nh)
def shadow(shape,opacity=.22,blur=6,distance=3):
    sp=shape._element.find(f'{{{P}}}spPr')
    sp.append(xml(f'<a:effectLst xmlns:a="{A}"><a:outerShdw blurRad="{round(blur*12700)}" dist="{round(distance*12700)}" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="{round(opacity*100000)}"/></a:srgbClr></a:outerShdw></a:effectLst>'))
def morph(slide,seconds=1.15):
    slide._element.append(xml(f'''<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p="{P}" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main"><mc:Choice Requires="p159"><p:transition p14:dur="{round(seconds*1000)}" advClick="1"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition advClick="1"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'''))
def filled(shape,rid,opacity=1):
    sp=shape._element.find(f'{{{P}}}spPr')
    for ch in list(sp):
        if ch.tag.split('}')[-1] in ('solidFill','noFill','gradFill'):sp.remove(ch)
    fill=xml(f'<a:blipFill xmlns:a="{A}" xmlns:r="{R}" rotWithShape="0"><a:blip r:embed="{rid}"><a:alphaModFix amt="{round(opacity*100000)}"/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>')
    sp.find(f'{{{A}}}ln').addprevious(fill)
def ring(slide,name,cx,cy,d,angle,color,rid=None,width=.20):
    g=slide.shapes.add_group_shape();g.name=name
    s=g.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,Inches(8),Inches(8));s.fill.background();s.line.fill.background();s.name=name+'Pivot'
    for k in range(4):
        pts=[]
        for radius,angles in [(4,[k*90+2+t*86/48 for t in range(49)]),(4*(1-width),[k*90+88-t*86/48 for t in range(49)])]:
            pts.extend([(4+radius*math.cos(math.radians(a)),4+radius*math.sin(math.radians(a))) for a in angles])
        sh=poly(g,name+f'Face{k}',pts,color,.82)
        if rid:filled(sh,rid,.9)
    g.width=g.height=Inches(d);g.left=Inches(cx-d/2);g.top=Inches(cy-d/2);g.rotation=angle
    return g
def diamond(slide,name,cx,cy,d,angle,rid):
    g=slide.shapes.add_group_shape();g.name=name
    pivot=g.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,Inches(8),Inches(8));pivot.fill.background();pivot.line.fill.background();pivot.name=name+'Pivot'
    for j,pts in enumerate([[(0,0),(8,0),(6.5,1.5),(1.5,1.5)],[(8,0),(8,8),(6.5,6.5),(6.5,1.5)],[(8,8),(0,8),(1.5,6.5),(6.5,6.5)],[(0,8),(0,0),(1.5,1.5),(1.5,6.5)]]):
        sh=poly(g,name+str(j),pts,'D5C391');filled(sh,rid,.95)
    g.width=g.height=Inches(d);g.left=Inches(cx-d/2);g.top=Inches(cy-d/2);g.rotation=angle
    return g
def curve_points(offset=0):
    pts=[]
    controls=[((10.3,0),(9.1,.4),(10.0,1.7),(8.6,2.1)),((8.6,2.1),(7.2,2.35),(8.5,3.1),(6.8,3.65)),((6.8,3.65),(6.1,4.0),(9.5,4.2),(9.4,5.1)),((9.4,5.1),(9.2,6.2),(10.1,6.6),(10.6,7.5))]
    for a,b,c,d in controls:
        for i in range(25):
            t=i/24;u=1-t;pts.append((u**3*a[0]+3*u*u*t*b[0]+3*u*t*t*c[0]+t**3*d[0]+offset,u**3*a[1]+3*u*u*t*b[1]+3*u*t*t*c[1]+t**3*d[1]))
    return [(-1,-1),(pts[0][0],-1)]+pts+[(pts[-1][0],8.5),(-1,8.5)]
def curve_panel(slide,name,color='F7F5EF',offset=0):return poly(slide,name,curve_points(offset),color)
def three_d(shape,tilt):
    sp=shape._element.find(f'{{{P}}}spPr')
    sp.append(xml(f'<a:scene3d xmlns:a="{A}"><a:camera prst="perspectiveFront" fov="2700000"><a:rot lat="{round(tilt*60000)}" lon="0" rev="0"/></a:camera><a:lightRig rig="threePt" dir="t"/></a:scene3d>'))
    sp.append(xml(f'<a:sp3d xmlns:a="{A}" extrusionH="0" contourW="0" prstMaterial="flat"/>'))
def font(size,bold=False):
    candidates=[Path(__file__).parent/'fonts'/('NotoSansSC-Bold.ttf' if bold else 'NotoSansSC-Regular.ttf'),Path('C:/Windows/Fonts/msyhbd.ttc' if bold else 'C:/Windows/Fonts/msyh.ttc'),Path('/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc')]
    for p in candidates:
        if p.exists():return ImageFont.truetype(str(p),size)
    raise RuntimeError('Install Microsoft YaHei or Noto Sans CJK, or place fonts/NotoSansSC-Regular.ttf and Bold.ttf beside engine.py')
def draw_text(im,value,xy,size=72,fill='white',bold=False,maxwidth=None):
    f=font(size,bold);d=ImageDraw.Draw(im)
    while maxwidth and d.textbbox((0,0),value,font=f)[2]>maxwidth:size-=2;f=font(size,bold)
    d.text(xy,value,font=f,fill=fill,stroke_width=0)
def cover_words(im,spec,color='white'):
    draw_text(im,spec['english'],(116,192),25,color,maxwidth=950)
    draw_text(im,spec['title'],(110,350),106,color,True,maxwidth=1080)
    draw_text(im,spec['slides'][0]['body'].split('。')[0],(120,540),29,color,maxwidth=1060)
    draw_text(im,'SEKAI  /  MOTION COLLECTION',(120,965),18,color)
def petal_mask():
    m=Image.new('L',(W,H));d=ImageDraw.Draw(m)
    # Four asymmetric teardrops, each closed by cubic approximation.
    for points in [[(1290,535),(890,510),(1000,100),(1290,535)],[(1300,530),(1280,70),(1770,180),(1300,530)],[(1305,545),(1790,460),(1760,950),(1305,545)],[(1295,550),(1370,1000),(860,900),(1295,550)]]:
        a,b,c,z=points;polypts=[]
        for i in range(70):
            t=i/69;u=1-t;polypts.append((u**3*a[0]+3*u*u*t*b[0]+3*u*t*t*c[0]+t**3*z[0],u**3*a[1]+3*u*u*t*b[1]+3*u*t*t*c[1]+t**3*z[1]))
        d.polygon(polypts,fill=255)
    return m
def mask_for(mode):
    m=Image.new('L',(W,H));d=ImageDraw.Draw(m)
    if mode in ('curve','flower'):
        pts=[]
        for y in range(H+1):pts.append((int(1120+120*math.sin(y/H*math.pi*1.6)),y))
        d.polygon(pts+[(W,H),(W,0)],fill=255)
    elif mode=='layers':d.polygon([(int(x/SW*W),int(y/SH*H)) for x,y in curve_points()],fill=255)
    elif mode=='triangle':
        d.rectangle((0,0,W,H),fill=255)
        d.polygon([(1080,-40),(1780,-40),(1410,690)],fill=0)
        d.polygon([(1390,730),(1775,80),(2000,1080),(1190,1080)],fill=0)
        d.polygon([(1800,30),(1950,30),(1950,970)],fill=0)
    return m
def make_cover_video(spec,paths,cache):
    mode=spec['mode'];dst=cache/'opening.mp4';poster=cache/'opening.png';start=cache/'opening-start.png'
    signature=json.dumps({k:v for k,v in spec.items() if not k.startswith('_')},ensure_ascii=False,sort_keys=True)
    sigfile=cache/'spec-signature.json'
    if dst.exists() and poster.exists() and sigfile.exists() and sigfile.read_text('utf8')==signature:return dst,poster
    base=photo(str(paths[0]));duration=6 if mode in ('light','split','carousel','wheel','radiant') else 4
    fps=24;n=duration*fps;mask=mask_for(mode);pmask=petal_mask() if mode=='petal' else None
    bg=Image.blend(base,Image.new('RGB',(W,H),'#F7F5EF'),.9)
    if mode=='carousel':
        strip=Image.new('RGB',(W*3,740))
        for j in range(6):strip.paste(ImageOps.fit(photo(str(paths[j%len(paths)])),(960,740)),(j*960,0))
    textmask=Image.new('L',(W,H));draw_text(textmask,spec['title'],(150,350),180,255,True,maxwidth=1620)
    if mode=='split':
        glyph=textmask.crop(textmask.getbbox());textmask=Image.new('L',(W,H));textmask.paste(glyph,((W-glyph.width)//2,(H-glyph.height)//2))
        filledtext=base.copy();filledtext.putalpha(textmask)
    ff=imageio_ffmpeg.get_ffmpeg_exe();proc=subprocess.Popen([ff,'-y','-loglevel','error','-f','rawvideo','-pix_fmt','rgb24','-s',f'{W}x{H}','-r',str(fps),'-i','-','-an','-c:v','libx264','-preset','fast','-crf','18','-pix_fmt','yuv420p','-movflags','+faststart',str(dst)],stdin=subprocess.PIPE)
    for i in range(n):
        t=i/(n-1);z=1+.16*ease(t);im=crop_photo(paths[0],z)
        if mode=='petal':
            im=Image.composite(im,bg,pmask);cover_words(im,spec,'#273B32')
        elif mode in ('layers','triangle'):
            if mode=='layers':
                for off,col in [(50,'#6C623C'),(32,'#B9AA79'),(15,'#DBD1AE')]:
                    shifted=ImageChops.offset(mask,off,0);im=Image.composite(Image.new('RGB',(W,H),col),im,shifted)
            im=Image.composite(Image.new('RGB',(W,H),'#F7F5EF'),im,mask);cover_words(im,spec,'#25352E')
        elif mode in ('curve','flower'):
            im=Image.composite(Image.new('RGB',(W,H),'#F7F5EF'),im,mask)
            title=spec['title']
            glyph=Image.new('L',(W,H));draw_text(glyph,title,(130,340),300,255,True,maxwidth=1660)
            inv=ImageChops.invert(mask);left=ImageChops.multiply(glyph,inv);right=ImageChops.multiply(glyph,mask)
            im=Image.composite(Image.new('RGB',(W,H),'#FFFFFF'),im,left);im=Image.composite(crop_photo(paths[0],z),im,right)
            draw_text(im,spec['english'],(1270,200),24,'#424B43',maxwidth=570)
            draw_text(im,'让时间留下温柔的回响' if mode=='flower' else '在留白中，听见海',(1280,800),28,'#424B43',maxwidth=500)
        elif mode=='split':
            im=Image.new('RGB',(W,H),'#080B10');p=ease(t/.27);opening=ease((t-.38)/.32)
            for j in range(2):
                crop=filledtext.crop((0,0 if j==0 else 540,W,540 if j==0 else H));dx=int((1-p)*300)*(1 if j==0 else -1);dy=int(opening*600)*(-1 if j==0 else 1)
                im.paste(crop,(dx,(0 if j==0 else 540)+dy),crop)
            band=int(H*opening/2)
            if band:im.paste(base.crop((0,540-band,W,540+band)),(0,540-band))
            if t>.7:
                end=Image.blend(base,Image.new('RGB',(W,H),'#06131C'),.42);cover_words(end,spec)
                im=Image.blend(im,end,ease((t-.7)/.2))
        elif mode in ('light','wheel','radiant'):
            lettering=Image.new('RGB',(W,H),'#101418')
            if mode!='light':
                ringmask=Image.new('L',(W,H));rd=ImageDraw.Draw(ringmask)
                for k in range(4):rd.arc((600,160,1320,880),k*90+2,k*90+88,fill=255,width=155)
                lettering=Image.composite(base,lettering,ringmask)
            else:cover_words(lettering,spec,'#F4EFE4')
            theta=.72*math.cos(t*math.pi*4)*(1-.5*t);cx=int(960+580*math.sin(theta));cy=int(-80+650*math.cos(theta))
            glow=Image.new('L',(W,H));d=ImageDraw.Draw(glow);d.ellipse((cx-330,cy-250,cx+330,cy+250),fill=255);glow=glow.filter(ImageFilter.GaussianBlur(130))
            im=Image.composite(lettering,Image.new('RGB',(W,H),'#040608'),glow)
            if t>.75:
                final=lettering if mode=='light' else Image.blend(base,Image.new('RGB',(W,H),'#08151A'),.46)
                if mode!='light':cover_words(final,spec)
                im=Image.blend(im,final,ease((t-.75)/.25))
            d=ImageDraw.Draw(im);d.line((960,-80,cx,cy),fill='#D7D2C7',width=4);d.ellipse((cx-13,cy-13,cx+13,cy+13),fill='#FFFFFF')
        elif mode=='carousel':
            im=Image.new('RGB',(W,H),'#B3322E');offset=round(ease(t)*W*1.7);im.paste(strip.crop((offset,0,offset+W,740)),(0,170))
            d=ImageDraw.Draw(im);d.ellipse((-400,-420,W+400,260),fill='#B3322E');d.ellipse((-400,850,W+400,1530),fill='#B3322E');d.arc((-400,-420,W+400,260),0,180,fill='white',width=8);d.arc((-400,850,W+400,1530),180,360,fill='white',width=8)
            draw_text(im,spec['title'],(120,35),64,'white',True);draw_text(im,spec['english'],(120,990),23,'white')
        proc.stdin.write(im.convert('RGB').tobytes())
        if i==0:im.save(start)
        if i==n-1:im.save(poster)
    proc.stdin.close()
    if proc.wait()!=0:raise RuntimeError('Video encoding failed')
    sigfile.write_text(signature,encoding='utf8')
    return dst,poster
def add_movie(slide,path,poster):
    s=slide.shapes.add_movie(str(path),0,0,Inches(SW),Inches(SH),poster_frame_image=str(poster),mime_type='video/mp4');s.name='OpeningFilm'
    # python-pptx supplies the native p:video timing tree. Set its start to slide entry.
    for ctn in slide._element.xpath('.//p:video/p:cMediaNode/p:cTn'):
        for cond in ctn.findall(f'{{{P}}}stCondLst/{{{P}}}cond'):cond.set('delay','0')
    return s
def back(slide,path,dark=.4,zoom=1):
    pic(slide,'!!ScenePhoto',path,zoom=zoom)
    rect(slide,'!!SceneShade',0,0,SW,SH,'07151D',dark)
def sun(slide,index,accent):
    g=slide.shapes.add_group_shape();g.name='!!SunRays'
    pivot=g.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,Inches(10),Inches(10));pivot.fill.background();pivot.line.fill.background();pivot.name='SunPivot'
    for j in range(28):
        a=2*math.pi*j/28;b=a+.045
        pts=[(5+1.1*math.cos(a),5+1.1*math.sin(a)),(5+5*math.cos(a),5+5*math.sin(a)),(5+5*math.cos(b),5+5*math.sin(b)),(5+1.1*math.cos(b),5+1.1*math.sin(b))]
        poly(g,f'Ray{j}',pts,accent,.38)
    g.left=Inches(5.2);g.top=Inches(-1.3);g.width=g.height=Inches(10);g.rotation=index*17
def native_background(slide,spec,index,path,hero,phase=1):
    mode=spec['mode'];accent=spec['accent'];light=mode in ('petal','flower','curve','layers','triangle','diagonal','carousel');ink='24372F' if light else 'F6F3EB';x=.8;tw=6.0
    if mode in ('ring','portal','wheel','diamond','radiant'):
        back(slide,path,.48 if mode!='wheel' else .63,1+.025*(index%3))
        _,rid=slide.part.get_or_add_image_part(str(path))
        if mode=='ring':
            ring(slide,'!!MainRing',10,3.8,8,index*45,accent,width=.16);ring(slide,'!!InnerRing',10,3.8,5.8,-index*24,'F0E9DA',width=.025)
            tw=4.8
        elif mode in ('portal','wheel'):
            if index==0 and mode=='portal':
                for j in range(5):ring(slide,f'!!Dial{j}',6.6667,3.75,25-j*3.8,45-j*12,accent,width=.28)
                x=4.3;tw=4.8
            elif index==1:
                for j in range(5):
                    ring(slide,f'!!Dial{j}',1.7+j*2.48,4.65,1.85,index*30,accent,rid if mode=='wheel' else None,width=.3)
                    txt(slide,f'!!DialNumber{j}',f'{j+1:02}',1.2+j*2.48,4.38,1,.7,20,ink,align=PP_ALIGN.CENTER)
                tw=11
            else:
                for j in range(5):
                    active=((max(0,index-2))//2)%5
                    d=8.6 if j==active else 1.4;cx=1.0 if j==active else -8-j*2
                    ring(slide,f'!!Dial{j}',cx,4.1,d,index*38+j*8,accent,rid if mode=='wheel' else None,width=.28)
                x=5.8;tw=6.6
        elif mode=='diamond':
            for j in range(4):
                if index==1:cx,cy,d,angle=2+j*3.1,5,1.85,45
                elif index==0:cx,cy,d,angle=10.5,3.8,9.6-j*1.7,45+j*10
                else:cx,cy,d,angle=10.1,3.9,6.8-j*1.35,index*22+45+j*10
                diamond(slide,f'!!Prism{j}',cx,cy,d,angle,rid)
            tw=10.9 if index==1 else 4.8
        else:sun(slide,index,accent);ring(slide,'!!GoldenOrbit',9.6,3.8,7.7,index*30,accent,width=.012)
    elif mode in ('petal','flower','curve','layers','triangle'):
        pic(slide,'!!ScenePhoto',path,zoom=1+.035*(index%4))
        if mode=='petal':
            bg=Image.blend(photo(str(path)),Image.new('RGB',(W,H),'#F7F5EF'),.93);bg.putalpha(ImageChops.invert(petal_mask()));pic(slide,'!!PetalVeil',stream(bg));tw=5.5
        elif mode in ('flower','curve'):
            # Native freeform curve; a large photograph remains visible on the left.
            pts=[(6.7+.75*math.sin(y/7.5*math.pi*1.6),y) for y in [i*7.5/80 for i in range(81)]]
            poly(slide,'!!IvoryCurve',pts+[(14,8),(14,-1)],'F7F5EF');x=8.0;tw=4.5
        elif mode=='layers':
            for j,col in enumerate(['746641','B5A776','D8CDA9','F7F5EF']):
                s=curve_panel(slide,'!!PaperLayer'+str(j),col,.18*(3-j));shadow(s,.18,4,1.5)
            tw=5.8
        else:
            # A stationary triangular aperture; background moves beneath its white mask.
            veil=Image.new('RGBA',(W,H),'#F7F5EF');veil.putalpha(mask_for('triangle'));pic(slide,'!!TriangleVeil',stream(veil));tw=5.8
    elif mode=='gradient':
        pic(slide,'!!ScenePhoto',path,zoom=1+.02*(index%3))
        rect(slide,'!!SolidField',0,0,4.9,SH,accent)
        for j in range(5):rect(slide,f'!!GradientStep{j}',4.9+j*.52,0,.53,SH,accent,.83-j*.155)
        x=.8;tw=5.2
    elif mode in ('portrait','diagonal'):
        back(slide,path,.6 if mode=='portrait' else .12)
        if mode=='portrait':
            _,rid=slide.part.get_or_add_image_part(str(path))
            platform=poly(slide,'!!PerspectiveStage',[(2.2,5.3),(10.7,5.3),(12.7,7.0),(.4,7.0)],'E8E2D7');filled(platform,rid)
            hp=contain(slide,'!!StandingCharacter',hero,1.2,.8 if phase else 3.05,4.2,5.9);three_d(hp,0 if phase else 74)
            x=6.6;tw=5.8
        else:
            rect(slide,'!!PortraitWash',0,0,SW,SH,'F7F5EF',.87)
            poly(slide,'!!DiagonalColor',[(8.7,7.5),(13.4,2.7),(13.4,7.5)],accent)
            faded=contain(slide,'!!PortraitEcho',hero,5,-.6,5.2,8.2)
            faded._element.xpath('./p:blipFill/a:blip')[0].append(xml(f'<a:alphaModFix xmlns:a="{A}" amt="14000"/>'))
            contain(slide,'!!HeroCutout',hero,8.15,.65,4.0,6.3);tw=6.0
    elif mode=='carousel':
        rect(slide,'!!Ivory',0,0,SW,SH,'F7F5EF');ink='922D29';tw=6.2
        pic(slide,'!!GalleryA',path,7.6,1.7,4.7,4.3)
        rect(slide,'!!GalleryBand',7.6,5.65,4.7,.65,'B3322E');txt(slide,'GalleryIndex',f'MEMORY  /  {index+1:02}',7.9,5.8,4,.4,12,'FFFFFF')
        for j in range(3):pic(slide,f'!!GalleryThumb{j}',spec['_paths'][(index+j)%len(spec['_paths'])],7.6+j*1.62,6.45,1.48,.75)
    elif mode=='comic':
        rect(slide,'!!ComicBlack',0,0,SW,SH,'101014')
        poly(slide,'!!ComicRed',[(6.5,-1),(14,-1),(14,8),(8.8,8),(10.6,3.7)],accent)
        for j in range(9):
            star=slide.shapes.add_shape(MSO_SHAPE.STAR_5_POINT,Inches(8.3+(j%3)*1.75),Inches(.3+(j//3)*2.4),Inches(1.8),Inches(1.8));star.name=f'!!Star{j}';star.fill.background();star.line.color.rgb=RGBColor.from_string('F6F3EB');star.line.width=Pt(1.2);star.rotation=index*17+j*14
        poly(slide,'!!ComicPaper',[(.25,1.4),(7.1,1.1),(6.3,6.3),(.65,6.7)],'F7F5EF')
        ink='121218';x=1.0;tw=5.2
        contain(slide,'!!ComicHero',hero,8.2,1.2,3.8,6)
    else:
        back(slide,path,.75);rect(slide,'!!LightAccent',8.2,0,.025,3.2,accent);s=slide.shapes.add_shape(MSO_SHAPE.OVAL,Inches(8.02),Inches(3.1),Inches(.38),Inches(.38));s.fill.solid();s.fill.fore_color.rgb=RGBColor.from_string(accent);s.line.fill.background();s.name='!!Lamp';tw=6.8
    return x,tw,ink
def page_content(slide,spec,item,index,x,tw,ink):
    mode=spec['mode'];accent=spec['accent'];cover=index==0;closing=index==len(spec['slides'])-1
    header=spec['english'] if len(spec['english'])<37 else spec['english'][:37]
    txt(slide,'Header',header,.8,.37,10,.35,10,ink)
    txt(slide,'PageNumber',f'{index+1:02} / {len(spec["slides"]):02}',11.4,.37,1.15,.35,10,ink,align=PP_ALIGN.RIGHT)
    y=2.1 if cover or closing else 1.65
    if mode in ('flower','curve'):y=2.05
    if mode=='comic':y=2.0
    if mode in ('portal','wheel') and index==1:y=1.25
    kicker=item['title'] if cover and item['title']!=spec['title'] else 'OPENING' if cover else 'NEXT CHAPTER' if closing else f'FIELD NOTE  {index:02}'
    txt(slide,f'Page{index}Kicker',kicker,x,y-.55,tw,.4,11,ink)
    title_size=42 if cover or closing else 32
    if len(item['title'])>12:title_size=29
    if tw<5:title_size=min(title_size,31)
    txt(slide,f'Page{index}Title',spec['title'] if cover else item['title'],x,y,tw,1.28,title_size,ink,True)
    ruley=y+1.28
    rect(slide,f'Page{index}Rule',x,ruley,.6,.035,accent)
    bodyy=y+1.65
    if mode in ('portal','wheel') and index==1:bodyy=2.85
    parts=[v+'。' for v in item['body'].split('。') if v]
    layout=item.get('layout')
    if layout=='cards' and len(parts)>=2 and tw>=5.2 and mode not in ('portal','wheel','diamond','comic'):
        cw=(tw-.22)/2
        for j,value in enumerate([parts[0],''.join(parts[1:])]):
            xx=x+j*(cw+.22);rect(slide,f'Page{index}Card{j}',xx,bodyy,cw,2.45,'FFFFFF',.13 if ink=='F6F3EB' else .65)
            txt(slide,f'Page{index}CardLabel{j}','INSIGHT' if j==0 else 'PRACTICE',xx+.18,bodyy+.15,cw-.36,.3,10,ink)
            txt(slide,f'Page{index}Body{j}',value,xx+.18,bodyy+.62,cw-.36,1.65,16,ink)
    elif layout=='statement' and len(parts)>=2 and not (mode in ('portal','wheel','diamond') and index==1):
        txt(slide,f'Page{index}Body0',parts[0],x,bodyy,tw,1.1,23 if tw>=5.2 else 20,ink,True)
        txt(slide,f'Page{index}Body1',''.join(parts[1:]),x,bodyy+1.18,tw,1.25,17,ink)
    else:txt(slide,f'Page{index}Body',item['body'],x,bodyy,tw,2.25,19 if tw>=5.2 else 17,ink)
    if item.get('layout')=='timeline' and mode not in ('portal','wheel','comic'):
        for j,word in enumerate(['观察','行动','回望']):
            xx=x+j*(tw/3);rect(slide,f'Page{index}StepLine{j}',xx,6.1,tw/3-.18,.025,accent)
            txt(slide,f'Page{index}Step{j}',f'0{j+1}  {word}',xx,6.22,tw/3,.4,12,ink)
    txt(slide,'Footer','SEKAI  /  VISUAL STORIES',.8,7.0,8,.3,9,ink)
def build(content,output):
    content=Path(content).resolve();output=Path(output).resolve();spec=json.loads(content.read_text('utf-8-sig'))
    paths=[(content.parent/p).resolve() for p in spec['images']];hero=(content.parent/spec.get('hero','assets/explorer.png')).resolve();spec['_paths']=paths
    if not spec['slides']:raise ValueError('At least one substantive page is required')
    for path in paths:
        if not path.exists():raise FileNotFoundError(path)
    cache=output.parent/'media';cache.mkdir(parents=True,exist_ok=True)
    prs=Presentation();prs.slide_width=Inches(SW);prs.slide_height=Inches(SH)
    movie_modes={'petal','flower','split','light','curve','layers','triangle','carousel','wheel','radiant'}
    video=make_cover_video(spec,paths,cache) if spec['mode'] in movie_modes else None
    closing_video=None
    if spec['mode']=='flower':
        closing_spec={**spec,'title':spec['slides'][-1]['title']}
        closecache=cache/'closing';closecache.mkdir(exist_ok=True)
        closing_video=make_cover_video(closing_spec,paths,closecache)
    if spec['mode'] in ('portal','diamond'):
        intro=prs.slides.add_slide(prs.slide_layouts[6]);back(intro,paths[0],.5)
        _,rid=intro.part.get_or_add_image_part(str(paths[0]))
        for j in range(5 if spec['mode']=='portal' else 4):
            if spec['mode']=='portal':ring(intro,f'!!Dial{j}',6.6667,3.75,4.4-j*.75,j*12,spec['accent'],width=.28)
            else:diamond(intro,f'!!Prism{j}',6.6667,3.75,3.8-j*.65,j*12,rid)
        intro.notes_slide.notes_text_frame.text='动画起始状态，不计入正文页数。点击推进穿入封面。'
    for index,item in enumerate(spec['slides']):
        if spec['mode']=='portrait' and index in (0,2,4,6):
            prep=prs.slides.add_slide(prs.slide_layouts[6]);native_background(prep,spec,index,paths[index%len(paths)],hero,phase=0)
            if len(prs.slides)>1:morph(prep,.8)
            prep.notes_slide.notes_text_frame.text='人物平放准备状态，不计入正文页数。点击使人物立起。'
        slide=prs.slides.add_slide(prs.slide_layouts[6]);path=paths[index%len(paths)]
        x,tw,ink=native_background(slide,spec,index,path,hero)
        page_content(slide,spec,item,index,x,tw,ink)
        if index==0 and video:add_movie(slide,*video)
        if index==len(spec['slides'])-1 and closing_video:add_movie(slide,*closing_video)
        if len(prs.slides)>1:morph(slide,spec.get('seconds',1.15))
        slide.notes_slide.notes_text_frame.text=f"{spec['example_notice']}\n正文页 {index+1}/{len(spec['slides'])}\n{item['title']}\n{item['body']}\n效果：{spec['name']}。\n照片：{path.name}，见素材来源清单。"
    if spec['mode']=='ring':
        # Stable identities for the visible page and its two off-canvas neighbours.
        originals=[[deepcopy(s._element) for s in sl.shapes if s.name.startswith(f'Page{i}')] for i,sl in enumerate(prs.slides)]
        for i,sl in enumerate(prs.slides):
            for s in sl.shapes:
                if s.name.startswith(f'Page{i}'):s.name='!!'+s.name
            nextid=max(s.shape_id for s in sl.shapes)+1
            for j in (i-1,i+1):
                if not 0<=j<len(prs.slides):continue
                for el in originals[j]:
                    cp=deepcopy(el);nv=cp.find('.//{'+P+'}cNvPr');nv.set('id',str(nextid));nextid+=1;nv.set('name','!!'+nv.get('name'))
                    off=cp.find('.//{'+A+'}xfrm/{'+A+'}off')
                    if off is not None:off.set('y',str(int(off.get('y'))+int(Inches(SH*(1 if j>i else -1)))))
                    sl.shapes._spTree.insert_element_before(cp,'p:extLst')
    output.parent.mkdir(parents=True,exist_ok=True);prs.save(output)
    check=Presentation(output);texts='\n'.join(s.text for sl in check.slides for s in sl.shapes if s.has_text_frame)
    for item in spec['slides']:
        assert item['title'] in texts
        for part in item['body'].split('。'):
            if part:assert part in texts
    with zipfile.ZipFile(output) as z:
        assert z.testzip() is None and len(z.namelist())==len(set(z.namelist()))
    report={'output':str(output),'effect':spec['mode'],'content_pages':len(spec['slides']),'slides':len(check.slides),'text_verified':True,'package_verified':True,'embedded_opening_video':bool(video),'opening_resolution':'1920x1080' if video else None,'playback_verified':False,'renderer':'PowerPoint verification pending'}
    output.with_suffix('.checks.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8');print(json.dumps(report,ensure_ascii=False),flush=True)
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('content');ap.add_argument('output');args=ap.parse_args();build(args.content,args.output)
