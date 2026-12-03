import sys, os, json, subprocess, re
import numpy as np
from PIL import Image, ImageDraw, ImageFont, ImageFilter
sys.path.insert(0,'/home/claude/vid'); sys.path.insert(0,'/home/claude/vid/masc')
from script import SC
FPS=30; W,H=1920,1080
SH='/home/claude/vid/shots/'; OUT='/home/claude/vid/scenes/'
DUR=json.load(open('/home/claude/vid/vo/dur.json'))
FR='/usr/share/fonts/opentype/noto/NotoSansCJK-%s.ttc'
_fc={}
def F(w,s):
    if (w,s) not in _fc: _fc[(w,s)]=ImageFont.truetype(FR%w,s,index=3)
    return _fc[(w,s)]
BG=(11,13,18); NAVY=(19,40,77); ACC=(92,140,230); GOLD=(242,201,76); INK=(238,242,250); MUTE=(150,160,180)
PX,PY,PW,PH=400,112,1440,810
ONLY=sys.argv[1:] or None
def ease(t): t=max(0,min(1,t)); return t*t*(3-2*t)
# mascots
def load_mascots():
    from mascot import svg
    from playwright.sync_api import sync_playwright
    specs={}
    for pose in ('point','wave','book','cheer'):
        for e in ('open','blink'):
            for m in ('smile','talk'):
                specs[(pose,e,m)]=svg('dsg',pose,e,m)
    res={}
    with sync_playwright() as p:
        b=p.chromium.launch(); pg=b.new_page(viewport={'width':600,'height':648})
        for k,s in specs.items():
            pg.set_content(f'<html><body style="margin:0;background:transparent">{s.replace("<svg ","<svg width=600 height=648 ",1)}</body></html>')
            pg.screenshot(path='/tmp/m.png',omit_background=True,clip={'x':0,'y':0,'width':600,'height':648})
            res[k]=Image.open('/tmp/m.png').convert('RGBA').copy()
        b.close()
    return res
MAS=load_mascots()
MS={k:v.resize((300,324),Image.LANCZOS) for k,v in MAS.items()}
ML={k:v.resize((470,508),Image.LANCZOS) for k,v in MAS.items()}
def env(sid):
    raw=subprocess.check_output(['ffmpeg','-v','error','-i',f'/home/claude/vid/vo/{sid}.mp3','-ac','1','-ar','16000','-f','s16le','-'])
    a=np.frombuffer(raw,np.int16).astype(float); hop=16000//FPS
    e=np.array([np.sqrt(np.mean(a[j:j+hop]**2)+1) for j in range(0,len(a),hop)])
    return e>800
def chunks(t):
    parts=[p for p in re.split(r'(?<=[，。！？])',t) if p.strip()]
    out=[];cur=''
    for p in parts:
        if len(cur)+len(p)<=24: cur+=p
        else:
            if cur: out.append(cur)
            cur=p
    if cur: out.append(cur)
    return [c.rstrip('，。') for c in out]
def wrap_draw(d,xy,text,font,fill,maxw,lh):
    x,y=xy; line=''
    for ch in text:
        if d.textlength(line+ch,font=font)>maxw: d.text((x,y),line,font=font,fill=fill); y+=lh; line=ch
        else: line+=ch
    if line: d.text((x,y),line,font=font,fill=fill); y+=lh
    return y
def rr(d,box,r,**k): d.rounded_rectangle(box,r,**k)
def base_canvas(step):
    im=Image.new('RGB',(W,H),BG); d=ImageDraw.Draw(im)
    # 頂部品牌列
    d.text((60,36),'DESCENTE GOLF',font=F('Bold',30),fill=INK)
    d.text((330,42),'27Q3Q4 換季款 Early Buy　線上下單教學',font=F('Regular',22),fill=MUTE)
    if step:
        m=re.match(r'(STEP \d+)　(.*)',step); a,b=m.group(1),m.group(2)
        tw=d.textlength(a,font=F('Bold',26))
        rr(d,(1180,30,1180+tw+36,78),24,fill=NAVY,outline=ACC,width=2); d.text((1198,36),a,font=F('Bold',26),fill=INK)
        d.text((1180+tw+56,34),b,font=F('Bold',30),fill=INK)
    return im
def shot_panel(name):
    im=Image.open(SH+name+'.jpg').convert('RGB').resize((PW,PH),Image.LANCZOS); return im
def panel_frame(canvas,shot,focus,alpha):
    fr=canvas.copy()
    # 陰影＋邊框
    sh=Image.new('RGBA',(PW+60,PH+60),(0,0,0,0)); ImageDraw.Draw(sh).rounded_rectangle((30,30,PW+30,PH+30),14,fill=(0,0,0,160)); sh=sh.filter(ImageFilter.GaussianBlur(14))
    fr.paste(sh,(PX-30,PY-22),sh)
    p=shot.copy()
    if focus and alpha>0:
        s=PW/1920; x0,y0,x1,y1=[int(v*s) for v in focus]
        dim=Image.new('RGBA',(PW,PH),(0,0,0,int(120*alpha))); md=ImageDraw.Draw(dim); md.rounded_rectangle((x0,y0,x1,y1),8,fill=(0,0,0,0))
        p=Image.alpha_composite(p.convert('RGBA'),dim)
        ImageDraw.Draw(p).rounded_rectangle((x0-3,y0-3,x1+3,y1+3),10,outline=GOLD+(int(255*alpha),),width=4)
        p=p.convert('RGB')
    mask=Image.new('L',(PW,PH),0); ImageDraw.Draw(mask).rounded_rectangle((0,0,PW-1,PH-1),12,fill=255)
    fr.paste(p,(PX,PY),mask)
    return fr
SUBY=948
def sub_layer(text):
    im=Image.new('RGBA',(W,H-SUBY),(0,0,0,0)); d=ImageDraw.Draw(im); f=F('Medium',38)
    tw=d.textlength(text,font=f); x=(W-tw)/2+120
    rr(d,(x-28,14,x+tw+28,92),16,fill=(0,0,0,190)); d.text((x,22),text,font=f,fill=(255,255,255,255))
    return im
def render_scene(sc):
    sid,kind,step,text,segs,pose=sc
    T=DUR[sid]+0.7; N=int(T*FPS); E=env(sid)
    subs=chunks(text); L=sum(len(c) for c in subs); bounds=[];acc=0
    for c in subs: acc+=len(c); bounds.append(acc/L*DUR[sid])
    sublayers=[sub_layer(c) for c in subs]
    # 背景
    if kind=='step':
        canvas=base_canvas(step); shots=[(shot_panel(n),f,w) for n,f,w in segs]
        tot=sum(w for *_,w in segs); cuts=[];a=0
        for *_,w in shots: a+=w/tot*T; cuts.append(a)
        bgcache={}
    else:
        canvas=Image.new('RGB',(W,H),BG); d=ImageDraw.Draw(canvas)
        if kind=='title':
            d.text((640,250),'DESCENTE GOLF',font=F('Black',92),fill=INK)
            d.text((640,370),'27Q3Q4 換季款 Early Buy',font=F('Bold',60),fill=ACC)
            d.text((640,470),'經銷線上下單教學',font=F('Bold',60),fill=INK)
            d.text((644,580),'marcwang13.github.io/dsg-27q3q4-order',font=F('Regular',30),fill=MUTE)
            d.text((644,630),'EMERS-WHL TW',font=F('Medium',26),fill=MUTE)
        elif kind=='why':
            d.text((640,170),'為什麼改用線上下單？',font=F('Bold',58),fill=INK)
            items=[('以前','Excel 訂單本一格一格找款號、對尺寸'),('以前','改一次就要重寄一次檔案'),('現在','網頁上挑款、填數量，一次看完商品介紹與實拍'),('現在','按送出，業務馬上收到；你也會收到確認信＋Excel')]
            y=300
            for tag,t in items:
                col=(110,116,130) if tag=='以前' else ACC
                rr(d,(640,y,740,y+56),10,fill=col); d.text((660,y+8),tag,font=F('Bold',30),fill=(255,255,255))
                d.text((768,y+6),t,font=F('Medium',36),fill=INK if tag=='現在' else MUTE); y+=96
        else:
            d.text((640,250),'祝下單順利！',font=F('Black',88),fill=INK)
            d.text((640,380),'下單截止：2026/12/9（三）',font=F('Bold',56),fill=GOLD)
            d.text((640,480),'有問題請聯絡你的 DESCENTE GOLF 業務',font=F('Medium',40),fill=INK)
            d.text((644,560),'marcwang13.github.io/dsg-27q3q4-order',font=F('Regular',30),fill=MUTE)
    tmp=OUT+sid+'.tmp.mp4'
    p=subprocess.Popen(['ffmpeg','-y','-v','error','-f','rawvideo','-pix_fmt','rgb24','-s',f'{W}x{H}','-r',str(FPS),'-i','-','-c:v','libx264','-preset','veryfast','-crf','18','-pix_fmt','yuv420p',tmp],stdin=subprocess.PIPE)
    big=kind!='step'
    for i in range(N):
        t=i/FPS
        if kind=='step':
            k=next((j for j,c in enumerate(cuts) if t<c),len(cuts)-1); st=cuts[k-1] if k else 0
            lt=t-st; a=ease((lt-0.35)/0.45)
            key=(k,round(a,2))
            if key not in bgcache:
                fr=panel_frame(canvas,shots[k][0],shots[k][1],a)
                if k>0 and lt<0.3:   # 換畫面淡入
                    prev=panel_frame(canvas,shots[k-1][0],shots[k-1][1],1); fr=Image.blend(prev,fr,ease(lt/0.3))
                    key=None
                if key: bgcache[key]=fr
            else: fr=bgcache[key]
            fr=fr.copy()
        else:
            fr=canvas.copy()
        # 小E
        talk=bool(E[i]) if i<len(E) and (i//3)%2==0 else False
        blink=(i%96)<4
        m=(ML if big else MS)[(pose,'blink' if blink else 'open','talk' if talk else 'smile')]
        bob=int(4*np.sin(i/9))
        if big: fr.paste(m,(120,250+bob),m)
        else: fr.paste(m,(40,640+bob),m)
        # 字幕
        if t<DUR[sid]+0.2:
            si=next((j for j,b in enumerate(bounds) if t<=b),len(bounds)-1)
            fr.paste(sublayers[si],(0,SUBY),sublayers[si])
        # 淡入淡出（場景首尾 0.25s）
        if t<0.25 or t>T-0.25:
            f=min(t/0.25,(T-t)/0.25); fr=Image.blend(Image.new('RGB',(W,H),BG),fr,max(0,min(1,f)))
        p.stdin.write(fr.tobytes())
    p.stdin.close(); assert p.wait()==0; os.replace(tmp,OUT+sid+'.mp4'); print(sid,T)
    # 音軌（含尾段靜音補齊）
    subprocess.check_call(['ffmpeg','-y','-v','error','-i',f'/home/claude/vid/vo/{sid}.mp3','-af',f'apad=whole_dur={T:.3f}','-ar','44100','-ac','2',OUT+sid+'.wav'])
for sc in SC:
    if ONLY and sc[0] not in ONLY: continue
    render_scene(sc)
