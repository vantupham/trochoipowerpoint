from PIL import Image, ImageDraw, ImageFont
F="/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
def ch(v):
    x=v/255; return x/12.92 if x<=0.03928 else ((x+0.055)/1.055)**2.4
def lum(c): return .2126*ch(c[0])+.7152*ch(c[1])+.0722*ch(c[2])
def con(a,b):
    la,lb=lum(a),lum(b); la,lb=max(la,lb),min(la,lb); return (la+.05)/(lb+.05)
def mix(a,b,f): return tuple(round(a[i]+(b[i]-a[i])*f) for i in range(3))
top=lambda c: mix(c,(255,255,255),.12); bot=lambda c: mix(c,(0,0,0),.12)
def best(b1,b2,pref):
    cp=min(con(pref,b1),con(pref,b2))
    if cp>=4.5: return pref,cp
    W,D=(255,255,255),(28,28,28)
    cw=min(con(W,b1),con(W,b2)); cd=min(con(D,b1),con(D,b2))
    return (W,cw) if cw>=cd else (D,cd)
T={
 "Vui nhộn":dict(bg=(255,249,230),bg2=(255,222,173),pri=(191,54,12),acc=(21,101,192),good=(30,110,36),bad=(198,40,40),text=(62,39,35),card=(255,255,255),onp=(255,255,255)),
 "Biển xanh":dict(bg=(232,247,255),bg2=(179,229,252),pri=(1,87,155),acc=(0,105,120),good=(0,105,92),bad=(183,28,28),text=(1,45,85),card=(255,255,255),onp=(255,255,255)),
 "Rừng xanh":dict(bg=(243,249,236),bg2=(204,230,178),pri=(27,94,32),acc=(130,60,10),good=(30,110,36),bad=(183,28,28),text=(20,55,22),card=(255,255,255),onp=(255,255,255)),
 "Kẹo ngọt":dict(bg=(253,236,242),bg2=(248,200,220),pri=(173,20,87),acc=(94,53,177),good=(30,110,36),bad=(183,28,28),text=(74,20,46),card=(255,255,255),onp=(255,255,255)),
 "Đêm sao":dict(bg=(16,26,56),bg2=(44,24,84),pri=(255,193,7),acc=(0,188,212),good=(102,187,106),bad=(255,112,104),text=(255,255,255),card=(33,47,90),onp=(25,25,25)),
 "Mầm non":dict(bg=(225,245,254),bg2=(255,249,196),pri=(200,60,0),acc=(106,27,154),good=(46,125,50),bad=(198,40,40),text=(55,71,79),card=(255,255,255),onp=(255,255,255)),
 "Tiểu học":dict(bg=(227,242,253),bg2=(255,236,179),pri=(13,71,161),acc=(191,54,12),good=(27,94,32),bad=(183,28,28),text=(26,35,126),card=(255,255,255),onp=(255,255,255)),
 "Trung học":dict(bg=(245,246,248),bg2=(225,229,236),pri=(55,71,79),acc=(0,105,92),good=(27,94,32),bad=(183,28,28),text=(33,33,33),card=(255,255,255),onp=(255,255,255)),
 "Tối giản":dict(bg=(250,251,253),bg2=(228,233,242),pri=(31,56,100),acc=(0,105,92),good=(27,94,32),bad=(183,28,28),text=(33,37,41),card=(255,255,255),onp=(255,255,255)),
}
PAL=[(198,40,40),(191,54,12),(30,110,36),(21,101,192),(123,31,162),(0,105,92)]
W,H=480,270
sheet=Image.new("RGB",(W*3+40,H*3+130),(240,240,240)); 
worst=99
for k,(name,t) in enumerate(T.items()):
    flat = name in ('Vui nhộn','Mầm non')
    top=(lambda c: c) if flat else (lambda c: mix(c,(255,255,255),.12)); bot=(lambda c: c) if flat else (lambda c: mix(c,(0,0,0),.12))
    im=Image.new("RGB",(W,H)); d=ImageDraw.Draw(im)
    for y in range(H): d.line([(0,y),(W,y)],fill=mix(t['bg'],t['bg2'],y/H))
    def grad(box,c):
        x0,y0,x1,y1=box
        for y in range(y0,y1): d.line([(x0,y),(x1,y)],fill=mix(top(c),bot(c),(y-y0)/max(1,y1-y0)))
    grad((0,0,W,34),t['pri']); d.rectangle((0,34,W,37),fill=t['acc'])
    f=lambda s: ImageFont.truetype(F,s)
    c,v=best(top(t['pri']),bot(t['pri']),t['onp']); worst=min(worst,v)
    d.text((W/2,17),"Đúng hay sai",font=f(18),fill=c,anchor="mm")
    d.rounded_rectangle((30,50,W-30,130),12,fill=t['card'],outline=t['pri'],width=3)
    c,v=best(t['card'],t['card'],t['text']); worst=min(worst,v)
    d.text((W/2,90),"Con mèo có 4 chân.",font=f(20),fill=c,anchor="mm")
    for i,(lab,col) in enumerate([("ĐÚNG",t['good']),("SAI",t['bad'])]):
        x=60+i*200; d.rounded_rectangle((x,145,x+160,195),12,fill=col,outline=(255,255,255),width=2)
        c,v=best(top(col),bot(col),(255,255,255)); worst=min(worst,v)
        d.text((x+80,170),lab,font=f(20),fill=c,anchor="mm")
    for i,col in enumerate(PAL):
        x=20+i*62; d.rounded_rectangle((x,210,x+52,250),8,fill=col)
        c,v=best(top(col),bot(col),(255,255,255)); worst=min(worst,v)
        d.text((x+26,230),str(i+1),font=f(18),fill=c,anchor="mm")
    d.rounded_rectangle((W-100,212,W-15,250),10,fill=t['acc'])
    c,v=best(top(t['acc']),bot(t['acc']),t['onp']); worst=min(worst,v)
    d.text((W-57,231),"Tiếp ►",font=f(15),fill=c,anchor="mm")
    cx,cy=10+(k%3)*(W+10),10+(k//3)*(H+40)
    sheet.paste(im,(cx,cy))
    ImageDraw.Draw(sheet).text((cx+W/2,cy+H+18),name,font=f(18),fill=(30,30,30),anchor="mm")
import sys; sheet.save(sys.argv[1] if len(sys.argv)>1 else "/tmp/prev/themes.png"); print("worst contrast %.2f"%worst)
