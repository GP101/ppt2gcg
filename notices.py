from pathlib import Path
import struct,re,time
ROOT=Path(__file__).resolve().parent
SD=(720,486)
HD=(1920,1080)

def load_template(canvas):
    name='GenCG_News(hd).gcg' if canvas==HD else 'GenCG_News.gcg'
    path=ROOT/name
    data=(path if path.exists() else ROOT.parent/'GenCG/DOCUMENTS'/name).read_bytes()
    if len(data)!=(673888 if canvas==HD else 569664) or struct.unpack_from('<II',data,28)!=canvas:
        raise ValueError(f'{name} template mismatch')
    return data

# Both formats use the SD sample's text record and page settings.
b=load_template(SD)
t=b[239684:240293]
def geometry(canvas):
    w,h=canvas
    return round(48*w/720),round(620*w/720),round(5*h/486)

def obj(s,y,size=26,idx=0,canvas=SD):
    left,width,gap=geometry(canvas)
    a=bytearray(t[:66])
    struct.pack_into('<6i',a,1,left,y,0,-size,width,gap)
    struct.pack_into('<i',a,62,len(s)+1)
    for i,c in enumerate(s+'\0'):
        u=bytearray(t[66:114] if not i else t[177:225])
        struct.pack_into('<H',u,0,ord(c))
        struct.pack_into('<i',u,2,idx*2)
        struct.pack_into('<i',u,17,size)
        struct.pack_into("<i",u,6,idx*2+1)
        u[15]=0
        u[21]=85
        u[26]=1
        a+=u[:10] if i else u
        if not i:a+=b'\xff'*8+t[122:177]
    return a
from PIL import Image,ImageDraw,ImageFont
def preview(page,canvas,thumb):
    left,_,gap=geometry(canvas)
    im=Image.new('RGB',canvas)
    draw=ImageDraw.Draw(im)
    for s,y,z in page:
        for j,line in enumerate(s.split('\r')):
            draw.text((left,y-z+j*(z+gap)),line,font=ImageFont.truetype('malgun.ttf',z),fill='white')
    return b''.join(struct.pack('<H',(r>>3)<<10|(g>>3)<<5|(v>>3)) for r,g,v in struct.iter_unpack('BBB',im.resize(thumb).tobytes()))

def make(pages,path,canvas=SD):
    template=load_template(HD) if canvas==HD else b
    end=165493 if canvas==HD else 192133
    h=bytearray(template[:end])
    thumb=struct.unpack_from('<II',h,end-12)
    struct.pack_into('<i',h,end-24,0)
    struct.pack_into('<i',h,end-4,len(pages))
    for page in pages:
        h+=b[217992:218084]+preview(page,canvas,thumb)
        for j,(s,y,z) in enumerate(page):h+=obj(s,y,z,j,canvas)
        h+=bytes(1)
    h+=template[-282:]

    path.write_bytes(h)

    return path


import subprocess,tempfile,sys,os,unicodedata
from collections import Counter
from datetime import datetime

def extract(src):
    with tempfile.TemporaryDirectory() as tmp:
        tool=ROOT/'rhwp.exe'
        subprocess.run([str(tool) if tool.exists() else 'rhwp','export-text',str(src),'-o',tmp],check=True,capture_output=True,creationflags=subprocess.CREATE_NO_WINDOW)
        lines=[]
        for file in sorted(Path(tmp).glob('*.txt')):
            rows=[' '.join(x.split()) for x in file.read_text('utf-8-sig').splitlines() if x.strip()]
            if rows and rows[-1].isdigit() and rows[-1]==str(int(file.stem.split('_')[-1])):
                rows.pop()
            lines.extend(rows)
    keys=[x.replace(' ','') for x in lines]
    if '알려드리는말씀' not in keys or '섬기는분들' not in keys:
        raise ValueError('주보에서 알려드리는 말씀 또는 섬기는 분들 제목을 찾지 못했습니다.')
    a=keys.index('알려드리는말씀')
    z=keys.index('섬기는분들',a+1)
    return lines[a:z]

def sections(lines):
    a=next(i for i,x in enumerate(lines) if re.match(r'1\. ',x))
    pre=lines[:a]
    if len(pre)>15 and all(re.match(r'\d+일',x) for x in pre[2:9]):
        pre=pre[:3]+['    '.join(pair) for pair in zip(pre[3:9],pre[9:15])]+pre[15:]
    split=next((i for i,x in enumerate(pre) if "암송" in x),len(pre))
    yield pre[:split]
    if split<len(pre):yield pre[split:]
    groups=[]
    for x in lines[a:]:
        if re.match(r'\d+\. |<.*릴레이|.*위한 기도제목$',x) and not (groups and '기도제목' in groups[-1][0]):
            groups.append([])
        groups[-1].append(x)
    for g in groups:
        if g[1:5]==list('남전도회') and g[9:13]==list('여전도회') and (len(g)-17)%8==0:
            for k in [0,1]:
                j=1+k*8
                yield ([g[0]] if not k else [])+[''.join(g[j:j+4]),'   '.join(g[j+4:j+8])]+['   '.join(g[i:i+4]) for i in range(17+4*k,len(g),8)]
        elif '릴레이기도표' in g[0] and len(g)==14:
            yield g[:2]+['    '.join(pair) for pair in zip(g[2:8],g[8:])]
        else:
            yield g

def wrap(s,size,canvas=SD):
    limit=600*canvas[0]/720/size
    while s:
        width=0
        for i,c in enumerate(s):
            width+=1 if unicodedata.east_asian_width(c) in 'WFA' else .6
            if width>limit:
                cut=s.rfind(' ',0,i+1)
                if cut<i*.68:cut=i
                yield s[:cut].strip()
                s=s[cut:].strip()
                break
        else:
            yield s
            return

def sentences(group):
    # Keep tables, dates and prayer lists in their original rows.
    if (group[0].replace(' ','')=='알려드리는말씀' or
        any(x in ('남전도회','여전도회') for x in group) or
        '릴레이기도표' in group[0] or '기도제목' in group[0]):
        yield from group
        return
    items=[]
    for line in group:
        marker=re.match(r'^(?:\d+\)|\(\d+\)|\d+부\s|[※*])',line)
        if not items or marker or items[-1].endswith(('.', '!', '?', ')', '|', '다.', '。')):
            items.append(line)
        else:
            items[-1]+=' '+line
    for item in items:
        # Ignore numbering, dates and decimal points.
        for part in re.split(
                r'(?<=[!?。])\s+|(?<=[^\d]\.)(?:\s+|(?=\())',item):
            if part.strip():
                yield part.strip()

def paginate(lines,canvas=SD):
    scale=canvas[1]/486
    minimum=round(16*scale)
    pages=[]
    for group in sections(lines):
        table=any(x in ('남전도회','여전도회') for x in group)
        cap,step=(12,33) if table else (11,36)
        page=[]
        used=0
        for i,s in enumerate(sentences(group)):
            size=round((28 if i==0 and len(s)<=21 else 24)*scale)
            if table:
                size=round(22*scale)
                while size>minimum and len(list(wrap(s,size,canvas)))>1:size-=1
            rows=list(wrap(s,size,canvas))
            while len(rows)>cap and size>minimum:
                size-=1
                rows=list(wrap(s,size,canvas))
            if len(rows)>cap:
                raise ValueError('한 화면에 담을 수 없는 긴 문장입니다: '+s[:35])
            if used+len(rows)>cap:
                pages.append(page)
                page=[]
                used=0
            page.append(('\r'.join(rows),round((62+step*used)*scale),size))
            used+=len(rows)
        if page:pages.append(page)
    return pages

def check(path,pages,canvas=SD):
    data=path.read_bytes()
    pos=165493 if canvas==HD else 192133
    assert struct.unpack_from('<II',data,28)==canvas
    tw,th=struct.unpack_from('<II',data,pos-12)
    left,width,gap=geometry(canvas)
    assert struct.unpack_from('<I',data,pos-4)[0]==len(pages)
    for page in pages:
        pos+=92+tw*th*2
        for j,(s,y,z) in enumerate(page):
            assert data[pos]==1
            assert struct.unpack_from('<6i',data,pos+1)==(left,y,0,-z,width,gap)
            n=struct.unpack_from('<I',data,pos+62)[0]
            pos+=66
            chars=[]
            for k in range(n):
                c,f,color=struct.unpack_from('<Hii',data,pos)
                assert (f,color)==(2*j,2*j+1)
                if k==0 and data[pos+48:pos+56]!=b'\xff'*8: raise ValueError('Expected opaque white text')
                chars.append(chr(c))
                pos+=10 if k else 111
            assert ''.join(chars)==s+'\0'
        assert data[pos]==0
        pos+=1
    assert pos+282==len(data)

def convert(src,output=None,canvas=SD):
    lines=extract(src)
    pages=paginate(lines,canvas)
    text='\n\n'.join('\n'.join(x for x,_,_ in page) for page in pages).replace('\r','\n')
    if Counter(''.join(text.split()))!=Counter(''.join(''.join(lines).split())):
        raise ValueError('표 변환 중 원문 불일치')
    folder=(output or ROOT/'output')/datetime.now().strftime('HWP_%Y%m%d_%H%M%S_%f')
    folder.mkdir(parents=True)
    path=folder/'announcements.gcg'
    make(pages,path,canvas)
    check(path,pages,canvas)
    path.with_suffix('.txt').write_text(text,'utf-8-sig')
    (folder/'source.txt').write_text('\n'.join(lines),'utf-8-sig')
    print(path,len(pages))
    return path

if __name__=='__main__':
    if len(sys.argv)>1:
        convert(Path(sys.argv[1]).resolve())
    else:
        import tkinter as tk
        from tkinter import filedialog,messagebox
        tk.Tk().withdraw()
        src=filedialog.askopenfilename(filetypes=[('한글 주보','*.hwp')])
        if src:
            try:os.startfile(convert(src).parent)
            except Exception as e:messagebox.showerror('변환 실패',str(e))

