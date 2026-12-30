from pathlib import Path
import struct,sys,editable,json
from concurrent.futures import CancelledError
from PIL import Image
ROOT=Path(__file__).resolve().parent
SD=(720,486)
HD=(1920,1080)

def build(pages,out,canvas=SD,check=lambda: None):
    W,H=canvas
    b=((ROOT/'GenCG_News.gcg') if (ROOT/'GenCG_News.gcg').exists() else ROOT.parent/'GenCG/DOCUMENTS/GenCG_News.gcg').read_bytes()
    n=len(pages)
    if len(b)!=569664 or b[217884:217924].lower()!=br'C:\Compix\GenCG\BACKGROUNDS\headline.tga'.lower():
        raise ValueError('GenCG_News.gcg template mismatch')
    template=b
    if canvas==HD:
        name='GenCG_News(hd).gcg'
        template=((ROOT/name) if (ROOT/name).exists() else ROOT.parent/'GenCG/DOCUMENTS'/name).read_bytes()
        if len(template)!=673888 or struct.unpack_from('<II',template,28)!=HD:
            raise ValueError('GenCG HD template mismatch')
    end=165493 if canvas==HD else 192133
    head=bytearray(template[:end])
    tw,th=struct.unpack_from('<II',head,end-12)
    struct.pack_into('<I',head,end-24,0)
    struct.pack_into('<I',head,end-4,n)
    with out.open('xb') as f:
        f.write(head)
        for thumb,objects in pages:
            check()
            f.write(b[217992:218084])
            if thumb.size!=(tw,th):
                raise ValueError('preview size')
            for r,g,v in struct.iter_unpack('BBB',thumb.tobytes()):
                f.write(struct.pack('<H',(r>>3)<<10|(g>>3)<<5|(v>>3)))
            f.write(editable.encode(b,objects))
        f.write(template[-282:])

def convert(src,canvas=SD,output=None,progress=None,proportional=False,render_fonts=False,cancel=None):
    from datetime import datetime
    src=Path(src).resolve(strict=True)
    if src.suffix.lower() not in ('.ppt','.pptx'):
        raise ValueError('PPT 또는 PPTX 파일을 선택하세요.')
    folder=(output or ROOT/'output')/datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    def check():
        if cancel is not None and cancel.is_set():
            raise CancelledError()
    check()
    folder.mkdir(parents=True)
    try:
        return _convert(src,canvas,folder,progress,proportional,render_fonts,check)
    except CancelledError:
        # This directory was created exclusively for the current conversion.
        for file in folder.iterdir():
            if file.suffix.lower() in ('.png','.tga','.gcg','.json') and file.is_file():
                file.unlink()
        folder.rmdir()
        raise

def _convert(src,canvas,folder,progress,proportional,render_fonts,check):
    from tempfile import TemporaryDirectory
    import win32com.client
    W,H=canvas
    display_h=540 if canvas==SD else H
    app=win32com.client.Dispatch('PowerPoint.Application')
    old=app.AutomationSecurity
    try:
        app.AutomationSecurity=3
        doc=app.Presentations.Open(str(src),True,True,False)
    finally:
        app.AutomationSecurity=old
    pages=[]
    fonts=[]
    try:
        with TemporaryDirectory() as tmp:
            png=str(Path(tmp)/'slide.png')
            for i in range(1,doc.Slides.Count+1):
                check()
                page=doc.Slides(i)
                sw,sh=doc.PageSetup.SlideWidth,doc.PageSetup.SlideHeight
                scale=min(W/sw,display_h/sh)
                w,h=round(sw*scale),round(sh*scale*H/display_h)
                if proportional:
                    w,h=W,H
                x,y=(W-w)//2,(H-h)//2
                path=folder/f'{i:04}.tga'
                tw,th=(160,90) if canvas==HD else (120,90)
                thumb=Image.new('RGB',(tw,th))
                # Preview transparent areas on black in the unsaved copy.
                page.FollowMasterBackground = False
                fill = page.Background.Fill
                fill.Solid()
                fill.Visible = True
                fill.ForeColor.RGB = 0
                fill.Transparency = 0
                page.Export(png,'PNG',640)
                with Image.open(png) as im:
                    thumb.paste(im.convert('RGB').resize((max(1,round(w*tw/W)),max(1,round(h*th/H)))),(round(x*tw/W),round(y*th/H)))
                fonts.append(dict(slide=i, shapes=[]))
                objects=editable.extract(page,path,(x,y,w/sw,h/sh),proportional,
                                         fonts[-1]['shapes'],render_fonts,check)
                # GenCG stores the frontmost object first.
                pages.append((thumb,list(reversed(objects))))
                if progress: progress(i,doc.Slides.Count)
                elif sys.stdout: print(i, '/',doc.Slides.Count,flush=True)
    finally:
        doc.Saved=True
        doc.Close()
    check()
    if not pages:
        raise ValueError('빈 프레젠테이션입니다.')
    out=folder/(src.stem+('_HD_' if canvas==HD else '_')+folder.name[9:15]+'.gcg')
    build(pages,out,canvas,check)
    verify(pages,out,canvas,check)
    check()
    out.with_suffix('.fonts.json').write_text(json.dumps(
        dict(source=src.name,render_fonts=render_fonts,slides=fonts),
        ensure_ascii=False,indent=2),encoding='utf-8')
    check()
    return out

def verify(pages,out,canvas=SD,check=lambda: None):
    W,H=canvas
    data=out.read_bytes()
    pos=165493 if canvas==HD else 192133
    if struct.unpack_from('<I',data,pos-4)[0]!=len(pages):
        raise ValueError('page count')
    if struct.unpack_from('<II',data,28)!=canvas:
        raise ValueError('canvas')
    for thumb,objects in pages:
        check()
        pos=editable.check(data,pos+92+thumb.width*thumb.height*2,objects)
    if pos+282!=len(data):
        raise ValueError('file length')

if __name__=='__main__':
    import tkinter as tk
    from tkinter import filedialog,messagebox
    canvas=HD if '--hd' in sys.argv else SD
    args=[arg for arg in sys.argv[1:] if arg!='--hd']
    if args:
        print(convert(args[0],canvas))
    else:
        tk.Tk().withdraw()
        src=filedialog.askopenfilename(filetypes=[('PowerPoint','*.ppt *.pptx')])
        if src:
            try:
                out=convert(src,canvas)
                import os
                os.startfile(out.parent)
                messagebox.showinfo('PPT → GenCG',f'{out}\nTGA 파일과 폴더 위치를 유지하세요.')
            except Exception as e:
                messagebox.showerror('변환 실패',str(e))



