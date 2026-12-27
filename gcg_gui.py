import json, tempfile
import ctypes, os, sys, queue, threading
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinterdnd2 import TkinterDnD, DND_FILES

VERSION = '1.1'

SETTINGS = Path(os.environ.get('LOCALAPPDATA') or Path.home()) / 'ppt2gcg' / 'ppt.json'

def load_options():
    try:
        options = json.loads(SETTINGS.read_text(encoding='utf-8'))
        return options if isinstance(options, dict) else {}
    except (OSError, ValueError):
        return {}

def usable_folder(path):
    try:
        if not path.is_absolute() or not path.is_dir():
            return False
        # Each conversion needs a new subfolder and writable files inside it.
        with tempfile.TemporaryDirectory(dir=path) as probe:
            (Path(probe) / 'test').touch()
        return True
    except (OSError, ValueError):
        return False

class Converter:
    def __init__(self,root,ppt):
        self.root,self.ppt=root,ppt
        self.busy=False
        self.events=queue.Queue()
        self.dest=None
        self.result=None
        self.formats=('.ppt','.pptx') if ppt else ('.hwp',)
        self.name='PowerPoint' if ppt else '한글 주보'
        accent='#AE4221' if ppt else '#16629C'
        root.title(self.name+' → GenCG')
        root.configure(bg='#F3F6FA')
        root.resizable(False,False)
        root.option_add('*Font',('맑은 고딕',10))
        menu=tk.Menu(root)
        file=tk.Menu(menu,tearoff=False)
        file.add_command(label='열기...',accelerator='Ctrl+O',command=self.choose)
        file.add_command(label='저장 폴더 선택...',command=self.folder)
        file.add_command(label='원본 옆에 저장',command=lambda:self.folder(True))
        file.add_separator()
        file.add_command(label='종료',command=self.close)
        menu.add_cascade(label='파일',menu=file)
        help_menu=tk.Menu(menu,tearoff=False)
        help_menu.add_command(label='About',command=self.about)
        menu.add_cascade(label='도움말',menu=help_menu)
        root.config(menu=menu)
        root.bind('<Control-o>',lambda e:self.choose())
        root.protocol('WM_DELETE_WINDOW',self.close)
        def label(parent,text,sz=10,color='#40546C',bold=False):
            return tk.Label(parent,text=text,bg=parent['bg'],fg=color,font=('맑은 고딕',sz,'bold' if bold else 'normal'))
        def button(parent,text,fn,primary=False):
            return tk.Button(parent,text=text,command=fn,bg=accent if primary else '#E1EAF3',fg='white' if primary else '#163553',relief='flat',cursor='hand2',padx=18,pady=6)
        body=tk.Frame(root,bg=root['bg'])
        body.pack(padx=26,pady=22,fill='both')
        label(body,self.name+' → GenCG',18,'#132B48',True).pack(anchor='w')
        label(body,'PowerPoint 설치 필요  ·  생성된 TGA 파일은 같은 위치에 유지하세요.' if ppt else '성안주보 양식  ·  알려드리는 말씀부터 섬기는 분들 직전까지 변환합니다.').pack(anchor='w',pady=(4,16))
        drop=tk.Frame(body,bg='white',highlightbackground=accent,highlightthickness=2)
        drop.pack(fill='x')
        label(drop,'파일을 여기에 끌어 놓으세요',14,accent,True).pack(pady=(23,4))
        label(drop,('PPT  /  PPTX' if ppt else 'HWP')+'   ·   선택하면 바로 변환합니다').pack()
        self.open=button(drop,'파일 열기',self.choose,True)
        self.open.pack(pady=(12,22))
        root.drop_target_register(DND_FILES)
        root.dnd_bind('<<Drop>>',lambda e:self.start(root.tk.splitlist(e.data)))
        self.proportional=tk.BooleanVar(value=ppt)
        self.hd=tk.BooleanVar(value=True)
        self.render_fonts=tk.BooleanVar(value=False)
        if ppt:
            options=load_options()
            for key,var in self.option_vars().items():
                if isinstance(options.get(key),bool):
                    var.set(options[key])
            scale=tk.Checkbutton(body,text='화면 비율에 맞춰 글자 크기 조정 (해제 시 PPT 포인트 유지)',variable=self.proportional,bg=body['bg'])
            scale.pack(anchor='w')
            if self.render_fonts.get():
                scale.config(state='disabled')
            tk.Checkbutton(body,text='원본 글꼴 모양 유지 (TGA 이미지로 변환, 글자 편집 불가)',
                           variable=self.render_fonts,bg=body['bg'],
                           command=lambda:scale.config(state='disabled' if self.render_fonts.get() else 'normal')).pack(anchor='w')
            label(body,'원본 글꼴 정보는 GCG 옆에 .fonts.json 파일로 저장합니다.',9).pack(anchor='w')
        else:
            label(body,'문장별 흰색 텍스트 개체   ·   투명 배경').pack(anchor='w',pady=(14,0))
        row=tk.Frame(body,bg=body['bg'])
        row.pack(fill='x',pady=(12,0))
        for val,title in [(True,'Full HD  1920 × 1080 (기본)'),(False,'NTSC  720 × 486 (SD)')]:
            tk.Radiobutton(row,text=title,variable=self.hd,value=val,bg=row['bg'],fg='#163553').pack(side='left',padx=5)
        self.where=label(body,'저장 위치   원본 옆 GCG_output 폴더')
        self.where.configure(width=60,anchor='w')
        self.where.pack(fill='x',pady=(16,6))
        self.bar=ttk.Progressbar(body)
        self.bar.pack(fill='x')
        self.status=label(body,'변환할 파일을 선택하세요.',10,'#163553',True)
        self.status.configure(width=60,anchor='w')
        self.status.pack(fill='x',pady=9)
        from PIL import Image, ImageTk
        footer=tk.Frame(body,bg=body['bg'])
        footer.pack(side='bottom',fill='x',pady=(18,0))
        ttk.Separator(footer).pack(fill='x')
        with Image.open(Path(__file__).with_name('seongan_logo.png')) as logo:
            logo.thumbnail((root.winfo_pixels('240p'),root.winfo_pixels('40p')),Image.Resampling.LANCZOS)
            self.logo=ImageTk.PhotoImage(logo)
        tk.Label(footer,image=self.logo,bg=footer['bg'],bd=0).pack(pady=(14,6))
        label(footer,'Copyright (C) 2026 성안교회방송부',9).pack()
        self.change=button(body,'저장 위치 변경',self.folder)
        self.change.pack(side='left')
        self.show=button(body,'결과 폴더 열기',lambda:os.startfile(self.result),True)
        self.show.pack(side='right')
        self.show.configure(state='disabled')
        if ppt:
            saved=options.get('dest')
            if isinstance(saved,str) and saved:
                self.set_folder(Path(saved))
            for var in self.option_vars().values():
                var.trace_add('write',self.save_options)
        root.after(100,self.poll)

    def option_vars(self):
        return dict(hd=self.hd,proportional=self.proportional,render_fonts=self.render_fonts)

    def save_options(self,*_):
        options={key:var.get() for key,var in self.option_vars().items()}
        options['dest']=str(self.dest) if self.dest else None
        try:
            SETTINGS.parent.mkdir(parents=True,exist_ok=True)
            with tempfile.NamedTemporaryFile('w',dir=SETTINGS.parent,encoding='utf-8',delete=False) as f:
                json.dump(options,f,ensure_ascii=False,indent=2)
            Path(f.name).replace(SETTINGS)
        except OSError:
            self.status.config(text='설정을 저장하지 못했습니다. 설정 폴더 권한을 확인하세요.')

    def about(self):
        messagebox.showinfo('About', f'{self.name} → GenCG\n버전 {VERSION}\n\nCopyright (C) 2026 성안교회방송부', parent=self.root)

    def folder(self,reset=False):
        if self.busy:return
        d=None if reset else filedialog.askdirectory()
        if not d and not reset:return
        self.set_folder(Path(d) if d else None)

    def set_folder(self,path):
        if self.ppt and path and not usable_folder(path):
            path=None
            self.status.config(text='저장 폴더를 사용할 수 없어 기본 위치로 변경했습니다.')
        self.dest=path
        self.where.config(text='저장 위치   '+(str(self.dest)[-44:] if self.dest else '원본 옆 GCG_output 폴더'))
        if self.ppt:
            self.save_options()

    def choose(self):
        if not self.busy:
            self.start(filedialog.askopenfilenames(filetypes=[(self.name,' '.join('*'+x for x in self.formats))]))

    def start(self,files):
        if self.busy or not files:return
        paths=[Path(x).resolve() for x in files]
        if any(not x.is_file() or x.suffix.lower() not in self.formats for x in paths):
            messagebox.showerror('파일 형식 확인','지원 파일  '+' / '.join(self.formats))
            return
        if self.ppt and self.dest and not usable_folder(self.dest):
            self.set_folder(None)
        self.busy=True
        self.result=None
        for b in [self.show,self.open,self.change]:b.config(state='disabled')
        self.bar.config(mode='indeterminate')
        self.bar.start()
        threading.Thread(target=self.work,args=(paths,self.hd.get(),self.proportional.get(),self.render_fonts.get()),daemon=True).start()

    def work(self,paths,hd,proportional,render_fonts):
        errors=[]
        last=None
        for i,src in enumerate(paths,1):
            title=f'{i}/{len(paths)}   {src.name[:30]}'
            self.events.put(('status',title+'   변환 중'))
            try:
                dest=self.dest or src.parent/'GCG_output'
                if self.ppt:
                    import pythoncom,convert
                    pythoncom.CoInitialize()
                    try:
                        last=convert.convert(src,convert.HD if hd else convert.SD,dest,
                            lambda a,b:self.events.put(('status',title+f'   {a}/{b}장')),proportional or render_fonts,render_fonts)
                    finally:pythoncom.CoUninitialize()
                else:
                    import notices
                    last=notices.convert(src,dest,notices.HD if hd else notices.SD)
            except Exception as e:
                errors.append(src.name+'\n'+str(e))
        self.events.put(('done',(last,errors,len(paths))))

    def poll(self):
        while not self.events.empty():
            kind,value=self.events.get()
            if kind=='status':
                self.status.config(text=value)
                continue
            last,errors,total=value
            self.busy=False
            self.bar.stop()
            self.bar.config(mode='determinate',value=100*(total-len(errors))/total)
            self.open.config(state='normal')
            self.change.config(state='normal')
            self.status.config(text=f'변환 완료  {total-len(errors)}/{total}개   '+(last.name[:32] if last else ''))
            if last:
                self.result=last.parent if total==1 else last.parent.parent
                self.show.config(state='normal')
            if errors:messagebox.showerror('변환 실패','\n\n'.join(errors[:5]))
        self.root.after(100,self.poll)

    def close(self):
        if self.busy:messagebox.showinfo('변환 중','변환 완료 후 종료해 주세요.')
        else:self.root.destroy()

def main(ppt):
    ctypes.windll.user32.SetProcessDPIAware()
    root=TkinterDnD.Tk()
    app=Converter(root,ppt)
    if len(sys.argv)>1:root.after(200,lambda:app.start(sys.argv[1:]))
    root.mainloop()

