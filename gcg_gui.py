from concurrent.futures import CancelledError
import json, tempfile, re
import ctypes, os, sys, queue, threading
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, colorchooser
from tkinterdnd2 import TkinterDnD, DND_FILES

VERSION = '1.2'
COPYRIGHT = 'Copyright (C) 2026 성안교회방송부'

SETTINGS = Path(os.environ.get('LOCALAPPDATA') or Path.home()) / 'ppt2gcg' / 'ppt.json'

def load_options(path=None):
    try:
        options = json.loads((path or SETTINGS).read_text(encoding='utf-8'))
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
    def __init__(self,root,ppt,*,ppt_export=None,subtitle=False,lyrics=False):
        self.lyrics=lyrics
        self.subtitle=subtitle
        self.ppt_export=ppt_export
        self.settings=SETTINGS.with_name('txt2ppt.json' if subtitle else 'hwp2ppt.json') if ppt_export else SETTINGS
        self.default_folder='원본 파일과 같은 폴더' if ppt_export else '원본 옆 GCG_output 폴더'
        self.root,self.ppt=root,ppt
        self.cancel_event=threading.Event()
        self.busy=False
        self.events=queue.Queue()
        self.dest=None
        self.result=None
        self.formats=('.txt',) if subtitle else ('.ppt','.pptx') if ppt else ('.hwp','.hwpx') if ppt_export else ('.hwp',)
        self.name='TXT' if subtitle else 'PowerPoint' if ppt else '한글 주보'
        accent='#AE4221' if ppt else '#16629C'
        self.caption='TXT → 자막 PPT' if subtitle else self.name+(' → 광고 PPT' if ppt_export else ' → GenCG')
        if lyrics:
            self.settings=SETTINGS.with_name('score2txt.json')
            self.default_folder='원본 파일과 같은 폴더'
            self.formats=('.png','.jpg','.jpeg','.bmp','.webp','.pdf')
            self.name='악보 이미지 및 PDF'
            self.caption='악보 → 가사 TXT'
        def label(parent,text,sz=10,color='#40546C',bold=False):
            return tk.Label(parent,text=text,bg=parent['bg'],fg=color,font=('맑은 고딕',sz,'bold' if bold else 'normal'))
        def button(parent,text,fn,primary=False):
            return tk.Button(parent,text=text,command=fn,bg=accent if primary else '#E1EAF3',fg='white' if primary else '#163553',relief='flat',cursor='hand2',padx=18,pady=6)
        body=tk.Frame(root,bg=root['bg'])
        body.pack(padx=26,pady=22,fill='both')
        label(body,self.caption,18,'#132B48',True).pack(anchor='w')
        if lyrics:
            label(body,'PDF는 모든 페이지를 TXT 하나에 저장하고 페이지 사이에 빈 두 줄을 넣습니다.').pack(anchor='w',pady=(4,16))
        elif subtitle:
            label(body,'두 줄씩 묶거나 빈 줄로 문단을 나누어 화면 아래에 배치합니다.').pack(anchor='w',pady=(4,16))
        else:
            label(body,'PowerPoint 설치 필요  ·  생성된 TGA 파일은 같은 위치에 유지하세요.' if ppt else '성안주보 양식  ·  알려드리는 말씀부터 섬기는 분들 직전까지 변환합니다.').pack(anchor='w',pady=(4,16))
        drop=tk.Frame(body,bg='white',highlightbackground=accent,highlightthickness=2)
        drop.pack(fill='x')
        label(drop,'파일을 여기에 끌어 놓으세요',14,accent,True).pack(pady=(23,4))
        label(drop,'  /  '.join(x[1:].upper() for x in self.formats)+'   ·   선택하면 바로 변환합니다').pack()
        if subtitle:
            actions=tk.Frame(drop,bg='white')
            actions.pack(pady=(12,22))
            self.open=button(actions,'파일 열기',self.choose,True)
            self.open.pack(side='left')
            self.editor=None
            button(actions,'텍스트창',self.open_editor).pack(side='left',padx=(10,0))
        else:
            self.open=button(drop,'파일 열기',self.choose,True)
            self.open.pack(pady=(12,22))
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
        elif ppt_export:
            from hwp2ppt import BACKGROUND_COLORS, DEFAULT_BACKGROUND
            self.template=None
            row=tk.Frame(body,bg=body['bg'])
            row.pack(fill='x',pady=(10,0))
            label(row,'배경색').pack(side='left',padx=(0,8))
            self.background=ttk.Combobox(row,state='readonly',width=13,values=tuple(BACKGROUND_COLORS))
            self.background.set(DEFAULT_BACKGROUND)
            self.background.pack(side='left')
            self.background.bind('<<ComboboxSelected>>',self.save_options)
            self.use_template=tk.BooleanVar(value=False)
            self.template_check=tk.Checkbutton(row,text='템플릿 적용',variable=self.use_template,
                                               command=self.toggle_template,bg=row['bg'])
            self.template_check.pack(side='left',padx=10)
            row=tk.Frame(body,bg=body['bg'])
            row.pack(fill='x',pady=(12,0))
            self.pick=button(row,'PPT 템플릿 선택',self.choose_template)
            self.pick.pack(side='left')
            self.clear=button(row,'선택 해제',lambda:self.set_template(None))
            self.clear.pack(side='right')
            self.template_label=label(row,'',9)
            self.template_label.pack(side='left',padx=8)
            self.option_widgets=[]
            if subtitle:
                label(body,'빈줄로 구분할 때 [제목]으로 시작하는 문단은 두 번째 슬라이드를 사용합니다.',9).pack(anchor='w',pady=(5,0))
                row=tk.Frame(body,bg=body['bg'])
                row.pack(fill='x',pady=(10,0))
                label(row,'생성 옵션').pack(side='left',padx=(0,10))
                self.mode=tk.StringVar(value='pairs')
                for value,title in [('pairs','두줄씩 아래배치'),('paragraphs','빈줄로 구분')]:
                    radio=tk.Radiobutton(row,text=title,variable=self.mode,value=value,
                                         bg=row['bg'],command=self.save_options)
                    radio.pack(side='left',padx=5)
                    self.option_widgets.append(radio)
                row=tk.Frame(body,bg=body['bg'])
                row.pack(fill='x',pady=(6,0))
                self.left_margin=tk.StringVar(value='1')
                self.right_margin=tk.StringVar(value='1')
                for title,var in [('왼쪽 여백',self.left_margin),('오른쪽 여백',self.right_margin)]:
                    label(row,title).pack(side='left',padx=(0,6))
                    margin=ttk.Spinbox(row,from_=0,to=98,width=6,textvariable=var)
                    margin.pack(side='left')
                    label(row,'%').pack(side='left',padx=(3,18))
                    self.option_widgets.append(margin)
                label(row,'템플릿 미사용 시 좌우 한 글자 추가',9).pack(side='left')
                row=tk.Frame(body,bg=body['bg'])
                row.pack(fill='x',pady=(6,0))
                self.title_size=tk.StringVar(value='38')
                self.caption_size=tk.StringVar(value='33')
                for title,var in [('제목폰트크기',self.title_size),('자막폰트크기',self.caption_size)]:
                    label(row,title).pack(side='left',padx=(0,6))
                    size=ttk.Spinbox(row,from_=1,to=400,width=5,textvariable=var)
                    size.pack(side='left')
                    label(row,'pt').pack(side='left',padx=(3,12))
                    self.option_widgets.append(size)
                self.template_override=tk.BooleanVar(value=False)
                override=tk.Checkbutton(row,text='템플릿 Override',variable=self.template_override,
                                        bg=row['bg'],command=self.toggle_template)
                override.pack(side='left')
                self.option_widgets.append(override)
            else:
                label(body,'템플릿이 여러 장이면 섹션별로 순환합니다.',9).pack(anchor='w',pady=(5,0))
            row=tk.Frame(body,bg=body['bg'])
            row.pack(fill='x',pady=(10,0))
            self.color_labels={'text_color':'글자색'}
            if not subtitle:
                self.color_labels['shadow_color']='그림자 색'
            self.color_labels['outline_color']='외곽선 색'
            self.colors={}
            self.swatches={}
            for key,title in self.color_labels.items():
                self.colors[key]='#FFFFFF' if key=='text_color' else '#000000'
                if not subtitle and key=='outline_color':
                    self.outline=tk.BooleanVar(value=False)
                    check=tk.Checkbutton(row,text=title,variable=self.outline,bg=row['bg'],
                                         command=self.save_options)
                    check.pack(side='left',padx=(0,5))
                    self.option_widgets.append(check)
                else:
                    label(row,title).pack(side='left',padx=(0,5))
                swatch=tk.Button(row,width=9,relief='solid',bd=1,cursor='hand2',
                                 command=lambda k=key:self.choose_color(k))
                swatch.pack(side='left',padx=(0,14))
                self.swatches[key]=swatch
                self.option_widgets.append(swatch)
            self.bold=tk.BooleanVar(value=subtitle)
            bold=tk.Checkbutton(row,text='굵게',variable=self.bold,bg=row['bg'],
                                command=self.save_options)
            bold.pack(side='left',padx=(0,10))
            self.option_widgets.append(bold)
            self.set_template(None,save=False)
            if not subtitle:
                label(row,'그림자').pack(side='left',padx=(0,5))
                self.shadow_mode=ttk.Combobox(row,state='readonly',width=13,
                                             values=('템플릿 사용 시','항상 켜기','끄기'))
                self.shadow_mode.pack(side='left')
                self.shadow_mode.bind('<<ComboboxSelected>>',self.save_options)
        elif lyrics:
            row=tk.Frame(body,bg=body['bg'])
            row.pack(fill='x',pady=(14,4))
            label(row,'문자 인식 엔진',bold=True).pack(side='left',padx=(0,10))
            self.engine=ttk.Combobox(row,state='readonly',width=16,values=('Windows OCR','PaddleOCR'))
            self.engine.pack(side='left')
            self.engine.bind('<<ComboboxSelected>>',self.select_engine)
            label(body,'Windows OCR은 한국어 OCR 기능이 필요합니다. PaddleOCR은 처음 선택할 때 약 13.5MB를 받습니다.',9).pack(anchor='w')
            label(body,'선명하고 수평인 악보를 사용하세요. 인식 후 가사와 띄어쓰기를 확인하세요.').pack(anchor='w')
        else:
            label(body,'문장별 흰색 텍스트 개체   ·   투명 배경').pack(anchor='w',pady=(14,0))
        if not ppt_export and not lyrics:
            row=tk.Frame(body,bg=body['bg'])
            row.pack(fill='x',pady=(12,0))
            for val,title in [(True,'Full HD  1920 × 1080 (기본)'),(False,'NTSC  720 × 486 (SD)')]:
                tk.Radiobutton(row,text=title,variable=self.hd,value=val,bg=row['bg'],fg='#163553').pack(side='left',padx=5)
        self.where=label(body,'저장 위치   '+self.default_folder)
        self.where.configure(width=60,anchor='w')
        self.where.pack(fill='x',pady=(16,6))
        self.bar=ttk.Progressbar(body)
        self.bar.pack(fill='x')
        self.status=label(body,'변환할 파일을 선택하세요.',10,'#163553',True)
        self.status.configure(width=60,anchor='w')
        self.status.pack(fill='x',pady=9)
        self.change=button(body,'저장 위치 변경',self.folder)
        self.change.pack(side='left')
        self.show=button(body,'결과 폴더 열기',lambda:os.startfile(self.result),True)
        self.show.pack(side='right')
        self.show.configure(state='disabled')
        if ppt:
            self.cancel_button=button(body,'변환 취소',self.cancel)
            self.cancel_button.pack(side='left',padx=10)
            self.cancel_button.config(state='disabled')
            saved=options.get('dest')
            if isinstance(saved,str) and saved:
                self.set_folder(Path(saved))
            for var in self.option_vars().values():
                var.trace_add('write',self.save_options)
        elif ppt_export:
            options=load_options(self.settings)
            if options.get('background') in tuple(BACKGROUND_COLORS):
                self.background.set(options['background'])
            if subtitle:
                if options.get('mode')=='paragraphs':
                    self.mode.set('paragraphs')
                self.template_override.set(options.get('template_override') is True)
                self.bold.set(options.get('bold',True) is True)
                for key,var in [('title_size',self.title_size),('caption_size',self.caption_size)]:
                    saved=options.get(key)
                    if type(saved) in (int,float) and 1 <= saved <= 400:
                        var.set(f'{saved:g}')
                    var.trace_add('write',self.save_options)
                for key,var in [('left_margin',self.left_margin),('right_margin',self.right_margin)]:
                    saved=options.get(key,1)
                    if type(saved) in (int,float) and 0 <= saved <= 98:
                        var.set(f'{saved:g}')
                    var.trace_add('write',self.save_options)
            for key in self.colors:
                color=options.get(key)
                if isinstance(color,str) and re.fullmatch('#[0-9a-fA-F]{6}',color):
                    self.colors[key]=color.upper()
                self.paint_color(key)
            if not subtitle:
                self.bold.set(options.get('bold') is True)
                self.outline.set(options.get('outline') is True)
                enabled=options.get('shadow')
                self.shadow_mode.current(1 if enabled is True else 2 if enabled is False else 0)
            folder=options.get('dest')
            template=options.get('template')
            if isinstance(folder,str) and folder:
                self.set_folder(Path(folder),save=False)
            if isinstance(template,str) and template:
                self.use_template.set(options.get('use_template') is not False)
                self.set_template(Path(template),save=False)
        elif lyrics:
            options=load_options(self.settings)
            self.engine.current(1 if options.get('engine')=='PaddleOCR' else 0)
            saved=options.get('dest')
            if isinstance(saved,str) and saved:
                self.set_folder(Path(saved),save=False)
        root.after(100,self.poll)

    def option_vars(self):
        return dict(hd=self.hd,proportional=self.proportional,render_fonts=self.render_fonts)

    def paint_color(self,key):
        color=self.colors[key]
        r,g,b=bytes.fromhex(color[1:])
        fg='black' if 299*r+587*g+114*b>140000 else 'white'
        self.swatches[key].config(text=color,bg=color,fg=fg,activebackground=color,activeforeground=fg)

    def choose_color(self,key):
        title=self.color_labels[key]+' 선택'
        _,color=colorchooser.askcolor(color=self.colors[key],title=title,parent=self.root)
        if color:
            self.colors[key]=color.upper()
            self.paint_color(key)
            self.save_options()

    def text_style(self):
        if self.subtitle:
            from txt2ppt import validate_margins
            try:
                left=float(self.left_margin.get())
                right=float(self.right_margin.get())
                validate_margins(left,right)
            except ValueError:
                raise ValueError('좌우 여백은 각각 0~98%로 입력하고 합계는 100% 미만으로 설정하세요.') from None
            try:
                title=float(self.title_size.get())
                caption=float(self.caption_size.get())
            except ValueError:
                raise ValueError('폰트 크기는 숫자로 입력하세요.') from None
            if not (1 <= title <= 400 and 1 <= caption <= 400):
                raise ValueError('폰트 크기는 1~400pt로 입력하세요.')
            return dict(self.colors,background=self.background.get(),mode=self.mode.get(),
                        left_margin=left,right_margin=right,title_size=title,caption_size=caption,
                        template_override=self.template_override.get(),bold=self.bold.get())
        return dict(self.colors,background=self.background.get(),outline=self.outline.get(),bold=self.bold.get(),
                    shadow=(None,True,False)[self.shadow_mode.current()])

    def save_options(self,*_):
        if self.ppt_export:
            try:
                options=dict(self.text_style(),template=str(self.template) if self.template else None,
                             use_template=self.use_template.get())
            except ValueError:
                return  # Allow incomplete numbers while editing the margin.
        elif self.lyrics:
            options=dict(engine=self.engine.get())
        else:
            options={key:var.get() for key,var in self.option_vars().items()}
        options['dest']=str(self.dest) if self.dest else None
        try:
            self.settings.parent.mkdir(parents=True,exist_ok=True)
            with tempfile.NamedTemporaryFile('w',dir=self.settings.parent,encoding='utf-8',delete=False) as f:
                json.dump(options,f,ensure_ascii=False,indent=2)
            Path(f.name).replace(self.settings)
        except OSError:
            self.status.config(text='설정을 저장하지 못했습니다. 설정 폴더 권한을 확인하세요.')

    def open_editor(self):
        from subtitle_editor import SubtitleEditor
        if self.editor is None or not self.editor.winfo_exists():
            self.editor=SubtitleEditor(self.root.winfo_toplevel(), self.generate_subtitles,
                                       lambda: self.generate_subtitles(gcg=True))
        else:
            self.editor.deiconify()
            self.editor.lift()
            self.editor.refresh()
            self.editor.text.focus_set()
        self.update_generation_buttons()

    def update_generation_buttons(self):
        if self.subtitle and self.editor is not None and self.editor.winfo_exists():
            self.editor.set_generating(self.busy)

    def generate_subtitles(self, *, gcg=False):
        if self.busy:
            messagebox.showinfo('자막 PPT', '이미 변환 중입니다.', parent=self.editor)
        elif not self.editor.path or not self.editor.text.get('1.0', 'end-1c').strip():
            messagebox.showinfo('자막 PPT', '자막을 입력하거나 파일을 선택하세요.', parent=self.editor)
        elif self.editor.save():
            self.start([self.editor.path], gcg=gcg)

    def about(self):
        messagebox.showinfo('About', f'{self.caption}\n버전 {VERSION}\n\n{COPYRIGHT}', parent=self.root)

    def folder(self,reset=False):
        if self.busy:return
        d=None if reset else filedialog.askdirectory()
        if not d and not reset:return
        self.set_folder(Path(d) if d else None)

    def set_folder(self,path,*,save=True):
        if (self.ppt or self.ppt_export or self.lyrics) and path and not usable_folder(path):
            path=None
            self.status.config(text='저장 폴더를 사용할 수 없어 기본 위치로 변경했습니다.')
        self.dest=path
        self.where.config(text='저장 위치   '+(str(self.dest)[-44:] if self.dest else self.default_folder))
        if save and (self.ppt or self.ppt_export or self.lyrics):
            self.save_options()

    def choose_template(self):
        path=filedialog.askopenfilename(title='자막 템플릿 선택' if self.subtitle else '광고 배경으로 사용할 PowerPoint 선택',
                                        filetypes=[('PowerPoint','*.pptx *.ppt')])
        if path:
            self.set_template(Path(path))

    def toggle_template(self):
        self.update_template_controls()
        self.save_options()

    def update_template_controls(self):
        self.background.config(state='disabled' if self.use_template.get() else 'readonly')
        if self.subtitle:
            use_template_colors=self.use_template.get() and not self.template_override.get()
            for swatch in self.swatches.values():
                swatch.config(state='disabled' if use_template_colors else 'normal')
        state='normal' if self.template else 'disabled'
        self.template_check.config(state=state)
        self.clear.config(state=state)

    def set_template(self,path,*,save=True):
        if path:
            try:
                valid=path.is_absolute() and path.suffix.lower() in ('.ppt','.pptx') and path.is_file()
            except (OSError,ValueError):
                valid=False
            if not valid:
                self.status.config(text='템플릿을 찾을 수 없어 선택한 배경색을 사용합니다.')
                path=None
        self.template=path
        if save or not path:
            self.use_template.set(bool(path))
        self.update_template_controls()
        name=path.name if path else '템플릿 없음 (16:9)'
        self.template_label.config(text=name if len(name)<=25 else name[:15]+'…'+name[-9:])

        if save:
            self.save_options()

    def choose(self):
        if not self.busy:
            self.start(filedialog.askopenfilenames(filetypes=[(self.name,' '.join('*'+x for x in self.formats))]))

    def cancel(self):
        if self.ppt and self.busy:
            self.cancel_event.set()
            self.cancel_button.config(state='disabled')
            self.status.config(text='변환 취소 중… 현재 작업이 끝나면 중단합니다.')

    def select_engine(self,event):
        self.save_options()
        if self.engine.get()=='PaddleOCR':
            self.busy=True
            self.engine.config(state='disabled')
            self.open.config(state='disabled')
            self.status.config(text='PaddleOCR 모델 확인 중')
            self.bar.start()
            threading.Thread(target=self.prepare_model,daemon=True).start()
        else:
            self.status.config(text='변환할 파일을 선택하세요.')

    def prepare_model(self):
        try:
            self.get_reader()
        except Exception as exc:
            self.events.put(('prepared',str(exc)))
        else:
            self.events.put(('prepared',None))

    def get_reader(self):
        import paddle_reader
        return paddle_reader.prepare(lambda msg:self.events.put(('status',msg)))

    def start(self,files,*,gcg=False):
        if self.busy or not files:return
        paths=[Path(x).resolve() for x in files]
        if any(not x.is_file() or x.suffix.lower() not in self.formats for x in paths):
            messagebox.showerror('파일 형식 확인','지원 파일  '+' / '.join(self.formats))
            return
        if (self.ppt or self.ppt_export or self.lyrics) and self.dest and not usable_folder(self.dest):
            self.set_folder(None)
        if self.ppt_export:
            try:
                self.export_style=self.text_style()
                self.export_style['template']=self.template if self.use_template.get() else None
            except ValueError as error:
                messagebox.showerror('자막 설정',str(error))
                return
            if not self.subtitle:
                self.shadow_mode.config(state='disabled')
            for widget in self.option_widgets:
                widget.config(state='disabled')
            self.background.config(state='disabled')
            self.pick.config(state='disabled')
            self.clear.config(state='disabled')
            self.template_check.config(state='disabled')
        if self.lyrics:
            self.use_paddle=self.engine.get()=='PaddleOCR'
            self.engine.config(state='disabled')
        self.cancel_event.clear()
        if self.ppt:
            self.cancel_button.config(state='normal')
        self.busy=True
        self.update_generation_buttons()
        self.result=None
        for b in [self.show,self.open,self.change]:b.config(state='disabled')
        self.bar.config(mode='indeterminate')
        self.bar.start()
        settings=self.gcg_settings if gcg else self
        threading.Thread(target=self.work,args=(paths,settings.hd.get(),settings.proportional.get(),
                                                settings.render_fonts.get(),gcg),daemon=True).start()

    def work(self,paths,hd,proportional,render_fonts,gcg):
        errors=[]
        last=None
        completed=0
        reader=None
        if self.lyrics and self.use_paddle:
            try:
                reader=self.get_reader()
            except Exception as exc:
                self.events.put(('done',(None,[str(exc)],len(paths),0)))
                return
        for i,src in enumerate(paths,1):
            if self.cancel_event.is_set():
                break
            title=f'{i}/{len(paths)}   {src.name[:30]}'
            self.events.put(('status',title+'   변환 중'))
            try:
                if self.lyrics:
                    from score2txt import convert as extract_lyrics
                    last=extract_lyrics(src,folder=self.dest,reader=reader,
                        progress=lambda n,total:self.events.put(('status',title+f'   {n}/{total}페이지 인식 중')))
                    self.events.put(('editor',last))
                    completed+=1
                    continue
                if self.ppt_export and not gcg:
                    last, _ = self.ppt_export(src, folder=self.dest, **self.export_style)
                    completed+=1
                    continue
                dest=self.dest or src.parent/'GCG_output'
                if self.ppt or gcg:
                    import pythoncom,convert
                    def export_gcg(presentation, folder):
                        pythoncom.CoInitialize()
                        try:
                            return convert.convert(presentation,convert.HD if hd else convert.SD,folder,
                                lambda a,b:self.events.put(('status',title+f'   {a}/{b}장')),
                                proportional or render_fonts,render_fonts,cancel=self.cancel_event)
                        finally:
                            pythoncom.CoUninitialize()
                    if gcg:
                        with tempfile.TemporaryDirectory() as tmp:
                            presentation,_=self.ppt_export(src,folder=tmp,**self.export_style)
                            last=export_gcg(presentation,self.dest or src.parent)
                    else:
                        last=export_gcg(src,dest)
                else:
                    import notices
                    last=notices.convert(src,dest,notices.HD if hd else notices.SD)
            except CancelledError:
                break
            except Exception as e:
                errors.append(src.name+'\n'+str(e))
            else:
                completed+=1
        self.events.put(('done',(last,errors,len(paths),completed)))

    def poll(self):
        while not self.events.empty():
            kind,value=self.events.get()
            if kind=='prepared':
                self.busy=False
                self.bar.stop()
                self.open.config(state='normal')
                self.engine.config(state='readonly')
                if value:
                    self.status.config(text='모델 준비 실패 · 파일을 열면 다시 시도합니다.')
                    messagebox.showerror('PaddleOCR 준비 실패',value)
                else:
                    self.status.config(text='PaddleOCR 준비 완료 · 악보 이미지 또는 PDF를 선택하세요.')
                continue
            if kind=='editor':
                try:
                    os.startfile(str(value))
                except OSError as error:
                    messagebox.showwarning('편집기 열기 실패',f'TXT는 저장되었습니다.\n{value}\n{error}')
                continue
            if kind=='status':
                if not self.cancel_event.is_set():
                    self.status.config(text=value)
                continue
            last,errors,total,completed=value
            cancelled=completed+len(errors)<total and self.cancel_event.is_set()
            if self.lyrics:
                self.engine.config(state="readonly")
            if self.ppt:
                self.cancel_button.config(state='disabled')
            self.busy=False
            self.update_generation_buttons()
            self.bar.stop()
            self.bar.config(mode='determinate',value=100*completed/total)
            self.open.config(state='normal')
            if self.ppt_export:
                if not self.subtitle:
                    self.shadow_mode.config(state='readonly')
                for widget in self.option_widgets:
                    widget.config(state='normal')
                self.pick.config(state='normal')
                self.set_template(self.template,save=False)
            self.change.config(state='normal')
            if errors and not completed:
                self.status.config(text='변환 실패 · 오류 내용을 확인하세요.')
            elif cancelled:
                self.status.config(text=f'변환 취소됨   {completed}/{total}개 완료')
            else:
                self.status.config(text=f'변환 완료  {completed}/{total}개   '+(last.name[:32] if last else ''))
            if last:
                self.result=last.parent if total==1 or self.ppt_export or self.lyrics else last.parent.parent
                self.show.config(state='normal')
            if errors:messagebox.showerror('변환 실패','\n\n'.join(errors[:5]))
        self.root.after(100,self.poll)


class ConverterWindow:
    def __init__(self, root, ppt=None, *, bulletin_export=None):
        self.root=root
        root.configure(bg='#F3F6FA')
        root.resizable(False,False)
        root.option_add('*Font',('맑은 고딕',10))
        self.tabs=None
        if ppt is None:
            root.title('GenCgTools')
            ttk.Style(root).configure('Tools.TNotebook.Tab',padding=(16,6),font=('맑은 고딕',10,'bold'))
            self.tabs=ttk.Notebook(root,style='Tools.TNotebook')
            self.tabs.pack(fill='both',expand=True)
            self.apps=[]
            from txt2ppt import convert as subtitle_export
            for options in [dict(ppt=True), dict(ppt=False,ppt_export=bulletin_export),
                            dict(ppt=False,ppt_export=subtitle_export,subtitle=True),
                            dict(ppt=False,lyrics=True)]:
                page=tk.Frame(self.tabs,bg=root['bg'])
                app=Converter(page,**options)
                self.tabs.add(page,text=app.caption)
                self.apps.append(app)
                if app.subtitle:
                    app.gcg_settings=self.apps[0]
            from bible_tab import BibleTab
            self.bible = BibleTab(self.tabs)
            self.tabs.add(self.bible, text='성경')
        else:
            self.apps=[Converter(root,ppt,ppt_export=bulletin_export)]
            root.title(self.active().caption)
        self.build_footer(root)
        menu=tk.Menu(root)
        file=tk.Menu(menu,tearoff=False)
        file.add_command(label='열기...',accelerator='Ctrl+O',command=lambda:self.active() and self.active().choose())
        file.add_command(label='저장 폴더 선택...',command=lambda:self.active().folder())
        file.add_command(label='원본 옆에 저장',command=lambda:self.active().folder(True))
        file.add_separator()
        file.add_command(label='종료',command=self.close)
        menu.add_cascade(label='파일',menu=file)
        help_menu=tk.Menu(menu,tearoff=False)
        help_menu.add_command(label='About',command=lambda:(self.active() or self.apps[0]).about())
        menu.add_cascade(label='도움말',menu=help_menu)
        if self.tabs:
            def update_menu(event):
                for index in range(3):
                    file.entryconfigure(index, state='normal' if self.active() else 'disabled')
            self.tabs.bind('<<NotebookTabChanged>>', update_menu)
        root.config(menu=menu)
        root.bind('<Control-o>',lambda e:self.active() and self.active().choose())
        root.protocol('WM_DELETE_WINDOW',self.close)
        root.bind('<Escape>',lambda e:self.active() and self.active().cancel())
        root.drop_target_register(DND_FILES)
        root.dnd_bind('<<Drop>>',lambda e:self.active() and self.active().start(root.tk.splitlist(e.data)))

    def build_footer(self, root):
        from PIL import Image, ImageTk
        footer=tk.Frame(root,bg=root['bg'])
        footer.pack(side='bottom',fill='x',padx=26,pady=(0,22))
        ttk.Separator(footer).pack(fill='x')
        with Image.open(Path(__file__).with_name('seongan_logo.png')) as logo:
            logo.thumbnail((root.winfo_pixels('240p'),root.winfo_pixels('40p')),Image.Resampling.LANCZOS)
            self.logo=ImageTk.PhotoImage(logo)
        tk.Label(footer,image=self.logo,bg=footer['bg'],bd=0).pack(pady=(14,6))
        tk.Label(footer,text=COPYRIGHT,bg=footer['bg'],fg='#40546C',
                 font=('맑은 고딕',9)).pack()

    def active(self):
        index = self.tabs.index('current') if self.tabs else 0
        return self.apps[index] if index < len(self.apps) else None

    def open_arguments(self, files):
        if self.tabs:
            for index,app in enumerate(self.apps):
                if Path(files[0]).suffix.lower() in app.formats:
                    self.tabs.select(index)
                    break
        if self.active():
            self.active().start(files)

    def close(self):
        if any(app.busy for app in self.apps):
            messagebox.showinfo('변환 중','변환 완료 후 종료해 주세요.')
        else:
            for app in self.apps:
                editor=getattr(app,'editor',None)
                if editor and editor.winfo_exists() and not editor.confirm():
                    return
            self.root.destroy()

def main(ppt=None,*,bulletin_export=None):
    ctypes.windll.user32.SetProcessDPIAware()
    root=TkinterDnD.Tk()
    window=ConverterWindow(root,ppt,bulletin_export=bulletin_export)
    if len(sys.argv)>1:root.after(200,lambda:window.open_arguments(sys.argv[1:]))
    root.mainloop()
