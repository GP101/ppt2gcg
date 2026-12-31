import codecs
import re
import sys
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, simpledialog, ttk
from tkinter.scrolledtext import ScrolledText
from bible_tab import REFERENCE, load_bible


VERSE_RANGE = re.compile(r'([가-힣]+)(\d+):(\d+)절?[~-](?:(\d+):)?(\d+)절?')
CHAPTER_RANGE = re.compile(r'([가-힣]+)(\d+)장?[~-](\d+)장?')


def range_bounds(label, bible):
    match = VERSE_RANGE.fullmatch(label)
    if match:
        name, chapter, start, end_chapter, end = match.groups()
        book = bible.books.get(name)
        first = bible.lines.get(f'{book}{chapter}:{start}')
        last = bible.lines.get(f'{book}{end_chapter or chapter}:{end}')
    else:
        match = CHAPTER_RANGE.fullmatch(label)
        if not match:
            return None
        name, chapter, end_chapter = match.groups()
        book = bible.books.get(name)
        first = bible.lines.get(f'{book}{chapter}:1')
        last = bible.chapter_ends.get(f'{book}{end_chapter}')
    if first and last and first <= last:
        return first, last, name


def existing_end(lines, cursor, verse):
    # Recognize subtitles already split into several lines.
    expected = ''.join(verse.split())
    current = ''
    for pos in range(cursor, len(lines)):
        part = ''.join(lines[pos].split())
        if not part or not expected.startswith(current + part):
            break
        current += part
        if current == expected:
            return pos + 1
    return cursor


def verse_edits(lines, bible):
    for index, line in enumerate(lines):
        label = line.strip()
        suffix = ''
        bracketed = label.startswith('[')
        if bracketed:
            label, _, suffix = label[1:].partition(']')
        label = ''.join(label.split())
        span = range_bounds(label, bible)
        cursor = index + 1
        if span:
            first, last, name = span
            blocks = []
            for number in range(first, last + 1):
                if number not in bible.content:
                    continue
                ref = bible.references[number].removeprefix(bible.books[name])
                verse = bible.content[number].strip()
                end = existing_end(lines, cursor, verse)
                body = '\n'.join(lines[cursor:end]) if end > cursor else verse
                heading = f'[{name}{ref}]' if bracketed else f'{name}{ref}'
                blocks.append(f'{heading}{suffix}\n{body}')
                suffix = ''
                cursor = end
            yield index, cursor, '\n\n'.join(blocks)
            continue
        match = REFERENCE.fullmatch(label)
        bounds = bible.bounds(match) if match else None
        if bounds:
            verse = bible.content[bounds[0]].strip()
            if existing_end(lines, cursor, verse) == cursor:
                yield index, cursor, line + '\n' + verse


def text_folder():
    return Path(sys.executable if getattr(sys, 'frozen', False) else __file__).parent / 'txt'


def read_memo(path):
    meta = path.with_suffix('.meta')
    try:
        raw = meta.read_bytes()
    except FileNotFoundError:
        return None, ''
    header, _, memo = raw.decode('utf-8-sig').replace('\r\n', '\n').partition('\n')
    if header != '[메모]':
        raise ValueError(f'{meta.name}에 [메모] 머리글이 없습니다.')
    return raw, memo


def memo_bytes(memo):
    return ('[메모]\n' + memo).encode('utf-8')


class SubtitleEditor(tk.Toplevel):
    def __init__(self, parent, generate, generate_gcg):
        super().__init__(parent)
        self.title('텍스트창')
        self.geometry('920x600')
        self.minsize(580, 320)
        self.folder = text_folder()
        self.path = None
        self.protocol('WM_DELETE_WINDOW', self.close)
        bar = ttk.Frame(self, padding=8)
        bar.pack(fill='x')
        self.generate_buttons = []
        for label, action in [('새로만들기', self.create), ('저장', self.save),
                              ('성경본문삽입', self.insert_verses), ('PPT생성', generate),
                              ('GenCG생성', generate_gcg), ('새로고침', self.refresh)]:
            button = ttk.Button(bar, text=label, command=action)
            if action == self.save:
                self.save_button = button
            button.pack(side='left', padx=3)
            if action in (generate, generate_gcg):
                self.generate_buttons.append(button)
        self.bind('<Control-s>', lambda event: self.save())
        split = ttk.Panedwindow(self, orient='horizontal')
        split.pack(fill='both', expand=True, padx=10, pady=(0, 10))
        sidebar = ttk.Frame(split)
        self.files = tk.Listbox(sidebar, width=30, exportselection=False, activestyle='none')
        scroll = ttk.Scrollbar(sidebar, command=self.files.yview)
        scroll.pack(side='right', fill='y')
        self.files.configure(yscrollcommand=scroll.set)
        self.files.pack(fill='both', expand=True)
        self.files.bind('<<ListboxSelect>>', self.select)
        self.files.bind('<Button-3>', self.file_menu)
        self.context_menu = tk.Menu(self, tearoff=False)
        self.context_menu.add_command(label='현재파일복사', command=lambda: self.copy_current(self.menu_path))
        self.context_menu.add_command(label='삭제', command=lambda: self.delete_file(self.menu_path))
        self.context_menu.add_command(label='이름바꾸기', command=lambda: self.rename_file(self.menu_path))
        panes = tk.PanedWindow(split, orient='vertical', sashwidth=7, sashrelief='raised',
                               showhandle=True, opaqueresize=True, bd=0)
        self.text = ScrolledText(panes, width=1, height=1, wrap='char', undo=True,
                                 padx=20, pady=8, font=('맑은 고딕', 12), state='disabled')
        self.markers = []
        self.marker_job = None
        self.text.configure(yscrollcommand=self.on_scroll)
        self.text.bind('<Configure>', self.schedule_markers)
        # Track edits even when the visible line count and scroll position stay unchanged.
        self.tk.call('trace', 'add', 'execution', self.text._w, 'leave',
                     self.text.register(self.on_text_command))
        split.add(sidebar)
        split.add(panes, weight=1)
        notes = ttk.LabelFrame(panes, text='메모')
        self.memo = ScrolledText(notes, width=1, height=4, wrap='char', undo=True,
                                 padx=12, pady=5, font=('맑은 고딕', 11), state='disabled')
        self.memo.pack(fill='both', expand=True)
        for box in (self.text, self.memo):
            box.bind('<<Modified>>', self.update_save_label)
        panes.add(self.text.frame, minsize=90, stretch='always')
        panes.add(notes, minsize=65, stretch='never')
        self.refresh()

    def set_generating(self, busy):
        for button in self.generate_buttons:
            button.configure(state='disabled' if busy else 'normal')

    def on_text_command(self, command, code, result, operation):
        if command.split(' ', 2)[1] in ('insert', 'delete', 'replace', 'edit'):
            self.schedule_markers()

    def on_scroll(self, first, last):
        self.text.vbar.set(first, last)
        self.schedule_markers()

    def schedule_markers(self, event=None):
        if self.marker_job is None:
            self.marker_job = self.after_idle(self.draw_markers)

    def draw_markers(self):
        # Overlay only visible newline characters. Tk adds a final newline of its own.
        self.marker_job = None
        text = self.text
        first = int(text.index('@0,0').split('.')[0])
        last = int(text.index(f'@0,{text.winfo_height()}').split('.')[0])
        final = int(text.index('end-1c').split('.')[0])
        used = 0
        for line in range(first, min(last + 1, final)):
            bounds = text.bbox(f'{line}.end')
            if not bounds:
                continue
            x, y, _, height = bounds
            if used == len(self.markers):
                marker = tk.Label(text, text='↵', font=('Segoe UI Symbol', 10),
                                  fg='#6487A5', bg=text['bg'], bd=0, padx=0, pady=0, cursor='xterm')
                marker.bind('<Button-1>', self.click_marker)
                marker.bind('<MouseWheel>', lambda e: text.event_generate('<MouseWheel>', delta=e.delta))
                self.markers.append(marker)
            self.markers[used].place(x=x, y=y, height=height, bordermode='ignore')
            used += 1
        for marker in self.markers[used:]:
            marker.place_forget()

    def click_marker(self, event):
        self.text.focus_set()
        self.text.tag_remove('sel', '1.0', 'end')
        self.text.mark_set('insert', f'@{event.widget.winfo_x()},{event.widget.winfo_y() + event.y}')

    def refresh(self):
        try:
            self.folder.mkdir(exist_ok=True)
            paths = sorted((p for p in self.folder.glob('*.txt') if p.is_file()),
                           key=lambda p: (p.stat().st_mtime_ns, p.name), reverse=True)
        except OSError as error:
            messagebox.showerror('목록 오류', str(error), parent=self)
            return
        self.files.delete(0, 'end')
        if paths:
            self.files.insert('end', *(p.name for p in paths))
            if self.path is None:
                self.load(paths[0])
            self.mark_current()

    def mark_current(self):
        self.files.selection_clear(0, 'end')
        names = self.files.get(0, 'end')
        if self.path and self.path.name in names:
            index = names.index(self.path.name)
            self.files.selection_set(index)
            self.files.activate(index)
            self.files.see(index)

    def select(self, event):
        selected = self.files.curselection()
        if selected:
            path = self.folder / self.files.get(selected[0])
            if path != self.path and self.confirm():
                self.load(path)
            self.mark_current()

    def file_menu(self, event):
        index = self.files.nearest(event.y)
        bounds = self.files.bbox(index) if self.files.size() else None
        if not bounds or not bounds[1] <= event.y < bounds[1] + bounds[3]:
            return
        self.menu_path = self.folder / self.files.get(index)
        self.context_menu.tk_popup(event.x_root, event.y_root)

    def delete_file(self, path):
        prompt = f'{path.name} 파일과 메모를 영구 삭제할까요?'
        if path == self.path and self.modified():
            prompt += '\n저장하지 않은 변경 내용도 사라집니다.'
        if not messagebox.askyesno('삭제', prompt, parent=self, default='no'):
            return
        try:
            path.unlink()
        except OSError as error:
            messagebox.showerror('삭제 오류', str(error), parent=self)
            return
        try:
            path.with_suffix('.meta').unlink(missing_ok=True)
        except OSError as error:
            messagebox.showerror('메모 삭제 오류', str(error), parent=self)
        if path == self.path:
            self.path = None
            self.title('텍스트창')
            for box in (self.text, self.memo):
                box.delete('1.0', 'end')
                box.edit_reset()
                box.edit_modified(False)
                box.configure(state='disabled')
        self.refresh()

    def rename_file(self, path):
        name = simpledialog.askstring('이름바꾸기', f'{path.name}의 새 이름을 입력하세요.',
                                      initialvalue=path.stem, parent=self)
        if name is None:
            return
        name = name.strip()
        if not name or name.endswith('.') or re.search(r'[<>:"/\\|?*\x00-\x1f]', name):
            messagebox.showerror('이름바꾸기', '사용할 수 없는 파일 이름입니다.', parent=self)
            return
        target = self.folder / (name if name.lower().endswith('.txt') else name + '.txt')
        if target.name == path.name:
            return
        try:
            meta = path.with_suffix('.meta')
            new_meta = target.with_suffix('.meta')
            if target != path and (target.exists() or new_meta.exists()):
                raise FileExistsError
            path.rename(target)
            try:
                if meta.exists():
                    meta.rename(new_meta)
            except OSError:
                target.rename(path)
                raise
        except FileExistsError:
            messagebox.showerror('이름바꾸기', '같은 이름의 파일이 이미 있습니다.', parent=self)
            return
        except OSError as error:
            messagebox.showerror('이름바꾸기 오류', str(error), parent=self)
            return
        if path == self.path:
            self.path = target
            self.title(f'{target.name} - 텍스트창')
        self.refresh()

    def load(self, path):
        try:
            data = path.read_bytes()
            original_meta, memo = read_memo(path)
            encoding = 'utf-8'
            for bom, codec in [(codecs.BOM_UTF8, 'utf-8-sig'), (codecs.BOM_UTF16_LE, 'utf-16-le'),
                               (codecs.BOM_UTF16_BE, 'utf-16-be')]:
                if data.startswith(bom):
                    encoding = codec
                    break
            try:
                content = data.decode(encoding)
            except UnicodeDecodeError:
                if encoding != 'utf-8':
                    raise
                encoding = 'cp949'
                content = data.decode(encoding)
        except (OSError, ValueError) as error:
            messagebox.showerror('열기 오류', str(error), parent=self)
            return
        self.path, self.original, self.encoding = path, data, encoding
        self.original_meta = original_meta
        self.memo.configure(state='normal')
        self.memo.delete('1.0', 'end')
        self.memo.insert('1.0', memo)
        self.memo.mark_set('insert', '1.0')
        self.memo.yview_moveto(0)
        self.memo.edit_reset()
        self.memo.edit_modified(False)
        self.newline = '\r\n' if not content or '\r\n' in content else '\n'
        self.title(f'{path.name} - 텍스트창')
        self.text.configure(state='normal')
        self.text.delete('1.0', 'end')
        self.text.insert('1.0', content.removeprefix('\ufeff').replace('\r\n', '\n'))
        self.text.mark_set('insert', '1.0')
        self.text.yview_moveto(0)
        self.text.edit_reset()
        self.text.edit_modified(False)

    def insert_verses(self):
        if not self.path:
            return
        try:
            bible = load_bible()
        except (OSError, UnicodeError) as error:
            messagebox.showerror('성경 파일 오류', str(error), parent=self)
            return
        lines = self.text.get('1.0', 'end-1c').split('\n')
        changes = list(verse_edits(lines, bible))
        if not changes:
            return
        # Insert from the bottom so the original line numbers remain valid.
        self.text.edit_separator()
        self.text.configure(autoseparators=False)
        try:
            for start, end, replacement in reversed(changes):
                self.text.replace(f'{start + 1}.0', f'{end}.end', replacement)
        finally:
            self.text.configure(autoseparators=True)
        self.text.edit_separator()
        self.text.see(f'{changes[0][0] + 1}.0')
        self.text.focus_set()

    def create(self):
        if self.confirm():
            self.new_file(b'')

    def copy_current(self, path):
        if path != self.path:
            try:
                data = path.read_bytes()
                _, memo = read_memo(path)
            except (OSError, ValueError) as error:
                messagebox.showerror('복사 오류', str(error), parent=self)
                return
            if self.confirm():
                self.new_file(data, memo)
            return
        data = self.original
        if self.text.edit_modified():
            try:
                data = self.editor_bytes()
            except UnicodeEncodeError:
                data = self.text.get('1.0', 'end-1c').encode('utf-8')
        self.new_file(data, self.memo.get('1.0', 'end-1c'))

    def new_file(self, data, memo=''):
        stem = datetime.now().strftime('자막_%Y%m%d_%H%M%S')
        path = self.folder / f'{stem}.txt'
        suffix = 1
        try:
            while True:
                try:
                    meta = path.with_suffix('.meta')
                    with path.open('xb') as output:
                        try:
                            output.write(data)
                            with meta.open('xb') as sidecar:
                                sidecar.write(memo_bytes(memo))
                        except OSError:
                            output.close()
                            path.unlink()
                            raise
                    break
                except FileExistsError:
                    path = self.folder / f'{stem}_{suffix}.txt'
                    suffix += 1
        except OSError as error:
            messagebox.showerror('생성 오류', str(error), parent=self)
            return
        self.load(path)
        self.refresh()
        self.text.focus_set()

    def editor_bytes(self):
        content = self.text.get('1.0', 'end-1c').replace('\n', self.newline)
        if self.encoding.startswith('utf-16'):
            content = '\ufeff' + content
        return content.encode(self.encoding)

    def modified(self):
        return self.text.edit_modified() or self.memo.edit_modified()

    def update_save_label(self, event=None):
        self.save_button.configure(text='저장*' if self.modified() else '저장')

    def save(self):
        if not self.path or not self.modified():
            return True
        try:
            if self.path.read_bytes() != self.original or (
                    self.memo.edit_modified() and read_memo(self.path)[0] != self.original_meta):
                messagebox.showwarning('저장 중단', '다른 곳에서 변경된 파일입니다.', parent=self)
                return False
            if self.text.edit_modified():
                data = self.editor_bytes()
                self.path.write_bytes(data)
                self.original = data
                self.text.edit_modified(False)
            if self.memo.edit_modified():
                data = memo_bytes(self.memo.get('1.0', 'end-1c'))
                self.path.with_suffix('.meta').write_bytes(data)
                self.original_meta = data
                self.memo.edit_modified(False)
        except (OSError, ValueError) as error:
            messagebox.showerror('저장 오류', str(error), parent=self)
            return False
        self.refresh()
        return True

    def confirm(self):
        if not self.modified():
            return True
        answer = messagebox.askyesnocancel('텍스트창', f'{self.path.name} 변경 내용을 저장할까요?', parent=self)
        return answer is not None and (not answer or self.save())

    def close(self):
        if self.confirm():
            self.destroy()
