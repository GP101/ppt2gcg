from functools import lru_cache
import re
import tkinter as tk
from pathlib import Path
from tkinter import ttk

REFERENCE = re.compile(r'([가-힣]+)(\d+)(?:장?|장(\d+)절|:(\d+)(?:[~-](\d+))?절?)')


class Bible:
    def __init__(self):
        base = Path(__file__).parent
        rules = (base / '성경찾기규칙.txt.md').read_text(encoding='utf-8-sig')
        self.body = (base / '개역개정성경.txt').read_text(encoding='cp949')
        self.books = {}
        self.lines = {}
        self.verses = []
        self.content = {}
        self.references = {}
        self.chapter_ends = {}
        for rule in rules.splitlines():
            name, short, *_ = rule.split(': ')
            self.books[name] = self.books[short] = short
        for line, verse in enumerate(self.body.splitlines(), 1):
            if verse:
                reference, _, content = verse.partition(' ')
                self.lines[reference] = line
                self.content[line] = content
                self.references[line] = reference
                self.chapter_ends[reference.partition(':')[0]] = line
                self.verses.append((line, len(reference) + 1, content))

    def bounds(self, match):
        book, chapter, korean, verse, end = match.groups()
        prefix = self.books.get(book, '') + chapter + ':'
        start = korean or verse or '1'
        first = self.lines.get(prefix + start)
        last = self.lines.get(prefix + (end or start))
        if first and last and first <= last:
            return first, last


@lru_cache(maxsize=1)
def load_bible():
    return Bible()


class BibleTab(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding=12)
        bar = ttk.Frame(self)
        bar.pack(fill='x', pady=(0, 8))
        ttk.Label(bar, text='성경찾기').pack(side='left')
        self.entry = ttk.Entry(bar, width=24)
        self.entry.pack(side='left', padx=8)
        self.entry.bind('<Return>', self.find)
        ttk.Button(bar, text='찾기', command=self.find).pack(side='left')
        self.auto_copy = tk.BooleanVar(self, value=False)
        ttk.Checkbutton(bar, text='즉시 복사', variable=self.auto_copy).pack(side='left', padx=(8, 0))
        self.status = ttk.Label(bar, foreground='#A53020')
        self.status.pack(side='left', padx=8)
        search = ttk.Frame(self)
        search.pack(fill='x', pady=(0, 8))
        ttk.Label(search, text='본문찾기').pack(side='left')
        self.query = tk.StringVar(self)
        field = ttk.Entry(search, textvariable=self.query, width=24)
        field.pack(side='left', padx=8)
        field.bind('<Return>', self.find_text)
        ttk.Button(search, text='찾기', command=self.find_text).pack(side='left')
        self.count = ttk.Label(search, text='0건', anchor='center', width=18)
        self.count.pack(side='left')
        self.previous = ttk.Button(search, text='이전', width=6, state='disabled',
                                   command=lambda: self.navigate(-1))
        self.previous.pack(side='left')
        self.next_button = ttk.Button(search, text='다음', width=6, state='disabled',
                                      command=lambda: self.navigate(1))
        self.next_button.pack(side='left', padx=4)
        self.verses = []
        self.results = []
        self.pending = None
        self.query.trace_add('write', self.schedule_search)
        self.text = tk.Text(self, width=1, height=1, wrap='char', font=('맑은 고딕', 12),
                            padx=8, pady=5, spacing3=4, cursor='arrow', undo=False)
        scroll = ttk.Scrollbar(self, command=self.text.yview)
        scroll.pack(side='right', fill='y')
        self.text.configure(yscrollcommand=scroll.set)
        self.text.pack(fill='both', expand=True)
        self.text.tag_configure('found', background='yellow')
        self.copy_menu = tk.Menu(self.text, tearoff=False)
        self.copy_menu.add_command(label='복사', command=self.copy_selection)
        self.text.bind('<Button-3>', self.show_copy_menu)
        self.timer = None
        self.books = {}
        self.lines = {}
        self.text.configure(state='disabled')
        self.bind('<Map>', self.load)

    def load(self, event):
        self.entry.focus_set()
        if self.lines:
            return
        try:
            self.bible = load_bible()
        except (OSError, UnicodeError):
            self.status.configure(text='성경 파일을 읽을 수 없습니다.')
            return
        self.books = self.bible.books
        self.lines = self.bible.lines
        self.verses = self.bible.verses
        body = self.bible.body
        self.text.configure(state='normal')
        self.text.insert('1.0', body)
        # Leave room to scroll even the final verse to the top.
        self.text.insert('end', '\n', 'margin')
        self.text.tag_configure('margin', spacing3=self.winfo_height())
        self.text.configure(state='disabled')

    def cancel_search(self):
        if self.pending is not None:
            self.after_cancel(self.pending)
            self.pending = None

    def schedule_search(self, *_):
        self.cancel_search()
        self.clear_highlight()
        self.results.clear()
        self.count.configure(text='0건')
        self.previous.configure(state='disabled')
        self.next_button.configure(state='disabled')
        if self.query.get().strip():
            self.pending = self.after(250, self.find_text)

    def find_text(self, event=None):
        self.cancel_search()
        term = self.query.get().strip()
        if not term:
            return
        pattern = re.compile(re.escape(term))
        self.results = [(line, offset + m.start(), offset + m.end())
                        for line, offset, content in self.verses
                        for m in pattern.finditer(content)]
        if self.results:
            self.position = 0
            self.navigate(0)
            if len(self.results) > 1:
                self.previous.configure(state='normal')
                self.next_button.configure(state='normal')

    def navigate(self, step):
        total = len(self.results)
        self.position = (self.position + step) % total
        line, start, end = self.results[self.position]
        self.count.configure(text=f'{self.position + 1:,} / {total:,}건')
        self.highlight(f'{line}.{start}', f'{line}.{end}')

    def clear_highlight(self):
        if self.timer is not None:
            self.after_cancel(self.timer)
        self.text.tag_remove('found', '1.0', 'end')
        self.timer = None

    def find(self, event=None):
        match = REFERENCE.fullmatch(''.join(self.entry.get().split()))
        if not match:
            self.status.configure(text='예) 창1장, 요3:16, 출1:1~3')
            return
        bounds = self.bible.bounds(match) if self.lines else None
        if not bounds:
            self.status.configure(text='해당 본문을 찾을 수 없습니다.')
            return
        self.status.configure(text='')
        self.cancel_search()
        first, last = bounds
        start, end = f'{first}.0', f'{last}.end'
        self.highlight(start, end)
        if self.auto_copy.get():
            self.copy_text(self.text.get(start, end))

    def show_copy_menu(self, event):
        index = self.text.index(f'@{event.x},{event.y}')
        if 'sel' in self.text.tag_names(index):
            bounds = self.text.bbox(index)
            if bounds:
                x, y, width, height = bounds
                if x <= event.x < x + width and y <= event.y < y + height:
                    self.copy_menu.tk_popup(event.x_root, event.y_root)
        return 'break'

    def copy_selection(self):
        if self.text.tag_ranges('sel'):
            self.copy_text(self.text.get('sel.first', 'sel.last'))

    def copy_text(self, passage):
        try:
            self.clipboard_clear()
            self.clipboard_append(passage)
        except tk.TclError:
            self.status.configure(text='클립보드에 복사하지 못했습니다.')

    def highlight(self, start, end):
        self.clear_highlight()
        self.text.tag_remove('sel', '1.0', 'end')
        self.text.tag_add('found', start, end)
        self.text.yview(start)
        self.timer = self.after(3000, self.clear_highlight)
