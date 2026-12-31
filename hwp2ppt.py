"""Convert church bulletin announcements to an editable widescreen presentation."""
from copy import deepcopy
import io
import re
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter
from functools import lru_cache
from pathlib import Path
from xml.etree import ElementTree as ET

from PIL import Image, ImageFont
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.dml.color import RGBColor
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE


def xml(z, name):
    root = ET.fromstring(z.read(name))
    for node in root.iter():
        node.tag = node.tag.split('}')[-1]
        if node.tag in ('fwSpace', 'nbSpace', 'tab', 'lineBreak'):
            node.text = ' '
    return root


def clean(text):
    # Replace the HWP private-use bullet before measuring and wrapping text.
    return ' '.join(text.replace('\uf09e', '\u2022').split())


def content(p):
    return clean(''.join(''.join(t.itertext()) for t in p.findall('./run/t')))


def extract(z):
    h = xml(z, 'Contents/header.xml')
    sizes = {c.get('id'): int(c.get('height')) for c in h.iter('charPr')}
    hanging = {p.get('id') for p in h.iter('paraPr')
               if any(int(a.get('value', 0)) < 0 for a in p.iter()
                      if a.tag in ('intent', 'indent'))}
    files = {Path(x).stem: x for x in z.namelist() if x.startswith('BinData/')}
    sections = sorted((x for x in z.namelist() if re.fullmatch(r'Contents/section\d+.xml', x)),
                      key=lambda x: int(re.search(r'\d+', x)[0]))
    ps = [p for x in sections for p in xml(z, x).iter('p')]
    keys = [re.sub(r'[^가-힣]', '', content(p)) for p in ps]
    try:
        start = keys.index('알려드리는말씀') + 1
        end = keys.index('섬기는분들', start)
    except ValueError:
        raise ValueError('알려드리는 말씀과 섬기는 분들 사이의 광고 구간을 찾을 수 없습니다.')
    ps = ps[start:end]
    events = []
    skip = set()
    boxed = set()
    for p in ps:
        if p in skip:
            continue
        text = content(p)
        if text:
            size = next((sizes.get(r.get('charPrIDRef'), 0) for r in p.findall('run')
                         if any(clean(''.join(t.itertext())) for t in r.findall('t'))), 0)
            events.append(('text', text, size, p.get('paraPrIDRef') in hanging, p in boxed))
        for obj in p.findall('./run/*'):
            if obj.tag == 'tbl':
                cells = obj.findall('./tr/tc')
                # Layout tables contain regular paragraphs. Keep actual data grids together.
                if (len(cells) >= 4 and all(len(c.findall('.//p')) <= 3 for c in cells)
                        and not any(a.tag == 'tbl' for c in cells for a in c.iter())
                        and set(obj.iter('p')).issubset(ps)):
                    rows = []
                    for tr in obj.findall('tr'):
                        row = [''] * int(obj.get('colCnt'))
                        for c in tr.findall('tc'):
                            row[int(c.find('cellAddr').get('colAddr'))] = '\n'.join(content(q) for q in c.iter('p') if content(q))
                        rows.append(row)
                    events.append(('grid', rows))
                    for img in obj.iter('img'):
                        data = z.read(files[img.get('binaryItemIDRef')])
                        w, h = Image.open(io.BytesIO(data)).size
                        if len(rows) == 2 and w == h:
                            events.append(('square', data))
                        else:
                            events.append(('image', data))
                    skip.update(obj.iter('p'))
                elif set(obj.iter('p')).issubset(ps):
                    first = next(obj.iter('p'), None)
                    boxed.add(first)
                    if first is not None and content(first):
                        events.append(('break', None))
            elif obj.tag != 't':
                for img in obj.iter('img'):
                    events.append(('image', z.read(files[img.get('binaryItemIDRef')])))
    return events


@lru_cache(None)
def font(size, bold):
    return ImageFont.truetype('malgunbd.ttf' if bold else 'malgun.ttf', size)


def wrap(text, size, width=864, bold=False):
    f = font(size, bold)
    lines = []
    line = ''
    for word in text.split():
        if line and f.getlength(line + ' ' + word) > width:
            lines.append(line)
            line = ''
        if f.getlength(word) > width:
            for ch in word:
                if f.getlength(line + ch) > width:
                    lines.append(line)
                    line = ''
                line += ch
        else:
            line = (line + ' ' + word).strip()
    return lines + ([line] if line else [])


def open_template(path, tmp):
    if not path:
        return None
    path = Path(path).resolve()
    if path.suffix.lower() == '.ppt':
        import pythoncom
        from win32com.client import Dispatch
        pythoncom.CoInitialize()
        try:
            app = Dispatch('PowerPoint.Application')
            source = app.Presentations.Open(str(path), True, True, False)
            try:
                path = Path(tmp)/'template.pptx'
                source.SaveCopyAs(str(path), 24)
            finally:
                source.Close()
        finally:
            pythoncom.CoUninitialize()
    ppt = Presentation(path)
    if not len(ppt.slides):
        raise ValueError('템플릿에 슬라이드가 없습니다.')
    return ppt


BACKGROUND_COLORS = {'black': '000000', 'magenta': 'FF00FF', 'dark green': '006400'}
DEFAULT_BACKGROUND = 'dark green'


def add_solid_slide(ppt, background):
    slide = ppt.slides.add_slide(ppt.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(BACKGROUND_COLORS[background])
    return slide


def copy_background(ppt, source):
    # Keep the original layout/master and copy slide-level artwork and its resources.
    slide = ppt.slides.add_slide(source.slide_layout)
    tree = slide.shapes._spTree
    tree.clear()
    original = source._element.cSld
    for child in original.spTree:
        tree.append(deepcopy(child))
    if original.bg is not None:
        slide._element.cSld.insert(0, deepcopy(original.bg))
    for key in ('showMasterSp', 'showMasterPhAnim'):
        if key in source._element.attrib:
            slide._element.set(key, source._element.get(key))
    for child in source._element:
        if child.tag.endswith('}clrMapOvr'):
            current = slide._element.find(child.tag)
            if current is not None:
                slide._element.remove(current)
            slide._element.append(deepcopy(child))
    for node in slide._element.cSld.iter():
        for key, rid in list(node.attrib.items()):
            if not key.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'):
                continue
            if not rid:
                continue
            rel = source.part.rels[rid]
            if rel.reltype.endswith('/slide'):
                del node.attrib[key]
                continue
            target = rel.target_ref if rel.is_external else rel.target_part
            node.set(key, slide.part.relate_to(target, rel.reltype, rel.is_external))
    return slide


class Deck:
    def __init__(self, template=None, *, text_color='#FFFFFF', shadow=None, shadow_color='#000000',
                 outline=False, outline_color='#000000', bold=False, background=DEFAULT_BACKGROUND):
        self.force_bold = bold
        self.background = background
        self.text_color = RGBColor.from_string(text_color.lstrip('#'))
        self.shadow_color = RGBColor.from_string(shadow_color.lstrip('#'))
        self.shadow_enabled = template is not None if shadow is None else shadow
        self.outline_color = RGBColor.from_string(outline_color.lstrip('#')) if outline else None
        self.ppt = template if template is not None else Presentation()
        self.backgrounds = list(self.ppt.slides)
        self.section_index = -1
        if not self.backgrounds:
            self.ppt.slide_width, self.ppt.slide_height = Pt(960), Pt(540)
        self.sx = self.ppt.slide_width.pt / 960
        self.sy = self.ppt.slide_height.pt / 540
        self.scale = min(self.sx, self.sy)
        self.section = self.title = ''
        self.body = []
        self.prefix = ""
        self.grid_bottom = 540

    def box(self, text, y, height, size, bold=False, x=32, width=896, center=True, top_align=False, prefix=""):
        shape = self.slide.shapes.add_textbox(Pt(x*self.sx), Pt(y*self.sy), Pt(width*self.sx), Pt(height*self.sy))
        tf = shape.text_frame
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.margin_right = Pt((16 if width > 800 else 6)*self.scale)
        tf.vertical_anchor = MSO_ANCHOR.TOP if top_align else MSO_ANCHOR.MIDDLE
        tf.text = text
        for p in tf.paragraphs:
            p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
            p.font.name, p.font.size, p.font.bold = '맑은 고딕', Pt(size*self.scale), self.force_bold or bold
            p.font.color.rgb = self.text_color
            if self.outline_color is not None:
                p.font._element.insert(0, parse_xml(
                    f'<a:ln {nsdecls("a")} w="{Pt(size * self.scale * .022)}">'
                    f'<a:solidFill><a:srgbClr val="{self.outline_color}"/></a:solidFill>'
                    '<a:round/></a:ln>'))
            if self.shadow_enabled:
                shadow = parse_xml(
                    f'<a:effectLst {nsdecls("a")}><a:outerShdw blurRad="19050" '
                    'dist="12700" dir="2700000" rotWithShape="0">'
                    f'<a:srgbClr val="{self.shadow_color}"><a:alpha val="95000"/></a:srgbClr>'
                    '</a:outerShdw></a:effectLst>')
                props = p.font._element
                props.insert(props.index(props.find('{http://schemas.openxmlformats.org/drawingml/2006/main}latin')), shadow)
            p.space_after = p.space_before = Pt(0)
            p.line_spacing = Pt(size * 1.32*self.scale)

        if prefix:
            first = tf.paragraphs[0]
            title = first.runs[0]
            rest = title.text[len(prefix):]
            title.text = prefix
            title.font.size = Pt(38*self.scale)
            title.font.bold = True
            first.add_run().text = rest
            first.line_spacing = Pt(50*self.scale)

    def page(self):
        if self.backgrounds:
            index = max(0, self.section_index) % len(self.backgrounds)
            self.slide = copy_background(self.ppt, self.backgrounds[index])
        else:
            self.slide = add_solid_slide(self.ppt, self.background)
        if self.section:
            self.box(self.section, 10, 50, 32, True, center=False)
        if self.title:
            lines = wrap(self.title, 38, bold=True)
            self.box(self.title, 62, 52 * len(lines), 38, True, center=False)

    def flush(self):
        if not (self.title or self.body):
            return
        top = 72 + 52 * len(wrap(self.title, 38, bold=True))
        pending = self.body
        while True:
            # Estimate height only. PowerPoint wraps each original paragraph itself.
            for size in range(34, 9, -2):
                heights = []
                for i, text in enumerate(pending):
                    inline = i == 0 and self.prefix
                    pt = 38 if inline else size
                    heights.append(len(wrap(text, pt, bold=self.force_bold or bool(inline))) * pt * 1.36)
                if not heights or sum(heights) <= 518-top or (size <= 26 and heights[0] <= 518-top):
                    break
            used = 0
            count = 0
            for height in heights:
                if count and used + height > 518-top:
                    break
                used += height
                count += 1
            self.page()
            if pending:
                self.box('\n'.join(pending[:count]), top, 518-top, size,
                         center=not self.prefix and used <= size*2.72, top_align=True, prefix=self.prefix)
            self.prefix = ''
            pending = pending[count:]
            if not pending:
                break
        self.title = ''
        self.body.clear()

    def grid(self, rows):
        # Blank separator columns divide adjacent schedules.
        groups = [[]]
        for col in zip(*rows):
            if any(col):
                groups[-1].append(col)
            elif groups[-1]:
                groups.append([])
        for cols in filter(bool, groups):
            self.page()
            w = 900 / len(cols)
            y = 134 if self.title else (70 if self.section else 20)
            if self.body:
                lines = wrap(self.body[0], 38, bold=True)
                self.box('\n'.join(self.body), y, 50*len(lines), 28,
                         center=not self.prefix, top_align=True, prefix=self.prefix)
                y += 50*len(lines)+10
            for row in zip(*cols):
                size = 24
                while size > 20 and max(font(size, True).getlength(t) for t in row) > w-6:
                    size -= 1
                blocks = [[line for para in t.splitlines() for line in wrap(para, size, w-6, True)] for t in row]
                height = max(59, max(map(len, blocks))*size*1.36)
                if y + height > 530:
                    self.page()
                    y = 134
                for j, lines in enumerate(blocks):
                    if lines:
                        self.box(row[j], y, height, size, y == 134, 30+w*j, w)
                y += height
            self.grid_bottom = y+6
        self.title = self.prefix = ''

    def build(self, events):
        freq = Counter(e[2] for e in events if e[0]=='text' for _ in range(len(e[1])))
        normal = freq.most_common(1)[0][0] if freq else 800
        for event in events:
            kind, value = event[:2]
            if kind == 'break':
                self.flush()
            elif kind == 'square' and self.grid_bottom <= 360:
                side = 520 - self.grid_bottom
                self.slide.shapes.add_picture(io.BytesIO(value), Pt((960*self.sx-side*self.scale)/2),
                                              Pt(self.grid_bottom*self.sy), Pt(side*self.scale), Pt(side*self.scale))
                self.grid_bottom = 540
            elif kind in ('image', 'square'):
                self.flush()
                self.page()
                stream = io.BytesIO(value)
                w, h = Image.open(stream).size
                scale = min(908*self.sx/w, 448*self.sy/h)
                self.slide.shapes.add_picture(stream, Pt((960*self.sx-w*scale)/2), Pt(290*self.sy-h*scale/2),
                                              Pt(w*scale), Pt(h*scale))
            elif kind == 'grid':
                if self.body and (len(self.body)>1 or not self.prefix or len(self.body[0])>38):
                    self.flush()
                self.grid(value)
                self.body.clear()
            else:
                size, indent, boxed = event[2:]
                numbered = re.match(r'^\d+\.\s*\D', value)
                sub = re.match(r'^(\d+\)|[①-⑳]|\d+호\s*-)', value)
                if value.startswith('◈') or (size >= normal*1.15 and len(value)<21
                        and not boxed and not numbered and not indent and '|' not in value and not sub):
                    self.flush()
                    self.section_index += 1
                    self.section = value.lstrip('◈ ')
                elif value.startswith('<') and ':' in value and '|' not in value:
                    self.flush()
                    self.prefix = value.partition(':')[0]
                    self.body.append(value)
                elif numbered or (not sub and ('|' in value or (indent and (size>normal or not self.title) and len(value)<50))):
                    self.flush()
                    heading, _, rest = value.partition('|')
                    self.title = value
                    if rest.strip(' >'):
                        self.prefix = heading.rstrip()
                        self.title = ''
                        self.body.append(value)
                elif (boxed or size > normal) and not sub and len(value)<30:
                    self.flush()
                    self.title = value
                else:
                    self.body.append(value)
        self.flush()
        # Remove the source pages only after all copies reference their assets.
        ids = self.ppt.slides._sldIdLst
        for item in list(ids)[:len(self.backgrounds)]:
            self.ppt.part.drop_rel(item.rId)
            ids.remove(item)
        if not self.ppt.slides:
            raise ValueError('광고 내용이 없습니다.')
        return self.ppt


def convert(src, output=None, *, folder=None, template=None,
            text_color='#FFFFFF', shadow=None, shadow_color='#000000',
            outline=False, outline_color='#000000', bold=False, background=DEFAULT_BACKGROUND):
    src = Path(src).resolve()
    directory = Path(folder) if folder else src.parent
    dest = Path(output) if output else directory / (src.stem + '_광고.pptx')
    if dest.suffix.lower() != '.pptx':
        raise ValueError('출력 파일은 .pptx로 지정하세요.')
    if not output:
        n = 1
        while dest.exists():
            n += 1
            dest = directory / (f'{src.stem}_광고_{n}.pptx')
    if template and dest.resolve() == Path(template).resolve():
        raise ValueError('템플릿과 다른 출력 파일을 지정하세요.')
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp)/'bulletin.hwpx'
        if src.suffix.lower() == '.hwpx':
            path = src
        else:
            result = subprocess.run([Path(__file__).with_name('rhwp.exe'), 'export-hwpx', src, path],
                                    capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode:
                raise ValueError(result.stderr.decode('utf8','replace') or 'HWP 변환 실패')
        with zipfile.ZipFile(path) as z:
            ppt = Deck(open_template(template, tmp), background=background, text_color=text_color,
                       shadow=shadow, shadow_color=shadow_color,
                       outline=outline, outline_color=outline_color, bold=bold).build(extract(z))
        ppt.save(dest)
    return dest, len(ppt.slides)


def main():
    args = sys.argv[1:]
    template = None
    if '--template' in args:
        i = args.index('--template')
        template = args[i+1]
        del args[i:i+2]
    if template or (len(args) == 2 and Path(args[1]).suffix.lower() == '.pptx') or (args and sys.stdout):
        dest, count = convert(*args, template=template)
        if sys.stdout:
            print(dest, count)
        return
    from gcg_gui import main as run_gui
    run_gui(False, bulletin_export=convert)


if __name__ == '__main__':
    main()
