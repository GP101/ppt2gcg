"""Create editable, bottom-aligned PowerPoint subtitles from plain text."""
from copy import deepcopy
from dataclasses import dataclass
import re
from threading import current_thread, main_thread
from pathlib import Path
from tempfile import TemporaryDirectory

from pptx import Presentation
from pptx.dml.fill import FillFormat
from pptx.oxml.ns import qn
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Emu, Pt

from hwp2ppt import DEFAULT_BACKGROUND, add_solid_slide, copy_background, font, open_template


def read_text(path):
    data = path.read_bytes()
    if data.startswith((b'\xff\xfe', b'\xfe\xff')):
        return data.decode('utf-16')
    try:
        return data.decode('utf-8-sig')
    except UnicodeDecodeError:
        return data.decode('cp949')


def pages(text, mode):
    if mode not in ('pairs', 'paragraphs'):
        raise ValueError('지원하지 않는 자막 생성 옵션입니다.')
    lines = []
    for line in text.splitlines():
        if line.strip():
            lines.append(line)
        if (mode == 'pairs' and len(lines) == 2) or (
                mode == 'paragraphs' and lines and not line.strip()):
            yield lines
            lines = []
    if lines:
        yield lines


def caption_box(slide, width, height):
    candidates = []
    for shape in slide.shapes:
        if not shape.has_text_frame or shape.top is None or not shape.height:
            continue
        if shape.is_placeholder and shape.placeholder_format.type not in (
                PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
            continue
        if shape.name.lower() in ('자막', 'subtitle'):
            return shape
        if shape.top + shape.height >= height * .7 and shape.width and shape.width >= width * .45:
            candidates.append(shape)
    return max(candidates, key=lambda s: (bool(s.text.strip()), s.top + s.height), default=None)


def validate_margins(left, right):
    if not (0 <= left <= 98 and 0 <= right <= 98 and left + right < 100):
        raise ValueError('좌우 여백은 각각 0~98%로 입력하고 합계는 100% 미만으로 설정하세요.')


def caption_bounds(width, right_margin, left_margin=1, *, box=None):
    validate_margins(left_margin, right_margin)
    # Percentages are relative to the unmodified caption box on each slide.
    origin = 0
    if box is not None:
        origin, width = box.left, box.width
    left = round(width * left_margin / 100)
    return origin + left, width - left - round(width * right_margin / 100)


def run_style(box):
    style = None
    if box is not None:
        run = next((r for p in box.text_frame.paragraphs for r in p.runs if r.text.strip()), None)
        if run is not None:
            style = deepcopy(run._r.rPr)

    return style


TEMPLATE_INSET = .50  # em per side
CAPTION_BOTTOM_INSET = .30


def set_template_insets(box, size):
    frame = box.text_frame
    frame.margin_left = frame.margin_right = Pt(size * TEMPLATE_INSET)


def add_caption_padding(box, size):
    # Grow upward so the template's lower edge stays in place.
    padding = Pt(size * CAPTION_BOTTOM_INSET)
    box.text_frame.margin_bottom = padding
    box.height += padding
    box.top -= padding


def caption_format(ppt, template, blocks, available):
    width, height = ppt.slide_width, ppt.slide_height
    box = caption_box(template, width, height) if template is not None else None
    style = run_style(box)

    # Width and height can be limited by different slides.
    measure = font(100, True)
    longest = max(measure.getlength(line) for lines in blocks for line in lines)
    if template is not None:
        longest += 2 * TEMPLATE_INSET * 96
    size = min(Emu(available).pt * 96 / max(1, longest),
               height.pt * .91 / (1.45 * max(map(len, blocks)) + CAPTION_BOTTOM_INSET))
    if size < 1:
        raise ValueError('한 페이지에 자막이 너무 많습니다. 줄이나 문단을 나눠 주세요.')
    return size, style


def add_caption(ppt, slide, lines, size, style, left, available, colors):
    width, height = ppt.slide_width, ppt.slide_height
    box = caption_box(slide, width, height)
    if box is None:
        box = slide.shapes.add_textbox(left, 0, available, height)
        box.name = '자막'
    else:
        box.left, box.width = left, available
    write_caption(box, height, lines, size, style, colors)
    return box


def write_caption(box, height, lines, size, style, colors):
    box.height = Pt(size * 1.45 * len(lines))
    box.top = height - height // 30 - box.height
    frame = box.text_frame
    frame.clear()
    frame.margin_top = frame.margin_bottom = frame.margin_left = frame.margin_right = 0
    frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = False
    for index, line in enumerate(lines):
        p = frame.add_paragraph() if index else frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = Pt(size * 1.32)
        props = p._p.get_or_add_pPr()
        props.set('marL', '0')
        props.set('indent', '0')
        for child in list(props):
            if child.tag.split('}')[-1].startswith('bu'):
                props.remove(child)
        props.insert_element_before(parse_xml(f'<a:buNone {nsdecls("a")}/>'),
                                    'a:tabLst', 'a:defRPr', 'a:extLst')
        run = p.add_run()
        run.text = line
        if style is not None:
            run._r.insert(0, deepcopy(style))
        else:
            run.font.name = '맑은 고딕'
            run.font.bold = True
            run.font.color.rgb = colors[0]
            run.font._element.insert(0, parse_xml(
                f'<a:ln {nsdecls("a")} w="{Pt(size * .022)}">'
                f'<a:solidFill><a:srgbClr val="{colors[1]}"/></a:solidFill><a:round/></a:ln>'))
            run.font._element.append(parse_xml(f'<a:ea {nsdecls("a")} typeface="맑은 고딕"/>'))
        run.font.size = Pt(size)


def split_title(lines):
    match = re.match(r'^[ \t]*\[([^\]]+)\][ \t]*', lines[0])
    if not match or not match[1].strip():
        return None, lines
    rest = lines[0][match.end():]
    return match[1].strip(), ([rest] if rest else []) + lines[1:]


def replace_template_text(box, lines):
    """Keep paragraph and run formatting, including inherited font properties."""
    frame = box.text_frame
    sample = next((p for p in frame.paragraphs if p.text.strip()), frame.paragraphs[0])
    props = deepcopy(sample._p.pPr)
    style = run_style(box)
    frame.clear()
    frame.word_wrap = False
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    for i, line in enumerate(lines):
        para = frame.add_paragraph() if i else frame.paragraphs[0]
        if para._p.pPr is not None:
            para._p.remove(para._p.pPr)
        if props is not None:
            para._p.insert(0, deepcopy(props))
        para.space_before = para.space_after = Pt(0)
        para.line_spacing = 1.0
        run = para.add_run()
        run.text = line
        if style is not None:
            run._r.insert(0, deepcopy(style))


def template_metrics(box, measured=None):
    # Read effective font size from PowerPoint before overriding any run sizes.
    if measured is not None and measured.Font.Size > 0:
        return measured.Font.Size, measured.BoundWidth
    frame = box.text_frame
    para = frame.paragraphs[0]
    size = para.runs[0].font.size or para.font.size
    defaults = frame._txBody.xpath('./a:lstStyle/a:lvl1pPr/a:defRPr/@sz')
    pts = size.pt if size else (int(defaults[0]) / 100 if defaults else 18)
    measure = font(100, True)
    return pts, max(measure.getlength(p.text) for p in frame.paragraphs) * pts / 96


def fit_template_font(box, metrics, width, limit):
    original, actual = metrics or template_metrics(box)
    # Fit the text and both insets together, including auto-width titles.
    actual += 2 * TEMPLATE_INSET * original
    size = min(original, limit)
    if actual > width:
        size = min(size, original * .995 * width / actual)
    if size < 1:
        raise ValueError('텍스트를 표시할 공간이 부족합니다. 줄이나 문단을 나눠 주세요.')
    if size < original:
        for para in box.text_frame.paragraphs:
            para.runs[0].font.size = Pt(size)
    set_template_insets(box, size)
    return size, actual * size / original


@dataclass
class TemplatePage:
    box: object
    bottom: int
    title: object = None
    offset: int = 0
    caption_metrics: tuple = None
    title_metrics: tuple = None

    def render(self, width):
        paragraphs = self.box.text_frame.paragraphs
        limit = Emu(self.bottom - max(0, self.offset)).pt / (1.45 * len(paragraphs) + CAPTION_BOTTOM_INSET)
        size, _ = fit_template_font(self.box, self.caption_metrics, self.box.width.pt, limit)
        for para in paragraphs:
            para.line_spacing = Pt(size * 1.32)
        self.box.height = Pt(size * 1.45 * len(paragraphs))
        self.box.top = self.bottom - self.box.height
        add_caption_padding(self.box, size)
        if self.title is not None:
            self.title.top = self.box.top - self.offset
            space = Emu(width - self.title.left).pt
            _, used = fit_template_font(self.title, self.title_metrics, space - 2,
                                        self.title.height.pt)
            self.title.width = Pt(min(space, used + 2))


def template_page(ppt, source, heading, lines, *, allow_new_title=False):
    slide = copy_background(ppt, source)
    box = caption_box(slide, ppt.slide_width, ppt.slide_height)
    shapes = [s for s in slide.shapes if s.has_text_frame]
    if box is None:
        box = max((s for s in shapes if s.text.strip()), key=lambda s: s.width, default=None)
    if box is None:
        raise ValueError('템플릿에서 자막 텍스트 상자를 찾을 수 없습니다.')
    page = TemplatePage(box, box.top + box.height)
    replace_template_text(box, lines or [''])
    box.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    others = [s for s in shapes if s.shape_id != box.shape_id]
    if heading:
        title = next((s for s in others if s.name.lower() in ('제목', 'title')), None)
        if title is None:
            title = next((s for s in others if s.text.strip() and s.top < box.top), None)
        if title is None and allow_new_title:
            title = slide.shapes.add_textbox(box.left, box.top, box.width, Pt(1))
            title.name = '제목'
        if title is None:
            raise ValueError('두 번째 슬라이드에서 제목 텍스트 상자를 찾을 수 없습니다.')
        page.title, page.offset = title, box.top - title.top
        replace_template_text(title, [heading])
        title.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    for shape in others:
        if shape is not page.title and shape.text:
            shape.text_frame.clear()
    return page


def set_wrapping(box, size, override_colors=None):
    frame = box.text_frame
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = True
    for para in frame.paragraphs:
        para.line_spacing = Pt(size * 1.32)
        para._p.get_or_add_pPr().set('latinLnBrk', '1')
        for run in para.runs:
            run.font.size = Pt(size)
            if override_colors is not None:
                run.font.fill.solid()
                run.font.color.rgb = override_colors[0]
                props = run.font._element
                line = props.find(qn('a:ln'))
                if line is None:
                    line = parse_xml(f'<a:ln {nsdecls("a")}><a:round/></a:ln>')
                    props.insert(0, line)
                if not int(line.get('w', '0')):
                    line.set('w', str(Pt(size * .022)))
                fill = FillFormat.from_fill_parent(line)
                fill.solid()
                fill.fore_color.rgb = override_colors[1]
                end = para._p.find(qn('a:endParaRPr'))
                if end is not None:
                    replacement = deepcopy(props)
                    replacement.tag = end.tag
                    para._p.replace(end, replacement)


def wrapped_height(box, size, measured):
    if not box.text.strip():
        return 0
    if measured is not None:
        return Pt(max(size * 1.45, measured + size * .25))
    # Estimate wrapped lines when PowerPoint automation is unavailable.
    face = font(100, True)
    frame = box.text_frame
    limit = (box.width.pt - frame.margin_left.pt - frame.margin_right.pt) * 96 / size
    count = 0
    for paragraph in box.text_frame.paragraphs:
        used = 0
        count += 1
        for char in paragraph.text:
            advance = face.getlength(char)
            if used and used + advance > limit:
                count += 1
                used = 0
            used += advance
    return Pt(size * 1.45 * count)


@dataclass
class WrappedPage:
    box: object
    bottom: int
    title: object = None
    gap: int = 0
    caption_height: float = None
    title_height: float = None
    uses_template: bool = False

    def resize_title(self, text_width):
        frame = self.title.text_frame
        required = Pt(text_width + 2) + frame.margin_left + frame.margin_right
        self.title.width = min(self.title.width, required)

    def render(self, title_size, caption_size):
        self.box.height = wrapped_height(self.box, caption_size, self.caption_height)
        self.box.top = self.bottom - self.box.height
        if self.uses_template and self.box.text.strip():
            add_caption_padding(self.box, caption_size)
        top = self.box.top
        if self.title is not None:
            if self.uses_template and self.title_height is None:
                self.resize_title(template_metrics(self.title)[1])
            self.title.height = wrapped_height(self.title, title_size, self.title_height)
            top -= self.title.height + self.gap
            self.title.top = top
        if top < 0:
            raise ValueError('줄바꿈한 내용이 슬라이드 높이를 초과합니다. 문단을 나누거나 폰트 크기를 줄여 주세요.')


def wrapped_page(ppt, originals, block, title_size, caption_size, left_margin, right_margin,
                 background, colors, mode):
    heading, lines = split_title(block)
    title = None
    gap = Pt(4)
    if originals and (mode == 'paragraphs' or heading) and len(originals) >= 2:
        page = template_page(ppt, originals[1 if heading else 0], heading, lines, allow_new_title=True)
        box, title, bottom = page.box, page.title, page.bottom
        left, width = caption_bounds(ppt.slide_width, right_margin, left_margin, box=box)
        if title is not None:
            gap = max(0, page.offset - title.height)
            title.left += left - box.left
            title.width = max(Pt(1), left + width - title.left)
        box.left, box.width = left, width
    else:
        slide = copy_background(ppt, originals[0]) if originals else add_solid_slide(ppt, background)
        sample = caption_box(slide, ppt.slide_width, ppt.slide_height)
        left, width = caption_bounds(ppt.slide_width, right_margin, left_margin, box=sample)
        if not originals and width <= Pt(2 * max(caption_size, title_size if heading else 0)):
            raise ValueError('한 글자씩의 안쪽 여백을 제외하면 글자가 들어갈 공간이 부족합니다. 좌우 여백이나 폰트 크기를 줄여 주세요.')
        style = run_style(sample)
        box = add_caption(ppt, slide, lines or [''], caption_size, style, left, width, colors)
        bottom = box.top + box.height
        if heading:
            title = slide.shapes.add_textbox(left, 0, width, Pt(1))
            title.name = '제목'
            write_caption(title, ppt.slide_height, [heading], title_size, style, colors)
    override_colors = colors if originals else None
    set_wrapping(box, caption_size, override_colors)
    if title is not None:
        set_wrapping(title, title_size, override_colors)
    if originals:
        set_template_insets(box, caption_size)
        if title is not None:
            set_template_insets(title, title_size)
    else:
        box.text_frame.margin_left = box.text_frame.margin_right = Pt(caption_size)
        if title is not None:
            title.text_frame.margin_left = title.text_frame.margin_right = Pt(title_size)
    return WrappedPage(box, bottom, title, gap, uses_template=bool(originals))


def measured_size(ppt, boxes, size, path, layouts=None):
    """Account for fonts inherited from the template and PowerPoint font substitution."""
    try:
        import pythoncom
        from win32com.client import Dispatch
    except ImportError:
        return size
    # pythoncom initializes the main thread on import.
    worker = current_thread() is not main_thread()
    if worker:
        pythoncom.CoInitialize()
    try:
        try:
            app = Dispatch('PowerPoint.Application')
        except pythoncom.com_error:
            return size
        ppt.save(path)
        doc = app.Presentations.Open(str(path), True, True, False)
        try:
            widest = 0
            for i, (slide, box) in enumerate(zip(doc.Slides, boxes, strict=True)):
                shape = next(s for s in slide.Shapes if s.Id == box.shape_id)
                text = shape.TextFrame.TextRange
                if layouts:
                    page = layouts[i]
                    if isinstance(page, WrappedPage):
                        page.caption_height = text.BoundHeight
                        if page.title is not None:
                            title = next(s for s in slide.Shapes if s.Id == page.title.shape_id)
                            if page.uses_template:
                                # Measure unwrapped text in the temporary presentation only.
                                title.TextFrame.WordWrap = 0
                                page.resize_title(title.TextFrame.TextRange.BoundWidth)
                                title.Width = page.title.width.pt
                                title.TextFrame.WordWrap = -1
                            page.title_height = title.TextFrame.TextRange.BoundHeight
                        continue
                    page.caption_metrics = template_metrics(box, text)
                    if page.title is not None:
                        title = next(s for s in slide.Shapes if s.Id == page.title.shape_id)
                        page.title_metrics = template_metrics(page.title, title.TextFrame.TextRange)
                else:
                    required = text.BoundWidth + 2 * TEMPLATE_INSET * size
                    widest = max(widest, required / box.width.pt)
            if layouts:
                return
            limit = ppt.slide_height.pt * .91 / (1.45 * max(
                len(box.text_frame.paragraphs) for box in boxes) + CAPTION_BOTTOM_INSET)
            return min(limit, size / widest) if widest else size
        finally:
            doc.Close()
    finally:
        if worker:
            pythoncom.CoUninitialize()


def set_bold(box, bold):
    for paragraph in box.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.bold = bold
        end = paragraph._p.find(qn('a:endParaRPr'))
        if end is not None:
            end.set('b', '1' if bold else '0')


def convert(src, *, folder=None, template=None, mode='pairs', left_margin=1, right_margin=1,
            title_size=38, caption_size=33, template_override=False, bold=True,
            background=DEFAULT_BACKGROUND, text_color='#FFFFFF', outline_color='#000000'):
    src = Path(src).resolve()
    directory = Path(folder) if folder else src.parent
    blocks = list(pages(read_text(src), mode))
    if not blocks:
        raise ValueError('TXT 파일에 자막으로 사용할 내용이 없습니다.')
    with TemporaryDirectory() as tmp:
        ppt = open_template(template, tmp)
        if ppt is None:
            ppt = Presentation()
            ppt.slide_width, ppt.slide_height = Pt(960), Pt(540)
        originals = list(ppt.slides)
        layouts = []
        fixed = not originals or template_override
        if fixed:
            colors = tuple(RGBColor.from_string(c.lstrip('#')) for c in (text_color, outline_color))
            layouts = [wrapped_page(ppt, originals, block, title_size, caption_size, left_margin,
                                    right_margin, background, colors, mode) for block in blocks]
            boxes = [page.box for page in layouts]
            size = None
        elif len(originals) >= 2 and (mode == 'paragraphs' or any(split_title(b)[0] for b in blocks)):
            for block in blocks:
                heading, lines = split_title(block)
                source = originals[1 if heading else 0]
                page = template_page(ppt, source, heading, lines)
                left, available = caption_bounds(ppt.slide_width, right_margin, left_margin,
                                                 box=page.box)
                if page.title is not None:
                    page.title.left += left - page.box.left
                page.box.left, page.box.width = left, available
                layouts.append(page)
            boxes = [page.box for page in layouts]
            size = None  # Each template box has its own font size.
        else:
            if template:
                text_color, outline_color = '#FFFFFF', '#000000'
            colors = tuple(RGBColor.from_string(c.lstrip('#')) for c in (text_color, outline_color))
            source = originals[0] if originals else None
            box = caption_box(source, ppt.slide_width, ppt.slide_height) if source is not None else None
            left, available = caption_bounds(ppt.slide_width, right_margin, left_margin, box=box)
            size, style = caption_format(ppt, source, blocks, available)
            boxes = []
            for lines in blocks:
                if originals:
                    slide = copy_background(ppt, originals[0])
                else:
                    slide = add_solid_slide(ppt, background)
                boxes.append(add_caption(ppt, slide, lines, size, style, left, available, colors))
        # Measure with the final weight so wrapping and title width match the output.
        if fixed or bold:
            for box in boxes:
                set_bold(box, bold)
            for page in layouts:
                if page.title is not None:
                    set_bold(page.title, bold)
        ids = ppt.slides._sldIdLst
        for item in list(ids)[:len(originals)]:
            ppt.part.drop_rel(item.rId)
            ids.remove(item)
        fitted = measured_size(ppt, boxes, size, Path(tmp) / 'measure.pptx', layouts)
        if fixed:
            for page in layouts:
                page.render(title_size, caption_size)
        elif layouts:
            for page in layouts:
                page.render(ppt.slide_width)
        else:
            for box, lines in zip(boxes, blocks, strict=True):
                if abs(fitted - size) >= .01:
                    write_caption(box, ppt.slide_height, lines, fitted, style, colors)
                    if bold:
                        set_bold(box, True)
                actual_size = box.text_frame.paragraphs[0].runs[0].font.size.pt
                set_template_insets(box, actual_size)
                add_caption_padding(box, actual_size)
        dest = directory / f'{src.stem}_자막.pptx'
        number = 1
        while dest.exists():
            number += 1
            dest = directory / f'{src.stem}_자막_{number}.pptx'
        ppt.save(dest)
    return dest, len(blocks)
