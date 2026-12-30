"""Create editable, bottom-aligned PowerPoint subtitles from plain text."""
from copy import deepcopy
from threading import current_thread, main_thread
from pathlib import Path
from tempfile import TemporaryDirectory

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Emu, Pt

from hwp2ppt import copy_background, font, open_template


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
    return max(candidates, key=lambda s: s.top + s.height, default=None)


def validate_margins(left, right):
    if not (0 <= left <= 98 and 0 <= right <= 98 and left + right < 100):
        raise ValueError('좌우 여백은 각각 0~98%로 입력하고 합계는 100% 미만으로 설정하세요.')


def caption_bounds(width, right_margin, left_margin=1):
    validate_margins(left_margin, right_margin)
    left = round(width * left_margin / 100)
    return left, width - left - round(width * right_margin / 100)


def caption_format(ppt, template, blocks, available):
    width, height = ppt.slide_width, ppt.slide_height
    box = caption_box(template, width, height) if template is not None else None
    style = None
    if box is not None:
        run = next((r for p in box.text_frame.paragraphs for r in p.runs if r.text.strip()), None)
        if run is not None:
            style = deepcopy(run._r.rPr)

    # Width and height can be limited by different slides.
    measure = font(100, True)
    longest = max(measure.getlength(line) for lines in blocks for line in lines)
    size = min(Emu(available).pt * 96 / max(1, longest),
               height.pt * .91 / (1.45 * max(map(len, blocks))))
    if size < 1:
        raise ValueError('한 페이지에 자막이 너무 많습니다. 줄이나 문단을 나눠 주세요.')
    return size, style


def add_caption(ppt, slide, lines, size, style, left, available):
    width, height = ppt.slide_width, ppt.slide_height
    box = caption_box(slide, width, height)
    if box is None:
        box = slide.shapes.add_textbox(left, 0, available, height)
        box.name = '자막'
    else:
        box.left, box.width = left, available
    write_caption(box, height, lines, size, style)
    return box


def write_caption(box, height, lines, size, style):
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
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font._element.insert(0, parse_xml(
                f'<a:ln {nsdecls("a")} w="{Pt(size * .022)}">'
                '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:round/></a:ln>'))
            run.font._element.append(parse_xml(f'<a:ea {nsdecls("a")} typeface="맑은 고딕"/>'))
        run.font.size = Pt(size)


def measured_size(ppt, boxes, size, path):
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
            for slide, box in zip(doc.Slides, boxes, strict=True):
                shape = next(s for s in slide.Shapes if s.Id == box.shape_id)
                text = shape.TextFrame.TextRange
                widest = max(widest, text.BoundWidth)
            limit = ppt.slide_height.pt * .91 / (1.45 * max(
                len(box.text_frame.paragraphs) for box in boxes))
            return min(limit, size * boxes[0].width.pt / widest) if widest else size
        finally:
            doc.Close()
    finally:
        if worker:
            pythoncom.CoUninitialize()


def convert(src, *, folder=None, template=None, mode='pairs', left_margin=1, right_margin=1):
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
        left, available = caption_bounds(ppt.slide_width, right_margin, left_margin)
        size, style = caption_format(ppt, originals[0] if originals else None, blocks, available)
        boxes = []
        for lines in blocks:
            if originals:
                slide = copy_background(ppt, originals[0])
            else:
                slide = ppt.slides.add_slide(ppt.slide_layouts[6])
                slide.background.fill.solid()
                slide.background.fill.fore_color.rgb = RGBColor(0, 0, 0)
            boxes.append(add_caption(ppt, slide, lines, size, style, left, available))
        ids = ppt.slides._sldIdLst
        for item in list(ids)[:len(originals)]:
            ppt.part.drop_rel(item.rId)
            ids.remove(item)
        fitted = measured_size(ppt, boxes, size, Path(tmp) / 'measure.pptx')
        if abs(fitted - size) >= .01:
            for box, lines in zip(boxes, blocks, strict=True):
                write_caption(box, ppt.slide_height, lines, fitted, style)
        dest = directory / f'{src.stem}_자막.pptx'
        number = 1
        while dest.exists():
            number += 1
            dest = directory / f'{src.stem}_자막_{number}.pptx'
        ppt.save(dest)
    return dest, len(blocks)
