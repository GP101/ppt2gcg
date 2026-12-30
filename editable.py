"""PowerPoint shapes to GenCG object records."""
from pathlib import Path
import struct
from PIL import Image, ImageFont
from functools import lru_cache
import unicodedata

def style_record(template, size, rgb, stretch, leading):
    style = bytearray(template[76:177])
    style[5] = 0
    struct.pack_into('<i', style, 7, size)
    style[11] = stretch
    style[16] = leading
    # PowerPoint COLORREF is 0x00BBGGRR. GenCG stores B, G, R, A.
    style[38:46] = ((rgb & 0xffffff).to_bytes(3,'big')+b'\xff')*2
    return style

def text_record(template, spans, x, y, width, index):
    a = bytearray(template[:66])
    struct.pack_into('<6i', a, 1, x, y, 0, -spans[0][1], width, 5)
    count = 0
    # Both style IDs are page-local. Define each pair on its first character.
    for j,(text,size,rgb,stretch,leading) in enumerate(spans):
        units = (text+('\0' if j==len(spans)-1 else '')).encode('utf-16-le')
        count += len(units)//2
        for k,(c,) in enumerate(struct.iter_unpack('<H',units)):
            a += struct.pack('<Hii',c,index*2,index*2+1)
            if not k:
                a += style_record(template,size,rgb,stretch,leading)
        index += 1
    struct.pack_into('<I', a, 62, count)
    return a

@lru_cache(maxsize=512)
def advance(c):
    # GenCG uses a full-width CJK face and proportional Latin glyphs.
    if unicodedata.east_asian_width(c) in ('W','F'):
        return 1.0
    return latin_font().getlength(c)/100

@lru_cache(maxsize=1)
def latin_font():
    return ImageFont.truetype('arial.ttf',100)

def fit_line(runs,width,leading,aspect):
    # At SD resolution GenCG rounds each advance to an integer. Distribute
    # fractional advances between adjacent widths within the same text object.
    total = sum(z*sum(map(advance,t)) for t,z,_ in runs)
    count = sum(len(t) for t,_,_ in runs)
    bearing = runs[0][1]*min(.06,max(0,.12-count*.003)) if count>1 else 0
    factor = max(1,width-bearing)/max(1,total)
    for text,size,color in runs:
        exact = size*factor
        lo = int(exact)
        split = round(len(text)*(exact-lo))
        for part,step in ((text[:split],lo+1),(text[split:],lo)):
            if part:
                stretch = max(1,min(255,round((step+(.22 if step==lo else -.22))*100*aspect/size)))
                yield part,size,color,stretch,leading

def label(tr, bounds, proportional, aspect=1):
    ox,oy,sx,sy = bounds
    spans = []
    lines = list(tr.Lines())
    if not lines:
        return None
    first = lines[0]
    for i,line in enumerate(lines):
        runs = []
        previous_face = None
        for run in line.Runs():
            text = run.Text.rstrip('\r\n\v')
            if not text:
                continue
            size = min(999,max(1,round(run.Font.Size*(sy/aspect if proportional else 1))))
            color = run.Font.Color.RGB
            font = run.Font
            face = (font.NameAscii,font.NameFarEast,font.Bold,font.Italic,font.Underline)
            if runs and previous_face == face and runs[-1][1:] == (size,color):
                text = runs.pop()[0]+text
            previous_face = face
            runs.append((text,size,color))
        if i:
            if not spans:
                spans.append(('\r',max(1,round(first.Font.Size*(sy/aspect if proportional else 1))),first.Font.Color.RGB,100,1))
            else:
                spans[-1] = (spans[-1][0]+'\r',*spans[-1][1:])
        if not runs:
            continue
        if proportional:
            leading = 1
            if i+1<len(lines):
                nxt = lines[i+1]
                pitch = (nxt.BoundTop+nxt.BoundHeight-line.BoundTop-line.BoundHeight)*sy
                leading = max(0,min(127,round(pitch-max(r[1] for r in runs)-5)))
            spans.extend(fit_line(runs,line.BoundWidth*sx,leading,aspect))
        else:
            spans.extend((*r,100,1) for r in runs)
    if not any(span[0].strip() for span in spans):
        return None
    size = spans[0][1]
    x = ox+round(tr.BoundLeft*sx)
    y = oy+round((first.BoundTop+first.BoundHeight/2)*sy+size/2)
    if proportional:
        # Offset the GenCG left bearing and baseline relative to the PPT line box.
        x = ox+round(tr.BoundLeft*sx-(size*.075 if len(tr.Text)>1 else 0))
        y = oy+round((first.BoundTop+first.BoundHeight/2)*sy+size*.29)
    return spans,x,y,max(1,round(tr.BoundWidth*sx))

def leaves(shape):
    if shape.Visible == 0:
        return
    if shape.Type == 6:
        for child in shape.GroupItems:
            yield from leaves(child)
    elif shape.HasTable:
        table = shape.Table
        for r in range(1,table.Rows.Count+1):
            for c in range(1,table.Columns.Count+1):
                yield table.Cell(r,c).Shape
    else:
        yield shape

def font_runs(tr):
    for run in tr.Runs():
        font = run.Font
        yield dict(text=run.Text, name=font.Name, latin=font.NameAscii,
                   east_asian=font.NameFarEast, size_pt=font.Size,
                   bold=font.Bold, italic=font.Italic, underline=font.Underline,
                   colorref=font.Color.RGB)

def export_on_slide(slide, root, anchor, png, ew, eh, frame):
    """Render a transparent layer in slide coordinates, clipping any overhang."""
    def export(reference):
        pair = slide.Shapes.Range([root.ZOrderPosition, reference.ZOrderPosition])
        pair.Export(str(png), 2, ew, eh, 1)
        with Image.open(png) as im:
            return im.convert('RGBA')

    layer = export(anchor)
    fw, fh = frame
    if layer.width <= fw and layer.height <= fh:
        return layer

    # PowerPoint expands the PNG to include off-slide effects, but doesn't
    # report the new origin. A symmetric frame restores a known slide center.
    sw, sh = anchor.Width, anchor.Height
    pad_x = max(0, layer.width - fw + 2) * sw / fw
    pad_y = max(0, layer.height - fh + 2) * sh / fh
    layer.close()
    outer = slide.Shapes.AddShape(1, -pad_x, -pad_y, sw+2*pad_x, sh+2*pad_y)
    try:
        outer.Fill.Visible = outer.Line.Visible = 0
        with export(outer) as expanded:
            x = (expanded.width - fw) // 2
            y = (expanded.height - fh) // 2
            return expanded.crop((x, y, x+fw, y+fh))
    finally:
        outer.Delete()


def extract(slide, base, bounds, proportional, fonts=None, render_fonts=False, check=lambda: None):
    ox,oy,sx,sy = bounds
    objects = []
    setup = slide.Parent.PageSetup
    sw,sh = setup.SlideWidth,setup.SlideHeight
    # Ungroup on the unsaved copy so PowerPoint resolves nested transforms.
    def flatten(shapes):
        for shape in list(shapes):
            check()
            if not shape.Visible:
                continue
            if shape.Type == 6:
                yield from flatten(shape.Ungroup())
            else:
                yield shape

    roots = list(flatten(slide.Shapes))
    # An invisible reference rectangle preserves slide coordinates even for
    # asymmetric callouts, rotated shapes and shadows. Crop it out by alpha.
    anchor = slide.Shapes.AddShape(1,0,0,sw,sh)
    anchor.Fill.Visible = anchor.Line.Visible = 0
    export_scale = None
    for j,root in enumerate(roots,1):
        check()
        clear = []
        labels = []
        for shape in leaves(root):
            check()
            if not shape.HasTextFrame or not shape.TextFrame.HasText:
                continue
            tr = shape.TextFrame.TextRange
            if fonts is not None:
                fonts.append(dict(shape=shape.Name, root_index=j, runs=list(font_runs(tr))))
            if render_fonts:
                continue
            block = label(tr,bounds,proportional,0.9 if round(sh*sy)==486 else 1)
            if block:
                labels.append(block)
            clear.append(tr)
        plain = ((root.Type in (1,17) or (root.Type == 14 and labels)) and root.HasTextFrame
                 and not root.Fill.Visible and not root.Line.Visible
                 and not root.HasTable and not root.HasChart)
        if not plain or render_fonts:
            for tr in clear:
                tr.Text = ''
            path = base.with_name(f'{base.stem}_shape{j:03}.tga')
            png = path.with_suffix('.png')
            # Measure the slide alone once. The shape group can extend
            # beyond the slide, so its PNG size isn't a reliable scale.
            zoom = max(1.5,1.5*max(sx,sy))
            ew,eh = round(sw*zoom),round(sh*zoom)
            if export_scale is None:
                anchor.Export(str(png),2,ew,eh,1)
                with Image.open(png) as ref:
                    frame = ref.size
                    export_scale = sx*sw/ref.width, sy*sh/ref.height
                png.unlink()
            rgba = export_on_slide(slide, root, anchor, png, ew, eh, frame)
            png.unlink()
            box = rgba.getchannel('A').getbbox()
            if box:
                left,top,right,bottom = box
                dx,dy = export_scale
                x,y = round(left*dx),round(top*dy)
                w,h = max(1,round(right*dx)-x),max(1,round(bottom*dy)-y)
                rgba.crop(box).resize((w,h),Image.Resampling.LANCZOS).save(path)
                objects.append((path,ox+x,oy+y,w,h))
        objects.extend(labels)

    check()
    anchor.Delete()
    return objects

def encode(b, objects):
    result = bytearray()
    index = 0
    for item in objects:
        if isinstance(item[0],Path):
            path,x,y,w,h = item
            name = str(path.resolve()).encode('cp949')
            if len(name)>255:
                raise ValueError('TGA 경로가 너무 깁니다.')
            result += struct.pack('<Biiiiii',3,x,y,0,0,w,h)+b[217854:217883]+bytes([len(name)])+name+b[217924:217991]
        else:
            result += text_record(b[239684:240293],*item,index)
            index += len(item[0])
    return result+b'\0'

def check(data,pos,objects):
    for item in objects:
        if isinstance(item[0],Path):
            path,x,y,w,h = item
            n = data[pos+54]
            if struct.unpack_from('<Biiiiii',data,pos)!=(3,x,y,0,0,w,h) or Path(data[pos+55:pos+55+n].decode('cp949'))!=path.resolve():
                raise ValueError('GCG 이미지 위치 또는 경로 오류')
            with Image.open(path) as im:
                im.load()
                if im.size!=(w,h):
                    raise ValueError('TGA 크기 오류')
            pos += 55+n+67
        else:
            spans = item[0]
            n = struct.unpack_from('<I',data,pos+62)[0]
            if data[pos]!=1:
                raise ValueError('Expected a text object')
            pos += 66
            raw = bytearray()
            previous = None
            styles = []
            for _ in range(n):
                char,font,color = struct.unpack_from('<Hii',data,pos)
                raw += data[pos:pos+2]
                pos += 10
                if (font,color)!=previous:
                    previous = font,color
                    styles.append((struct.unpack_from('<i',data,pos+7)[0],int.from_bytes(data[pos+38:pos+41],'big'),data[pos+11],data[pos+16]))
                    pos += 101
            if styles != [(size,rgb & 0xffffff,w,l) for _,size,rgb,w,l in spans]:
                raise ValueError('GCG style mismatch')
            if raw.decode('utf-16-le')!=''.join(t for t,*_ in spans)+'\0':
                raise ValueError('GCG text mismatch')
    if data[pos]!=0:
        raise ValueError('GCG 페이지 종료 오류')
    return pos+1
