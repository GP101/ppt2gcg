"""Extract printed lyrics from images and PDF pages with local OCR."""
import asyncio
from contextlib import closing
import io
from pathlib import Path
import re

from PIL import Image, ImageOps


def bands(rows, gap):
    start = last = None
    for y in rows:
        if last is None or y - last > gap:
            if last is not None:
                yield start, last + 1
            start = y
        last = y
    if last is not None:
        yield start, last + 1


def lyric_rows(image):
    # Horizontal ink density peaks at the five equally spaced staff lines.
    ink = image.point(lambda x: 255 if x < 160 else 0)
    if not ink.getbbox():
        return
    image = image.crop(ink.getbbox())
    ink = ink.crop(ink.getbbox())
    density = ink.resize((1, ink.height), Image.Resampling.BOX).tobytes()
    peaks = [a for a, _ in bands((i for i, v in enumerate(density) if v >= 145), 1)]
    staves = []
    for i, first in enumerate(peaks):
        if staves and first <= staves[-1][1]:
            continue
        # A faded inner staff line may not reach the density threshold.
        for last in reversed(peaks[i+3:i+5]):
            step = (last-first)/4
            if step < 3 or step > ink.width/10:
                continue
            hits = sum(any(abs(y-(first+k*step)) <= max(1.1, step*.22)
                           for y in peaks[i+1:i+4]) for k in range(1,4))
            if hits >= 2 and last-first <= (peaks[i+1]-first)*6:
                staves.append((first,last,step))
                break
        else:
            # A rasterized PDF can blur the fifth line below the peak threshold.
            group = peaks[i:i+4]
            if len(group) == 4:
                step = (group[-1]-first)/3
                fifth = round(group[-1]+step)
                if (3 <= step <= ink.width/10 and fifth < ink.height
                        and all(abs(y-first-k*step) <= 1 for k,y in enumerate(group))
                        and density[fifth] >= 100):
                    staves.append((first, fifth, step))
    if not staves:
        yield image, False
        return
    for i, (_, bottom, step) in enumerate(staves):
        end = staves[i+1][0] if i+1 < len(staves) else ink.height
        threshold = 3 if end == ink.height else 8
        rows = (y for y in range(bottom+1, end) if density[y] >= threshold)
        for top, stop in bands(rows, max(1, round(step*.2))):
            if top <= bottom+1 or stop-top < step*.95 or stop-top > step*5 or stop >= end-1 and end < ink.height:
                continue
            strip = ink.crop((0, top, ink.width, stop))
            left, _, right, _ = strip.getbbox()
            strip = image.crop((left, top, right, stop))
            if strip.width >= strip.height:
                yield strip, True


def clean_line(text):
    text = ' '.join(text.strip(' |\t_~—').split())
    if not re.search('[가-힣A-Za-z]', text):
        return ''
    if all(re.fullmatch(r'[A-G][#b♭♯]?(?:m|maj|min|dim|aug|sus|add)?\d*(?:/[A-G][#b]?)?', word)
           for word in text.split()):
        return ''
    if re.search('[가-힣]', text):
        text = re.sub(r'[-=﹣]+', '', text)
    return ''.join(text.split())


def compact_syllables(image):
    # Note durations can leave isolated syllables too far apart for Windows OCR.
    ink = image.point(lambda x: 255 if x < 165 else 0)
    columns = ink.resize((ink.width, 1), Image.Resampling.BOX).tobytes()
    spans = list(bands((x for x,v in enumerate(columns) if v), max(2, image.height//2)))
    if len(spans) < 2:
        return image
    parts = []
    for start, end in spans:
        bounds = ink.crop((start, 0, end, ink.height)).getbbox()
        if bounds and bounds[3]-bounds[1] >= ink.height*.4:
            parts.append(image.crop((start, 0, end, image.height)))
    if not parts:
        return image
    gap = max(1, image.height//4)
    width = sum(part.width for part in parts) + gap*(len(parts)-1)
    compact = Image.new('L', (width, image.height), 255)
    x = 0
    for part in parts:
        compact.paste(part, (x, 0))
        x += part.width + gap
    return compact


async def read_region(engine, image, single_line, limit):
    from winrt.windows.graphics.imaging import BitmapDecoder
    from winrt.windows.storage.streams import DataWriter, InMemoryRandomAccessStream

    # Leave a white border so that tight crops retain their outer characters.
    scale = min(40/image.height if single_line else 2, (limit-40)/max(image.size))
    size = tuple(max(1, round(n*scale)) for n in image.size)
    scaled = image.resize(size, Image.Resampling.LANCZOS)
    png = io.BytesIO()
    ImageOps.expand(scaled, 20, 255).save(png, 'PNG')
    with InMemoryRandomAccessStream() as stream:
        with DataWriter(stream) as writer:
            writer.write_bytes(png.getvalue())
            await writer.store_async()
            writer.detach_stream()
        stream.seek(0)
        decoder = await BitmapDecoder.create_async(stream)
        with await decoder.get_software_bitmap_async() as bitmap:
            result = await engine.recognize_async(bitmap)
            if single_line:
                # Windows sometimes returns several fragments for one lyric row.
                words = sorted((w for line in result.lines for w in line.words),
                               key=lambda w: w.bounding_rect.x)
                return [' '.join(w.text for w in words)]
            return [line.text for line in result.lines]


async def read_lyrics(image):
    import winrt.windows.foundation.collections  # WinRT vector projections
    from winrt.windows.globalization import Language
    from winrt.windows.media.ocr import OcrEngine

    engine = OcrEngine.try_create_from_language(Language('ko'))
    if engine is None:
        raise RuntimeError('Windows 설정의 언어 옵션에서 한국어 OCR 기능을 설치하세요.')
    lines = []
    for region, single_line in lyric_rows(image):
        rows = await read_region(engine, region, single_line, OcrEngine.max_image_dimension)
        if single_line and not rows[0].strip():
            compact = compact_syllables(region)
            if compact.width < region.width * .5:
                retry = await read_region(engine, compact, True, OcrEngine.max_image_dimension)
                # Compacting chord symbols can turn them into spurious Latin words.
                if re.search(r'[가-힣]', retry[0]):
                    rows = retry
        lines.extend(filter(None, map(clean_line, rows)))
    return lines


def windows_lines(image):
    # WinRT may load an older bundled C++ runtime that prevents later ONNX imports.
    import ctypes
    try:
        runtime = ctypes.WinDLL('msvcp140.dll', winmode=0x800)  # System32 only
    except OSError:
        runtime = None  # WinRT can still use its bundled copy.

    try:
        from winrt.runtime import MTA, init_apartment, uninit_apartment
        init_apartment(MTA)
        try:
            lines = asyncio.run(read_lyrics(image))
        finally:
            uninit_apartment()
    except ImportError as exc:
        raise RuntimeError('Windows OCR 모듈이 없습니다. requirements.txt의 winrt 패키지를 설치하세요.') from exc
    return lines


def paddle_lines(image, reader):
    for region, single_line in lyric_rows(image):
        if single_line:
            yield clean_line(reader(region))
            continue
        # The recognition model accepts one line at a time, including staff-free crops.
        ink = region.point(lambda x: 255 if x < 160 else 0)
        density = ink.resize((1, ink.height), Image.Resampling.BOX).tobytes()
        for start, end in bands((i for i,v in enumerate(density) if v), 2):
            bounds = ink.crop((0,start,ink.width,end)).getbbox()
            if bounds and end-start >= 3:
                yield clean_line(reader(region.crop((bounds[0],start,bounds[2],end))))


def page_text(image, reader):
    lines = windows_lines(image) if reader is None else paddle_lines(image, reader)
    return '\n'.join(filter(None, lines))


def pdf_text(src, reader, progress):
    import pypdfium2 as pdfium

    pages = []
    with pdfium.PdfDocument(src) as pdf:
        for index in range(len(pdf)):
            if progress:
                progress(index + 1, len(pdf))
            try:
                with closing(pdf[index]) as page:
                    # Render one page at a time, limiting memory for oversized scores.
                    scale = min(300 / 72, 4000 / max(page.get_size()))
                    with closing(page.render(scale=scale, grayscale=True)) as bitmap:
                        with bitmap.to_pil() as image:
                            pages.append(page_text(image, reader))
            except Exception as exc:
                raise RuntimeError(f'PDF {index+1}페이지 처리 실패: {exc}') from exc
    # Three line breaks leave exactly two empty lines between page texts.
    return '\n\n\n'.join(pages)


def convert(src, *, folder=None, reader=None, progress=None):
    src = Path(src)
    if src.suffix.lower() == '.pdf':
        text = pdf_text(src, reader, progress)
    else:
        with Image.open(src) as original:
            rgba = ImageOps.exif_transpose(original).convert('RGBA')
            image = Image.new('L', rgba.size, 255)
            image.paste(rgba.convert('L'), mask=rgba.getchannel('A'))
        text = page_text(image, reader)
    if not text.strip():
        raise ValueError('가사를 인식하지 못했습니다. 선명한 악보 파일을 사용하세요.')
    directory = Path(folder) if folder else src.parent
    number = 1
    while True:
        suffix = '' if number == 1 else f'_{number}'
        dest = directory / f'{src.stem}_가사{suffix}.txt'
        try:
            with dest.open('x', encoding='utf-8') as output:
                output.write(text + '\n')
            return dest
        except FileExistsError:
            number += 1
