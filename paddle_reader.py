"""Per-user PaddleOCR Korean recognizer. Only the runtime ships with the app."""
from functools import lru_cache
import hashlib
import os
from pathlib import Path
import tempfile
from urllib.request import urlopen

from PIL import Image

MODEL = 'korean_PP-OCRv5_mobile_rec_onnx'
REVISION = '5c6f574b8e2230adf4287b33e736d71b9fabd28e'
BASE_URL = f'https://huggingface.co/PaddlePaddle/{MODEL}/resolve/{REVISION}/'
FILES = {
    'inference.onnx': (13418787, '92f0b7785e64fc9090106a241cf4c1eb97472824558272751b88a2a4476d3a08'),
    'inference.yml': (96039, 'f757fa1c40e99edcf27e9cce879b93eb2a51fa46f5ef39095689b8c37dd75998'),
}


def model_dir():
    return Path(os.environ.get('LOCALAPPDATA') or Path.home()) / 'ppt2gcg' / 'models' / MODEL / REVISION


def fetch(path, size, digest, report):
    if path.is_file() and path.stat().st_size == size:
        with path.open('rb') as f:
            if hashlib.file_digest(f, 'sha256').hexdigest() == digest:
                return
    report(f'PaddleOCR 다운로드 중  {path.name}')
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix='.part', delete=False) as out:
        staging = Path(out.name)
    try:
        checksum = hashlib.sha256()
        received = 0
        with urlopen(BASE_URL + path.name, timeout=30) as response, staging.open('wb') as out:
            while chunk := response.read(256 * 1024):
                received += len(chunk)
                if received > size:
                    raise ValueError('예상 파일 크기를 초과했습니다.')
                out.write(chunk)
                checksum.update(chunk)
                report(f'PaddleOCR 다운로드 중  {path.name}  {received*100//size}%')
        if received != size or checksum.hexdigest() != digest:
            raise ValueError('모델 파일 검증에 실패했습니다.')
        staging.replace(path)
    finally:
        staging.unlink(missing_ok=True)


def prepare(report=lambda message: None):
    folder = model_dir()
    try:
        folder.mkdir(parents=True, exist_ok=True)
        for name, (size, digest) in FILES.items():
            fetch(folder / name, size, digest, report)
    except (OSError, ValueError) as exc:
        raise RuntimeError(f'PaddleOCR 모델을 준비하지 못했습니다. 인터넷 연결과 폴더 권한을 확인하세요.\n{folder}\n{exc}') from exc
    report('PaddleOCR 모델 불러오는 중')
    return load_reader(folder)


@lru_cache(maxsize=1)
def load_reader(folder):
    import numpy as np
    import onnxruntime as ort
    import yaml

    config = yaml.safe_load((folder/'inference.yml').read_text(encoding='utf8'))
    alphabet = [''] + config['PostProcess']['character_dict'] + [' ']
    options = ort.SessionOptions()
    options.log_severity_level = 3
    options.intra_op_num_threads = 2
    session = ort.InferenceSession(str(folder/'inference.onnx'), options, providers=['CPUExecutionProvider'])
    input_name = session.get_inputs()[0].name

    def read(image):
        width = min(3200, max(4, round(image.width*48/image.height)))
        scaled = image.resize((width,48),Image.Resampling.BICUBIC)
        pixels = np.asarray(scaled, dtype='float32') / 127.5 - 1
        tensor = np.zeros((1,3,48,max(320,width)), dtype='float32')
        tensor[:,:,:,:width] = pixels
        scores = session.run(None, {input_name: tensor})[0][0]
        # CTC decoding skips blank tokens and collapses adjacent duplicates.
        ids = scores.argmax(axis=1)
        indices = [i for i,j in enumerate(ids) if j and (i == 0 or ids[i-1] != j)]
        if not indices or scores[indices,ids[indices]].mean() < .45:
            return ''
        return ''.join(alphabet[ids[i]] for i in indices)
    return read
