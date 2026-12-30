# 06. PaddleOCR 모델 자동 다운로드와 배포 검증

[05. 악보 가사 추출과 PPT 배경색 선택](05_악보_가사_추출과_PPT_배경색_선택.md)에서 소개한 **악보 → 가사 TXT** 탭에 문자 인식 엔진 선택 기능을 추가했다. PaddleOCR을 선택하면 실행 중인 PC의 Windows 사용자 계정에 한국어 모델을 내려받는다. 개발 PC의 모델 폴더를 따로 복사할 필요가 없다.

## 1. 다른 PC에서 처음 사용하기

1. [GenCgTools.exe](../dist/GenCgTools.exe)를 대상 Windows PC에 복사해 실행한다.
2. **악보 → 가사 TXT** 탭의 **문자 인식 엔진**에서 **PaddleOCR**을 선택한다.
3. 인터넷에 연결된 상태에서 약 13.5MB의 모델과 문자 사전이 다운로드될 때까지 기다린다. 화면에 **PaddleOCR 준비 완료**가 표시되면 악보 이미지를 연다.
4. 기본 편집기에 열린 TXT를 원본 악보와 대조한다. 줄바꿈은 유지되고 줄 안의 공백은 제거되므로 잘못 읽은 글자를 교정하고 띄어쓰기를 넣어 저장한다.

인터넷을 사용할 수 없는 장소에서 작업하려면 **실제로 사용할 PC와 Windows 계정**으로 미리 PaddleOCR을 선택하고 악보 한 장을 변환해 둔다. 같은 PC라도 다른 계정으로 실행하면 해당 계정에서 모델을 다시 준비해야 한다.

## 2. 엔진별 실행 조건

| 항목 | Windows OCR | PaddleOCR |
|---|---|---|
| 선택 방식 | 최초 기본값 | 사용자가 선택 |
| 필요한 환경 | Windows 한국어 OCR 기능 | 최초 모델 다운로드 시 인터넷 연결 |
| 인식 방식 | Windows 내장 문자 인식 | 한국어 PP-OCRv5 모델을 ONNX Runtime으로 실행 |
| 오프라인 사용 | 한국어 OCR 기능 설치 후 가능 | 모델 다운로드 및 검증 후 가능 |

두 엔진 모두 악보 이미지를 PC에서 처리한다. PaddleOCR은 CPU를 사용하며 배포용 EXE에 ONNX Runtime이 포함되어 있어 별도의 Python, PaddlePaddle, CUDA 설치가 필요 없다. 마지막으로 선택한 엔진과 TXT 저장 위치는 `%LOCALAPPDATA%\ppt2gcg\score2txt.json`에 기록한다.

## 3. 모델 저장 위치와 오류 복구

[paddle_reader.py](../paddle_reader.py)는 [PaddlePaddle의 한국어 PP-OCRv5 모델](https://huggingface.co/PaddlePaddle/korean_PP-OCRv5_mobile_rec_onnx/tree/5c6f574b8e2230adf4287b33e736d71b9fabd28e)에서 다음 두 파일을 받아 버전별로 저장한다.

```text
%LOCALAPPDATA%\ppt2gcg\models\
└── korean_PP-OCRv5_mobile_rec_onnx\
    └── 5c6f574b8e2230adf4287b33e736d71b9fabd28e\
        ├── inference.onnx
        └── inference.yml
```

| 파일 | 용도 | 크기 |
|---|---|---:|
| `inference.onnx` | 가사 한 줄을 인식하는 모델 | 13,418,787바이트 |
| `inference.yml` | 인식 결과를 문자로 변환하는 사전과 설정 | 96,039바이트 |

프로그램은 파일 크기와 SHA-256 값을 확인해 정상 파일을 재사용한다. 누락되거나 손상된 파일만 다시 받는다. 다운로드 중에는 임시 파일에 저장하고 검증을 통과한 뒤에만 정식 파일명으로 교체한다.

**PaddleOCR 준비 실패**가 표시되면 인터넷 연결, Hugging Face 접속 가능 여부, 모델 폴더의 쓰기 권한을 확인한 뒤 악보 파일을 다시 연다. 한국어 OCR 기능이 설치된 PC에서는 **Windows OCR**으로 전환할 수도 있다.

## 4. 배포 빌드와 검증 결과

2026년 12월 30일에 [빌드 스크립트](../build_gui.ps1)에 ONNX Runtime 라이브러리를 포함하도록 설정하고 단일 EXE를 생성했다. 배포 파일은 `dist\GenCgTools.exe`이며 크기는 80,614,122바이트(약 76.9MiB)다. 모델과 문자 사전은 EXE에 포함하지 않았다.

| 검증 대상 | 확인 결과 |
|---|---|
| EXE 최초 실행 환경 | 빈 임시 사용자 폴더에서 모델과 문자 사전을 내려받고 테스트 이미지의 한글 두 줄을 정확히 추출했다. |
| EXE 모델 재사용 | 다운로드 연결을 차단한 뒤 다시 실행해 동일한 TXT가 생성되고 모델 수정 시각이 유지되는 것을 확인했다. |
| Windows OCR 전환 | 같은 테스트 이미지에서 한글 두 줄을 공백 없이 추출했다. |
| 기존 변환 기능 | 자막 PPT 2장에 magenta, 광고 PPT 27장에 black이 적용됐으며 PPTX에서 GCG도 생성됐다. |
| 소스 실행 테스트 | 실제 악보 JPG 세 장에서 각각 9줄, 10줄, 14줄을 추출했다. 문자 사전을 손상시킨 뒤 해당 파일만 다시 받는 동작도 확인했다. |

검증은 개발 PC에서 임시 사용자 폴더를 사용해 진행했다. 다른 물리적 PC에서의 실행은 아직 확인하지 않았다. 실제 악보의 추출 줄 수는 문자 정확도를 나타내지 않으므로 송출 전에 원문과 대조한다.
