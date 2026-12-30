# ppt2gcg

## GenCgTools

`dist\GenCgTools.exe` 또는 `python GenCgTools.py`로 실행합니다.

1. **PowerPoint → GenCG** 탭에서 PPT·PPTX를 GCG로 변환합니다. PowerPoint가 필요하며 생성된 TGA 파일은 GCG와 함께 보관합니다.
2. **한글 주보 → 광고 PPT** 탭에서 성안주보 HWP·HWPX를 광고용 PPTX로 변환합니다. PPT 템플릿, 글자색, 그림자를 설정할 수 있습니다.
3. **TXT → 자막 PPT** 탭에서 텍스트를 편집 가능한 하단 자막으로 변환합니다. 기본 저장 파일명은 원본 폴더의 `파일명_자막.pptx`입니다.
4. **악보 → 가사 TXT** 탭에서 PDF 또는 PNG·JPG·JPEG·BMP·WebP 악보를 열면 가사를 인식해 UTF-8 TXT로 저장하고 Windows의 기본 TXT 편집기로 엽니다.

선택한 탭에서 파일을 끌어 놓거나 Ctrl+O로 열면 변환이 시작됩니다. 저장 위치와 옵션은 탭별로 기억합니다. 기존 개별 프로그램도 계속 사용할 수 있습니다.

광고 PPT와 자막 PPT의 **배경색**은 탭마다 따로 저장합니다. `black`(#000000), `magenta`(#FF00FF), `dark green`(#006400, 기본값) 중에서 선택합니다. 템플릿을 해제하면 선택한 배경색을 다시 사용합니다.

### TXT 자막 생성 옵션

- **두줄씩 아래배치**는 빈 줄을 제외하고 처음부터 두 줄씩 묶습니다. 마지막 한 줄도 슬라이드로 만듭니다.
- **빈줄로 구분**은 문단 안의 줄바꿈을 유지하고 빈 줄마다 페이지를 나눕니다. 연속된 빈 줄은 한 번만 구분합니다.

기본 디자인은 진한 녹색(#006400) 16:9 배경과 검은 외곽선이 있는 흰색 굵은 글자입니다. PPT·PPTX 템플릿을 선택하면 첫 장을 반복합니다. PowerPoint 선택 창에서 텍스트 상자 이름을 `자막` 또는 `Subtitle`로 지정하면 해당 상자의 예시 문구를 교체합니다. 이름을 지정하지 않으면 화면 하단의 넓은 텍스트 상자를 찾고, 없으면 새로 추가합니다. 자막은 하단 왼쪽에 정렬합니다. **왼쪽 여백**과 **오른쪽 여백**은 각각 화면 너비의 0~98%로 설정합니다(기본 각 1%, 소수 입력 가능). 두 여백의 합은 100% 미만이어야 합니다. 가장 긴 줄이 남은 폭을 채우도록 전체 슬라이드의 글자 크기를 통일합니다. 문단이 화면 높이를 넘으면 크기를 줄입니다. PowerPoint가 설치되어 있으면 실제 텍스트 폭을 측정하고, 없으면 기본 글꼴로 폭을 추정합니다.

### 악보에서 가사 추출하기

**문자 인식 엔진**에서 Windows OCR 또는 PaddleOCR을 선택합니다. 선택한 엔진과 저장 위치는 사용자별 `score2txt.json`에 저장됩니다.

- **Windows OCR**은 기본값이며 Windows 한국어 OCR 기능이 필요합니다.
- **PaddleOCR**을 선택하면 [PaddlePaddle 한국어 PP-OCRv5 모델](https://huggingface.co/PaddlePaddle/korean_PP-OCRv5_mobile_rec_onnx)의 ONNX 파일과 문자 사전(약 13.5MB)을 현재 PC의 `%LOCALAPPDATA%\ppt2gcg\models` 아래에 내려받습니다. 준비 완료 후 악보를 선택합니다. ONNX Runtime으로 CPU에서 실행하므로 Windows 한국어 OCR이나 별도의 PaddlePaddle 설치가 필요하지 않습니다.

모델은 EXE와 별도로 보관하며 다른 PC나 사용자 계정에서 처음 사용할 때 인터넷 연결이 필요합니다. 유효한 파일은 오프라인에서도 재사용합니다. 누락되거나 손상된 파일만 다시 받습니다. 다운로드가 실패하면 연결을 확인하고 파일을 다시 열거나 Windows OCR을 선택합니다. 두 엔진 모두 악보 이미지를 외부에 전송하지 않습니다.

소스에서 실행하려면 `python -m pip install -r requirements.txt`로 실행 환경에 패키지를 설치합니다.

파일을 선택하거나 끌어 놓으면 입력 파일마다 원본 폴더 또는 지정한 폴더에 `파일명_가사.txt`를 만듭니다. 같은 이름이 있으면 `_2`부터 번호를 붙입니다. PDF는 모든 페이지를 순서대로 하나의 TXT에 저장하고 페이지 사이에 빈 줄을 두 줄 넣습니다. 줄바꿈은 유지하고 각 줄의 공백은 모두 제거합니다. 편집기에서 가사를 확인하고 띄어쓰기를 직접 넣은 뒤 저장하면 세 번째 탭에서 자막 PPT로 변환할 수 있습니다.

수평으로 인쇄된 오선 아래의 가사 줄을 대상으로 합니다. 오선을 찾지 못하면 이미지 전체를 읽어 제목이나 코드가 포함될 수 있습니다. 기울어진 사진, 음표와 겹친 글자, 음절 사이가 넓은 악보는 인식 오류가 생길 수 있습니다.

## 기존 프로그램
Convert ppt or pptx file to Compix gcg file.

PowerPoint 슬라이드와 특정 양식의 한글 주보를 Compix GenCG 문서로 변환하는 Windows 앱입니다.

## 배포용 EXE 빌드

Windows 64비트에서 Python 3.11.9와 PowerShell을 사용했습니다. Python 설치 시 Tcl/Tk와 pip를 포함하고 `python` 명령을 PATH에 등록합니다.

저장소를 복제한 후 아래 세 파일을 `build_gui.ps1`과 같은 폴더에 놓습니다. 이 파일들은 Git에서 제외됩니다.

| 파일 | 준비 방법 |
| --- | --- |
| GenCG_News.gcg | GenCG 설치 폴더의 DOCUMENTS에서 복사 (569,664바이트) |
| GenCG_News(hd).gcg | 같은 폴더에서 복사 (673,888바이트) |
| rhwp.exe | export-text 명령을 지원하는 Windows CLI (사용 버전 v0.9.2) |

템플릿의 내부 구조에 의존하므로 다른 버전에서는 변환이 실패할 수 있습니다. 프로젝트 루트에서 실행합니다.

```powershell
.\build_gui.ps1
```

스크립트가 .buildenv 가상환경을 만들고 requirements.txt의 패키지를 설치한 뒤 PyInstaller로 빌드합니다. 첫 설치에는 인터넷 연결 또는 캐시가 필요합니다.

- `dist\PPT_to_GCG.exe`는 SD와 HD 템플릿을 포함합니다. 변환 PC에 데스크톱 PowerPoint가 필요합니다.
- `dist\HWP_to_GCG.exe`는 SD와 HD 템플릿 및 rhwp.exe를 포함합니다. 맑은 고딕을 사용합니다.

각 EXE는 Python 설치 없이 실행하도록 패키징됩니다. EXE를 외부에 배포하기 전에 포함된 템플릿, 로고 및 외부 도구의 재배포 조건을 확인하세요.

## 사용 방법

GUI에서 파일을 선택하거나 끌어 놓습니다. 기본 저장 위치는 원본 옆의 GCG_output 폴더입니다. PPT 변환 결과에 연결된 TGA는 원래 위치에 유지합니다.

소스에서 실행하려면 빌드 후 PowerShell에서 아래 두 명령 중 하나를 실행합니다.

```powershell
.\.buildenv\Scripts\python.exe ppt_app.py
.\.buildenv\Scripts\python.exe hwp_app.py
```

별도 CMD 실행기는 PATH의 Python을 사용합니다. 가상환경을 사용하려면 먼저 `.\.buildenv\Scripts\Activate.ps1`을 실행합니다. 변환 범위와 제약은 [PowerPoint 안내](PPT_README.md)와 [한글 주보 안내](HWP_README.md)를 참고하세요.
