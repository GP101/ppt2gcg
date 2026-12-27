# ppt2gcg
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
