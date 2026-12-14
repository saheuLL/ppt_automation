# PPT 만들기 (`ppt-merger`)

찬양·예배 곡 목록을 붙여넣으면 로컬 폴더에서 PPT를 찾아 순서대로 하나의 PPT로 합쳐주는 Windows 데스크톱 앱입니다.  
로컬 폴더에 없는 곡은 티스토리 블로그(새찬송가 / CCM PPT악보)에서 자동으로 검색해 다운로드합니다.

> **실행 환경:** Windows 64비트 + Microsoft PowerPoint 설치 필요 (Python 별도 설치 불필요)

## 실행 방법

### 방법 1. `PPT만들기.bat`으로 실행 (Windows 11 스마트 앱 컨트롤 차단 시 추천)
Windows 11의 **스마트 앱 컨트롤**이 서명 없는 `.exe` 실행을 차단하는 PC에서는 이 방법을 사용하세요.
1. Microsoft Store에서 **Python 3.13**을 설치합니다. (최초 1회)
2. 이 저장소를 ZIP으로 다운로드(우측 상단 `Code → Download ZIP`) 후 압축을 풉니다.
3. 폴더 안의 **`PPT만들기.bat`**을 더블클릭합니다.
   - 최초 1회 필요한 패키지를 자동 설치한 뒤 프로그램이 실행됩니다.
   - 두 번째부터는 검은 창 없이 바로 GUI가 열립니다.

### 방법 2. 단일 `.exe` 파일로 실행 (스마트 앱 컨트롤이 꺼진 PC)
1. [GitHub Releases](https://github.com/saheuLL/ppt_automation/releases/latest)에서 **`PPT만들기.exe`**를 다운로드합니다.
2. 처음 실행 시 Windows SmartScreen 경고가 뜨면 `추가 정보 → 실행`을 누릅니다.

### 기본 사용 순서
1. 최초 1회 우측 상단 **`[설정]`**에서 찬양 PPT가 모여 있는 **PPT 폴더**를 지정합니다.
2. 메인 화면에서 **베이스 PPT**를 고르고, 곡 목록을 한 줄에 하나씩 붙여넣은 뒤 **`[PPT 만들기]`**를 누릅니다.

## 주요 기능
- **베이스 PPT 직접 저장:** 베이스의 1번 슬라이드만 남기고 곡들을 순서대로 합쳐 원래 파일 이름으로 저장합니다. 저장 전 `.bak` 백업을 만들고, 성공 시 자동 삭제합니다. (설정에서 새 파일로 저장도 가능)
- **원본 서식·배경 유지:** PowerPoint COM으로 슬라이드별 마스터·배경·텍스트 여백을 보존해 병합합니다.
- **유연한 검색:** 띄어쓰기·`_`·`-`·대소문자를 무시하며, `1. 꽃들도(G)`처럼 앞쪽 번호나 뒤쪽 코드 표기가 붙어 있어도 자동으로 정리해 찾습니다.
- **없는 곡 온라인 자동 검색·다운로드:**
  - 새찬송가 645곡(`hymns.csv`) 기준 자동 분기 → 찬송가는 배경 있는 새찬송가 PPT, 일반 찬양(CCM)은 Wide PPT 우선 다운로드
  - 로컬 캐시(`~/.ppt_merger_cache/`)로 서버 부담 최소화
- **편의 UI (`customtkinter`):** 헤더(`[설정]` `[도움말]` `[다크/라이트]`), 읽기 전용 경로 표시, 완료 후 `[폴더 열기]`(생성된 파일 선택 상태로 탐색기 열기), 실패/누락 로그 빨간색 강조

---

## 개발자 설치 및 실행

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -e ".[dev]"
```

### GUI 실행
```powershell
python run_gui.py
```

### CLI 사용
```powershell
# 베이스 PPT에 직접 저장 (--out 생략)
python -m ppt_merger --folder C:\ppts --base C:\ppts\base.pptx

# 새 파일로 저장 + txt 리스트 사용 (--no-web 으로 온라인 검색 비활성화 가능)
python -m ppt_merger --folder C:\ppts --base C:\ppts\base.pptx --out C:\ppts\result.pptx --list list.txt
```

### 단일 exe 빌드 (`dist\PPT만들기.exe`)
```powershell
pip install pyinstaller
python -m PyInstaller --onefile --noconsole `
  --name "PPT만들기" `
  --icon "src\ppt_merger\public\app.ico" `
  --paths src `
  --hidden-import win32timezone `
  --collect-data customtkinter `
  --add-data "src\ppt_merger\public\hymns.csv;ppt_merger/public" `
  --add-data "src\ppt_merger\public\app.ico;ppt_merger/public" `
  --distpath dist --workpath build --specpath build `
  run_gui.py -y
```

### 테스트
```powershell
pytest
```

## 라이선스
[MIT License](LICENSE)

## 문서
- [CHANGELOG](CHANGELOG.md)
- 계획서: [v0.1](docs/plan/v0.1.md) · [v0.2](docs/plan/v0.2.md) · [v0.3](docs/plan/v0.3.md)
- [작업일지](docs/worklog/) (날짜별, 템플릿: `_template.md`)
