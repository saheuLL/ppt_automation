# ppt-merger

파일명 리스트를 붙여넣으면 로컬 폴더에서 PPT를 찾아 순서대로 하나로 합칩니다. (Windows + PowerPoint 필요)

## 설치
```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -e .[dev]
```

## 사용
```powershell
python -m ppt_merger --folder C:\ppts --base C:\ppts\base.pptx --out C:\ppts\result.pptx
```
실행 후 이름을 붙여넣고 빈 줄로 끝냅니다.
```
aaa
bbb
ccc
```
txt 파일로 넣으려면 `--list list.txt`를 추가합니다 (한 줄에 이름 하나, UTF-8).
```powershell
python -m ppt_merger --folder C:\ppts --base C:\ppts\base.pptx --out C:\ppts\result.pptx --list list.txt
```
- 베이스는 1번 슬라이드만 남습니다.
- 후보가 여러 개면 번호를 물어봅니다. 없으면 "없음"으로 알려줍니다.

## GUI / exe
```powershell
python run_gui.py          # GUI 실행
pip install pyinstaller
python -m PyInstaller --onefile --noconsole --name ppt-merger --paths src --hidden-import win32timezone --distpath dist --workpath build --specpath build run_gui.py
```
빌드 결과: `dist\ppt-merger.exe` (실행하는 PC에 PowerPoint 필요)

## 테스트
```powershell
pytest
```

## 문서
- [CHANGELOG](CHANGELOG.md)
- [v0.1 계획서](docs/plan/v0.1.md)
- [작업일지](docs/worklog/) (날짜별, 템플릿: `_template.md`)
