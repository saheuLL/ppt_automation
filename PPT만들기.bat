@echo off
chcp 65001 >nul
cd /d "%~dp0"

if exist ".venv\Scripts\pythonw.exe" (
    start "" ".venv\Scripts\pythonw.exe" run_gui.py
    exit /b 0
)

echo [PPT 만들기] 최초 1회 실행 환경을 준비합니다...
echo.

where python >nul 2>&1
if errorlevel 1 (
    where py >nul 2>&1
    if errorlevel 1 (
        echo [오류] Python이 설치되어 있지 않습니다.
        echo Microsoft Store에서 "Python 3.13"을 설치한 뒤 이 파일을 다시 실행해 주세요.
        echo.
        pause
        exit /b 1
    )
    set "PY_CMD=py -3"
) else (
    set "PY_CMD=python"
)

echo 1/2. 가상환경(.venv) 생성 중...
%PY_CMD% -m venv .venv
if errorlevel 1 (
    echo [오류] 가상환경 생성에 실패했습니다.
    pause
    exit /b 1
)

echo 2/2. 필요한 패키지 설치 중... (1분 정도 걸릴 수 있습니다)
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
".venv\Scripts\python.exe" -m pip install -e .
if errorlevel 1 (
    echo [오류] 패키지 설치에 실패했습니다. 인터넷 연결을 확인해 주세요.
    pause
    exit /b 1
)

echo.
echo 준비 완료! 프로그램을 실행합니다.
start "" ".venv\Scripts\pythonw.exe" run_gui.py
exit /b 0
