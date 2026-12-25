@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
echo [1/4] 패키지 설치 중...
%PY% -m pip install -r requirements.txt
if errorlevel 1 ( echo 설치 실패. Python이 설치되어 있는지 확인하세요. & pause & exit /b )
echo Outlook 연결 모듈(pywin32) 확인 중...
%PY% -m pip install --upgrade pywin32
%PY% -c "import pythoncom, win32com.client" 2>nul
if errorlevel 1 %PY% -m pip install --upgrade --force-reinstall pywin32
%PY% -c "import pythoncom, win32com.client" 2>nul
if errorlevel 1 %PY% -m pywin32_postinstall -install 2>nul
%PY% -c "import pythoncom, win32com.client; print('pywin32 OK')"
if errorlevel 1 ( echo pywin32를 불러오지 못했습니다. 이 검은 창을 사진으로 찍어 보내 주세요. & pause & exit /b )
echo.
echo [2/4] 샘플로 테스트 실행 (Outlook 사용 안 함)...
%PY% make_drafts.py --ship "sample\ship_sample.xlsx" --air "sample\air_sample.xlsx" --dry-run -y --week-monday 2026-11-23
echo.
echo [3/4] 바탕화면에 바로가기 만들기...
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\MailMaker.lnk'); $s.TargetPath='%~dp00_run_app.bat'; $s.WorkingDirectory='%~dp0'; $s.IconLocation='%SystemRoot%\System32\shell32.dll,156'; $s.Save()"
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\MailMakerWeb.lnk'); $s.TargetPath='%~dp00_run_web.bat'; $s.WorkingDirectory='%~dp0'; $s.IconLocation='%SystemRoot%\System32\shell32.dll,14'; $s.Save()"
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\MailMakerKim.lnk'); $s.TargetPath='%~dp00_run_web_kim.bat'; $s.WorkingDirectory='%~dp0'; $s.IconLocation='%SystemRoot%\System32\shell32.dll,14'; $s.Save()"
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\MailMakerOutlook.lnk'); $s.TargetPath='%~dp00_outlook_bridge.bat'; $s.WorkingDirectory='%~dp0'; $s.WindowStyle=7; $s.IconLocation='%SystemRoot%\System32\shell32.dll,156'; $s.Save()"
echo.
echo [4/4] 윈도를 켤 때 Outlook 연결 프로그램이 자동으로 뒤에서 켜지도록 등록...
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Startup')+'\MailMakerOutlook.lnk'); $s.TargetPath='%~dp00_outlook_bridge.bat'; $s.WorkingDirectory='%~dp0'; $s.WindowStyle=7; $s.Save()"
call "%~dp00_outlook_bridge.bat"
echo 등록 끝. 이제 GitHub 링크 화면에서 [Outlook 임시 보관함에 저장]을 바로 누를 수 있습니다.
echo.
echo 끝. 바탕화면의 "메일 작성기"를 더블클릭하면 창이 열립니다.
pause
