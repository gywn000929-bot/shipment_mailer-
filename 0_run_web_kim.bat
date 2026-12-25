@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
echo 메일 작성기(김민지 계장)가 브라우저에 열립니다. 이 검은 창은 최소화해 두고, 다 쓰면 닫으세요.
%PY% web_app.py --kim
pause
