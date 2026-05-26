@echo off
REM 파일이름 일괄 변경기 실행 (콘솔 창 없이)
REM 이 파일을 더블클릭하면 됩니다.

cd /d "%~dp0"
start "" pythonw "filename_renamer.py"
