@echo off
chcp 65001 >nul
setlocal
if "%~1"=="" (
  echo 用法：把 .docx 文件拖到这个 bat 上
  pause
  exit /b 1
)
python "%~dp0reformat.py" "%~1"
echo.
echo 完成。排版稿在同目录，文件名带“-排版”。
pause
