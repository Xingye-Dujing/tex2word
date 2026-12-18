@echo off
rem One-shot: LaTeX -> Chinese Word (localized captions + three-line tables)
rem Usage: build_zh.cmd input.tex [output.docx]
rem NOTE: keep this file ASCII-only; cmd.exe reads it in the OEM code page.
setlocal
set "ROOT=%~dp0"
set "TMP=%ROOT%.tmp"
set "TEMP=%ROOT%.tmp"
if not exist "%ROOT%.tmp" mkdir "%ROOT%.tmp" >nul 2>&1
set "UV_CACHE_DIR=%ROOT%.cache\uv"
set "PYTHONWARNINGS=ignore"
set "PY=%ROOT%.venv\Scripts\python.exe"
set "T2W=%ROOT%.venv\Scripts\tex2word.exe"

if "%~1"=="" (
  echo Usage: build_zh.cmd input.tex [output.docx]
  exit /b 2
)
if "%~2"=="" (
  set "OUT=%~dpn1.docx"
) else (
  set "OUT=%~2"
)
rem Intermediate raw file lives in .tmp (unique name), never beside the output:
rem a failed run leaves nothing behind and cannot clobber an existing file.
set "RAW=%ROOT%.tmp\build_zh-%RANDOM%-%RANDOM%.raw.docx"

"%T2W%" convert "%~1" -o "%RAW%" --vector-figures
if errorlevel 1 goto :fail
"%PY%" -X utf8 "%ROOT%tools\zh_docx.py" "%RAW%" -o "%OUT%" --cn
if errorlevel 1 goto :fail
if exist "%RAW%" del "%RAW%"
endlocal
exit /b 0

:fail
if exist "%RAW%" del "%RAW%"
endlocal
exit /b 1
