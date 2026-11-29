@echo off
rem One-shot: LaTeX -> Chinese Word (localized captions + three-line tables)
rem Usage: build_zh.cmd input.tex [output.docx]
rem NOTE: keep this file ASCII-only; cmd.exe reads it in the OEM code page.
setlocal
set "ROOT=%~dp0"
set "TMP=%ROOT%.tmp"
set "TEMP=%ROOT%.tmp"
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

"%T2W%" convert "%~1" -o "%OUT%.raw.docx" --vector-figures
if errorlevel 1 exit /b 1
"%PY%" -X utf8 "%ROOT%tools\zh_docx.py" "%OUT%.raw.docx" -o "%OUT%" --cn
if errorlevel 1 exit /b 1
del "%OUT%.raw.docx"
endlocal
