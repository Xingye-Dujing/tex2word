@echo off
rem tex2word launcher -- keeps temp/cache files on this drive (nothing on C:)
rem NOTE: keep this file ASCII-only; cmd.exe reads it in the OEM code page.
setlocal
set "ROOT=%~dp0"
set "TMP=%ROOT%.tmp"
set "TEMP=%ROOT%.tmp"
set "UV_CACHE_DIR=%ROOT%.cache\uv"
set "PYTHONWARNINGS=ignore"
"%ROOT%.venv\Scripts\tex2word.exe" %*
endlocal
