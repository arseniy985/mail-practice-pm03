@echo off
pushd "%~dp0"
powershell -NoProfile -File scripts\launch.ps1
if errorlevel 1 pause
popd
