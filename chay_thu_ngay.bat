@echo off
chcp 65001 >nul
set PYTHON="C:\Users\Tuan\AppData\Local\Python\pythoncore-3.14-64\python.exe"
if not exist %PYTHON% set PYTHON=python
echo Dang khoi dong ThiOnline Pro tai http://localhost:8080 ...
start "" http://localhost:8080
%PYTHON% -m http.server 8080
