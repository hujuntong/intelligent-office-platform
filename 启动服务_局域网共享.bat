@echo off
chcp 65001 >nul
title 企业智能办公平台 局域网共享服务
cd /d "%~dp0"
echo.
echo  已按局域网共享模式启动，同事可通过你的IP访问…
echo  请访问 http://你的IP:8899 告知同事
echo  查看本机IP：另开一个 cmd 运行 ipconfig
echo.
set HOST=0.0.0.0
python server.py
if errorlevel 1 (
  echo.
  echo 未检测到 python，尝试用 py -3 启动...
  py -3 server.py
)
pause
