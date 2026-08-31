@echo off
title 航飞AI 独立服务（局域网共享）
cd /d "%~dp0"
echo.
echo  正在以局域网模式启动（同事可通过你的内网IP访问）...
echo  启动后把 http://你的内网IP:8899 发给同事即可
echo  查看内网IP：另开一个 cmd 输入 ipconfig
echo.
set HOST=0.0.0.0
python server.py
if errorlevel 1 (
  echo.
  echo 未检测到 python，尝试用 py -3 启动...
  py -3 server.py
)
pause
