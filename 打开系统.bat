@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 企业智能办公平台 打开系统
curl -s -m 2 -o nul http://127.0.0.1:8899/api/me
if errorlevel 1 (
  echo 服务未启动，正在自动启动，请稍候…
  start "" "%~dp0启动服务_局域网共享.bat"
  timeout /t 4 /nobreak >nul
)
start "" http://127.0.0.1:8899/
