@echo off
chcp 65001 >nul
title Publicar Servidor Central RPA (Cloudflare Worker)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0servidor_nuvem\worker\deploy_worker.ps1"
echo.
pause

