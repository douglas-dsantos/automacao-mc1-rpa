@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Preparar Pasta IA/ Opcional (Ollama + Qwen Sob Demanda)

if exist ".build_venv_3.14\Scripts\python.exe" (
    ".build_venv_3.14\Scripts\python.exe" preparar_pasta_ia.py
) else (
    python preparar_pasta_ia.py
)
echo.
pause
