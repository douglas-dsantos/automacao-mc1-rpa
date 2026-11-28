"""supervisor_externo.py - Watchdog Externo com IA (Gemini 3.8 Flash)
Executa a Automação MC1 RPA como subprocesso. Se ocorrer falha ou encerramento
inesperado, aciona a IA para analisar o erro, propor o patch e permitir reiniciar.
"""

from __future__ import annotations

import collections
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

import tkinter as tk

try:
    import customtkinter as ctk
    _TEM_CTK = True
except ImportError:
    _TEM_CTK = False

from ia_supervisor import (
    JanelaSupervisorIA,
    abrir_supervisor_ia_se_solicitado,
    SCRIPT_PRINCIPAL,
    BASE_DIR,
)

BUFFER_LOGS_MAX = 200


def encontrar_python_executavel() -> str:
    """Encontra o python do venv ou o python atual."""
    venv_py = BASE_DIR / ".build_venv_3.14" / "Scripts" / "python.exe"
    if venv_py.is_file():
        return str(venv_py)
    return sys.executable


def monitorar_e_executar():
    python_cmd = encontrar_python_executavel()
    script_alvo = SCRIPT_PRINCIPAL

    print("==================================================")
    print("🤖 SUPERVISOR EXTERNO COM IA (Gemini 3.8 Flash)")
    print(f"Alvo: {script_alvo.name}")
    print(f"Python: {python_cmd}")
    print("==================================================")

    while True:
        print(f"\n🚀 Iniciando automação [{time.strftime('%H:%M:%S')}]...")
        buffer_logs = collections.deque(maxlen=BUFFER_LOGS_MAX)

        proc = subprocess.Popen(
            [python_cmd, str(script_alvo)],
            cwd=str(BASE_DIR),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            universal_newlines=True,
        )

        # Ler saída em tempo real
        for linha in iter(proc.stdout.readline, ""):
            print(linha, end="")
            buffer_logs.append(linha)
        proc.stdout.close()
        proc.wait()

        codigo_retorno = proc.returncode
        print(f"\nProcesso finalizado com código: {codigo_retorno}")

        if codigo_retorno == 0:
            print("✅ Automação finalizada com sucesso.")
            break

        # Processo caiu com erro!
        print("⚠️ Falha detectada! Coletando logs para o Supervisor IA...")
        logs_completos = "".join(buffer_logs)

        # Extrair mensagem de erro dos logs
        erro_resumo = f"Processo encerrou com código de saída {codigo_retorno}."
        for l in reversed(list(buffer_logs)):
            if "Error" in l or "Exception" in l or "Traceback" in l or "ERRO" in l:
                erro_resumo = l.strip()
                break

        # Abrir interface gráfica do Supervisor IA
        root = ctk.CTk() if _TEM_CTK else tk.Tk()
        root.withdraw()

        janela = abrir_supervisor_ia_se_solicitado(
            parent=root,
            erro_msg=erro_resumo,
            traceback_str=logs_completos[-2000:],
            logs_recentes=logs_completos[-3000:],
            perguntar_ao_usuario=True,
        )

        if janela:
            janela.root.wait_window()

        resposta = tk.messagebox.askyesno(
            "Supervisor Externo",
            "Deseja iniciar a automação novamente?",
            parent=root,
        )
        root.destroy()

        if not resposta:
            print("Encerrando Supervisor Externo.")
            break


if __name__ == "__main__":
    monitorar_e_executar()
