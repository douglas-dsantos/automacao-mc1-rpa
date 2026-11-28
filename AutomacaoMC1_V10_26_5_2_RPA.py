# -*- coding: utf-8 -*-
"""
Automação de Impressão - MC1 RPA

Fluxo:
1. Seleciona/abre a planilha pelo Excel COM.
2. Lê a aba principal (A = CANAL, B = V2/ROTA, C = PLACA).
3. Para cada linha válida:
   - Executa a impressão no Excel pelo macro CTRL+B, preenchendo cada rota e clicando em IMPRIMIR.
   - Acessa o sistema via Playwright.
   - Excel: imprime o espelho de cada ROTA presente em V2 para o veículo.
   A PLACA nunca é usada como rota.
   - MC1: pesquisa a PLACA; quando for SEM PLACA, filtra as rotas pelos intervalos do CANAL. V2 é usado somente para os espelhos.
4. Fecha tudo com limpeza segura mesmo em caso de erro.

REGRA DE NEGÓCIO DOS ESPELHOS (V10.15):
- Para ASE e TRAD, usar diretamente o valor da coluna B (V2) como texto enviado
  ao macro Ctrl+B do Excel. O próprio macro processa o veículo e seus espelhos.
- Não abrir nem consultar CONTAGEM DE CESTOS.
- Somente depois de o macro concluir o espelho do V2, o MC1 pesquisa a PLACA da coluna C.
- PLACA = SEM PLACA: imprimir o espelho normalmente; no MC1 selecionar apenas rotas ASE 5000–6000 ou TRAD 7000–8000, conforme o CANAL do veículo.

Melhorias desta versão:
- Uma única instância do Excel durante toda a execução.
- Compatível com arquivos que o Excel abre, incluindo XLSX/XLSM/XLSB.
- Sem openpyxl para leitura: evita o warning de Slicer/segmentação.
- Leitura das planilhas apenas uma vez.
- Excel/UserForm são controlados preferencialmente por Win32/pywinauto, sem mouse/teclado global; pyautogui fica apenas como fallback.
- Usa a UserForm real aberta por CTRL+B e localiza o campo de rota e o botão IMPRIMIR.
- Para evitar mistura de espelhos, abre uma UserForm nova para cada V2 e nunca repete a mesma impressão automaticamente após acionar IMPRIMIR.
- Playwright usa waits em vez de sleeps longos sempre que possível.
- V10.26.2: usa exclusivamente o navegador padrão Chromium-compatible do Windows, sem fallback embutido/alternativo; retry de inicialização e navegação.
- V10.26.2: usa exclusivamente a impressora padrão do Windows e não altera o padrão do sistema.
- PDF do MC1: clica no ícone IMPRIMIR do visualizador Chrome por UI Automation e confirma a janela nativa.
- Retry de impressão do site e recuperação de login/página.
- GUI Tkinter thread-safe, com botão Parar e progresso.
- Impressão real habilitada: todos os trabalhos usam a impressora padrão do Windows, sem seletores por tipo.
- PDFs do MC1 e da Impressão Compacta são encaminhados à impressora padrão do Windows.
- Calendário interativo no painel para selecionar a data de entrega do MC1; a escolha é salva e reaplicada a cada nova página/sessão.
- Credencial da senha não fica gravada no código: campo no painel ou variável MC1_SENHA.
- Macro do espelho usa por padrão BT_MENU_IMPRIMIR_ESPELHO_ROTA; não depende do acesso ao VBProject.
- Modo opcional de Área de Trabalho Virtual separada via pyvda, sem trocar para o desktop da automação.
- V10.26.2: impressora e navegador são exclusivamente os padrões configurados no Windows; retentativas limitadas para iniciar/navegar no MC1.
- No modo em segundo plano, fallbacks de pyautogui/global input são bloqueados por segurança.
"""

from __future__ import annotations

import os
import re
import ctypes
import base64
import functools
import calendar
import csv
import json
import sys
import time
import threading
import traceback

# Proteção contra OSError: [Errno 22] Invalid argument em executáveis compilados com --noconsole
class _SafeStream:
    def __init__(self, original_stream):
        self._orig = original_stream

    def write(self, s):
        try:
            if self._orig:
                self._orig.write(s)
        except Exception:
            pass

    def flush(self):
        try:
            if self._orig:
                self._orig.flush()
        except Exception:
            pass

    def isatty(self):
        return False

if sys.stderr is None or not hasattr(sys.stderr, "write"):
    sys.stderr = _SafeStream(None)
else:
    sys.stderr = _SafeStream(sys.stderr)

if sys.stdout is None or not hasattr(sys.stdout, "write"):
    sys.stdout = _SafeStream(None)
else:
    sys.stdout = _SafeStream(sys.stdout)

import shutil
import gzip
import hashlib
import ssl
import subprocess
import tempfile
import urllib.error
import urllib.request
import uuid
from datetime import date, timedelta
from pathlib import Path
from typing import Callable, Optional, Any

try:
    import winreg
except ImportError:  # pragma: no cover - winreg só existe no Windows
    winreg = None

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import customtkinter as ctk
    # Compatibilidade: permite chamar .configure(...) em widgets CTk sem lancar AttributeError
    try:
        ctk.CTkBaseClass.config = ctk.CTkBaseClass.configure
    except Exception:
        pass
except ImportError as exc:
    raise RuntimeError(
        "CustomTkinter não está instalado. Execute: python -m pip install customtkinter"
    ) from exc

from PIL import Image

# Controle de Áreas de Trabalho Virtuais do Windows 10/11.
# O pyvda atual permite criar desktops e mover janelas entre eles.
try:
    from pyvda import AppView, VirtualDesktop, get_virtual_desktops
    PYVDA_AVAILABLE = True
except ImportError:
    AppView = None
    VirtualDesktop = None
    get_virtual_desktops = None
    PYVDA_AVAILABLE = False

try:
    import pythoncom
    import win32com.client
    import win32gui
    import win32con
    import win32print
except ImportError as exc:  # pragma: no cover - dependência exclusiva do Windows
    raise RuntimeError(
        "pywin32 não está instalado. Execute: python -m pip install pywin32"
    ) from exc

from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


# =========================================================
# CONFIGURAÇÕES / RUNTIME (PYINSTALLER)
# =========================================================
# Quando executado como script, os arquivos ficam ao lado do .py.
# Quando executado como EXE --onefile, o PyInstaller extrai os dados para
# sys._MEIPASS. O diretório gravável (config/logs) continua sendo a pasta
# do EXE, enquanto os arquivos empacotados são lidos de _MEIPASS.
BASE_DIR = Path(__file__).resolve().parent
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else BASE_DIR
BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", BASE_DIR))
BUNDLE_PLAYWRIGHT_DIR = BUNDLE_DIR / "ms-playwright"

IMAGEM_FUNDO_NOME = "assets/Fundo_RPA.png"
ICONE_NOME = "assets/Icone_RPA.ico"


def caminho_recurso(nome: str) -> Path:
    """Resolve um recurso empacotado ou mantido ao lado do script."""
    nome_base = Path(nome).name
    candidatos = [
        BUNDLE_DIR / nome,
        BASE_DIR / nome,
        APP_DIR / nome,
        BUNDLE_DIR / nome_base,
        BASE_DIR / nome_base,
        APP_DIR / nome_base,
    ]
    for candidato in candidatos:
        if candidato.is_file():
            return candidato
    return BASE_DIR / nome
    return candidatos[0]


def criar_copia_temporaria_planilha(caminho_original: str, log_callback=None) -> str:
    """Cria uma cópia ao lado da planilha original, mantendo exatamente a extensão.

    A automação trabalha somente sobre a cópia. O arquivo selecionado não é aberto
    para gravação pelo motor de automação.
    """
    origem = Path(caminho_original).expanduser().resolve()
    if not origem.is_file():
        raise AutomacaoErro(f"A planilha original não existe: {origem}")

    # Limpeza preventiva de cópias temporárias antigas da pasta (>1 hora)
    try:
        agora = time.time()
        for arquivo_velho in origem.parent.glob(f"{origem.stem}__AUTOMACAO_TEMP_*"):
            if arquivo_velho.is_file() and (agora - arquivo_velho.stat().st_mtime > 3600):
                try:
                    arquivo_velho.unlink()
                    if log_callback:
                        log_callback(f"🧹 Cópia temporária órfã anterior removida: {arquivo_velho.name}")
                except Exception:
                    pass
    except Exception:
        pass
    extensao = origem.suffix.lower()
    if extensao not in {".xlsx", ".xlsm", ".xlsb", ".xls"}:
        raise AutomacaoErro(
            f"Formato de planilha não suportado para cópia temporária: '{origem.suffix}'. "
            "Use XLSX, XLSM, XLSB ou XLS."
        )
    marca = time.strftime("%Y%m%d_%H%M%S")
    nome_temporario = f"{origem.stem}__AUTOMACAO_TEMP_{marca}_{uuid.uuid4().hex[:8]}{origem.suffix}"
    destino = origem.with_name(nome_temporario)
    try:
        shutil.copy2(origem, destino)
        if not destino.is_file() or destino.stat().st_size != origem.stat().st_size:
            raise OSError("a cópia não passou na verificação de tamanho")
    except Exception as exc:
        try:
            if destino.exists():
                destino.unlink()
        except Exception:
            pass
        raise AutomacaoErro(
            "Não foi possível criar a cópia temporária da planilha. "
            "Salve e feche o arquivo original no Excel e tente novamente. "
            f"Detalhe: {exc}"
        ) from exc
    if log_callback:
        log_callback(f"🛡️ Planilha original preservada: {origem.name}")
        log_callback(f"📄 Cópia temporária criada e selecionada para a automação: {destino.name}")
    return str(destino)


def excluir_copia_temporaria_planilha(caminho_temporario: str, log_callback=None) -> bool:
    """Apaga a cópia depois do fechamento do Excel, com tentativas em caso de bloqueio."""
    if not caminho_temporario:
        return True
    temporario = Path(caminho_temporario)
    ultimo_erro = None
    for tentativa in range(1, 9):
        try:
            if not temporario.exists():
                return True
            temporario.unlink()
            if log_callback:
                log_callback(f"🧹 Cópia temporária excluída: {temporario.name}")
            return True
        except FileNotFoundError:
            return True
        except Exception as exc:
            ultimo_erro = exc
            if tentativa < 8:
                time.sleep(0.75)
    if log_callback:
        log_callback(
            f"⚠️ Não consegui excluir automaticamente a cópia temporária '{temporario}'. "
            f"Feche qualquer Excel que a esteja usando e exclua-a manualmente. Detalhe: {ultimo_erro}"
        )
    return False

# Mantemos o caminho para compatibilidade com pacotes gerados anteriormente, mas esta versão
# não inicia navegadores empacotados: usa exclusivamente o navegador padrão do Windows.

VERSION_APP = "10.26.5.2-RPA"

# Impressão real habilitada. Mantemos a chave de teste para possibilitar diagnóstico futuro,
# mas esta versão opera em modo normal e envia os trabalhos às impressoras físicas selecionadas.
MODO_TESTE_SEM_IMPRESSORA = False
PASTA_SAIDA_TESTE = APP_DIR / "SAIDA_TESTE_SEM_IMPRESSORA"

# Defina via variaveis de ambiente ou config_automacao.json:
# MC1_URL, MC1_DOMINIO, MC1_UNIDADE, MC1_SENHA
URL_SISTEMA = os.getenv("MC1_URL", "").strip()

ABA_PRINCIPAL_PADRAO = "BASE IMP."

USUARIO_PADRAO = ""
DOMINIO_PADRAO = os.getenv("MC1_DOMINIO", "").strip()
UNIDADE_MC1_PADRAO = os.getenv("MC1_UNIDADE", "").strip()
SENHA_PADRAO = os.getenv("MC1_SENHA", "")

CONFIG_AUTOMACAO = APP_DIR / "config_automacao.json"

TIMEOUT_PLAYWRIGHT = 20_000
# Recuperação conservadora do navegador padrão do Windows.
BROWSER_START_RETRIES = 3
BROWSER_NAV_RETRIES = 3
BROWSER_RETRY_DELAY_SECONDS = 5.0
BROWSER_LAUNCH_TIMEOUT_MS = 30_000
BROWSER_NAV_TIMEOUT_MS = 30_000
# V6: gerar 13 notas com boleto/PIX pode levar bem mais que 12s no servidor do MC1.
# Pode ser ajustado sem editar o código: set MC1_TIMEOUT_PDF=180
try:
    TIMEOUT_POPUP = float(os.getenv("MC1_TIMEOUT_PDF", "240"))
except ValueError:
    TIMEOUT_POPUP = 240.0

# V7: depois que a PRIMEIRA aba de PDF aparece, continua olhando por mais alguns segundos
# para pegar as demais (o MC1 abriu 2 abas "DownloadPdf" para o mesmo GERAR).
PDF_JANELA_ABAS = 8.0

# V9: quando a quantidade de PDFs esperada É conhecida (pelos ícones NF/Pix/Boleto), a
# automação espera até TIMEOUT_POPUP por todos eles. Quando NÃO dá para saber, continua
# esperando mais PDFs até ficar este tempo (segundos) sem chegar nenhum novo.
PDF_SILENCIO_SEM_ESPERADO = 30.0

# Impressão das notas: SEMPRE silenciosa via SumatraPDF ou GDI (pypdfium2).
# O fluxo não abre o diálogo de impressão do Chrome e usa exclusivamente a impressora padrão do Windows.
INTERVALO_APOS_IMPRIMIR_ESPELHO = 2.8
INTERVALO_ENTRE_FORMULARIOS_ESPELHO = 0.6
# Depois de terminar de preparar/enviar os espelhos de um veículo, só então liberar o MC1.
# No modo de teste sem impressora, espera-se esse intervalo mas nenhum job real é enviado.
ESPERA_FINAL_ESPELHOS_TESTE = 4.0
ESPERA_MINIMA_FILA_ESPELHOS = 1.5
TIMEOUT_FILA_ESPELHOS = 240.0
INTERVALO_POLL_FILA_ESPELHOS = 0.4
INTERVALO_ENTRE_VEICULOS = 0.8
TIMEOUT_RESULTADO_PESQUISA = 15.0

# Controle de interface realizado via Win32 API e Playwright.

# Mensagens Win32 usadas para controlar a UserForm VBA do espelho.
WM_SETTEXT = 0x000C
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
WM_CLOSE = 0x0010
WM_SETFOCUS = 0x0007
BM_CLICK = 0x00F5
WM_MOUSEMOVE = 0x0200
WM_LBUTTONDOWN = 0x0201
WM_LBUTTONUP = 0x0202
WM_KEYDOWN = 0x0100
WM_KEYUP = 0x0101
WM_CHAR = 0x0102
VK_CONTROL = 0x11
VK_A = 0x41
VK_B = 0x42
VK_RETURN = 0x0D
VK_TAB = 0x09

# Os controles nativos do MSForms não aparecem como HWNDs individuais.
# O corpo da UserForm é um único container "F3 Server xxxxxxxx" e os
# TextBox/CommandButton são desenhados dentro dele. As proporções abaixo
# correspondem ao layout atual de "Espelho de NF's" e escalam com DPI/tamanho.
ESPELHO_TEXTBOX_X = 0.535
ESPELHO_TEXTBOX_Y = 0.320
ESPELHO_IMPRIMIR_X = 0.265
ESPELHO_IMPRIMIR_Y = 0.580


# =========================================================
# TIPOS / EXCEÇÕES
# =========================================================
LogFn = Callable[[str], None]
ProgressFn = Callable[[int, int], None]


class AutomacaoErro(RuntimeError):
    """Erro controlado da automação."""


class SemNotasMC1(AutomacaoErro):
    """
    O MC1 respondeu normalmente, mas não há nota disponível para a placa pesquisada.

    É um resultado determinístico: repetir a pesquisa (ou refazer o login) não muda nada.
    O veículo é PULADO e entra no relatório final de pendências.
    """


# =========================================================
# FUNÇÕES GERAIS
# =========================================================
def normalizar(valor: Any) -> str:
    """Converte valores de Excel para texto comparável de forma consistente."""
    if valor is None:
        return ""

    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor)).strip().upper()

    texto = str(valor).replace("\u00a0", " ").strip().upper()
    return " ".join(texto.split())


PLACA_SEM_VALOR = {
    "SEM PLACA", "SEMPLACA", "N/A", "NA", "NÃO INFORMADO", "NAO INFORMADO",
    "SEM CADASTRO", "NENHUMA", "NONE", "NULL", "-", "—",
}


def placa_indisponivel(valor: Any) -> bool:
    """Não permite pesquisar o MC1 com marcadores de placa ausente."""
    placa = normalizar(valor)
    return not placa or placa in PLACA_SEM_VALOR


def _numero_coluna_excel(numero: int) -> str:
    """Converte o número de uma coluna Excel em letras (1=A, 28=AB)."""
    resultado = ""
    n = int(numero)
    while n:
        n, resto = divmod(n - 1, 26)
        resultado = chr(65 + resto) + resultado
    return resultado or "A"


def ler_canais_veiculos_planilha(caminho: str, nome_aba: str) -> list[tuple[str, str]]:
    """Lê (CANAL, V2) para montar a lista do painel, em Excel COM somente leitura.

    O arquivo pode ser XLSX, XLSM ou XLSB. A planilha é aberta numa instância
    oculta e separada do Excel, com macros/eventos desativados, e fechada sem salvar.
    """
    if not os.path.isfile(caminho):
        raise AutomacaoErro("O arquivo Excel selecionado não existe mais.")

    inicializado_com = False
    aplicativo = None
    workbook = None
    try:
        pythoncom.CoInitialize()
        inicializado_com = True
        aplicativo = win32com.client.DispatchEx("Excel.Application")
        aplicativo.Visible = False
        aplicativo.DisplayAlerts = False
        try:
            aplicativo.EnableEvents = False
            aplicativo.AskToUpdateLinks = False
            aplicativo.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        except Exception:
            pass
        workbook = aplicativo.Workbooks.Open(
            os.path.abspath(caminho),
            UpdateLinks=0,
            ReadOnly=True,
            IgnoreReadOnlyRecommended=True,
            AddToMru=False,
        )
        try:
            planilha = workbook.Worksheets(nome_aba)
        except Exception as exc:
            raise AutomacaoErro(
                f"A aba '{nome_aba}' não foi encontrada na planilha escolhida."
            ) from exc

        used = planilha.UsedRange
        ultima_linha = max(1, int(used.Row + used.Rows.Count - 1))
        ultima_coluna = max(3, min(30, int(used.Column + used.Columns.Count - 1)))
        dados = planilha.Range(f"A1:{_numero_coluna_excel(ultima_coluna)}{ultima_linha}").Value2
        if isinstance(dados, tuple):
            if dados and isinstance(dados[0], tuple):
                linhas = dados
            else:
                linhas = (dados,)
        else:
            linhas = ((dados,),)

        aliases_canal = {"CANAL", "TIPO CANAL", "CANAL VENDA"}
        aliases_v2 = {"V2", "ROTA", "ROTA V2", "V2 ROTA"}
        aliases_placa = {
            "PLACA", "PLACA VEICULO", "PLACA DO VEICULO",
            "PLACA DO VEÍCULO", "VEICULO/PLACA", "VEÍCULO/PLACA"
        }
        col_canal, col_v2, col_placa = 0, 1, 2
        linha_cabecalho = 0
        for r in range(min(20, len(linhas))):
            valores = [normalizar(v) for v in linhas[r]]
            cc = next((i for i, v in enumerate(valores) if v in aliases_canal), None)
            cv = next((i for i, v in enumerate(valores) if v in aliases_v2), None)
            cp = next((i for i, v in enumerate(valores) if v in aliases_placa), None)
            if cc is not None and cv is not None and cp is not None:
                col_canal, col_v2, col_placa = cc, cv, cp
                linha_cabecalho = r
                break

        resultado: list[tuple[str, str]] = []
        for linha in linhas[linha_cabecalho + 1:]:
            canal = normalizar(linha[col_canal] if col_canal < len(linha) else None)
            veiculo = normalizar(linha[col_v2] if col_v2 < len(linha) else None)
            placa = normalizar(linha[col_placa] if col_placa < len(linha) else None)
            if canal not in {"ASE", "TRAD"} or not veiculo or not placa:
                continue
            resultado.append((canal, veiculo))
        return resultado
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
            workbook = None
        if aplicativo is not None:
            try:
                aplicativo.Quit()
            except Exception:
                pass
            aplicativo = None
        if inicializado_com:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        try:
            import gc
            gc.collect()
        except Exception:
            pass


def parar_solicitado(stop_event: Optional[threading.Event]) -> bool:
    return bool(stop_event and stop_event.is_set())


def verificar_continuacao(stop_event: Optional[threading.Event]) -> None:
    if parar_solicitado(stop_event):
        raise AutomacaoErro("Execução interrompida pelo usuário.")


def obter_titulo_janela(hwnd: int) -> str:
    try:
        return win32gui.GetWindowText(hwnd) or ""
    except Exception:
        return ""


def ativar_janela(hwnd: int, foreground: bool = True) -> None:
    """Restaura uma janela; só assume o foco quando explicitamente permitido."""
    if not hwnd:
        return

    try:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    except Exception:
        pass

    if foreground:
        try:
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass
        time.sleep(0.35)


class VirtualDesktopController:
    """
    Coloca as janelas da automação em uma Área de Trabalho Virtual separada.

    O desktop atual do usuário nunca é alterado durante a execução.
    As janelas são movidas com pyvda/Win32, sem simular Win+Ctrl+seta.
    """

    def __init__(self, enabled: bool, log: LogFn):
        self.enabled = bool(enabled)
        self.log = log
        self.original: Optional[Any] = None
        self.target: Optional[Any] = None
        self.created = False
        self._known_window_handles: set[int] = set()

    def prepare(self) -> None:
        if not self.enabled:
            self.log("🖥️ Área virtual: desativada; automação usará a área atual.")
            return

        if not PYVDA_AVAILABLE or VirtualDesktop is None or AppView is None:
            raise AutomacaoErro(
                "O modo 'Área de Trabalho Virtual separada' exige o pacote 'pyvda'. "
                "Instale com: python -m pip install -U pyvda"
            )

        try:
            self.original = VirtualDesktop.current()
            desktops_antes = list(get_virtual_desktops()) if get_virtual_desktops else []
            self.target = VirtualDesktop.create()
            self.created = True
            try:
                self.target.rename("Automação MC1 RPA")
            except Exception:
                pass
            numero = getattr(self.target, "number", "?")
            self.log(
                f"🖥️ Área virtual: criada 'Automação MC1 RPA' (Desktop {numero}). "
                "Você permanece na área de trabalho atual."
            )
            if desktops_antes:
                self.log(f"🖥️ Áreas virtuais antes da automação: {len(desktops_antes)}.")
        except Exception as exc:
            self.target = None
            self.created = False
            raise AutomacaoErro(
                f"Não foi possível criar a Área de Trabalho Virtual da automação: {exc}"
            ) from exc

    def register_current_windows(self) -> None:
        self._known_window_handles = set(enumerar_janelas_topo())

    def move_window(self, hwnd: int, descricao: str = "janela") -> bool:
        if not self.enabled or not self.target or not hwnd:
            return False
        try:
            if not win32gui.IsWindow(hwnd):
                return False
            AppView(hwnd).move(self.target)
            self.log(f"🖥️ Área virtual: {descricao} movida para 'Automação MC1 RPA'.")
            return True
        except Exception as exc:
            # Janelas de diálogo filhas (UserForm) pertencem ao Excel e já estão no mesmo desktop
            if "-2147019873" in str(exc):
                return True
            self.log(f"⚠️ Área virtual: não foi possível mover {descricao} (HWND={hwnd}): {exc}")
            return False

    def move_new_browser_windows(self, retries: int = 6, delay: float = 0.25) -> int:
        """Move janelas Chrome recém-criadas sem tocar nas janelas Chrome do usuário."""
        if not self.enabled:
            return 0

        movidas = 0
        for _ in range(max(1, retries)):
            handles = enumerar_janelas_detalhadas()
            novas = []
            for hwnd, titulo, classe in handles:
                if hwnd in self._known_window_handles:
                    continue
                if classe == "Chrome_WidgetWin_1":
                    novas.append((hwnd, titulo))

            for hwnd, titulo in novas:
                if self.move_window(hwnd, f"Navegador '{titulo[:60]}'" if titulo else "janela do navegador"):
                    self._known_window_handles.add(hwnd)
                    movidas += 1

            if novas or movidas:
                break
            time.sleep(delay)

        return movidas

    def cleanup(self) -> None:
        if not self.created or not self.target:
            return
        try:
            # Nunca deixamos a máquina parada dentro do desktop temporário.
            try:
                atual = VirtualDesktop.current()
                if atual.id == self.target.id and self.original is not None:
                    self.original.go()
                    time.sleep(0.25)
            except Exception:
                pass

            try:
                self.target.remove(fallback=self.original)
            except TypeError:
                self.target.remove()
            self.log("🖥️ Área virtual 'Automação MC1 RPA' removida ao finalizar.")
        except Exception as exc:
            self.log(f"⚠️ Área virtual: não foi possível remover o desktop temporário: {exc}")
        finally:
            self.target = None
            self.original = None
            self.created = False


def enumerar_janelas_topo() -> list[int]:
    janelas: list[int] = []
    def callback(hwnd, _extra):
        try:
            if win32gui.IsWindow(hwnd):
                janelas.append(int(hwnd))
        except Exception:
            pass
    try:
        win32gui.EnumWindows(callback, None)
    except Exception:
        pass
    return janelas


def enumerar_janelas_detalhadas() -> list[tuple[int, str, str]]:
    resultado: list[tuple[int, str, str]] = []
    for hwnd in enumerar_janelas_topo():
        try:
            resultado.append((hwnd, obter_titulo_janela(hwnd), win32gui.GetClassName(hwnd)))
        except Exception:
            continue
    return resultado


def obter_impressora_padrao_windows() -> str:
    try:
        return str(win32print.GetDefaultPrinter() or "").strip()
    except Exception:
        return ""


def resolver_impressora_saida(log: Optional[LogFn] = None) -> str:
    """Retorna exclusivamente a impressora padrão configurada no Windows.

    Não consulta RPA_IMPRESSORA_SAIDA, não escolhe outra impressora física e
    não filtra impressoras virtuais: a escolha é sempre a configuração do Windows.
    """
    padrao = obter_impressora_padrao_windows()
    if not padrao:
        raise AutomacaoErro(
            "O Windows não tem uma impressora padrão definida. Defina a impressora desejada "
            "em Configurações do Windows > Impressoras e scanners e tente novamente."
        )
    if log:
        log(f"🖨️ Impressora definida pelo Windows: '{padrao}'. Todas as impressões usarão esse destino.")
    return padrao


def preparar_impressora_fisica_windows(log: Optional[LogFn] = None, impressora: str = "") -> tuple[str, str, bool]:
    """Valida a impressora padrão do Windows sem alterá-la.

    Mantém o retorno da função antiga por compatibilidade com ExcelController:
    (padrão_atual, padrão_original, alterou_padrao=False).
    """
    padrao = resolver_impressora_saida(log)
    return padrao, padrao, False


def restaurar_impressora_padrao_windows(original: str, log: Optional[LogFn] = None) -> None:
    """Compatibilidade com versões anteriores; esta versão nunca altera o padrão do Windows."""
    atual = obter_impressora_padrao_windows()
    if log and atual:
        log(f"🖨️ Padrão do Windows preservado: '{atual}'. Nenhuma restauração/modificação foi feita.")


# =========================================================
# IMPRESSÃO SILENCIOSA DE PDF (V6)
# =========================================================
@functools.lru_cache(maxsize=1)
def localizar_sumatra() -> Optional[str]:
    """Procura o SumatraPDF.exe (opcional). Se existir, é o motor de impressão preferido."""
    candidatos: list[Path] = []
    env = os.getenv("RPA_SUMATRA", "").strip()
    if env:
        candidatos.append(Path(env))
    for base in (APP_DIR, BASE_DIR, BUNDLE_DIR):
        candidatos.append(base / "SumatraPDF.exe")
        candidatos.append(base / "SumatraPDF" / "SumatraPDF.exe")
    for var in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        raiz = os.getenv(var)
        if raiz:
            candidatos.append(Path(raiz) / "SumatraPDF" / "SumatraPDF.exe")
    achado = shutil.which("SumatraPDF")
    if achado:
        candidatos.append(Path(achado))
    for caminho in candidatos:
        try:
            if caminho.is_file():
                return str(caminho)
        except Exception:
            continue
    return None


def _pypdfium2_disponivel() -> bool:
    try:
        import pypdfium2  # noqa: F401
        from PIL import ImageWin  # noqa: F401
        import win32ui  # noqa: F401
        return True
    except Exception:
        return False


@functools.lru_cache(maxsize=1)
def motor_impressao_pdf_disponivel() -> str:
    """Retorna 'sumatra', 'gdi' ou '' quando nenhum motor de impressão silenciosa existe."""
    if localizar_sumatra():
        return "sumatra"
    if _pypdfium2_disponivel():
        return "gdi"
    return ""


def _imprimir_pdf_gdi(
    caminho: str,
    log: LogFn,
    impressora: Optional[str] = None,
    modo_escala: str = "tamanho_real",
) -> int:
    """Renderiza cada página com pypdfium2 em 600 DPI (alta nitidez) e imprime em Tamanho Real (100%)."""
    import pypdfium2 as pdfium
    import win32ui
    import win32gui
    import ctypes
    from PIL import ImageWin

    impressora = resolver_impressora_saida(log)

    pdf = pdfium.PdfDocument(caminho)
    hdc = None
    try:
        total = len(pdf)
        if total <= 0:
            raise AutomacaoErro("O PDF baixado do MC1 não tem páginas.")

        escala_desc = "Tamanho Real (100% 1:1)" if "tamanho_real" in str(modo_escala).lower() else "Ajustar à Página"
        log(f"🖨️ PDF: {total} página(s) → impressora '{impressora}' ({escala_desc}, Ultra HD 600 DPI).")

        hdc = win32ui.CreateDC()
        hdc.CreatePrinterDC(impressora)

        # Modo HALFTONE no Windows GDI: evita perda de pixels finos, serrilhado e borrões em códigos de barras
        try:
            win32gui.SetStretchBltMode(hdc.GetSafeHdc(), win32con.HALFTONE)
            ctypes.windll.gdi32.SetBrushOrgEx(hdc.GetSafeHdc(), 0, 0, None)
        except Exception:
            pass

        dpi_x = int(hdc.GetDeviceCaps(win32con.LOGPIXELSX))
        dpi_y = int(hdc.GetDeviceCaps(win32con.LOGPIXELSY))
        if dpi_x <= 0:
            dpi_x = 600
        if dpi_y <= 0:
            dpi_y = 600

        horz_res = int(hdc.GetDeviceCaps(win32con.HORZRES))
        vert_res = int(hdc.GetDeviceCaps(win32con.VERTRES))
        phys_w = int(hdc.GetDeviceCaps(win32con.PHYSICALWIDTH))
        phys_h = int(hdc.GetDeviceCaps(win32con.PHYSICALHEIGHT))
        off_x = int(hdc.GetDeviceCaps(win32con.PHYSICALOFFSETX))
        off_y = int(hdc.GetDeviceCaps(win32con.PHYSICALOFFSETY))

        if phys_w <= 0:
            phys_w = horz_res
        if phys_h <= 0:
            phys_h = vert_res

        # Resolução vetorial nativa de 600 DPI para máxima nitidez de números, letras e códigos de barras
        # 300 DPI otimizado com HALFTONE: reduz peso da página em 75% (de 105MB para 26MB),
        # evitando travamento/estouro de buffer no spooler de impressoras em rede corporativa
        dpi_render = min(300, max(200, dpi_x))

        hdc.StartDoc("Notas MC1 - Automação RPA")
        try:
            for i in range(total):
                pagina = pdf[i]
                page_w_pt, page_h_pt = pagina.get_size()

                papel_paisagem = phys_w > phys_h
                doc_paisagem = page_w_pt > page_h_pt
                if papel_paisagem != doc_paisagem:
                    rotacao = 90
                    doc_w_pt, doc_h_pt = page_h_pt, page_w_pt
                else:
                    rotacao = 0
                    doc_w_pt, doc_h_pt = page_w_pt, page_h_pt

                # Renderização vetorial cristalina em 600 DPI reais
                imagem = pagina.render(
                    scale=dpi_render / 72.0,
                    rotation=rotacao,
                ).to_pil().convert("RGB")

                try:
                    is_tamanho_real = "tamanho_real" in str(modo_escala).lower() or "100" in str(modo_escala)
                    if not is_tamanho_real:
                        # Modo Ajustar à página (Fit) proporcional com centralização perfeita
                        fator = min(horz_res / imagem.width, vert_res / imagem.height)
                        w = max(1, int(imagem.width * fator))
                        h = max(1, int(imagem.height * fator))
                        x = max(0, (horz_res - w) // 2)
                        y = max(0, (vert_res - h) // 2)
                    else:
                        # TAMANHO REAL (100% / 1:1) - Padrão Danfe e Boletos
                        # 1 pt no PDF = 1/72 polegada exata no papel físico
                        w_alvo_dots = doc_w_pt * (dpi_x / 72.0)
                        h_alvo_dots = doc_h_pt * (dpi_y / 72.0)

                        # Centraliza na folha física de papel
                        centro_x = phys_w / 2.0
                        centro_y = phys_h / 2.0
                        inicio_x = centro_x - (w_alvo_dots / 2.0)
                        inicio_y = centro_y - (h_alvo_dots / 2.0)

                        x = int(round(inicio_x - off_x))
                        y = int(round(inicio_y - off_y))
                        w = int(round(w_alvo_dots))
                        h = int(round(h_alvo_dots))

                    hdc.StartPage()
                    ImageWin.Dib(imagem).draw(hdc.GetHandleOutput(), (x, y, x + w, y + h))
                    hdc.EndPage()
                finally:
                    try:
                        imagem.close()
                    except Exception:
                        pass
            hdc.EndDoc()
        except Exception:
            try:
                hdc.AbortDoc()
            except Exception:
                pass
            raise
        return total
    finally:
        if hdc is not None:
            try:
                hdc.DeleteDC()
            except Exception:
                pass
        try:
            pdf.close()
        except Exception:
            pass


def imprimir_pdf_arquivo(
    caminho: str,
    log: LogFn,
    impressora: Optional[str] = None,
    modo_escala: Optional[str] = None,
) -> int:
    """Envia um PDF local para a impressora padrão do Windows com suporte a Tamanho Real e 600 DPI."""
    impressora = resolver_impressora_saida(log)
    motor = motor_impressao_pdf_disponivel()
    if modo_escala is None:
        cfg = carregar_config_automacao()
        modo_escala = cfg.get("impressao_modo_escala", "tamanho_real")

    if motor == "sumatra":
        exe = localizar_sumatra() or ""
        log(f"🖨️ PDF: imprimindo diretamente em '{impressora}' via SumatraPDF ({Path(exe).name})...")
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        settings = "noscale" if "tamanho_real" in str(modo_escala).lower() else "fit"
        resultado = subprocess.run(
            [exe, "-print-to", impressora, "-print-settings", settings, "-silent", caminho],
            capture_output=True,
            timeout=180,
            creationflags=flags,
        )
        if resultado.returncode != 0:
            detalhe = (resultado.stderr or b"").decode("utf-8", "ignore").strip()
            raise AutomacaoErro(f"SumatraPDF terminou com código {resultado.returncode}. {detalhe}")
        return 0
    if motor == "gdi":
        return _imprimir_pdf_gdi(caminho, log, impressora, modo_escala=modo_escala)
    raise AutomacaoErro(
        "Nenhum motor de impressão silenciosa disponível. Instale com: "
        "python -m pip install pypdfium2 pillow  (ou coloque o SumatraPDF.exe ao lado do programa)."
    )

def limpar_pdfs_temporarios_antigos(
    horas: float = 24.0,
    log_func: Optional[Callable[[str], None]] = None,
) -> int:
    """Remove PDFs residuais rpa_notas_*.pdf criados há mais de `horas` em %TEMP%."""
    import glob
    temp_dir = tempfile.gettempdir()
    padrao = os.path.join(temp_dir, "rpa_notas_*.pdf")
    removidos = 0
    limite = time.time() - (horas * 3600.0)
    for c in glob.glob(padrao):
        try:
            if os.path.getmtime(c) < limite:
                os.remove(c)
                removidos += 1
        except Exception:
            pass
    if removidos > 0 and log_func:
        log_func(
            f"🧹 Faxina preventiva: {removidos} PDF(s) temporário(s) residual(is) antigo(s) "
            f"(> {horas:.0f}h) removido(s) de %TEMP%."
        )
    return removidos


def verificar_status_impressora(
    nome_impressora: Optional[str] = None,
    log_func: Optional[Callable[[str], None]] = None,
) -> tuple[bool, str]:
    """Verifica se a impressora física padrão ou informada está pronta e sem erros no Windows."""
    if win32print is None:
        return True, "win32print não disponível"
    try:
        alvo = nome_impressora or obter_impressora_padrao_windows()
        if not alvo:
            return False, "Nenhuma impressora configurada no Windows"
        handle = win32print.OpenPrinter(alvo)
        try:
            dados = win32print.GetPrinter(handle, 2)
            st = dados.get("Status", 0)
            alertas = []
            if st & 0x1: alertas.append("Pausada")
            if st & 0x2: alertas.append("Em Erro")
            if st & 0x8: alertas.append("Papel Atolado")
            if st & 0x10: alertas.append("Sem Papel")
            if st & 0x80: alertas.append("Offline / Desconectada")
            if st & 0x400000: alertas.append("Tampa Aberta")
            if alertas:
                aviso = f"Impressora '{alvo}': " + ", ".join(alertas)
                if log_func:
                    log_func(f"⚠️ AVISO SPOOLER WINDOWS: {aviso}!")
                return False, aviso
            return True, f"Impressora '{alvo}' pronta."
        finally:
            win32print.ClosePrinter(handle)
    except Exception as exc:
        return True, f"Verificação de impressora ignorada: {exc}"




def guardar_pdf_teste(caminho: str, log: LogFn, prefixo: str = "MC1_PDF") -> tuple[str, int]:
    """Valida um PDF e guarda uma cópia numa pasta de teste, sem enviar para impressora."""
    origem = Path(caminho)
    if not origem.is_file():
        raise AutomacaoErro(f"PDF de teste não encontrado: {origem}")
    with origem.open("rb") as arquivo:
        assinatura = arquivo.read(5)
    if assinatura != b"%PDF-":
        raise AutomacaoErro(f"O arquivo de teste não parece ser um PDF válido: {origem.name}")

    PASTA_SAIDA_TESTE.mkdir(parents=True, exist_ok=True)
    prefixo_seguro = re.sub(r"[^A-Za-z0-9_-]+", "_", str(prefixo)).strip("_") or "PDF"
    marca_tempo = time.strftime("%Y%m%d_%H%M%S")
    unico = time.time_ns() % 1_000_000_000
    destino = PASTA_SAIDA_TESTE / f"{prefixo_seguro}_{marca_tempo}_{unico:09d}.pdf"
    shutil.copy2(origem, destino)
    tamanho = destino.stat().st_size
    log(f"🧪 TESTE SEM IMPRESSORA: PDF validado e salvo em '{destino}' ({tamanho / 1024:.0f} KB).")
    return str(destino), tamanho


# =========================================================
# EXCEL COM + PYAUTOGUI
# =========================================================
class ExcelController:
    """Mantém uma única instância do Excel aberta durante toda a automação."""

    XL_UP = -4162

    def __init__(self, caminho: str, aba_principal: str, aba_rotas: str = "", log: Optional[LogFn] = None, impressora_espelhos: str = "", vdesktop: Optional[VirtualDesktopController] = None):
        self.caminho = str(Path(caminho).resolve())
        self.aba_principal = aba_principal.strip()
        self.aba_rotas = aba_rotas.strip()
        self.log = log
        self.impressora_espelhos = str(impressora_espelhos or "").strip()
        self.vdesktop = vdesktop
        self._excel_active_printer_original = None
        self._impressora_windows_original = ""
        self._impressora_windows_alterada = False
        self.app = None
        self.wb = None
        self.ws_principal = None
        self.ws_rotas = None
        self.hwnd = 0
        self._aberto_pela_automacao = False
        # No modo teste sem impressora, manter a mesma UserForm aberta entre veículos
        # evita reexecutar repetidamente Application.Run/CTRL+B, que pode desconectar o Excel COM.
        self._form_teste_hwnd: Optional[int] = None

    def configurar_impressora_espelhos(self) -> None:
        """
        Confirma a impressora que o Windows tem como padrão.

        A automação não troca o destino global nem tenta substituir uma impressora
        virtual pela impressora física de sua preferência.
        """
        if self.app is None:
            raise AutomacaoErro("Excel ainda não foi inicializado para configurar a impressora.")

        escolhida, original, alterou = preparar_impressora_fisica_windows(
            self.log, self.impressora_espelhos
        )
        self.impressora_espelhos = escolhida
        self._impressora_windows_original = original
        self._impressora_windows_alterada = alterou
        # Mantemos o fluxo original do VBA; ele usa a impressora padrão disponível
        # para a instância de Excel aberta pela automação.
        self.log(
            f"🖨️ Excel: espelhos enviados para a impressora padrão do Windows '{self.impressora_espelhos}'."
        )

    def dados_jobs_fila_espelhos(self) -> dict[int, dict[str, Any]]:
        """Retorna jobs da fila de espelhos, incluindo o status para detectar impressão concluída."""
        nome = str(self.impressora_espelhos or obter_impressora_padrao_windows()).strip()
        if not nome:
            raise AutomacaoErro("Não há uma impressora identificada para monitorar a fila dos espelhos.")
        try:
            handle = win32print.OpenPrinter(nome)
            try:
                jobs = win32print.EnumJobs(handle, 0, 999, 2) or []
            finally:
                win32print.ClosePrinter(handle)
            dados: dict[int, dict[str, Any]] = {}
            for job in jobs:
                try:
                    job_id = int(job.get("JobId"))
                except (TypeError, ValueError, AttributeError):
                    continue
                dados[job_id] = job
            return dados
        except Exception as exc:
            raise AutomacaoErro(
                f"Não consegui consultar a fila da impressora '{nome}' para confirmar os espelhos: {exc}"
            ) from exc

    def ids_jobs_fila_espelhos(self) -> set[int]:
        """Retorna apenas os IDs dos jobs da fila de espelhos."""
        return set(self.dados_jobs_fila_espelhos().keys())

    def aguardar_espelhos_concluidos(
        self,
        veiculo: str,
        jobs_antes: Optional[set[int]] = None,
        stop_event: Optional[threading.Event] = None,
    ) -> None:
        """Só libera o MC1 depois da espera final ou da conclusão dos jobs novos do Excel."""
        if MODO_TESTE_SEM_IMPRESSORA:
            self.log(
                f"🧪 TESTE SEM IMPRESSORA: nenhum espelho do veículo '{veiculo}' foi enviado à fila. "
                f"Aguardando {ESPERA_FINAL_ESPELHOS_TESTE:.1f}s para concluir o fluxo de teste antes do MC1."
            )
            fim = time.monotonic() + ESPERA_FINAL_ESPELHOS_TESTE
            while time.monotonic() < fim:
                verificar_continuacao(stop_event)
                time.sleep(min(0.2, max(0.0, fim - time.monotonic())))
            self.log(f"✅ TESTE: espera final dos espelhos de '{veiculo}' concluída; MC1 liberado.")
            return

        base = set(jobs_antes or set())
        inicio = time.monotonic()
        ultimo_log = 0.0
        espera_sem_job = 0
        # Status terminais do spooler: PRINTED, DELETED e COMPLETE. Um job retido
        # na fila como documento impresso já conta como concluído; não aguardamos até timeout.
        mascara_terminal = 0x80 | 0x100 | 0x1000
        status_textuais_terminais = ("PRINTED", "COMPLETE", "COMPLETED", "CONCLUIDO", "CONCLUÍDO", "IMPRESSO")
        while time.monotonic() - inicio < TIMEOUT_FILA_ESPELHOS:
            verificar_continuacao(stop_event)
            dados = self.dados_jobs_fila_espelhos()
            novos_pendentes: dict[int, int] = {}
            for job_id, job in dados.items():
                if job_id in base:
                    continue
                try:
                    status = int(job.get("Status") or 0)
                except (TypeError, ValueError):
                    status = 0
                try:
                    texto_status = normalizar(job.get("pStatus") or job.get("StatusText") or "")
                except Exception:
                    texto_status = ""
                terminal = bool(status & mascara_terminal) or any(x in texto_status for x in status_textuais_terminais)
                if not terminal:
                    novos_pendentes[job_id] = status

            decorrido = time.monotonic() - inicio
            if novos_pendentes:
                espera_sem_job = 0
                if decorrido - ultimo_log >= 3.0:
                    ultimo_log = decorrido
                    self.log(
                        f"🖨️ Fila dos espelhos '{veiculo}': {len(novos_pendentes)} job(s) novo(s) ainda pendente(s). "
                        f"Aguardando a conclusão do spooler ({decorrido:.0f}s)."
                    )
            elif decorrido >= ESPERA_MINIMA_FILA_ESPELHOS:
                espera_sem_job += 1
                if espera_sem_job >= 3:
                    self.log(
                        f"✅ Excel: jobs dos espelhos de '{veiculo}' concluídos/retirados da fila. "
                        "MC1 liberado."
                    )
                    return
            time.sleep(INTERVALO_POLL_FILA_ESPELHOS)

        dados = self.dados_jobs_fila_espelhos()
        pendentes = []
        for job_id, job in dados.items():
            if job_id in base:
                continue
            try:
                status = int(job.get("Status") or 0)
            except (TypeError, ValueError):
                status = 0
            if not (status & mascara_terminal):
                pendentes.append(job_id)
        raise AutomacaoErro(
            f"A fila da impressora não concluiu os espelhos do veículo '{veiculo}' em "
            f"{TIMEOUT_FILA_ESPELHOS:.0f}s. Jobs pendentes: {sorted(pendentes)}. "
            "O MC1 foi bloqueado para não avançar antes da conclusão do spooler."
        )

    def abrir(self) -> None:
        self.log(f"📗 Excel: abrindo {self.caminho}")

        if not os.path.isfile(self.caminho):
            raise AutomacaoErro(f"Arquivo Excel não existe: {self.caminho}")

        extensao = Path(self.caminho).suffix.lower()
        if extensao not in {".xlsx", ".xlsm", ".xlsb", ".xls"}:
            raise AutomacaoErro(f"Formato não suportado pelo fluxo: {extensao}")

        erros_abertura = []
        try:
            # DispatchEx cria uma instância isolada e evita interferir no Excel
            # pessoal do usuário. Para XLSB, começamos com Workbooks.Open mínimo;
            # alguns ambientes/versões do Excel retornam erro COM genérico quando
            # muitos parâmetros opcionais são enviados de uma vez pelo pywin32.
            self.app = win32com.client.DispatchEx("Excel.Application")
            self._aberto_pela_automacao = True
            self.app.Visible = True
            self.app.DisplayAlerts = False
            self.app.ScreenUpdating = True

            caminho = os.path.abspath(self.caminho)
            self.log(f"🔓 Excel: tentando abrir arquivo {extensao.upper()}...")

            try:
                self.wb = self.app.Workbooks.Open(caminho)
            except Exception as exc_min:            
                erros_abertura.append(f"abertura simples: {exc_min}")
                self.log(f"⚠️ Excel: abertura simples falhou: {exc_min}")
                # Segunda tentativa com parâmetros posicionais, mais compatível
                # com versões diferentes do Excel/pywin32.
                self.wb = self.app.Workbooks.Open(
                    caminho, 0, True, None, None, None, True, None, None,
                    False, False, None, False, True, 0
                )

            self.hwnd = int(self.app.Hwnd)
            if self.vdesktop is not None:
                self.vdesktop.move_window(self.hwnd, "Excel da automação")
            if MODO_TESTE_SEM_IMPRESSORA:
                self.impressora_espelhos = ""
                self.log("🧪 TESTE SEM IMPRESSORA: configuração de impressora ignorada; nenhum job será enviado pelo Excel.")
            else:
                # O destino é sempre relido do padrão do Windows; seleção antiga é ignorada.
                self.impressora_espelhos = resolver_impressora_saida(self.log)
                self.configurar_impressora_espelhos()

            # Só depois de abrir validamos as abas necessárias. Assim distinguimos
            # falha de arquivo de falha de nome de aba.
            try:
                self.ws_principal = self.wb.Worksheets(self.aba_principal)
            except Exception as exc:
                raise AutomacaoErro(
                    f"A planilha abriu, mas a aba '{self.aba_principal}' não foi encontrada. "
                    f"Verifique o nome exato da aba. Detalhe: {exc}"
                ) from exc

            self.ws_rotas = None
            self.ativar()
            self.log(
                f"✅ Excel aberto. Aba principal encontrada: '{self.aba_principal}'."
            )
        except AutomacaoErro:
            self.fechar()
            raise
        except Exception as exc:
            self.fechar()
            detalhe = f" Tentativas anteriores: {' | '.join(erros_abertura)}" if erros_abertura else ""
            raise AutomacaoErro(
                f"Falha ao abrir/configurar o Excel: {exc}. "
                "Se o arquivo for XLSB, confirme que ele abre manualmente no Excel sem solicitar reparo, "
                "senha ou modo protegido." + detalhe
            ) from exc

    def ativar(self) -> None:
        if self.app is None or self.wb is None:
            raise AutomacaoErro("Excel ainda não foi aberto.")

        self.app.Visible = True
        try:
            self.wb.Activate()
            self.ws_principal.Activate()
        except Exception:
            pass

        ativar_janela(self.hwnd, foreground=not (self.vdesktop and self.vdesktop.enabled))

    def _ultima_linha(self, ws, coluna: int) -> int:
        try:
            ultima = int(ws.Cells(ws.Rows.Count, coluna).End(self.XL_UP).Row)
            return max(1, ultima)
        except Exception:
            return 1

    def carregar_registros(self) -> list[tuple[int, str, str, str]]:
        """
        Lê a BASE IMP. no formato atual:
            A = CANAL
            B = V2 (VEÍCULO / NOME DO ESPELHO)
            C = PLACA (VEÍCULO / PESQUISA NO MC1)

        Retorna (linha_excel, canal, veiculo_v2, placa).
        """
        if self.ws_principal is None:
            raise AutomacaoErro("Aba principal não disponível.")

        try:
            used = self.ws_principal.UsedRange
            ultima_linha = max(1, int(used.Rows.Count))
            max_colunas = max(3, min(30, int(used.Columns.Count)))
        except Exception:
            ultima_linha = max(1, self._ultima_linha(self.ws_principal, 3))
            max_colunas = 3

        endereco = f"A1:{self._numero_coluna_excel(max_colunas)}{ultima_linha}"
        dados = self.ws_principal.Range(endereco).Value2
        if not isinstance(dados, tuple):
            dados = (dados,)

        linhas: list[tuple[Any, ...]] = []
        for linha in dados:
            linhas.append(tuple(linha) if isinstance(linha, tuple) else (linha,))

        aliases_canal = {"CANAL", "TIPO CANAL", "CANAL VENDA"}
        aliases_v2 = {"V2", "ROTA", "ROTA V2", "V2 ROTA"}
        aliases_placa = {
            "PLACA", "PLACA VEICULO", "PLACA DO VEICULO",
            "PLACA DO VEÍCULO", "VEICULO/PLACA", "VEÍCULO/PLACA"
        }

        col_canal, col_v2, col_placa = 0, 1, 2
        linha_cabecalho = 0
        cabecalho_encontrado = False

        for r in range(min(20, len(linhas))):
            valores = [normalizar(v) for v in linhas[r]]
            cc = next((i for i, v in enumerate(valores) if v in aliases_canal), None)
            cv = next((i for i, v in enumerate(valores) if v in aliases_v2), None)
            cp = next((i for i, v in enumerate(valores) if v in aliases_placa), None)
            if cc is not None and cv is not None and cp is not None:
                col_canal, col_v2, col_placa = cc, cv, cp
                linha_cabecalho = r
                cabecalho_encontrado = True
                break

        registros: list[tuple[int, str, str, str]] = []
        for r in range(linha_cabecalho + 1, len(linhas)):
            linha = linhas[r]
            canal = normalizar(linha[col_canal] if col_canal < len(linha) else None)
            rota_v2 = normalizar(linha[col_v2] if col_v2 < len(linha) else None)
            placa = normalizar(linha[col_placa] if col_placa < len(linha) else None)

            if canal not in {"ASE", "TRAD"}:
                continue
            if not placa:
                self.log(f"⚠️ Linha {r+1}: {canal} sem placa; ignorada.")
                continue
            if not rota_v2:
                self.log(f"⚠️ Linha {r+1}: placa {placa} sem rota em V2; espelho pendente.")

            registros.append((r + 1, canal, rota_v2, placa))

        if not registros:
            self.log("⚠️ Nenhum registro válido foi encontrado na BASE IMP.")
            self.log("🔎 Formato esperado: CANAL | V2 | Placa")
            self.log(f"🔎 Dimensão analisada: {len(linhas)} linhas x {max_colunas} colunas.")
            for i, linha in enumerate(linhas[:8], start=1):
                self.log("   Linha %d: %s" % (i, " | ".join(normalizar(v)[:60] for v in linha[:8])))

        status = "detectado" if cabecalho_encontrado else "não detectado; usando A=CANAL, B=V2, C=PLACA"
        self.log(f"📄 BASE IMP.: cabeçalho {status}. Registros válidos: {len(registros)}")
        return registros

    @staticmethod
    def _numero_coluna_excel(numero: int) -> str:
        """Converte 1->A, 2->B, ..., 27->AA."""
        resultado = ""
        n = int(numero)
        while n:
            n, resto = divmod(n - 1, 26)
            resultado = chr(65 + resto) + resultado
        return resultado

    def _janelas_visiveis(self) -> list[int]:
        janelas: list[int] = []

        def callback(hwnd, _extra):
            try:
                if win32gui.IsWindowVisible(hwnd):
                    janelas.append(hwnd)
            except Exception:
                pass

        try:
            win32gui.EnumWindows(callback, None)
        except Exception:
            pass
        return janelas

    def _encontrar_janela_espelho(self, timeout: float = 10.0) -> Optional[int]:
        """Localiza a UserForm VBA 'Espelho de NF's' aberta pelo Ctrl+B."""
        fim = time.time() + timeout
        while time.time() < fim:
            for hwnd in self._janelas_visiveis():
                try:
                    titulo = normalizar(win32gui.GetWindowText(hwnd))
                    if "ESPELHO DE NF" in titulo or "ESPELHO DE NF'S" in titulo:
                        return hwnd
                except Exception:
                    continue
            time.sleep(0.20)
        return None

    def _classe_janela(self, hwnd: int) -> str:
        try:
            return win32gui.GetClassName(hwnd) or ""
        except Exception:
            return ""

    def _localizar_f3_server(self, form_hwnd: int) -> Optional[int]:
        """
        Localiza o maior container ``F3 Server`` dentro da UserForm.

        Em MSForms os controles visuais (TextBox, CommandButton etc.) normalmente
        são desenhados dentro de uma janela interna ``F3 Server xxxxxxxx`` em vez
        de existir um HWND separado para cada controle. Por isso, procurar
        ``ThunderTextBox``/``ThunderCommandButton`` como filhos não funciona no
        cenário observado pelo usuário: o Windows expôs somente esse canvas.

        Há versões em que podem existir mais de um ``F3 Server`` por causa de
        Frames. O container com maior área costuma ser o corpo principal do form,
        então escolhemos o maior para receber os cliques internos.
        """
        candidatos: list[tuple[int, int]] = []

        def callback(hwnd, _extra):
            try:
                classe = self._classe_janela(hwnd).strip().lower()
                if not classe.startswith("f3 server"):
                    return True
                left, top, right, bottom = win32gui.GetClientRect(hwnd)
                area = max(1, int(right - left)) * max(1, int(bottom - top))
                candidatos.append((area, hwnd))
            except Exception:
                pass
            return True

        try:
            win32gui.EnumChildWindows(form_hwnd, callback, None)
        except Exception:
            pass

        if not candidatos:
            return None

        candidatos.sort(key=lambda item: item[0], reverse=True)
        return candidatos[0][1]

    @staticmethod
    def _lparam_xy(x: int, y: int) -> int:
        return (int(y) << 16) | (int(x) & 0xFFFF)

    def _client_size(self, hwnd: int) -> tuple[int, int]:
        try:
            left, top, right, bottom = win32gui.GetClientRect(hwnd)
            return max(1, int(right - left)), max(1, int(bottom - top))
        except Exception as exc:
            raise AutomacaoErro(f"Não foi possível obter o tamanho do F3 Server: {exc}") from exc

    def _clicar_f3_server(self, hwnd: int, x_ratio: float, y_ratio: float, descricao: str) -> tuple[int, int]:
        """Envia um clique para o F3 Server sem mover o mouse do Windows."""
        largura, altura = self._client_size(hwnd)
        x = min(max(int(largura * x_ratio), 1), largura - 1)
        y = min(max(int(altura * y_ratio), 1), altura - 1)
        lparam = self._lparam_xy(x, y)

        try:
            # WM_MOUSEMOVE ajuda o MSForms a atualizar qual controle está sob o
            # cursor lógico antes do down/up. Nada é movido fisicamente na tela.
            win32gui.SendMessage(hwnd, WM_MOUSEMOVE, 0, lparam)
            time.sleep(0.03)
            win32gui.SendMessage(hwnd, WM_LBUTTONDOWN, 0x0001, lparam)
            time.sleep(0.03)
            win32gui.SendMessage(hwnd, WM_LBUTTONUP, 0, lparam)
        except Exception as exc:
            raise AutomacaoErro(
                f"Não foi possível enviar o clique interno de {descricao} ao F3 Server: {exc}"
            ) from exc

        return x, y

    def _digitar_f3_server(self, hwnd: int, texto: str) -> None:
        """Limpa o campo focado e digita SOMENTE uma rota na UserForm."""
        try:
            # O clique anterior deve ter dado foco à caixa de rota.
            # Primeiro tentamos selecionar tudo e apagar. Depois usamos Home + Delete
            # repetidos para remover qualquer texto residual, mesmo se Ctrl+A não for
            # processado pelo canvas F3 Server da mesma forma que por um TextBox nativo.
            win32gui.SendMessage(hwnd, WM_KEYDOWN, VK_CONTROL, 0)
            win32gui.SendMessage(hwnd, WM_KEYDOWN, VK_A, 0)
            win32gui.SendMessage(hwnd, WM_KEYUP, VK_A, 0)
            win32gui.SendMessage(hwnd, WM_KEYUP, VK_CONTROL, 0)
            win32gui.SendMessage(hwnd, WM_CHAR, 0x08, 0)  # Backspace

            VK_HOME_LOCAL = 0x24
            VK_DELETE_LOCAL = 0x2E
            VK_END_LOCAL = 0x23
            VK_BACK_LOCAL = 0x08

            def tecla(vk: int) -> None:
                win32gui.SendMessage(hwnd, WM_KEYDOWN, vk, 0)
                win32gui.SendMessage(hwnd, WM_KEYUP, vk, 0)

            tecla(VK_HOME_LOCAL)
            for _ in range(20):
                tecla(VK_DELETE_LOCAL)
            tecla(VK_END_LOCAL)
            for _ in range(20):
                tecla(VK_BACK_LOCAL)
            time.sleep(0.08)

            for char in texto:
                win32gui.SendMessage(hwnd, WM_CHAR, ord(char), 0)
                time.sleep(0.025)

            # Pausa curta para que o controle gráfico processe todos os caracteres
            # antes do clique em IMPRIMIR.
            time.sleep(0.15)
        except Exception as exc:
            raise AutomacaoErro(f"Não foi possível limpar/preencher a rota '{texto}' no F3 Server: {exc}") from exc

    def _descobrir_macro_ctrl_b(self) -> Optional[str]:
        """Descobre o macro do Ctrl+B lendo Application.OnKey nos projetos VBA abertos."""
        if getattr(self, "_macro_ctrl_b_resolvida", None):
            return self._macro_ctrl_b_resolvida
        if self.app is None:
            return None

        # O nome do macro do espelho já é conhecido pelo seu fluxo atual.
        # Usamos esse nome como padrão para NÃO depender do acesso ao VBProject
        # (que o Excel pode bloquear pela Central de Confiabilidade).
        # A variável de ambiente continua permitindo sobrescrever o nome.
        macro_configurado = os.getenv(
            "MC1_MACRO_ESPELHO",
            "BT_MENU_IMPRIMIR_ESPELHO_ROTA",
        ).strip()
        if macro_configurado:
            self.log(
                f"🔎 Excel/VBA: usando macro configurado para o espelho: '{macro_configurado}'."
            )
            self._macro_ctrl_b_resolvida = macro_configurado
            return macro_configurado

        try:
            workbooks = self.app.Workbooks
            for wi in range(1, int(workbooks.Count) + 1):
                try:
                    wb = workbooks.Item(wi)
                    componentes = wb.VBProject.VBComponents
                    for i in range(1, int(componentes.Count) + 1):
                        comp = componentes.Item(i)
                        modulo = comp.CodeModule
                        total = int(modulo.CountOfLines)
                        if total <= 0:
                            continue
                        texto = str(modulo.Lines(1, total) or "")
                        for padrao in (
                            r"Application\.OnKey\s*\(\s*[\"']\^b[\"']\s*,\s*[\"']([^\"']+)[\"']",
                            r"Application\.OnKey\s+[\"']\^b[\"']\s*,\s*[\"']([^\"']+)[\"']",
                        ):
                            m=re.search(padrao,texto,re.IGNORECASE)
                            if m and m.group(1).strip():
                                macro=m.group(1).strip()
                                self.log(f"🔎 Excel/VBA: CTRL+B identificado como '{macro}' no arquivo '{wb.Name}'.")
                                return macro
                except Exception:
                    continue
        except Exception as exc:
            self.log(f"⚠️ Excel/VBA: acesso aos projetos VBA foi bloqueado ou não está disponível: {exc}")
        return None

    def _abrir_dialogo_espelho_ctrl_b(self) -> int:
        """Abre a UserForm sem trocar de desktop, sem SendKeys e sem pyautogui."""
        self.log("⌨️ Excel: abrindo 'Espelho de NF\'s' em segundo plano, sem trocar de Área de Trabalho...")
        if self.app is None or not self.hwnd:
            raise AutomacaoErro("Instância do Excel indisponível para abrir a UserForm.")

        macro=self._descobrir_macro_ctrl_b()
        if not macro:
            raise AutomacaoErro(
                "Não foi possível descobrir o macro associado ao CTRL+B sem acessar o projeto VBA. "
                "Para manter a automação 100% isolada, ela NÃO vai trocar de Área de Trabalho nem usar teclado global. "
                "Habilite no Excel: Arquivo → Opções → Central de Confiabilidade → Configurações de Macro → "
                "'Confiar no acesso ao modelo de objeto do projeto VBA', feche e reabra o Excel. "
                "Alternativamente, defina a variável MC1_MACRO_ESPELHO com o nome exato do macro."
            )

        # V9: o Application.Run falha de vez em quando (erro 1004 do VBA / Excel ocupado,
        # por exemplo logo após uma impressão). Tenta de novo com pausas antes de desistir.
        ultimo_erro: Optional[Exception] = None
        reaberturas_excel = 0
        for tentativa in range(1, 4):
            if not self.excel_vivo():
                if reaberturas_excel >= 1:
                    break
                reaberturas_excel += 1
                self.reabrir_se_necessario()
            try:
                self.log(f"▶️ Excel/VBA: executando Application.Run('{macro}') sem ativar o desktop do usuário.")
                try:
                    self.app.Run(macro)
                except Exception as exc_run:
                    # Alguns arquivos XLSB exigem o nome do workbook qualificado.
                    qualificados = []
                    try:
                        if self.wb is not None:
                            nome_wb = str(self.wb.Name or "").strip()
                            if nome_wb:
                                qualificados.append(f"'{nome_wb}'!{macro}")
                    except Exception:
                        pass
                    executado = False
                    for macro_qualificado in qualificados:
                        try:
                            self.log(
                                f"↪️ Excel/VBA: tentando macro qualificado '{macro_qualificado}'."
                            )
                            self.app.Run(macro_qualificado)
                            executado = True
                            break
                        except Exception:
                            continue
                    if not executado:
                        raise exc_run
                ultimo_erro = None
                break
            except Exception as exc:
                ultimo_erro = exc
                self.log(f"⚠️ Excel/VBA: Application.Run falhou (tentativa {tentativa}/3): {exc}")
                if tentativa < 3:
                    time.sleep(3.0 * tentativa)
        if ultimo_erro is not None:
            raise AutomacaoErro(
                f"O macro '{macro}' foi localizado, mas Application.Run falhou 3 vezes: {ultimo_erro}"
            ) from ultimo_erro

        hwnd=self._encontrar_janela_espelho(timeout=12.0)
        if not hwnd:
            raise AutomacaoErro(
                "O macro do CTRL+B foi executado, mas a janela 'Espelho de NF\'s' não apareceu. "
                "A automação não trocou de Área de Trabalho e não usou teclado/mouse global."
            )

        if self.vdesktop is not None and self.vdesktop.enabled:
            self.vdesktop.move_window(hwnd, "UserForm Espelho de NF\'s")
        self.log("✅ Excel: janela 'Espelho de NF\'s' aberta sem trocar de desktop.")
        return hwnd

    def _form_ainda_aberta(self, form_hwnd: int) -> bool:
        try:
            return bool(win32gui.IsWindow(form_hwnd) and win32gui.IsWindowVisible(form_hwnd))
        except Exception:
            return False

    def _fechar_form_espelho(self, form_hwnd: Optional[int]) -> bool:
        """Fecha a UserForm e aguarda que ela deixe de estar visível antes da próxima rota."""
        if not form_hwnd:
            return True
        try:
            if not win32gui.IsWindow(form_hwnd):
                return True
        except Exception:
            return True

        try:
            win32gui.PostMessage(form_hwnd, WM_CLOSE, 0, 0)
        except Exception:
            try:
                win32gui.SendMessage(form_hwnd, WM_CLOSE, 0, 0)
            except Exception:
                pass

        limite = time.time() + 2.0
        while time.time() < limite:
            try:
                if not win32gui.IsWindow(form_hwnd) or not win32gui.IsWindowVisible(form_hwnd):
                    time.sleep(0.15)
                    return True
            except Exception:
                return True
            time.sleep(0.10)

        self.log(
            f"⚠️ Excel: não consegui confirmar o fechamento da UserForm (HWND={form_hwnd}); "
            "não é seguro preencher outra rota nesse mesmo formulário."
        )
        return False

    def _preencher_rota_form(self, form_hwnd: int, rota: str) -> tuple[Any, Any]:
        """Preenche a rota na UserForm pelo canvas F3 Server sem mouse físico."""
        rota = normalizar(rota)
        if not rota:
            raise AutomacaoErro("Rota vazia recebida para impressão do espelho.")
        f3 = self._localizar_f3_server(form_hwnd)
        if not f3:
            raise AutomacaoErro("A UserForm abriu, mas o container 'F3 Server' não foi localizado.")
        largura, altura = self._client_size(f3)
        self.log(f"🧩 Excel: F3 Server encontrado (HWND={f3}, área={largura}x{altura}).")
        x,y = self._clicar_f3_server(f3, ESPELHO_TEXTBOX_X, ESPELHO_TEXTBOX_Y, "campo INFORME A ROTA")
        self.log(f"🧩 Excel: campo INFORME A ROTA selecionado internamente em ({x}, {y}).")
        time.sleep(0.08)
        self._digitar_f3_server(f3, rota)
        self.log(f"✅ Excel: rota {rota} digitada na UserForm sem usar o teclado global.")
        return f3, None

    def _clicar_imprimir_form(self, botao_hwnd_or_control: Any) -> None:
        """Aciona o botão IMPRIMIR dentro do F3 Server sem mover o mouse físico."""
        try:
            f3=int(botao_hwnd_or_control)
        except Exception as exc:
            raise AutomacaoErro(f"HWND do F3 Server inválido para clicar IMPRIMIR: {exc}") from exc
        x,y=self._clicar_f3_server(f3, ESPELHO_IMPRIMIR_X, ESPELHO_IMPRIMIR_Y, "botão IMPRIMIR")
        self.log(f"🖨️ Excel: IMPRIMIR acionado internamente no F3 Server em ({x}, {y}).")

    def imprimir_rotas_com_macro_ctrl_b(
        self,
        rotas: list[str],
        veiculo: str,
        stop_event: Optional[threading.Event] = None,
    ) -> int:
        """
        Imprime cada rota isoladamente.

        A UserForm é fechada após cada clique em IMPRIMIR e aberta novamente para a
        próxima rota. Isso impede que uma rota digitada anteriormente permaneça no
        campo e seja enviada junto com a rota seguinte. Se o clique em IMPRIMIR já
        aconteceu, nunca repetimos automaticamente a mesma rota para evitar duplicata.
        """
        rotas = [normalizar(r) for r in rotas if normalizar(r)]
        if not rotas:
            raise AutomacaoErro(f"Veículo {veiculo}: nenhuma rota/espelho para imprimir.")

        form_hwnd: Optional[int] = None
        impressos = 0
        self.ultimo_total_impressos = 0

        try:
            for indice, rota in enumerate(rotas, start=1):
                verificar_continuacao(stop_event)
                form_hwnd = None
                clique_imprimir_acionado = False

                if MODO_TESTE_SEM_IMPRESSORA and self._form_teste_hwnd and self._form_ainda_aberta(self._form_teste_hwnd):
                    form_hwnd = self._form_teste_hwnd
                    self.log(
                        f"🧪 TESTE: reutilizando a mesma UserForm do Excel (HWND={form_hwnd}); "
                        "não vou reexecutar Application.Run/CTRL+B para este veículo."
                    )
                else:
                    self.log(
                        f"🪞 Excel: veículo {veiculo} → rota {rota} "
                        f"({indice}/{len(rotas)}); "
                        + ("abrindo a UserForm de teste pela primeira vez." if MODO_TESTE_SEM_IMPRESSORA
                           else "formulário novo para garantir uma rota por impressão.")
                    )

                try:
                    if form_hwnd is None:
                        form_hwnd = self._abrir_dialogo_espelho_ctrl_b()
                        if MODO_TESTE_SEM_IMPRESSORA:
                            self._form_teste_hwnd = form_hwnd
                    if not self._form_ainda_aberta(form_hwnd):
                        raise AutomacaoErro("A UserForm do espelho não permaneceu visível após ser aberta.")

                    f3, _ = self._preencher_rota_form(form_hwnd, rota)
                    if MODO_TESTE_SEM_IMPRESSORA:
                        self.log(
                            f"🧪 TESTE SEM IMPRESSORA: rota/veículo '{rota}' preenchido no formulário; "
                            "não clicarei em IMPRIMIR e nenhum job real será enviado."
                        )
                        time.sleep(0.30)
                        # Deixamos o formulário vivo entre veículos e conservamos seu HWND.
                        # Só o campo é atualizado para o próximo V2; isso evita ciclos repetidos
                        # de abrir/fechar UserForm e reduz o risco de o Excel COM cair (RPC).
                        self._form_teste_hwnd = form_hwnd
                        form_hwnd = None  # não fechar no finally desta chamada
                        impressos += 1  # nesta versão, conta os espelhos simulados/preparados
                        self.ultimo_total_impressos = impressos
                        self.log(
                            f"✅ TESTE: V2 '{rota}' preparado; formulário do Excel mantido aberto "
                            "para reutilização no próximo veículo. Nenhuma impressão real ocorreu."
                        )
                        time.sleep(INTERVALO_ENTRE_FORMULARIOS_ESPELHO)
                        continue

                    # Modo normal: somente uma rota é enviada por impressão.
                    self.log(f"🔐 Excel: enviando somente a rota '{rota}' nesta impressão.")
                    self._clicar_imprimir_form(f3)
                    clique_imprimir_acionado = True
                    impressos += 1
                    self.ultimo_total_impressos = impressos

                    time.sleep(INTERVALO_APOS_IMPRIMIR_ESPELHO)
                    fechou = self._fechar_form_espelho(form_hwnd)
                    form_hwnd = None
                    if not fechou:
                        # A impressão já foi acionada. Não repetimos a rota: isso poderia
                        # gerar um segundo espelho ou combinar rotas no formulário persistente.
                        raise AutomacaoErro(
                            f"A rota '{rota}' já teve IMPRIMIR acionado, mas não consegui "
                            "confirmar o fechamento da UserForm. Parei para evitar duplicar ou misturar rotas."
                        )

                    self.log(
                        f"✅ Excel: rota {rota} enviada para impressão isoladamente. "
                        f"Formulário fechado; aguardando {INTERVALO_ENTRE_FORMULARIOS_ESPELHO:.1f}s antes da próxima rota."
                    )
                    time.sleep(INTERVALO_ENTRE_FORMULARIOS_ESPELHO)

                except Exception as exc:
                    # No teste sem impressora, não feche/reabra a UserForm nem reexecute o macro
                    # como retry automático: isso foi o caminho que precedeu o erro RPC do log.
                    # Conservamos o formulário se ainda estiver vivo e interrompemos com o erro real.
                    if MODO_TESTE_SEM_IMPRESSORA and not clique_imprimir_acionado:
                        try:
                            if form_hwnd and self._form_ainda_aberta(form_hwnd):
                                self._form_teste_hwnd = form_hwnd
                        except Exception:
                            pass
                        form_hwnd = None
                        raise AutomacaoErro(
                            f"Não consegui preparar o V2 '{rota}' no formulário de teste. "
                            "Não vou reabrir o macro automaticamente para evitar desconectar o Excel. "
                            f"Detalhe: {exc}"
                        ) from exc

                    # Se já clicamos em IMPRIMIR, não é seguro tentar de novo a mesma rota.
                    if clique_imprimir_acionado:
                        if form_hwnd:
                            self._fechar_form_espelho(form_hwnd)
                        raise AutomacaoErro(
                            f"A rota '{rota}' teve o clique em IMPRIMIR acionado, mas houve uma falha depois. "
                            "Não repeti a rota para evitar impressão duplicada. Detalhe: " + str(exc)
                        ) from exc

                    if form_hwnd:
                        fechou_form = self._fechar_form_espelho(form_hwnd)
                        if not fechou_form:
                            raise AutomacaoErro(
                                f"Falha antes da impressão da rota '{rota}', e não consegui "
                                "confirmar o fechamento da UserForm. Parei sem tentar preencher outra rota."
                            ) from exc
                    form_hwnd = None
                    self.log(f"⚠️ Excel: falha antes de acionar IMPRIMIR na rota {rota}: {exc}")

                    # Uma tentativa nova é permitida somente porque o clique de impressão
                    # ainda não aconteceu. A próxima rota só começa após fechar esse form.
                    verificar_continuacao(stop_event)
                    try:
                        form_hwnd = self._abrir_dialogo_espelho_ctrl_b()
                        if not self._form_ainda_aberta(form_hwnd):
                            raise AutomacaoErro("A UserForm do retry não permaneceu visível após ser aberta.")
                        f3, _ = self._preencher_rota_form(form_hwnd, rota)
                        if MODO_TESTE_SEM_IMPRESSORA:
                            self.log(f"🧪 TESTE: retry da rota '{rota}' preenchido; sem clicar IMPRIMIR.")
                            fechou = self._fechar_form_espelho(form_hwnd)
                            if not fechou:
                                raise AutomacaoErro(f"Não consegui fechar a UserForm do retry de '{rota}'.")
                            form_hwnd = None
                            impressos += 1
                            self.ultimo_total_impressos = impressos
                            self.log(f"✅ TESTE: retry de '{rota}' validado; nenhuma impressão real ocorreu.")
                            time.sleep(INTERVALO_ENTRE_FORMULARIOS_ESPELHO)
                            continue
                        self.log(f"🔐 Excel: retry isolado da rota '{rota}', sem rota anterior no formulário.")
                        self._clicar_imprimir_form(f3)
                        clique_imprimir_acionado = True
                        impressos += 1
                        self.ultimo_total_impressos = impressos
                        time.sleep(INTERVALO_APOS_IMPRIMIR_ESPELHO)
                        fechou = self._fechar_form_espelho(form_hwnd)
                        form_hwnd = None
                        if not fechou:
                            raise AutomacaoErro(
                                f"Retry de '{rota}' enviado, mas o fechamento da UserForm não foi confirmado."
                            )
                        self.log(f"✅ Excel: retry da rota {rota} impresso isoladamente.")
                        time.sleep(INTERVALO_ENTRE_FORMULARIOS_ESPELHO)
                    except Exception as retry_exc:
                        if form_hwnd:
                            self._fechar_form_espelho(form_hwnd)
                        form_hwnd = None
                        if clique_imprimir_acionado:
                            raise AutomacaoErro(
                                f"A rota '{rota}' foi enviada no retry, mas houve falha posterior; "
                                "não haverá nova tentativa para evitar duplicar a impressão. Detalhe: "
                                + str(retry_exc)
                            ) from retry_exc
                        raise AutomacaoErro(
                            f"Não foi possível imprimir a rota '{rota}' após uma tentativa e um retry. "
                            f"Detalhe: {retry_exc}"
                        ) from retry_exc

            return impressos
        finally:
            if form_hwnd and not MODO_TESTE_SEM_IMPRESSORA:
                self._fechar_form_espelho(form_hwnd)

    def excel_vivo(self) -> bool:
        """True se a instância COM do Excel e o workbook ainda respondem."""
        if self.app is None or self.wb is None:
            return False
        try:
            _ = self.app.Hwnd
            _ = self.wb.Name
            return True
        except Exception:
            return False

    def _matar_processo_excel_morto(self) -> None:
        """Encerra somente o EXCEL.EXE criado pela automação (DispatchEx) se ele travou."""
        hwnd = int(self.hwnd or 0)
        if not hwnd:
            return
        try:
            pid = ctypes.c_ulong(0)
            ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value:
                subprocess.run(
                    ["taskkill", "/F", "/PID", str(pid.value)],
                    capture_output=True, timeout=10,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                self.log(f"🧹 Excel: processo travado da automação encerrado (PID={pid.value}).")
        except Exception:
            pass

    def reabrir_se_necessario(self) -> bool:
        """Se o Excel caiu (ex.: 'O servidor RPC não está disponível'), reabre a planilha."""
        if self.excel_vivo():
            return False
        self.log("♻️ Excel: a instância do Excel caiu ou parou de responder (RPC). Reabrindo a planilha...")
        self._form_teste_hwnd = None
        hwnd_antigo = int(self.hwnd or 0)
        try:
            self.fechar()
        except Exception:
            pass
        self.hwnd = hwnd_antigo
        self._matar_processo_excel_morto()
        self.app = None
        self.wb = None
        self.hwnd = 0
        time.sleep(2.0)
        self.abrir()
        self.log("✅ Excel: planilha reaberta; continuando a partir do veículo atual.")
        return True

    def fechar(self) -> None:
        # A UserForm mantida aberta no teste é fechada uma única vez no encerramento final.
        if self._form_teste_hwnd:
            try:
                self._fechar_form_espelho(self._form_teste_hwnd)
            except Exception:
                pass
            self._form_teste_hwnd = None

        # A impressora do Windows pode ter sido alterada temporariamente para impedir
        # que o Excel abra "Salvar saída da impressão". Restaura a padrão original.
        if self._impressora_windows_alterada and self._impressora_windows_original:
            restaurar_impressora_padrao_windows(self._impressora_windows_original, self.log)
        self._impressora_windows_original = ""
        self._impressora_windows_alterada = False
        try:
            if self.app is not None and self._excel_active_printer_original:
                self.app.ActivePrinter = self._excel_active_printer_original
        except Exception:
            pass
        try:
            if self.wb is not None:
                try:
                    self.wb.Close(SaveChanges=False)
                except Exception:
                    pass
        finally:
            self.wb = None
            self.ws_principal = None
            self.ws_rotas = None

        try:
            if self.app is not None and self._aberto_pela_automacao:
                try:
                    self.app.DisplayAlerts = False
                except Exception:
                    pass
                try:
                    self.app.Quit()
                except Exception:
                    pass
        finally:
            self.app = None
            self.hwnd = 0
            self._aberto_pela_automacao = False
            try:
                import gc
                gc.collect()
            except Exception:
                pass


# =========================================================
# PLAYWRIGHT
# =========================================================
# V9: lê, na tabela de resultados do MC1, os ícones das colunas NF / Pix / Boleto.
# Devolve, para cada linha da tabela, se ela está marcada e o estado de cada coluna:
#   'V' = sinal verde (existe documento) | 'X' = sinal vermelho (não existe) | '?' = não reconhecido
_JS_LER_DOCUMENTOS = r"""
() => {
  const norm = s => (s || '').replace(/\\s+/g, ' ').trim().toLowerCase();
  const nomes = ['nf', 'pix', 'boleto'];
  const idx = {};
  for (const th of document.querySelectorAll('th, thead td')) {
    const t = norm(th.textContent);
    for (const n of nomes) {
      if (idx[n] === undefined && (t === n || t.startsWith(n + ' '))) idx[n] = th.cellIndex;
    }
  }
  const achados = Object.keys(idx);
  if (achados.length < nomes.length) {
    return {ok: false, motivo: 'cabeçalhos NF/Pix/Boleto não encontrados (achei: ' + (achados.join(', ') || 'nenhum') + ')'};
  }
  const maxIdx = Math.max(idx.nf, idx.pix, idx.boleto);
  const verdes = new Set(['check', 'done', 'check_circle', 'check_circle_outline', 'done_all', 'task_alt', 'verified', 'thumb_up']);
  const vermelhos = new Set(['block', 'cancel', 'close', 'clear', 'not_interested', 'do_not_disturb', 'do_not_disturb_alt', 'do_not_disturb_on', 'remove_circle', 'remove_circle_outline', 'highlight_off', 'report']);
  const classificar = (celula) => {
    if (!celula) return '?';
    const el = celula.querySelector('i, svg, img, [class*="icon"], span') || celula;
    const texto = norm(el.textContent);
    if (verdes.has(texto) || /[✓✔☑✅]/.test(texto)) return 'V';
    if (vermelhos.has(texto) || /[🚫⛔✖✗❌]/u.test(texto)) return 'X';
    const classe = (el.className && typeof el.className === 'object') ? el.className.baseVal : el.className;
    const attrs = ['alt', 'title', 'src', 'aria-label'].map(a => (el.getAttribute && el.getAttribute(a)) || '').join(' ');
    const pista = norm(classe) + ' ' + norm(celula.className) + ' ' + norm(attrs);
    if (/(^|[\s_\-\/])(green|success|check|done|ok)([\s_\-\.\/]|$)/.test(pista)) return 'V';
    if (/(^|[\s_\-\/])(red|danger|error|block|cancel|nok)([\s_\-\.\/]|$)/.test(pista)) return 'X';
    const cor = (getComputedStyle(el).color || '').match(/[\d.]+/g);
    if (cor && cor.length >= 3) {
      const [r, g, b] = cor.slice(0, 3).map(Number);
      if (g > r + 30 && g > b + 30) return 'V';
      if (r > g + 30 && r > b + 30) return 'X';
    }
    return '?';
  };
  const linhas = [];
  for (const tr of document.querySelectorAll('tbody tr')) {
    if (!tr.cells || tr.cells.length <= maxIdx) continue;
    const caixa = tr.querySelector('input[type="checkbox"]');
    if (!caixa) continue;
    linhas.push({
      selecionada: !!caixa.checked,
      nf: classificar(tr.cells[idx.nf]),
      pix: classificar(tr.cells[idx.pix]),
      boleto: classificar(tr.cells[idx.boleto]),
    });
  }
  return {ok: true, idx, linhas};
}
"""


# V10.20: seleção explícita das notas na tabela de resultados do MC1.
# Só conta as linhas da TABELA (tbody tr com checkbox, visíveis e fora do formulário de opções do PDF).
# Antes, a contagem usava TODOS os checkboxes do iframe — inclusive os de Nota Fiscal/Boleto/Pix do
# formulário de PDF, que ficam marcados depois da primeira geração — e a seleção era pulada.
_JS_HELPER_LINHAS_TABELA = r"""
const linhasTabela = () => [...document.querySelectorAll('tbody tr')].filter(tr => {
  if (tr.closest('#pdfOptionsForm')) return false;
  const st = getComputedStyle(tr);
  if (st.display === 'none' || st.visibility === 'hidden') return false;
  return !!tr.querySelector('input[type="checkbox"]');
});
"""

# V10.26: ao pesquisar SEM PLACA, a tabela do MC1 pode conter rotas ASE e TRAD misturadas.
# A coluna de rota é descoberta pelo cabeçalho (Rota/Route/Ruta); cada linha recebe um alvo
# explícito para selecionar somente a faixa pertencente ao CANAL atual.
_JS_MAPEAR_ROTAS_SEM_PLACA = r"""(cfg) => {
  const norm = value => String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ').trim().toLowerCase();
  const channels = [...new Set((cfg.channels || []).map(norm).map(x => x.toUpperCase()))];
  if (!channels.length || channels.some(c => !['ASE','TRAD'].includes(c))) {
    return {ok:false, reason:'CANAL ausente ou não reconhecido; esperado ASE e/ou TRAD', headers:[], rows:[]};
  }
  const isVisible = el => {
    const st = getComputedStyle(el), r = el.getBoundingClientRect();
    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
  };
  for (const old of document.querySelectorAll('[data-rpa-semplaca-row-v1026]')) {
    old.removeAttribute('data-rpa-semplaca-row-v1026');
    old.removeAttribute('data-rpa-semplaca-target-v1026');
  }
  const tables = [...document.querySelectorAll('table')].filter(table => {
    if (!isVisible(table)) return false;
    return [...table.querySelectorAll('tbody tr')].some(tr =>
      !tr.closest('#pdfOptionsForm') && isVisible(tr) && !!tr.querySelector('input[type="checkbox"]'));
  });
  const choices = [];
  for (const table of tables) {
    const headers = [...table.querySelectorAll('thead th, thead td')];
    const routeHeaders = headers.filter(th => {
      const h = norm(th.textContent);
      return h.includes('rota') || h.includes('route') || h.includes('ruta');
    });
    const indexes = [...new Set(routeHeaders.map(h => h.cellIndex))];
    if (!indexes.length) continue;
    const rows = [...table.querySelectorAll('tbody tr')].filter(tr =>
      !tr.closest('#pdfOptionsForm') && isVisible(tr) && !!tr.querySelector('input[type="checkbox"]'));
    if (rows.length) choices.push({table, indexes, rows, headers:routeHeaders.map(h=>norm(h.textContent))});
  }
  if (!choices.length) {
    return {ok:false, reason:'não encontrei uma tabela de resultados com caixas de seleção e cabeçalho Rota/Route/Ruta', headers:[], rows:[]};
  }
  choices.sort((a,b) => b.rows.length-a.rows.length);
  const choice = choices[0];

  // SEM PLACA pode retornar dezenas/centenas de rotas. Tenta expandir o tamanho da tabela
  // para Todos (ou para o maior tamanho suportado) antes de selecionar, evitando deixar rotas
  // válidas escondidas em páginas seguintes.
  const wrapper = choice.table.closest('.dataTables_wrapper') || choice.table.parentElement?.parentElement || document;
  const lengthSelect = wrapper.querySelector('select[name$="_length"], .dataTables_length select') ||
    (choice.table.id ? document.querySelector('select[aria-controls="' + choice.table.id.replace(/"/g, '\\"') + '"]') : null);

  // 1. Tentar expandir via API do DataTables (jQuery) caso disponível
  try {
    const $ = window.jQuery || window.$;
    if ($ && $.fn && $.fn.dataTable) {
      const dt = $(choice.table).DataTable();
      if (dt && typeof dt.page === 'object' && typeof dt.page.len === 'function') {
        const curLen = dt.page.len();
        if (curLen !== -1 && curLen < 500) {
          dt.page.len(-1).draw();
          return {ok:false, retry:true, reason:'expandindo tabela MC1 via DataTables API (-1/Todas)', rows:[]};
        }
      }
    }
  } catch(e) {}

  if (lengthSelect && lengthSelect.options && lengthSelect.options.length) {
    const options = [...lengthSelect.options];
    const allOpt = options.find(o => String(o.value).trim() === '-1' || /^(all|todos?|todas?)$/i.test(norm(o.textContent)));
    const numericOpts = options.filter(o => /^\d+$/.test(String(o.value).trim())).sort((a,b)=>Number(b.value)-Number(a.value));
    const targetOpt = allOpt || numericOpts[0] || null;
    if (targetOpt && String(lengthSelect.value) !== String(targetOpt.value)) {
      lengthSelect.value = String(targetOpt.value);
      try {
        const $ = window.jQuery || window.$;
        if ($) $(lengthSelect).val(String(targetOpt.value)).trigger('change');
      } catch(e) {}
      lengthSelect.dispatchEvent(new Event('change', {bubbles:true}));
      try {
        const selectWrapper = lengthSelect.closest('.select-wrapper');
        if (selectWrapper) {
          const lis = [...selectWrapper.querySelectorAll('ul.dropdown-content li')];
          const targetLi = lis.find(li => /^(all|todos?|todas?)$/i.test(norm(li.textContent)) || String(li.textContent).includes(String(targetOpt.value)));
          if (targetLi) targetLi.click();
        }
      } catch(e) {}
      return {ok:false, retry:true, reason:'ampliando a tabela para mostrar as rotas SEM PLACA',
              selectedLength:String(targetOpt.value), rows:[]};
    }
  }

  // Mapeamento direto de todas as rotas disponiveis na tabela para o CANAL atual
  const rows = [];
  for (let i=0; i<choice.rows.length; i++) {
    const tr = choice.rows[i];
    const cb = tr.querySelector('input[type="checkbox"]');
    const routeValues = [];
    for (const idx of choice.indexes) {
      const cell = tr.cells[idx];
      if (!cell) continue;
      const txt = String(cell.innerText || cell.textContent || '').replace(/\s+/g, ' ').trim();
      const normalizedTxt = txt.replace(/(\d)[.,\s](?=\d{3}\b)/g, '$1');
      const found = normalizedTxt.match(/\d{4,6}/g) || [];
      for (const f of found) routeValues.push(Number(f));
    }
    const distinct = [...new Set(routeValues)];
    if (distinct.length !== 1) {
      return {ok:false, reason:'a linha ' + (i+1) + ' não tem um único código de rota reconhecível na coluna de rota',
              headers:choice.headers, rows:[], sample:(tr.innerText||'').replace(/\s+/g,' ').trim().slice(0,200)};
    }
    const route = distinct[0];
    const target = (channels.includes('ASE') && route >= 5000 && route <= 6000) ||
                   (channels.includes('TRAD') && route >= 7000 && route <= 8000);
    tr.setAttribute('data-rpa-semplaca-row-v1026', String(i));
    tr.setAttribute('data-rpa-semplaca-target-v1026', target ? '1' : '0');
    rows.push({index:i, route, selected:!!cb.checked, target,
               text:(tr.innerText||'').replace(/\s+/g,' ').trim().slice(0,200)});
  }
  return {ok:true, headers:choice.headers, rowCount:rows.length, totalRows:rows.length,
          targetCount:rows.filter(r=>r.target).length, channels, rows};
}"""

_JS_AJUSTAR_ROTAS_SEM_PLACA = r"""(cfg) => {
  const norm = value => String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ').trim().toLowerCase();
  const channels = [...new Set((cfg.channels || []).map(norm).map(x => x.toUpperCase()))];
  
  const tables = [...document.querySelectorAll('table')].filter(table => {
    const st = getComputedStyle(table);
    return st.display !== 'none' && st.visibility !== 'hidden';
  });
  
  let targetTable = null;
  let routeIdx = -1;
  for (const table of tables) {
    const headers = [...table.querySelectorAll('thead th, thead td')];
    const rHeader = headers.find(th => {
      const h = norm(th.textContent);
      return h.includes('rota') || h.includes('route') || h.includes('ruta');
    });
    if (rHeader && table.querySelector('tbody tr input[type="checkbox"]')) {
      targetTable = table;
      routeIdx = rHeader.cellIndex;
      break;
    }
  }
  if (!targetTable || routeIdx < 0) return {ok: false, reason: 'Tabela de rotas não encontrada'};

  const rows = [...targetTable.querySelectorAll('tbody tr')].filter(tr => 
    !tr.closest('#pdfOptionsForm') && !!tr.querySelector('input[type="checkbox"]')
  );

  let totalAlvo = 0;
  let alterados = 0;
  for (let i = 0; i < rows.length; i++) {
    const tr = rows[i];
    const cb = tr.querySelector('input[type="checkbox"]');
    if (!cb) continue;
    const cell = tr.cells[routeIdx];
    if (!cell) continue;
    const txt = String(cell.innerText || cell.textContent || '').replace(/\s+/g, ' ').trim();
    const normalizedTxt = txt.replace(/(\d)[.,\s](?=\d{3}\b)/g, '$1');
    const found = normalizedTxt.match(/\d{4,6}/g) || [];
    if (!found.length) continue;
    const route = Number(found[0]);
    
    // Regra oficial: ASE (5000-6000), TRAD (7000-8000)
    const target = (channels.includes('ASE') && route >= 5000 && route <= 6000) ||
                   (channels.includes('TRAD') && route >= 7000 && route <= 8000);
    
    if (target) totalAlvo++;

    if (Boolean(cb.checked) !== Boolean(target)) {
      cb.checked = Boolean(target);
      cb.dispatchEvent(new Event('input', {bubbles: true}));
      cb.dispatchEvent(new Event('change', {bubbles: true}));
      try {
        const $ = window.jQuery || window.$;
        if ($) $(cb).prop('checked', Boolean(target)).trigger('change');
      } catch(e) {}
      alterados++;
    }
  }

  return {ok: true, rowCount: rows.length, targetCount: totalAlvo, alterados: alterados};
}"""


_JS_ESTADO_SELECAO_TABELA = "() => {" + _JS_HELPER_LINHAS_TABELA + r"""
  let total = 0, marcadas = 0, desabilitadas = 0;
  for (const tr of linhasTabela()) {
    const cb = tr.querySelector('input[type="checkbox"]');
    if (cb.disabled) { desabilitadas++; continue; }
    total++;
    if (cb.checked) marcadas++;
  }
  const cab = document.querySelector('thead input[type="checkbox"]');
  return {total, marcadas, desabilitadas, cabecalho: cab ? !!cab.checked : null};
}
"""

_JS_MARCAR_PROXIMA_LINHA = "() => {" + _JS_HELPER_LINHAS_TABELA + r"""
  for (const antigo of document.querySelectorAll('[data-rpa-row-target="v1020"]'))
    antigo.removeAttribute('data-rpa-row-target');
  for (const tr of linhasTabela()) {
    const cb = tr.querySelector('input[type="checkbox"]');
    if (cb.disabled || cb.checked) continue;
    const alvo = tr.querySelector('.switch label .lever') || tr.querySelector('.switch label')
              || tr.querySelector('label') || tr.querySelector('.lever');
    if (alvo) { alvo.setAttribute('data-rpa-row-target', 'v1020'); return {achou: true, metodo: 'clique'}; }
    cb.click();
    return {achou: true, metodo: 'js'};
  }
  return {achou: false};
}
"""

_JS_CONFIGURAR_OPCOES_PDF = r"""(cfg) => {
  const isAse = Boolean(cfg && cfg.is_ase);
  const form = document.querySelector('#pdfOptionsForm') || document.querySelector('form');
  if (!form) return { ok: false, motivo: 'formulario #pdfOptionsForm nao encontrado' };

  const norm = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
  const modal = form.closest('.modal') || form;
  const checkboxes = [...modal.querySelectorAll('input[type="checkbox"]')];
  if (!checkboxes.length) return { ok: false, motivo: 'nenhum checkbox encontrado no modal de PDF' };

  function getInfo(cb) {
    let el = cb;
    let textos = [];
    for (let i = 0; i < 4 && el && el !== modal; i++) {
      if (el.textContent) textos.push(el.textContent.trim());
      el = el.parentElement;
    }
    const combined = norm(textos.join(' ') + ' ' + (cb.id || '') + ' ' + (cb.name || '') + ' ' + (cb.value || ''));
    let tipo = 'outro';
    if (combined.includes('nota') || combined.includes('danfe') || combined.includes('fiscal') || combined.includes('nf')) {
      tipo = 'nf';
    } else if (combined.includes('boleto')) {
      tipo = 'boleto';
    } else if (combined.includes('pix')) {
      tipo = 'pix';
    }
    return { cb, tipo, combined };
  }

  function toggle(cb, desiredState) {
    if (Boolean(cb.checked) === Boolean(desiredState)) return true;
    const label = cb.closest('label');
    const lever = (label || cb.parentElement)?.querySelector('.lever');
    const span = label?.querySelector('span');
    const target = lever || span || label || cb;
    try { target.click(); } catch (e) {}
    if (Boolean(cb.checked) !== Boolean(desiredState)) {
      cb.checked = Boolean(desiredState);
      cb.dispatchEvent(new Event('change', { bubbles: true }));
      cb.dispatchEvent(new Event('input', { bubbles: true }));
      try {
        const $ = window.jQuery || window.$;
        if ($) $(cb).prop('checked', Boolean(desiredState)).trigger('change');
      } catch (e) {}
    }
    return Boolean(cb.checked) === Boolean(desiredState);
  }

  const items = checkboxes.map(getInfo);
  const resultado = {};

  for (const item of items) {
    if (item.tipo === 'nf') {
      const ok = toggle(item.cb, true);
      resultado.nf = { checked: item.cb.checked, ok };
    } else if (item.tipo === 'boleto') {
      const desired = !isAse;
      const ok = toggle(item.cb, desired);
      resultado.boleto = { checked: item.cb.checked, ok, desired };
    } else if (item.tipo === 'pix') {
      // Regra oficial: Pix SEMPRE marcado (no ASE, marcar Pix contorna erro de validação do MC1)
      const ok = toggle(item.cb, true);
      resultado.pix = { checked: item.cb.checked, ok, desired: true };
    }
  }

  return { ok: true, is_ase: isAse, resultado };
}"""

_JS_ABRIR_FILTRO_MC1 = r"""() => {
  const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
  const visible = el => {
    if (!el) return false;
    const st = getComputedStyle(el), r = el.getBoundingClientRect();
    return st.display !== 'none' && st.visibility !== 'hidden' &&
           Number(st.opacity || 1) > 0 && r.width > 0 && r.height > 0;
  };

  // 1. Verificar se o painel de filtro já está aberto
  for (const el of document.querySelectorAll('*')) {
    if (visible(el)) {
      const t = norm(el.textContent);
      if (t === 'tipo de rota' || t === 'nota emitida?' || t === 'tipo de nf') {
        return { ok: true, ja_aberto: true, aguardar_abertura: false };
      }
    }
  }

  // 2. Se não estiver aberto, clicar no botão de filtro (ícone filter_list, fundo verde-azulado #26a69a)
  let botaoFiltro = null;
  const cands = Array.from(document.querySelectorAll('button, a, .btn, [role="button"], div, span, i'));
  for (const c of cands) {
    if (!visible(c)) continue;
    const t = norm(c.textContent || c.innerText || '');
    const aria = norm(c.getAttribute('aria-label') || c.getAttribute('title') || c.getAttribute('data-tooltip') || '');
    
    if (t === 'filter_list' || aria.includes('filtro') || aria.includes('filtrar') || t.includes('filter_list')) {
      botaoFiltro = c.closest('button, a, .btn, [role="button"]') || c;
      break;
    }
    
    const bg = getComputedStyle(c).backgroundColor;
    const m = String(bg).match(/[\d.]+/g);
    if (m && m.length >= 3) {
      const [r, g, b] = m.slice(0, 3).map(Number);
      if (r < 70 && g > 130 && b > 120 && (c.tagName === 'BUTTON' || c.tagName === 'A' || c.classList.contains('btn'))) {
        botaoFiltro = c;
        break;
      }
    }
  }

  if (botaoFiltro) {
    try { botaoFiltro.click(); } catch(e) {}
    return { ok: true, ja_aberto: false, aguardar_abertura: true };
  }

  return { ok: false, motivo: 'Botão de filtro com ícone filter_list não encontrado' };
}"""

_JS_SELECIONAR_PREVENDA_E_FILTRAR = r"""() => {
  const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
  const visible = el => {
    if (!el) return false;
    const st = getComputedStyle(el), r = el.getBoundingClientRect();
    return st.display !== 'none' && st.visibility !== 'hidden' &&
           Number(st.opacity || 1) > 0 && r.width > 0 && r.height > 0;
  };

  // 1. Localizar o select ou controle correspondente a "Tipo de Rota"
  let selectEl = null;
  const selects = Array.from(document.querySelectorAll('select'));
  for (const s of selects) {
    const parentText = norm(s.parentElement ? s.parentElement.textContent : '');
    const grandParentText = norm(s.parentElement && s.parentElement.parentElement ? s.parentElement.parentElement.textContent : '');
    const label = norm(s.getAttribute('aria-label') || s.getAttribute('title') || s.name || s.id);
    if (parentText.includes('tipo de rota') || grandParentText.includes('tipo de rota') || label.includes('tipo de rota') || label.includes('tiporota')) {
      selectEl = s;
      break;
    }
  }

  // Fallback nos selects procurando se alguma opção se chama pre-venda
  if (!selectEl) {
    for (const s of selects) {
      for (const opt of s.options) {
        if (norm(opt.text).includes('pre-venda') || norm(opt.text).includes('prevenda')) {
          selectEl = s;
          break;
        }
      }
      if (selectEl) break;
    }
  }

  let selecionado = false;
  if (selectEl) {
    for (const opt of selectEl.options) {
      const t = norm(opt.text);
      const v = norm(opt.value);
      if (t.includes('pre-venda') || t.includes('prevenda') || v.includes('pre-venda') || v.includes('prevenda')) {
        selectEl.value = opt.value;
        opt.selected = true;
        selectEl.dispatchEvent(new Event('change', { bubbles: true }));
        selectEl.dispatchEvent(new Event('input', { bubbles: true }));
        selecionado = true;
        break;
      }
    }
    try {
      const $ = window.jQuery || window.$;
      if ($ && typeof $(selectEl).material_select === 'function') {
        $(selectEl).material_select();
      }
    } catch(e) {}
    try {
      if (window.M && window.M.FormSelect && typeof window.M.FormSelect.init === 'function') {
        window.M.FormSelect.init(selectEl);
      }
    } catch(e) {}
  }

  // Se for Materialize dropdown visual (select-wrapper)
  const containers = Array.from(document.querySelectorAll('div, td, tr'));
  for (const c of containers) {
    if (!visible(c)) continue;
    const txt = norm(c.textContent);
    if (txt.includes('tipo de rota')) {
      const inp = c.querySelector('input.select-dropdown, input[type="text"]');
      if (inp && visible(inp)) {
        try { inp.click(); } catch(e) {}
        const items = Array.from(document.querySelectorAll('.dropdown-content li, ul.select-dropdown li, li'));
        for (const it of items) {
          if (visible(it)) {
            const itTxt = norm(it.textContent);
            if (itTxt.includes('pre-venda') || itTxt.includes('prevenda')) {
              try { it.click(); } catch(e) {}
              selecionado = true;
              break;
            }
          }
        }
      }
      break;
    }
  }

  // 2. Clicar no botão FILTRAR
  let botaoFiltrar = null;
  const botoes = Array.from(document.querySelectorAll('button, a, input[type="button"], input[type="submit"], .btn'));
  for (const b of botoes) {
    if (!visible(b)) continue;
    const t = norm(b.textContent || b.value || b.getAttribute('title') || '');
    if (t.includes('filtrar') && !t.includes('sem')) {
      botaoFiltrar = b;
      break;
    }
  }

  if (botaoFiltrar) {
    try { botaoFiltrar.click(); } catch(e) {}
    return { ok: true, selecionado: selecionado, clicou_filtrar: true };
  }

  return { ok: selecionado, selecionado: selecionado, clicou_filtrar: false };
}"""




def detectar_navegador_padrao_windows() -> tuple[Optional[str], Optional[str], str]:
    """Obtém o executável registrado pelo Windows como padrão para links HTTPS.

    Retorna ("executable", caminho_exato, nome) apenas se for um navegador Chromium
    compatível reconhecido e existente no caminho registrado. Não substitui o
    padrão por Chrome/Edge instalados separadamente nem pelo Chromium do Playwright.
    """
    if os.name != "nt" or winreg is None:
        return None, None, ""

    prog_id = ""
    comando = ""
    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice",
        ) as chave:
            prog_id = str(winreg.QueryValueEx(chave, "ProgId")[0] or "").strip()
    except OSError:
        pass

    if not prog_id:
        return None, None, "Navegador HTTPS padrão não identificado"

    try:
        with winreg.OpenKey(
            winreg.HKEY_CLASSES_ROOT,
            prog_id + r"\shell\open\command",
        ) as chave:
            comando = str(winreg.QueryValueEx(chave, "")[0] or "").strip()
    except OSError:
        pass

    caminho_exe = ""
    if comando:
        correspondencia = re.match(r'^\s*"([^\"]+\.exe)"', comando, re.IGNORECASE)
        if not correspondencia:
            correspondencia = re.match(r"^\s*(.+?\.exe)(?:\s|$)", comando, re.IGNORECASE)
        if correspondencia:
            caminho_exe = os.path.expandvars(correspondencia.group(1).strip())

    if not caminho_exe or not Path(caminho_exe).is_file():
        return None, None, f"Padrão do Windows não resolvido ({prog_id})"

    nome_exe = Path(caminho_exe).name.casefold()
    nomes = {
        "msedge.exe": "Microsoft Edge (padrão do Windows)",
        "chrome.exe": "Google Chrome (padrão do Windows)",
        "brave.exe": "Brave (padrão do Windows)",
        "opera.exe": "Opera (padrão do Windows)",
        "launcher.exe": "Opera (padrão do Windows)",
        "vivaldi.exe": "Vivaldi (padrão do Windows)",
        "chromium.exe": "Chromium instalado (padrão do Windows)",
        "browser.exe": "Navegador baseado em Chromium (padrão do Windows)",
        "arc.exe": "Arc (padrão do Windows)",
        "thorium.exe": "Thorium (padrão do Windows)",
        "slimjet.exe": "Slimjet (padrão do Windows)",
        "iron.exe": "SRWare Iron (padrão do Windows)",
        "dragon.exe": "Comodo Dragon (padrão do Windows)",
        "maxthon.exe": "Maxthon (padrão do Windows)",
    }
    nome = nomes.get(nome_exe)
    if not nome:
        return None, None, f"Navegador padrão não compatível ({Path(caminho_exe).name}; {prog_id})"

    return "executable", str(Path(caminho_exe).resolve()), nome

def caminho_perfil_persistente_navegador(caminho_executavel: str) -> Path:
    """Retorna um perfil persistente EXCLUSIVO da automação, não o perfil pessoal ativo.

    O diretório fica no perfil atual do Windows para sobreviver a atualizações do EXE.
    O nome do navegador separa Chrome, Edge e outros navegadores baseados em Chromium.
    """
    raiz_local = os.getenv("LOCALAPPDATA")
    if raiz_local:
        raiz = Path(raiz_local)
    else:
        raiz = Path.home() / "AppData" / "Local"
    nome_browser = re.sub(r"[^a-z0-9_-]+", "_", Path(caminho_executavel).stem.casefold()).strip("_") or "navegador"
    return raiz / "AutomacaoMC1_RPA" / "PerfisNavegador" / nome_browser


def abrir_preferencias_impressora_windows(nome_impressora: str = "") -> None:
    """Abre as preferências da impressora padrão do Windows, sem permitir selecionar outra."""
    nome = obter_impressora_padrao_windows()
    if not nome:
        raise AutomacaoErro("O Windows não tem uma impressora padrão definida.")
    if os.name != "nt":
        raise AutomacaoErro("As preferências nativas de impressão estão disponíveis somente no Windows.")
    try:
        subprocess.Popen(
            ["rundll32.exe", "printui.dll,PrintUIEntry", "/e", "/n", nome],
            close_fds=True,
        )
    except Exception as exc:
        raise AutomacaoErro(
            f"Não foi possível abrir as preferências da impressora padrão '{nome}': {exc}"
        ) from exc


_RE_ROTA_PDF = re.compile(r"DownloadPdf|/Download/|\.pdf(\?|$)", re.IGNORECASE)
_RE_BOTAO_GERAR = re.compile(r"gerar", re.IGNORECASE)


class SiteController:
    def __init__(
        self,
        log: LogFn,
        stop_event: Optional[threading.Event] = None,
        impressora_notas: str = "",
        vdesktop: Optional[VirtualDesktopController] = None,
        data_entrega: Optional[date] = None,
        navegador_mc1: str = "auto",
        modo_escala: str = "tamanho_real",
    ):
        self.log = log
        self.stop_event = stop_event
        self.impressora_notas = str(impressora_notas or "").strip()
        self.vdesktop = vdesktop
        # Data escolhida no painel. O padrão é amanhã somente quando nenhuma data foi passada.
        self.data_entrega = data_entrega or (date.today() + timedelta(days=1))
        self.navegador_mc1 = str(navegador_mc1 or "auto").strip()
        self.modo_escala = str(modo_escala or "tamanho_real").strip()
        self.playwright = None
        self.browser = None
        self.context = None
        self.page = None
        # launch_persistent_context fecha o navegador junto com o contexto.
        self._contexto_persistente_browser = False
        # V6: marca que o PDF das notas já foi enviado à impressora, para nunca repetir a
        # impressão (duplicar 13 notas/boletos) caso algo falhe depois disso.
        self.impressao_iniciada = False
        # V8: PDFs capturados direto da resposta do navegador (o MC1 só entrega o arquivo
        # uma vez; baixar de novo pela URL devolve HTTP 404).
        self._capturar_ativo = False
        self._pdfs_capturados: list = []
        self._hashes_pdf: set = set()
        # V9: quantos PDFs DIFERENTES (por endereço) o navegador recebeu desde o GERAR.
        self._urls_pdf: set = set()
        self._respostas_pdf = 0
        self._falhas_captura_rede = 0
        self._ultima_pesquisa_termo: Optional[str] = None
        # As opções NF/Pix/Boleto são configuradas dinamicamente conforme o canal do veículo (ASE vs PADRÃO).
        self._pdf_opcoes_configuradas = False
        self._pdf_modo_configurado: Optional[str] = None
        self._paginas_com_handler_dialogo: set[int] = set()
        self._trad_filtro_configurado: bool = False
        limpar_pdfs_temporarios_antigos(24.0, self.log)

    def _esperar_retentativa_browser(self, segundos: float = BROWSER_RETRY_DELAY_SECONDS) -> None:
        """Espera em pequenos intervalos, respeitando o botão Parar."""
        limite = time.monotonic() + max(0.0, float(segundos))
        while time.monotonic() < limite:
            verificar_continuacao(self.stop_event)
            time.sleep(min(0.2, max(0.0, limite - time.monotonic())))

    def _fechar_sessao_browser(self) -> None:
        """Fecha os objetos Playwright; em contexto persistente isso também fecha o navegador."""
        era_persistente = self._contexto_persistente_browser
        contexto_fechado = False
        try:
            if self.context is not None:
                self.context.close()
                contexto_fechado = True
        except Exception:
            pass
        self.context = None
        # launch_persistent_context administra o ciclo de vida do browser.
        # Só chamamos browser.close separadamente se o contexto não fechou o browser.
        if self.browser is not None and (not era_persistente or not contexto_fechado):
            try:
                self.browser.close()
            except Exception:
                pass
        self.browser = None
        self.page = None
        self._contexto_persistente_browser = False

    def _criar_sessao_navegador_padrao(self) -> str:
        """Abre o executável padrão do Windows com um perfil persistente dedicado à automação.

        A sessão do MC1, cookies e armazenamento web ficam guardados entre execuções.
        Por segurança/compatibilidade, não tenta reutilizar diretamente o perfil pessoal
        padrão que o usuário já utiliza em outras janelas do Chrome/Edge.
        """
        if self.playwright is None:
            raise AutomacaoErro("Playwright não foi inicializado.")

        tipo, valor, nome = detectar_navegador_padrao_windows()
        if not tipo or not valor:
            detalhe = nome or "não identificado"
            raise AutomacaoErro(
                "Não consegui identificar um navegador padrão compatível com esta automação "
                f"(Windows identificou: {detalhe}). Para controlar o MC1, esta versão exige "
                "um navegador Chromium compatível definido como padrão do Windows, como "
                "Microsoft Edge ou Google Chrome. Não vou abrir um navegador alternativo nem "
                "o Chromium embutido no pacote."
            )

        if tipo != "executable":
            raise AutomacaoErro(
                f"Tipo de navegador padrão não suportado pela automação: {tipo!r}."
            )

        caminho = Path(valor)
        if not caminho.is_file():
            raise AutomacaoErro(
                f"O navegador padrão do Windows não foi encontrado no caminho registrado: {caminho}"
            )

        perfil = caminho_perfil_persistente_navegador(str(caminho))
        try:
            perfil.mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            raise AutomacaoErro(
                f"Não foi possível criar o perfil persistente da automação em '{perfil}': {exc}"
            ) from exc

        self.log(
            f"🌐 Navegador padrão do Windows: {nome}. Abrindo perfil persistente exclusivo da automação "
            f"em '{perfil}'. Cookies e sessão do MC1 desse perfil serão mantidos entre execuções."
        )
        self.log(
            "ℹ️ Esse perfil é separado do seu perfil pessoal atual do navegador. "
            "Na primeira utilização, entre no MC1 normalmente; depois a sessão poderá ser reaproveitada "
            "enquanto o portal mantiver o login válido."
        )

        try:
            # Um persistent context grava cookies/local storage e preferências específicas deste
            # perfil, em vez de descartar os dados com browser.new_context() a cada execução.
            args_otimizados = [
                "--new-window",
                "--disable-background-timer-throttling",
                "--disable-backgrounding-occluded-windows",
                "--disable-renderer-backgrounding",
                "--mute-audio",
            ]
            self.context = self.playwright.chromium.launch_persistent_context(
                user_data_dir=str(perfil),
                executable_path=str(caminho),
                headless=False,
                ignore_https_errors=True,
                args=args_otimizados,
                timeout=BROWSER_LAUNCH_TIMEOUT_MS,
            )
        except Exception as exc:
            raise AutomacaoErro(
                "Não foi possível abrir o navegador com o perfil persistente da automação. "
                "Feche eventuais janelas que estejam usando o perfil dedicado da Automação MC1 RPA "
                "e tente novamente. O perfil pessoal normal não será aberto nem alterado. "
                f"Detalhe: {exc}"
            ) from exc

        self._contexto_persistente_browser = True
        try:
            self.browser = self.context.browser
        except Exception:
            self.browser = None

        # Trata os alertas JavaScript em todas as páginas persistidas ou criadas nesse contexto.
        self.context.on("page", self._registrar_handler_dialogo_mc1)
        paginas_existentes = list(self.context.pages)
        for pagina_existente in paginas_existentes:
            self._registrar_handler_dialogo_mc1(pagina_existente)

        # Captura os PDFs do MC1 sem obrigar a automação a baixar novamente a mesma URL.
        try:
            self.context.route(
                _RE_ROTA_PDF,
                self._rota_pdf,
            )
        except Exception as exc_rota:
            self.log(f"⚠️ MC1: não foi possível preparar a captura do PDF ({exc_rota}).")

        paginas_abertas = [p for p in paginas_existentes if not p.is_closed()]
        self.page = paginas_abertas[-1] if paginas_abertas else self.context.new_page()
        self._registrar_handler_dialogo_mc1(self.page)
        self.page.set_default_timeout(TIMEOUT_PLAYWRIGHT)
        self.log(
            f"✅ Navegador pronto: {nome}. A automação usará o navegador padrão do Windows "
            "com perfil persistente dedicado; não será iniciado navegador embutido ou alternativo."
        )
        return nome

    def _abrir_sessao_navegador_padrao_com_retentativas(self) -> str:
        """Tenta abrir o navegador padrão até três vezes, aguardando cinco segundos entre tentativas."""
        ultimo_erro = None
        for tentativa in range(1, BROWSER_START_RETRIES + 1):
            verificar_continuacao(self.stop_event)
            self._fechar_sessao_browser()
            try:
                nome = self._criar_sessao_navegador_padrao()
                if self.vdesktop is not None:
                    movidas = self.vdesktop.move_new_browser_windows(retries=12, delay=0.25)
                    if movidas == 0:
                        self.log(
                            "⚠️ Área virtual: a janela do navegador não foi detectada ainda; "
                            "o fluxo continuará tentando localizá-la após a navegação."
                        )
                return nome
            except Exception as exc:
                ultimo_erro = exc
                self._fechar_sessao_browser()
                if tentativa >= BROWSER_START_RETRIES:
                    break
                self.log(
                    f"⚠️ Não consegui iniciar o navegador padrão do Windows "
                    f"(tentativa {tentativa}/{BROWSER_START_RETRIES}): {exc}. "
                    f"Aguardando {BROWSER_RETRY_DELAY_SECONDS:.0f}s antes de tentar novamente..."
                )
                self._esperar_retentativa_browser()
        raise AutomacaoErro(
            f"Não foi possível iniciar o navegador padrão do Windows após "
            f"{BROWSER_START_RETRIES} tentativas. Último erro: {ultimo_erro}"
        ) from ultimo_erro

    def _browser_conectado(self) -> bool:
        if self.browser is not None:
            try:
                if self.browser.is_connected():
                    return True
            except Exception:
                pass
        if self.context is not None:
            try:
                return not self.context.is_closed()
            except Exception:
                return bool(self._contexto_persistente_browser)
        return False

    def _reconectar_navegador_padrao(self, esperar: bool = True) -> None:
        """Reabre somente o padrão do Windows depois de uma desconexão/crash."""
        self.log("♻️ MC1: o navegador fechou ou deixou de responder; vou reconstruir a sessão usando o padrão do Windows.")
        self._fechar_sessao_browser()
        if esperar:
            self.log(f"⏳ MC1: aguardando {BROWSER_RETRY_DELAY_SECONDS:.0f}s antes de reabrir o navegador...")
            self._esperar_retentativa_browser()
        self._abrir_sessao_navegador_padrao_com_retentativas()

    def _navegar_com_retentativas(
        self,
        pagina,
        url: str,
        wait_until: str = "domcontentloaded",
        timeout: int = BROWSER_NAV_TIMEOUT_MS,
        tentativas: int = BROWSER_NAV_RETRIES,
    ):
        """Navega com tentativas limitadas; reconecta ao navegador padrão se ele cair.

        Esta rotina só repete navegação GET. Não é usada para repetir operações que
        possam imprimir ou gerar notas, evitando duplicidade por repetição automática.
        """
        pagina_atual = pagina
        ultimo_erro = None
        for tentativa in range(1, tentativas + 1):
            verificar_continuacao(self.stop_event)
            if not self._browser_conectado() or self.context is None:
                self._reconectar_navegador_padrao(esperar=True)
                pagina_atual = self.page
            else:
                try:
                    fechada = pagina_atual is None or pagina_atual.is_closed()
                except Exception:
                    fechada = True
                if fechada:
                    pagina_atual = self.context.new_page()
                    pagina_atual.set_default_timeout(TIMEOUT_PLAYWRIGHT)
                    self.page = pagina_atual

            try:
                pagina_atual.goto(url, wait_until=wait_until, timeout=timeout)
                self.page = pagina_atual
                return pagina_atual
            except AutomacaoErro:
                raise
            except Exception as exc:
                ultimo_erro = exc
                if tentativa < tentativas:
                    self.log(
                        f"⚠️ MC1: o navegador não carregou a página "
                        f"(tentativa {tentativa}/{tentativas}): {exc}. "
                        f"Aguardando {BROWSER_RETRY_DELAY_SECONDS:.0f}s para tentar novamente..."
                    )
                    self._esperar_retentativa_browser()
                    if not self._browser_conectado():
                        pagina_atual = None
                else:
                    break

        # Se o browser continuou conectado mas a página permaneceu travada, reabre o
        # browser padrão e faz uma última navegação. Nenhuma ação de impressão é repetida.
        self.log(
            f"⚠️ MC1: a página não carregou após {tentativas} tentativa(s). "
            "Vou reiniciar o navegador padrão e tentar mais uma vez."
        )
        self._reconectar_navegador_padrao(esperar=True)
        try:
            self.page.goto(url, wait_until=wait_until, timeout=timeout)
            return self.page
        except Exception as exc_final:
            raise AutomacaoErro(
                f"Não foi possível carregar '{url}' mesmo após as tentativas de recuperação. "
                f"Último erro: {exc_final or ultimo_erro}"
            ) from exc_final

    def iniciar(self) -> None:
        try:
            if self.vdesktop is not None:
                self.vdesktop.register_current_windows()
            # Valida antes de iniciar as tentativas. Não há fallback para outro navegador.
            tipo, valor, nome = detectar_navegador_padrao_windows()
            if not tipo or not valor:
                raise AutomacaoErro(
                    "O navegador padrão do Windows não foi identificado ou não é compatível com "
                    "esta automação. Defina um navegador Chromium compatível (por exemplo, Edge "
                    "ou Chrome) como padrão do Windows. Nenhum navegador alternativo será aberto."
                )
            self.playwright = sync_playwright().start()
            self._abrir_sessao_navegador_padrao_com_retentativas()
            self.log("✅ Navegador do MC1 pronto. O navegador padrão do Windows será usado exclusivamente.")
        except Exception as exc:
            self._fechar_sessao_browser()
            try:
                if self.playwright is not None:
                    self.playwright.stop()
            except Exception:
                pass
            self.playwright = None
            if isinstance(exc, AutomacaoErro):
                raise
            raise AutomacaoErro(
                "Não foi possível abrir o navegador padrão do Windows. "
                "Confirme que ele está instalado e definido como padrão para links HTTPS. "
                f"Detalhe: {exc}"
            ) from exc

    def _registrar_handler_dialogo_mc1(self, pagina) -> None:
        """Registra somente uma vez o tratamento de alertas do MC1 em cada página."""
        try:
            chave = id(pagina)
            if chave in self._paginas_com_handler_dialogo:
                return
            self._paginas_com_handler_dialogo.add(chave)
            pagina.on("dialog", self._tratar_dialogo_mc1)
        except Exception as exc:
            self.log(f"⚠️ MC1: não foi possível registrar o tratamento da mensagem OK: {exc}")

    def _tratar_dialogo_mc1(self, dialog) -> None:
        """Fecha alert/confirm JavaScript do MC1 com OK; prompts são cancelados por segurança."""
        try:
            tipo = str(getattr(dialog, "type", "") or "").lower()
            mensagem = str(getattr(dialog, "message", "") or "").strip()
            if tipo in {"alert", "confirm"}:
                self.log(
                    f"🔔 MC1: mensagem do sistema detectada ({tipo}): "
                    f"{mensagem[:180] or '(sem texto)'}. Confirmando OK..."
                )
                dialog.accept()
                self.log("✅ MC1: mensagem confirmada com OK; o fluxo pode continuar.")
            else:
                self.log(
                    f"⚠️ MC1: diálogo do tipo '{tipo}' não é um aviso OK; cancelando por segurança."
                )
                dialog.dismiss()
        except Exception as exc:
            self.log(f"⚠️ MC1: não consegui fechar o diálogo do sistema: {exc}")

    def _fechar_mensagem_ok_mc1(self, timeout: float = 1.5) -> bool:
        """Ao retornar do Excel, fecha uma mensagem HTML/alerta visível com botão OK, se existir."""
        if self.page is None or self.page.is_closed():
            return False

        # Os avisos do MC1 podem estar na página principal ou dentro do iframe do formulário.
        escopos = [("página", self.page)]
        try:
            escopos.append(("formulário MC1", self.frame_principal()))
        except Exception:
            pass

        seletores_modal = (
            '[role="alertdialog"]',
            '[role="dialog"]',
            '.swal2-container:visible',
            '.swal-modal:visible',
            '.sweet-alert:visible',
            '[aria-modal="true"]',
            '.modal.show',
            '.modal.open',
            '.modal.in',
            '.modal.fade.in',
            '.modal:visible',
            '.modal',
            '.bootbox.modal',
            '.bootbox',
            '.ui-dialog:visible',
        )
        fim = time.monotonic() + max(0.0, timeout)
        while time.monotonic() <= fim:
            for nome_escopo, escopo in escopos:
                for seletor in seletores_modal:
                    try:
                        modais = escopo.locator(seletor)
                        total = min(modais.count(), 8)
                    except Exception:
                        continue
                    for i in range(total):
                        modal = modais.nth(i)
                        try:
                            if not modal.is_visible():
                                continue
                            botoes = modal.locator('button, [role="button"], input[type="button"], a')
                            for j in range(min(botoes.count(), 20)):
                                botao = botoes.nth(j)
                                try:
                                    if not botao.is_visible():
                                        continue
                                    texto = (botao.inner_text(timeout=250) or "").strip()
                                except Exception:
                                    texto = ""
                                try:
                                    aria = (botao.get_attribute("aria-label") or "").strip()
                                    valor = (botao.get_attribute("value") or "").strip()
                                except Exception:
                                    aria = valor = ""
                                rotulo = re.sub(r"\s+", " ", texto or aria or valor).upper().strip(" !.:\t\r\n")
                                if rotulo in {"OK", "ACEITAR"}:
                                    try:
                                        botao.click(timeout=1500)
                                    except Exception:
                                        botao.click(force=True, timeout=1500)
                                    self.log(
                                        f"✅ MC1: aviso de confirmação fechado clicando em '{rotulo}' "
                                        f"no {nome_escopo}; liberando a pesquisa do próximo veículo."
                                    )
                                    try:
                                        self.page.wait_for_timeout(250)
                                    except Exception:
                                        pass
                                    return True
                        except Exception:
                            continue
            if self.page.is_closed():
                return False
            try:
                self.page.wait_for_timeout(150)
            except Exception:
                time.sleep(0.15)
        return False

    def preparar_foco(self, pagina=None) -> None:
        """Somente traz a página à frente quando o modo em segundo plano está desligado."""
        if pagina is None:
            pagina = self.page
        if pagina is None:
            return
        if self.vdesktop is None or not self.vdesktop.enabled:
            try:
                pagina.bring_to_front()
            except Exception:
                pass

    def fazer_login(self, usuario: str, senha: str, dominio: str) -> None:
        if self.page is None:
            raise AutomacaoErro("Página do site não foi criada.")

        verificar_continuacao(self.stop_event)
        self.log("🔐 Fazendo login no sistema...")

        # Os locators são recriados a cada tentativa porque uma recuperação pode abrir
        # uma nova página/contexto quando o navegador deixa de responder.
        campo_usuario = campo_senha = campo_dominio = frame_ja_logado = None

        # V7: abre a tela de login e decide o que fazer conforme o que aparece:
        #   - campo Usuário visível      -> faz o login normal;
        #   - formulário (iframe) pronto -> a sessão já estava ativa, não precisa logar;
        #   - nenhum dos dois em 20s     -> estado estranho: limpa os cookies (força a
        #                                   tela de login) e tenta mais uma vez do zero.
        url_destino = URL_SISTEMA or str(carregar_config_automacao().get("url_sistema") or "").strip()
        if not url_destino:
            raise AutomacaoErro(
                "URL do portal MC1 não configurada. Defina 'url_sistema' em config_automacao.json ou a variável de ambiente MC1_URL."
            )

        pronto_para_logar = False
        for tentativa in (1, 2):
            self.page = self._navegar_com_retentativas(
                self.page, url_destino, wait_until="domcontentloaded",
                timeout=BROWSER_NAV_TIMEOUT_MS, tentativas=BROWSER_NAV_RETRIES,
            )
            campo_usuario = self.page.get_by_role("textbox", name="Usuário")
            campo_senha = self.page.get_by_role("textbox", name="Senha")
            campo_dominio = self.page.get_by_role("textbox", name="Domínio")
            frame_ja_logado = self.page.locator('iframe[name="externalFormFrame"]')

            fim_espera = time.time() + 20
            ja_logado = False
            while time.time() < fim_espera:
                verificar_continuacao(self.stop_event)
                try:
                    if campo_usuario.is_visible():
                        pronto_para_logar = True
                        break
                    if frame_ja_logado.count() > 0:
                        ja_logado = True
                        break
                except Exception:
                    pass
                self._pausa(300)

            if ja_logado:
                self.log("✅ Sessão do MC1 já estava ativa; login não foi necessário.")
                return
            if pronto_para_logar:
                break

            if tentativa == 1:
                try:
                    url_atual = self.page.url
                except Exception:
                    url_atual = "?"
                self.log(
                    "⚠️ MC1: nem a tela de login nem o formulário apareceram "
                    f"(endereço atual: {url_atual[:90]}). Vou aguardar e reiniciar o navegador padrão..."
                )
                # A navegação pode ter terminado, mas o processo/renderizador pode estar travado.
                # Reiniciamos somente a sessão de navegador e voltamos ao endereço de login.
                try:
                    self._reconectar_navegador_padrao(esperar=True)
                except Exception as exc_reconexao:
                    self.log(f"⚠️ MC1: a reconexão inicial falhou; a próxima tentativa tentará recuperar novamente: {exc_reconexao}")

        if not pronto_para_logar:
            raise AutomacaoErro(
                "A tela de login do MC1 não apareceu, mesmo depois de limpar a sessão."
            )

        campo_usuario.fill(usuario)
        campo_senha.fill(senha)
        campo_dominio.fill(dominio)

        self.page.get_by_role("button", name="Entrar").click()

        frame = self.page.locator('iframe[name="externalFormFrame"]')
        try:
            frame.wait_for(state="attached", timeout=30_000)
        except PlaywrightTimeoutError as exc:
            # Uma única recuperação completa do login, sem repetição infinita.
            if getattr(self, "_login_recovery_active", False):
                raise AutomacaoErro(
                    "O MC1 não carregou o formulário de login mesmo após reiniciar o navegador padrão."
                ) from exc
            self.log(
                "⚠️ MC1: o login foi enviado, mas o formulário não apareceu em 30s. "
                f"Aguardando {BROWSER_RETRY_DELAY_SECONDS:.0f}s e tentando recuperar uma vez..."
            )
            self._login_recovery_active = True
            try:
                self._reconectar_navegador_padrao(esperar=True)
                self.fazer_login(usuario, senha, dominio)
                return
            except Exception as exc_recuperacao:
                raise AutomacaoErro(
                    "Não foi possível concluir o login do MC1 depois de reiniciar o navegador padrão. "
                    f"Detalhe: {exc_recuperacao}"
                ) from exc_recuperacao
            finally:
                self._login_recovery_active = False

        self.log("✅ Login realizado.")

    def frame_principal(self):
        if self.page is None:
            raise AutomacaoErro("Página não disponível.")
        return self.page.frame_locator('iframe[name="externalFormFrame"]')

    def frame_obj(self):
        """Retorna o Frame real para operações JavaScript que o FrameLocator não expõe."""
        if self.page is None:
            raise AutomacaoErro("Página não disponível.")

        frame = self.page.frame(name="externalFormFrame")
        if frame is None:
            raise AutomacaoErro("Iframe 'externalFormFrame' não está disponível.")
        return frame

    def configurar_data_entrega(self) -> None:
        """Aplica no MC1 a data escolhida no painel inicial."""
        frame_locator = self.frame_principal()
        frame_locator.get_by_text("Data de Entrega", exact=True).click()

        data_escolhida = self.data_entrega
        ano, mes, dia = data_escolhida.year, data_escolhida.month, data_escolhida.day

        frame = self.frame_obj()

        resultado = frame.evaluate(
            """([ano, mes, dia]) => {
                const input = document.querySelector('#dateDistribution');
                if (!input) return {ok:false, motivo:'input #dateDistribution não encontrado'};

                const jq = window.jQuery || window.$;
                if (jq && jq.fn && jq.fn.pickadate) {
                    try {
                        const picker = jq(input).pickadate('picker');
                        if (picker) {
                            picker.set('select', [ano, mes - 1, dia]);
                            const ev = new Event('change', {bubbles:true});
                            input.dispatchEvent(ev);
                            return {ok:true, metodo:'pickadate', valor:input.value};
                        }
                    } catch (e) {}
                }

                // Fallback para quando o plugin não estiver disponível.
                const data = String(dia).padStart(2,'0') + '/' + String(mes).padStart(2,'0') + '/' + ano;
                try {
                    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
                    setter.call(input, data);
                } catch (e) {
                    input.value = data;
                }
                input.dispatchEvent(new Event('input', {bubbles:true}));
                input.dispatchEvent(new Event('change', {bubbles:true}));
                return {ok:true, metodo:'input', valor:input.value};
            }
            """,
            [ano, mes, dia],
        )

        if not resultado.get("ok"):
            raise AutomacaoErro(
                f"Não foi possível localizar o campo da Data de Entrega: {resultado.get('motivo')}"
            )

        valor = resultado.get("valor") or ""
        # Confirma visualmente o valor. Caso o site use outro formato, a data foi alterada
        # pelo datepicker e o valor será aceito pelo controle.
        self.log(
            f"📅 MC1: Data de Entrega configurada para {dia:02d}/{mes:02d}/{ano}. "
            f"Valor no campo: {valor}"
        )

        try:
            frame_locator.get_by_role("button", name="fechar").click()
        except Exception:
            # O datepicker pode fechar sozinho depois do set().
            pass

    def selecionar_auto_servico(self) -> None:
        frame = self.frame_principal()
        link = frame.get_by_role("link", name="Auto Serviço")
        link.first.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)
        link.first.click()

    def preparar_pagina(self) -> None:
        """Configuração inicial que o fluxo original fazia antes das pesquisas."""
        verificar_continuacao(self.stop_event)
        frame = self.frame_principal()

        unidade_cd = str(carregar_config_automacao().get("unidade_mc1") or UNIDADE_MC1_PADRAO).strip()
        if not unidade_cd:
            raise AutomacaoErro(
                "Centro de Distribuição MC1 não configurado. Defina 'unidade_mc1' em config_automacao.json ou MC1_UNIDADE."
            )

        frame.get_by_role("heading", name="Centro de Distribuição").click()
        frame.get_by_role("textbox").first.click()
        frame.locator("span").filter(has_text=unidade_cd).first.click()

        # A data é escolhida no calendário do painel inicial; nenhuma data é forçada aqui.
        self.configurar_data_entrega()
        self._trad_filtro_configurado = False

        frame.get_by_role("heading", name="Canal").click()
        self.selecionar_auto_servico()

        frame.get_by_role("textbox", name="Pesquisar").wait_for(
            state="visible", timeout=TIMEOUT_PLAYWRIGHT
        )

        # Cada vez que uma nova página/aba do MC1 é preparada, depois de selecionar
        # Auto Serviço, deixamos este ícone AZUL antes de qualquer pesquisa de placa.
        # A data selecionada no painel também é aplicada aqui, inclusive na recuperação.
        self.log("🔧 MC1: Auto Serviço selecionado; ativando o ícone de lista para esta abertura...")
        self._ativar_icone_selecao_lista()
        self.log("✅ MC1: Auto Serviço selecionado e ícone de lista AZUL confirmado nesta página.")
        self.log(
            f"✅ Filtros iniciais do MC1 preparados; data = {self.data_entrega.strftime('%d/%m/%Y')} "
            "e canal = Auto Serviço."
        )

    def _contar_resultados_pesquisa(self) -> dict[str, Any]:
        """Lê a tabela atual do MC1 para confirmar que a pesquisa realmente carregou resultados."""
        try:
            frame = self.frame_obj()
            return frame.evaluate(
                """() => {
                    const linhas = [...document.querySelectorAll('tbody tr')].filter(tr => {
                        const style = getComputedStyle(tr);
                        const texto = (tr.innerText || '').trim();
                        return style.display !== 'none' && style.visibility !== 'hidden' && texto.length > 0;
                    });
                    const comCheckbox = linhas.filter(tr => !!tr.querySelector('input[type="checkbox"]')).length;
                    const textos = [...linhas.slice(0, 8), ...linhas.slice(-4)].map(tr => (tr.innerText || '').replace(/\\s+/g, ' ').trim());
                    const body = (document.body?.innerText || '').replace(/\\s+/g, ' ').trim();
                    return {
                        linhas: linhas.length,
                        comCheckbox,
                        textos,
                        nenhum: /nenhum dado|no data|sem dados|nenhum registro|no records/i.test(body)
                    };
                }"""
            )
        except Exception as exc:
            return {"linhas": 0, "comCheckbox": 0, "textos": [], "nenhum": False, "erro": str(exc)}

    def _aguardar_resultados_pesquisa(
        self,
        termo: str,
        estado_anterior: Optional[dict[str, Any]] = None,
        timeout: float = TIMEOUT_RESULTADO_PESQUISA,
    ) -> int:
        """Espera a tabela atualizar para a nova placa antes de permitir a seleção/PDF."""
        def assinatura(info: dict[str, Any]) -> tuple[Any, ...]:
            return (
                int(info.get("linhas") or 0),
                int(info.get("comCheckbox") or 0),
                tuple(info.get("textos") or []),
                bool(info.get("nenhum")),
            )

        antes = assinatura(estado_anterior or {})
        mesma_pesquisa = normalizar(self._ultima_pesquisa_termo or "") == normalizar(termo)
        inicio = time.monotonic()
        ultimo_log = 0.0
        ultima_assinatura = None
        leituras_estaveis = 0
        tabela_mudou = False
        ultima_info: dict[str, Any] = {}
        espera_minima = 1.5

        while time.monotonic() - inicio < timeout:
            verificar_continuacao(self.stop_event)
            info = self._contar_resultados_pesquisa()
            ultima_info = info
            linhas = int(info.get("linhas") or 0)
            com_checkbox = int(info.get("comCheckbox") or 0)
            atual = assinatura(info)

            if atual != antes:
                tabela_mudou = True

            if atual == ultima_assinatura:
                leituras_estaveis += 1
            else:
                ultima_assinatura = atual
                leituras_estaveis = 0

            decorridos = time.monotonic() - inicio
            if info.get("nenhum") and decorridos >= espera_minima:
                raise SemNotasMC1(
                    f"MC1: a pesquisa da PLACA '{termo}' terminou sem registros. O PDF não será gerado."
                )

            if linhas > 0 and decorridos >= espera_minima and leituras_estaveis >= 2:
                if tabela_mudou or mesma_pesquisa:
                    self._ultima_pesquisa_termo = normalizar(termo)
                    self.log(
                        f"✅ MC1: pesquisa da PLACA '{termo}' estabilizada — {linhas} linha(s) encontrada(s), "
                        f"{com_checkbox} com seleção disponível; tabela {'atualizada' if tabela_mudou else 'reutilizada para a mesma placa'}.")
                    return linhas

            if decorridos - ultimo_log >= 3.0:
                ultimo_log = decorridos
                self.log(
                    f"⏳ MC1: aguardando atualização/estabilização dos resultados da PLACA '{termo}' "
                    f"({decorridos:.1f}s/{timeout:.0f}s)..."
                )
            self._pausa(300)

        info = ultima_info or self._contar_resultados_pesquisa()
        if int(info.get("linhas") or 0) > 0 and not tabela_mudou and not mesma_pesquisa:
            raise AutomacaoErro(
                f"MC1: depois de pesquisar a PLACA '{termo}', a tabela não mudou em relação ao veículo anterior. "
                "Bloqueei a seleção/PDF para não gerar documentos da placa errada."
            )
        if info.get("nenhum"):
            raise SemNotasMC1(
                f"MC1: a pesquisa da PLACA '{termo}' terminou sem registros. O PDF não será gerado."
            )
        raise AutomacaoErro(
            f"MC1: os resultados da PLACA '{termo}' não estabilizaram/atualizaram dentro de {timeout:.0f}s. "
            "O PDF não será gerado para evitar reutilizar resultados antigos."
        )

    def _configurar_filtro_trad_prevenda(self) -> None:
        """Configura 'Tipo de Rota' = 'Pre-venda' no primeiro veículo TRAD da sessão."""
        self.log("🚚 MC1 (Canal TRAD): primeiro veículo da sessão. Abrindo filtro para selecionar 'Tipo de Rota' = 'Pre-venda'...")
        try:
            frame = self.frame_obj()
            res_abertura = frame.evaluate(_JS_ABRIR_FILTRO_MC1)
            if res_abertura and res_abertura.get("aguardar_abertura"):
                self.page.wait_for_timeout(800)

            res_filtro = frame.evaluate(_JS_SELECIONAR_PREVENDA_E_FILTRAR)
            self.log(f"🚚 MC1 (Canal TRAD): configuração do filtro concluída (resultado: {res_filtro}).")
            self.page.wait_for_timeout(1000)
        except Exception as exc:
            self.log(f"⚠️ MC1: tentativa de configurar filtro Pre-venda via JS falhou: {exc}. Aplicando fallback...")
            try:
                frame_loc = self.frame_principal()
                btn_filtro = frame_loc.locator("button:has(.material-icons:has-text('filter_list')), a:has(.material-icons:has-text('filter_list'))").first
                if btn_filtro.is_visible():
                    btn_filtro.click()
                    self.page.wait_for_timeout(600)

                try:
                    frame_loc.get_by_text("Tipo de Rota").first.click()
                    frame_loc.get_by_text("Pre-venda", exact=False).first.click()
                except Exception:
                    pass

                btn_exec_filtro = frame_loc.get_by_role("button", name=re.compile(r"filtrar", re.I)).first
                if btn_exec_filtro.is_visible():
                    btn_exec_filtro.click()
                    self.page.wait_for_timeout(1000)
            except Exception as fb_exc:
                self.log(f"⚠️ MC1: fallback de filtro Pre-venda: {fb_exc}")

    def _ativar_icone_selecao_lista(self) -> None:
        """Deixa AZUL o botão de lista à esquerda da lupa, após selecionar Auto Serviço.

        A tentativa anterior procurava ícones por palavras em toda a tela do iframe e podia
        identificar o controle errado ou classificar o botão sem clicar. Aqui usamos o campo
        Pesquisar como âncora: o botão procurado está na mesma linha, imediatamente à esquerda
        do botão da lupa. Preferimos o ícone de lista dentro dessa região; se o texto do ícone
        não estiver exposto no DOM, usamos a posição adjacente à lupa.

        O clique é feito por Playwright Locator.click() (mouse real via navegador), não por
        HTMLElement.click(). Depois aguardamos 1 segundo e só seguimos se a cor estiver azul.
        """
        frame_loc = self.frame_principal()
        campo_pesquisar = frame_loc.get_by_role("textbox", name="Pesquisar")
        campo_pesquisar.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)
        # Marcador temporário inequívoco: o JavaScript usa ESTE input como referência espacial.
        campo_pesquisar.evaluate(
            "el => el.setAttribute('data-rpa-search-anchor', 'v1012')"
        )
        frame = self.frame_obj()

        js_descobrir = r"""
        () => {
          const norm = s => String(s || '').replace(/\s+/g, ' ').trim().toLowerCase();
          const visible = el => {
            if (!el) return false;
            const st = getComputedStyle(el), r = el.getBoundingClientRect();
            return st.display !== 'none' && st.visibility !== 'hidden' &&
                   Number(st.opacity || 1) > 0 && r.width >= 20 && r.height >= 18;
          };
          const boxOf = el => {
            const r = el.getBoundingClientRect();
            return {left:r.left, right:r.right, top:r.top, bottom:r.bottom,
                    cx:r.left+r.width/2, cy:r.top+r.height/2,
                    width:r.width, height:r.height, area:r.width*r.height};
          };
          const isTransparent = c => !c || c === 'transparent' || /rgba\([^)]*,\s*0\s*\)$/.test(c);
          const isBlueColor = c => {
            const m = String(c || '').match(/[\d.]+/g);
            if (!m || m.length < 3) return false;
            const [r,g,b] = m.slice(0,3).map(Number);
            // O estado ligado observado no MC1 é azul/ciano; cinza tem canais quase iguais.
            return (b >= r + 22 && g >= r + 16 && b >= g - 30);
          };
          const bgOf = el => {
            let current = el;
            for (let i=0; current && i<3; i++, current=current.parentElement) {
              const bg = getComputedStyle(current).backgroundColor;
              if (!isTransparent(bg)) return {bg, element:current};
            }
            return {bg:'transparent', element:el};
          };
          const isBlue = el => {
            const info = bgOf(el);
            if (!isTransparent(info.bg)) return isBlueColor(info.bg);
            const cls = norm(info.element && info.element.className &&
                typeof info.element.className === 'object' ? info.element.className.baseVal :
                (info.element && info.element.className));
            return /(^|\s)(active|selected|is-active|is-selected|blue|light-blue|cyan)(\s|$)/.test(cls);
          };
          const descriptor = el => {
            const chunks = [el.innerText, el.textContent, el.getAttribute('aria-label'),
              el.getAttribute('title'), el.getAttribute('data-tooltip'),
              el.getAttribute('data-original-title'), el.id, el.className];
            for (const child of el.querySelectorAll('i,span,svg,[class]')) {
              chunks.push(child.innerText, child.textContent, child.getAttribute('aria-label'),
                child.getAttribute('title'), child.className);
            }
            return norm(chunks.map(x => typeof x === 'object' && x && x.baseVal ? x.baseVal : x).join(' '));
          };
          const search = document.querySelector('[data-rpa-search-anchor="v1012"]');
          if (!search || !visible(search)) return {ok:false, motivo:'campo Pesquisar não visível para localizar o botão adjacente'};
          const sr = boxOf(search);
          const raw = [...document.querySelectorAll('button,a,[role="button"],.btn,input[type="button"],input[type="submit"]')]
            .filter(visible);
          const dedup = new Map();
          for (const el of raw) {
            const target = el.closest('button,a,[role="button"],.btn,input[type="button"],input[type="submit"]') || el;
            if (visible(target)) dedup.set(target, target);
          }
          const controls = [...dedup.values()].map(el => {
            const r = boxOf(el), d = descriptor(el), color = bgOf(el).bg;
            return {el, r, d, color, blue:isBlue(el)};
          });

          // Identifica o botão da lupa somente na mesma faixa, imediatamente à esquerda do campo.
          const searchBtns = controls.filter(c => {
            const cue = /(^|[\s_-])(search|search icon|magnify|magnifying|pesquisar)([\s_-]|$)/.test(c.d) ||
                        c.d.includes('manage_search');
            return cue && Math.abs(c.r.cy - sr.cy) < 35 && c.r.right <= sr.left + 18 &&
                   c.r.left >= sr.left - 180;
          }).sort((a,b) => Math.abs(sr.left-a.r.right)-Math.abs(sr.left-b.r.right));
          const lupa = searchBtns[0] || null;

          // Busca candidatos à lista no MESMO cabeçalho. O filtro espacial impede selecionar
          // os botões azuis da barra superior, os filtros ou os switches das linhas da tabela.
          const listWords = ['format_list_bulleted','format_list_numbered','view_list','list_alt',
                             'view_headline','list','playlist_add_check','format_list'];
          let cands = controls.filter(c => {
            const sameRow = Math.abs(c.r.cy - sr.cy) < 35;
            const leftOfInput = c.r.right <= sr.left + 12 && c.r.left >= sr.left - 240;
            const explicitlyList = listWords.some(w => c.d.includes(w));
            const isSearch = /(^|[\s_-])(search|magnify|magnifying|pesquisar)([\s_-]|$)/.test(c.d) || c.d.includes('manage_search');
            return sameRow && leftOfInput && explicitlyList && !isSearch;
          });
          let strategy = 'ícone de lista no cabeçalho';

          if (!cands.length && lupa) {
            // Fallback visual: o botão da lista está imediatamente à esquerda da lupa.
            cands = controls.filter(c => {
              const sameRow = Math.abs(c.r.cy - lupa.r.cy) < 18;
              const immediatelyLeft = c.r.right <= lupa.r.left + 8 &&
                                      c.r.left >= lupa.r.left - 150;
              const looksLikeOtherAction = /picture_as_pdf|pdf|filter|filtro|file_download|download|excel|more_vert|more_horiz|search|pesquisar/.test(c.d);
              return sameRow && immediatelyLeft && !looksLikeOtherAction;
            }).sort((a,b) => {
              const gapA = Math.abs(lupa.r.left-a.r.right), gapB = Math.abs(lupa.r.left-b.r.right);
              if (gapA !== gapB) return gapA-gapB;
              return a.r.area-b.r.area;
            });
            strategy = 'botão imediatamente à esquerda da lupa (posição visual)';
          }

          if (!cands.length) {
            return {ok:false, motivo:'não foi encontrado botão de lista à esquerda da lupa na mesma linha',
                    search:{left:sr.left,top:sr.top,width:sr.width,height:sr.height},
                    candidatos:controls.filter(c => Math.abs(c.r.cy-sr.cy)<35 && c.r.right<=sr.left+18)
                      .map(c=>({desc:c.d.slice(0,120),x:Math.round(c.r.left),y:Math.round(c.r.top),
                                w:Math.round(c.r.width),h:Math.round(c.r.height),bg:c.color})).slice(0,8)};
          }

          // Se mais de um match iconográfico existir, prefere o que estiver mais perto da lupa.
          cands.sort((a,b) => {
            if (lupa) {
              const ga=Math.abs(lupa.r.left-a.r.right), gb=Math.abs(lupa.r.left-b.r.right);
              if (ga !== gb) return ga-gb;
            }
            return a.r.area-b.r.area;
          });
          const c = cands[0];
          for (const el of document.querySelectorAll('[data-rpa-list-target="v1012"]'))
            el.removeAttribute('data-rpa-list-target');
          c.el.setAttribute('data-rpa-list-target','v1012');
          return {ok:true, ativo:!!c.blue, bg:c.color, desc:c.d.slice(0,180),
                  strategy, x:Math.round(c.r.left), y:Math.round(c.r.top),
                  width:Math.round(c.r.width), height:Math.round(c.r.height),
                  area:c.r.area, lupaEncontrada:!!lupa};
        }
        """

        self.log("🔧 MC1: procurando o ícone de lista específico, à esquerda da lupa, após selecionar Auto Serviço...")
        info = None
        fim = time.time() + 12.0
        while time.time() < fim:
            verificar_continuacao(self.stop_event)
            try:
                # O filtro pode redesenhar a barra; garantir que o input continua marcado.
                campo_pesquisar.evaluate(
                    "el => el.setAttribute('data-rpa-search-anchor', 'v1012')"
                )
                info = frame.evaluate(js_descobrir)
            except Exception as exc:
                info = {"ok": False, "motivo": str(exc)}
            if info and info.get("ok"):
                break
            self.page.wait_for_timeout(250)

        if not info or not info.get("ok"):
            raise AutomacaoErro(
                "MC1: não consegui localizar com segurança o botão cinza/azul imediatamente à esquerda da lupa "
                "depois de selecionar Auto Serviço. Não vou pesquisar nem gerar PDF. Detalhe: "
                + str((info or {}).get("motivo", "sem informação"))
            )

        self.log(
            f"🔎 MC1: botão de lista identificado por {info.get('strategy')}; "
            f"posição=({info.get('x')},{info.get('y')}), tamanho={info.get('width')}x{info.get('height')}, "
            f"fundo={info.get('bg')}, estado={'AZUL' if info.get('ativo') else 'CINZA'}; "
            f"ícone={info.get('desc')}"
        )

        if info.get("ativo"):
            self.log("🔵 MC1: o botão de lista específico já está AZUL; não vou clicar para evitar desativá-lo.")
            return

        alvo = frame_loc.locator('[data-rpa-list-target="v1012"]')
        try:
            alvo.wait_for(state="visible", timeout=3000)
            self.log("🖱️ MC1: botão de lista está CINZA; executando UM clique real no botão à esquerda da lupa...")
            alvo.click(timeout=5000)
        except Exception as exc:
            raise AutomacaoErro(
                f"MC1: encontrei o botão de lista, mas o clique real do navegador falhou: {exc}. "
                "O fluxo foi interrompido antes da pesquisa/PDF."
            ) from exc

        self.log("⏳ MC1: aguardando 1.0s após o clique no botão de lista...")
        self.page.wait_for_timeout(1000)

        # O clique pode recriar o DOM; refazemos a âncora e consultamos a cor DO MESMO CONTROLE.
        try:
            campo_pesquisar = frame_loc.get_by_role("textbox", name="Pesquisar")
            campo_pesquisar.evaluate(
                "el => el.setAttribute('data-rpa-search-anchor', 'v1012')"
            )
        except Exception:
            pass

        inicio = time.time()
        ultimo_estado = None
        while time.time() - inicio < 5.0:
            verificar_continuacao(self.stop_event)
            try:
                estado = frame.evaluate(js_descobrir)
            except Exception as exc:
                estado = {"ok":False, "motivo":str(exc)}
            ultimo_estado = estado
            if estado and estado.get("ok") and estado.get("ativo"):
                self.log(
                    f"✅ MC1: o botão de lista ficou AZUL após um clique; fundo={estado.get('bg')}. "
                    "Confirmado antes da pesquisa da placa."
                )
                return
            self.page.wait_for_timeout(200)

        raise AutomacaoErro(
            "MC1: o botão imediatamente à esquerda da lupa não ficou azul após um clique. "
            "Não vou preencher/pesquisar a placa nem clicar em PDF. Último estado: "
            + str(ultimo_estado)
        )

    def pesquisar(self, termo: str) -> int:
        """Preenche EXPLICITAMENTE a PLACA, pesquisa e só devolve o controle após os resultados carregarem."""
        termo = normalizar(termo)
        if not termo:
            raise AutomacaoErro("Termo de pesquisa/PLACA vazio.")

        # Ao voltar do Excel para o MC1, pode haver um aviso de conclusão com botão OK.
        # Fecha-o antes de acessar o campo Pesquisar da próxima placa.
        self._fechar_mensagem_ok_mc1(timeout=1.5)

        # O ícone de lista já foi ativado e confirmado AZUL em preparar_pagina(),
        # imediatamente após Auto Serviço, em cada nova página/aba ou recuperação.
        # Não clicar novamente aqui: ele é um toggle e um segundo clique pode deixá-lo cinza.
        frame = self.frame_principal()
        campo = frame.get_by_role("textbox", name="Pesquisar")
        campo.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)

        # Guarda a assinatura anterior da tabela. Como o navegador fica aberto entre veículos,
        # precisamos confirmar que a pesquisa atualizou os resultados para a placa nova.
        info_resultados_antes = self._contar_resultados_pesquisa()

        # Limpa primeiro para impedir que uma placa anterior permaneça no campo.
        try:
            campo.fill("")
            campo.fill(termo)
        except Exception as exc:
            raise AutomacaoErro(f"MC1: não foi possível preencher a PLACA '{termo}' no campo Pesquisar: {exc}") from exc

        try:
            valor_campo = normalizar(campo.input_value())
        except Exception:
            valor_campo = ""

        self.log(f"⌨️ MC1: campo Pesquisar preenchido com PLACA '{termo}' (valor lido: '{valor_campo}').")
        if valor_campo != termo:
            raise AutomacaoErro(
                f"MC1: o campo Pesquisar não recebeu a PLACA correta. "
                f"Esperado '{termo}', encontrado '{valor_campo or '(vazio)'}'."
            )

        # O segundo botão da tela é o comando Pesquisar no layout atual do MC1.
        botoes = frame.get_by_role("button")
        botao_pesquisar = botoes.nth(1)
        botao_pesquisar.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)
        botao_pesquisar.click()
        self.log(f"🔎 MC1: pesquisa executada para a PLACA '{termo}'.")

        quantidade = self._aguardar_resultados_pesquisa(termo, estado_anterior=info_resultados_antes)

        # O ícone já foi garantido AZUL antes da pesquisa e não é clicado novamente.
        return quantidade

    def _estado_selecao_tabela(self) -> dict[str, Any]:
        """Lê quantas notas da TABELA do MC1 estão marcadas (ignora checkboxes do formulário de PDF)."""
        try:
            estado = self.frame_obj().evaluate(_JS_ESTADO_SELECAO_TABELA)
            return {
                "total": int(estado.get("total") or 0),
                "marcadas": int(estado.get("marcadas") or 0),
                "desabilitadas": int(estado.get("desabilitadas") or 0),
                "cabecalho": estado.get("cabecalho"),
            }
        except Exception as exc:
            return {"total": 0, "marcadas": 0, "desabilitadas": 0, "cabecalho": None, "erro": str(exc)}

    @staticmethod
    def _texto_estado_selecao(estado: dict[str, Any]) -> str:
        cab = estado.get("cabecalho")
        cab_txt = "?" if cab is None else ("marcada" if cab else "desmarcada")
        return (
            f"{estado.get('marcadas', 0)}/{estado.get('total', 0)} nota(s) marcada(s) na tabela "
            f"(chave geral {cab_txt})"
        )

    def _selecao_completa(self, estado: dict[str, Any]) -> bool:
        marcadas = int(estado.get("marcadas") or 0)
        total = int(estado.get("total") or 0)
        if total <= 0:
            return False
        if marcadas == total:
            return True
        # Se marcadas < total, mas marcadas > 0: confere se as linhas desmarcadas são rotas vazias (sem documentos)
        if marcadas > 0:
            try:
                r = self.frame_obj().evaluate(_JS_LER_DOCUMENTOS)
                if r and r.get("ok"):
                    linhas = r.get("linhas") or []
                    desmarcadas_com_doc = [
                        l for l in linhas
                        if not l.get("selecionada") and (l.get("nf") == "V" or l.get("pix") == "V" or l.get("boleto") == "V")
                    ]
                    if not desmarcadas_com_doc:
                        sem_doc = len([l for l in linhas if not l.get("selecionada")])
                        self.log(
                            f"ℹ️ MC1: {sem_doc} linha(s) desmarcada(s) não possuem notas faturadas no MC1. "
                            f"Todas as rotas com documentos ({marcadas}) estão devidamente marcadas."
                        )
                        return True
            except Exception:
                pass
        return False

    def _garantir_selecao_completa(self, etapa: str) -> None:
        """Bloqueia o fluxo se alguma nota selecionável da tabela não estiver marcada."""
        estado = self._estado_selecao_tabela()
        if not self._selecao_completa(estado):
            raise AutomacaoErro(
                f"MC1: antes de {etapa}, a seleção das notas está incompleta — "
                f"{self._texto_estado_selecao(estado)}. O PDF não será gerado para evitar documentos faltando."
            )

    def _avaliar_rotas_sem_placa(self, canais: list[str]) -> dict[str, Any]:
        """Mapeia linhas e faixas de rota da pesquisa SEM PLACA, sem alterar a seleção."""
        canais_normalizados = list(dict.fromkeys(normalizar(c) for c in canais if normalizar(c)))
        if not canais_normalizados or any(c not in {"ASE", "TRAD"} for c in canais_normalizados):
            raise AutomacaoErro(
                f"MC1 SEM PLACA: CANAL inválido para filtrar rotas: {canais_normalizados}. "
                "Esperado ASE e/ou TRAD."
            )
        info = None
        max_tentativas = 12
        try:
            for tentativa in range(max_tentativas):
                info = self.frame_obj().evaluate(
                    _JS_MAPEAR_ROTAS_SEM_PLACA,
                    {"channels": canais_normalizados},
                )
                if not info or not info.get("retry"):
                    break
                if info.get("paginated") and tentativa == max_tentativas - 1:
                    # Esgotou a espera: mantém o bloqueio de segurança (não gera PDF parcial).
                    info["ok"] = False
                    break
                self.log(
                    f"📋 MC1 SEM PLACA: {info.get('reason', 'ajustando quantidade de linhas')}; "
                    f"aguardando atualização da tabela ({tentativa + 1}/{max_tentativas})."
                )
                self.page.wait_for_timeout(1000)
        except Exception as exc:
            raise AutomacaoErro(f"MC1 SEM PLACA: falha ao ler a coluna de rotas: {exc}") from exc
        if not info or not info.get("ok"):
            raise AutomacaoErro(
                "MC1 SEM PLACA: não foi possível identificar com segurança as rotas da tabela. "
                "Não vou selecionar todas as notas nem gerar PDF. Detalhe: "
                + str((info or {}).get("reason", "resposta vazia"))
            )
        return info

    def _selecionar_rotas_sem_placa(self, canais: list[str]) -> int:
        """Seleciona as rotas do canal (ASE 5000-6000 ou TRAD 7000-8000).
        Utiliza o clique nativo na alavanca (.lever) do MC1 para que os pedidos sejam
        registrados nativamente no modelo JavaScript do portal (evitando o aviso 'Selecione os pedidos.').
        Rotas que desmarcam sozinhas nao possuem notas no MC1 e sao toleradas normalmente."""
        frame = self.frame_principal()
        info_inicial = self._avaliar_rotas_sem_placa(canais)
        canais_texto = "+".join(info_inicial.get("channels") or canais)
        if not any(r.get("target") for r in info_inicial.get("rows", [])):
            faixas = []
            if "ASE" in info_inicial.get("channels", []):
                faixas.append("ASE 5000-6000")
            if "TRAD" in info_inicial.get("channels", []):
                faixas.append("TRAD 7000-8000")
            raise SemNotasMC1(
                f"MC1 SEM PLACA: a pesquisa carregou {info_inicial.get('rowCount', 0)} linha(s), "
                f"mas nenhuma rota corresponde ao CANAL {canais_texto} ({' ou '.join(faixas)}). "
                "O PDF nao sera gerado."
            )

        self.log(
            f"ℹ️ MC1 SEM PLACA: coluna de rota identificada ({', '.join(info_inicial.get('headers', []))}); "
            f"CANAL={canais_texto}; {info_inicial.get('targetCount')}/{info_inicial.get('rowCount')} rota(s) "
            "na faixa permitida."
        )

        # 1. Utiliza a chave mestre do cabecalho (.lever) para marcar nativamente as notas no MC1
        # Isso garante que o MC1 registre os pedidos no seu modelo interno JavaScript (evitando 'Selecione os pedidos.')
        estado = self._estado_selecao_tabela()
        if estado.get("marcadas", 0) == 0:
            lever_master = frame.locator(".sorting_disabled > .switch > label > .lever").first
            try:
                lever_master.wait_for(state="visible", timeout=3000)
                lever_master.click()
                self.page.wait_for_timeout(400)
                estado = self._estado_selecao_tabela()
                # Se desmarcou em vez de marcar, clica mais uma vez (comportamento de toggle)
                if estado.get("marcadas", 0) == 0:
                    lever_master.click()
                    self.page.wait_for_timeout(400)
                self.log(f"🔄 MC1 SEM PLACA: chave geral clicada ({estado.get('marcadas', 0)} nota(s) marcadas nativamente).")
            except Exception as exc_master:
                self.log(f"⚠️ MC1 SEM PLACA: aviso ao clicar na chave geral: {exc_master}")

        # Fallback individual caso a chave geral nao tenha marcado as rotas do canal
        info_check = self._avaliar_rotas_sem_placa(canais)
        for r in info_check.get("rows", []):
            if r.get("target") and not r.get("selected"):
                idx = int(r["index"])
                try:
                    alavanca = frame.locator(f'tbody tr[data-rpa-semplaca-row-v1026="{idx}"] .switch label .lever').first
                    if alavanca.is_visible():
                        alavanca.click()
                        self.page.wait_for_timeout(100)
                except Exception:
                    pass

        self.page.wait_for_timeout(300)

        # 2. Desmarca NATIVAMENTE (via clique no .lever) as rotas que NAO pertencem ao canal
        info_atual = self._avaliar_rotas_sem_placa(canais)
        indesejadas = [r for r in info_atual.get("rows", []) if not r.get("target") and r.get("selected")]
        if indesejadas:
            self.log(f"🔄 MC1 SEM PLACA: desmarcando nativamente {len(indesejadas)} linha(s) de rotas fora do canal {canais_texto}...")
            for r in indesejadas:
                idx = int(r["index"])
                try:
                    alavanca_linha = frame.locator(f'tbody tr[data-rpa-semplaca-row-v1026="{idx}"] .switch label .lever').first
                    if alavanca_linha.is_visible():
                        alavanca_linha.click()
                    else:
                        self.frame_obj().evaluate(f"""() => {{
                            const tr = document.querySelector('tbody tr[data-rpa-semplaca-row-v1026="{idx}"]');
                            if (tr) {{
                                const lev = tr.querySelector('.switch label .lever') || tr.querySelector('label') || tr.querySelector('input[type="checkbox"]');
                                if (lev) lev.click();
                            }}
                        }}""")
                    self.page.wait_for_timeout(80)
                except Exception as exc_uncheck:
                    self.log(f"⚠️ MC1 SEM PLACA: aviso ao desmarcar rota fora da faixa (idx={idx}): {exc_uncheck}")

        self.page.wait_for_timeout(300)

        # 3. Avaliacao final: tolera rotas que desmarcam por nao ter notas no MC1
        final = self._avaliar_rotas_sem_placa(canais)
        selecionadas_alvo = sum(1 for r in final.get("rows", []) if r.get("target") and r.get("selected"))
        selecionadas_fora = sum(1 for r in final.get("rows", []) if not r.get("target") and r.get("selected"))

        rotas_sem_nota = [r.get("route") for r in final.get("rows", []) if r.get("target") and not r.get("selected")]
        if rotas_sem_nota:
            self.log(
                f"ℹ️ MC1 SEM PLACA: {len(rotas_sem_nota)} rota(s) do canal {canais_texto} nao possuem notas no MC1 "
                f"e desmarcaram automaticamente: {rotas_sem_nota}. Continuando com as rotas que possuem notas."
            )

        if selecionadas_fora > 0:
            raise AutomacaoErro(
                f"MC1 SEM PLACA: foram encontradas {selecionadas_fora} rota(s) marcadas fora do canal {canais_texto}. "
                "O PDF foi bloqueado por seguranca para nao misturar documentos."
            )

        if selecionadas_alvo <= 0:
            raise SemNotasMC1(
                f"MC1 SEM PLACA: nenhuma rota do canal {canais_texto} possui notas disponiveis para emissao hoje."
            )

        self.log(
            f"✅ MC1 SEM PLACA: selecao conferida — {selecionadas_alvo} rota(s) com notas marcadas para o canal {canais_texto}; "
            f"nenhuma rota de outro canal marcada. Liberando a etapa de PDF."
        )
        return selecionadas_alvo
    def _garantir_selecao_rotas_sem_placa(self, canais: list[str], etapa: str) -> None:
        """Última barreira de segurança: impede misturar rotas fora do canal e confirma ao menos 1 rota com nota."""
        info = self._avaliar_rotas_sem_placa(canais)
        selecionadas_alvo = sum(1 for r in info.get("rows", []) if r.get("target") and r.get("selected"))
        selecionadas_fora = sum(1 for r in info.get("rows", []) if not r.get("target") and r.get("selected"))
        if selecionadas_fora > 0:
            raise AutomacaoErro(
                f"MC1 SEM PLACA: antes de {etapa}, há rotas marcadas fora do canal autorizado — "
                f"fora da faixa marcadas={selecionadas_fora}. O PDF foi bloqueado."
            )
        if selecionadas_alvo <= 0:
            raise SemNotasMC1(
                f"MC1 SEM PLACA: antes de {etapa}, nenhuma rota do canal possui notas marcadas."
            )
        self.log(
            f"✅ MC1 SEM PLACA: conferência final antes de {etapa} — "
            f"{selecionadas_alvo} rota(s) do canal marcadas e nenhuma rota fora da faixa."
        )
    def _selecionar_todas_as_rotas_encontradas(self) -> None:
        """
        Marca TODAS as notas encontradas na tabela do MC1 ANTES de clicar em PDF.

        V10.20: a seleção é explícita e verificada em CADA veículo.
        - Conta somente as linhas da tabela de resultados (não os checkboxes do formulário de PDF,
          que permanecem marcados depois da primeira geração e faziam a V10.19 pular a seleção).
        - A chave geral do cabeçalho é um toggle; ela pode estar "marcada" de uma pesquisa anterior
          sem que as linhas novas estejam marcadas. Por isso o resultado é conferido após cada clique
          e, se preciso, repetido ou feito linha a linha.
        - Só segue quando marcadas == total de notas selecionáveis.
        """
        frame = self.frame_principal()

        info = self._contar_resultados_pesquisa()
        linhas = int(info.get("linhas") or 0)
        if linhas <= 0:
            raise AutomacaoErro(
                "MC1: não há resultados carregados para selecionar. "
                "A etapa de PDF foi bloqueada por segurança."
            )
        self.log(f"☑️ MC1: confirmados {linhas} resultado(s) na tabela antes da seleção.")

        estado = self._estado_selecao_tabela()
        total = int(estado.get("total") or 0)
        if total <= 0:
            if estado.get("erro"):
                # Falha ao LER a tabela (erro de JavaScript/DOM): não é "sem notas", pode ser repetida.
                raise AutomacaoErro(
                    f"MC1: não consegui ler o estado da seleção na tabela: {estado['erro']}. O PDF foi bloqueado."
                )
            desab = int(estado.get("desabilitadas") or 0)
            raise SemNotasMC1(
                f"MC1: a pesquisa encontrou {linhas} linha(s), mas nenhuma nota tem seleção disponível"
                + (f" ({desab} com seleção desabilitada)" if desab else "")
                + ". O PDF foi bloqueado."
            )
        self.log(f"☑️ MC1: estado atual da seleção — {self._texto_estado_selecao(estado)}.")

        if self._selecao_completa(estado):
            self.log("✅ MC1: todas as notas da tabela já estavam marcadas; não vou clicar na chave geral.")
            return

        lever = frame.locator(".sorting_disabled > .switch > label > .lever").first
        lever.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)

        # A chave geral é um toggle: se ela ficou marcada da pesquisa anterior, o 1º clique desmarca
        # tudo e o 2º marca tudo. Conferimos o resultado a cada clique (no máximo 3).
        for tentativa in range(1, 4):
            verificar_continuacao(self.stop_event)
            self.log(f"☑️ MC1: clicando na chave geral para marcar todas as notas (tentativa {tentativa}/3)...")
            lever.click()
            self.page.wait_for_timeout(500)
            estado = self._estado_selecao_tabela()
            self.log(f"☑️ MC1: após o clique — {self._texto_estado_selecao(estado)}.")
            if self._selecao_completa(estado):
                self.log(f"✅ MC1: seleção confirmada — {estado['marcadas']}/{estado['total']} nota(s) marcada(s).")
                return

        # Fallback: marca linha por linha as que continuam desmarcadas (re-lendo o DOM a cada clique).
        self.log("⚠️ MC1: a chave geral não marcou todas as notas; marcando as linhas uma a uma...")
        limite = total + 3
        for _ in range(limite):
            verificar_continuacao(self.stop_event)
            try:
                alvo_info = self.frame_obj().evaluate(_JS_MARCAR_PROXIMA_LINHA)
            except Exception as exc:
                raise AutomacaoErro(f"MC1: falha ao marcar as linhas individualmente: {exc}") from exc
            if not alvo_info.get("achou"):
                break
            if alvo_info.get("metodo") == "clique":
                try:
                    frame.locator('[data-rpa-row-target="v1020"]').first.click(timeout=3000)
                except Exception as exc:
                    raise AutomacaoErro(f"MC1: não consegui clicar na linha para marcá-la: {exc}") from exc
            self.page.wait_for_timeout(150)

        estado = self._estado_selecao_tabela()
        self.log(f"☑️ MC1: após marcar linha a linha — {self._texto_estado_selecao(estado)}.")
        if self._selecao_completa(estado):
            self.log(f"✅ MC1: seleção confirmada — {estado['marcadas']}/{estado['total']} nota(s) marcada(s).")
            return

        raise AutomacaoErro(
            "MC1: não consegui marcar todas as notas antes do PDF — "
            f"{self._texto_estado_selecao(estado)}. O PDF não será aberto para evitar gerar uma impressão incompleta."
        )

    def _configurar_opcoes_modal_pdf(self, is_ase: bool) -> None:
        """
        Configura os switches do modal #pdfOptionsForm:
          - Se for canal ASE: Nota Fiscal = ATIVADA, Pix = ATIVADO, Boleto = DESATIVADO.
            (Gera a Nota Fiscal com Pix marcado para validação do MC1; boletos nunca são gerados).
          - Se for PADRÃO (TRAD/outros): Nota Fiscal = ATIVADA, Boleto = ATIVADO, Pix = ATIVADO.
        Verifica o estado atual de cada opção para evitar toggles invertidos.
        """
        modo_alvo = "ASE" if is_ase else "PADRAO"
        if self._pdf_modo_configurado == modo_alvo:
            self.log(f"✅ MC1: opções de PDF já estão no modo {modo_alvo}; preservando opções.")
            return

        self.log(
            f"⚙️ MC1: configurando opções do modal de PDF para o modo {modo_alvo} "
            f"({'Nota Fiscal + Pix (sem boleto)' if is_ase else 'Nota Fiscal + Boleto + Pix'})..."
        )
        frame = self.frame_principal()
        formulario_pdf = frame.locator("#pdfOptionsForm")
        formulario_pdf.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)

        sucesso_js = False
        try:
            res = frame.evaluate(_JS_CONFIGURAR_OPCOES_PDF, {"is_ase": is_ase})
            if res and res.get("ok"):
                resultado = res.get("resultado") or {}
                self.log(f"📋 MC1: switches de PDF configurados via JS: {resultado}")
                if "nf" in resultado or "boleto" in resultado:
                    sucesso_js = True
        except Exception as exc:
            self.log(f"⚠️ MC1: erro na configuração JS das opções de PDF ({exc}); aplicando fallback Playwright.")

        if not sucesso_js:
            try:
                if self._pdf_modo_configurado is None:
                    frame.locator("#pdfOptionsForm .lever").first.click()
                    frame.get_by_text("Nota Fiscal", exact=True).first.click()
                    formulario_pdf.get_by_text("Boleto", exact=True).click()
                    formulario_pdf.get_by_text("Pix", exact=True).click()
                    frame.get_by_text("Nota Fiscal", exact=True).last.click()
                    self.page.wait_for_timeout(300)

                if is_ase:
                    try:
                        formulario_pdf.get_by_text("Boleto", exact=True).click()
                        self.log("🔒 MC1 (ASE fallback): toggle Boleto desmarcado.")
                    except Exception:
                        pass
                    # No ASE, o Pix permanece MARCADO junto com Nota Fiscal para contornar o erro do MC1.
                else:
                    if self._pdf_modo_configurado == "ASE":
                        try:
                            formulario_pdf.get_by_text("Boleto", exact=True).click()
                            self.log("🔓 MC1 (PADRÃO fallback): toggle Boleto reativado.")
                        except Exception:
                            pass
            except Exception as exc_fb:
                self.log(f"⚠️ MC1: exceção no fallback de opções de PDF ({exc_fb}).")

        self.page.wait_for_timeout(300)
        self._pdf_modo_configurado = modo_alvo
        self._pdf_opcoes_configuradas = True
        self.log(f"✅ MC1: modal de PDF configurado com sucesso no modo {modo_alvo}.")

    def selecionar_resultados_e_gerar_pdf(self, canais_sem_placa: Optional[list[str]] = None, canal_veiculo: str = "") -> None:
        """
        No MC1, o fluxo correto é:
            1. pesquisar a placa/rota;
            2. MARCAR os resultados encontrados;
            3. clicar em PDF;
            4. selecionar as opções de PDF;
            5. clicar explicitamente em GERAR;
            6. aguardar a nova aba/janela;
            7. imprimir o PDF.
        """
        frame = self.frame_principal()

        # IMPORTANTE: as rotas/notas precisam estar marcadas antes do PDF.
        # A busca normal por placa seleciona todas as notas retornadas. Para SEM PLACA,
        # a pesquisa pode misturar canais e selecionamos somente as rotas da faixa permitida.
        if canais_sem_placa:
            self._selecionar_rotas_sem_placa(canais_sem_placa)
        else:
            self._selecionar_todas_as_rotas_encontradas()

        is_ase = str(canal_veiculo).strip().upper() == "ASE" or (bool(canais_sem_placa) and any("ASE" in str(c).upper() for c in canais_sem_placa))

        # V9: confere os ícones NF / Pix / Boleto das notas marcadas para saber QUANTAS
        # abas/PDFs o MC1 vai abrir (para canal ASE: exclusivamente NF, sem boletos).
        esperado, tipos_esperados = self._planejar_pdfs(canal_veiculo=canal_veiculo)

        # PRIMEIRO: clicar em PDF.
        pdf_link = frame.get_by_role("link", name="picture_as_pdf PDF")
        pdf_link.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)
        pdf_link.click()
        self.log("📄 MC1: botão PDF clicado; aguardando opções de impressão...")

        # SEGUNDO: aguardar o formulário/modal de opções.
        frame.get_by_role(
            "heading", name="Selecione os tipos de PDF"
        ).wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)

        # TERCEIRO: configurar opções do modal de acordo com o canal (ASE vs PADRÃO).
        self._configurar_opcoes_modal_pdf(is_ase=is_ase)

        # QUARTO: clicar explicitamente em GERAR.
        # Evitamos clicar em um texto genérico "Gerar ... Fechar" e damos preferência
        # ao próprio botão/controle que contenha GERAR.
        botao_gerar = frame.get_by_role(
            "button", name=_RE_BOTAO_GERAR
        ).last

        try:
            botao_gerar.wait_for(state="visible", timeout=5_000)
        except PlaywrightTimeoutError:
            # Fallback compatível com a marcação atual observada no fluxo original.
            botao_gerar = frame.get_by_text(
                "Gerar picture_as_pdf Fechar",
                exact=True,
            )
            botao_gerar.wait_for(state="visible", timeout=TIMEOUT_PLAYWRIGHT)

        # Última barreira antes de GERAR. Em pesquisas normais todas as linhas devem estar marcadas;
        # na pesquisa SEM PLACA, somente as rotas compatíveis com o CANAL podem permanecer marcadas.
        if canais_sem_placa:
            self._garantir_selecao_rotas_sem_placa(canais_sem_placa, "clicar em GERAR")
        else:
            self._garantir_selecao_completa("clicar em GERAR")
            self.log("✅ MC1: conferência final — todas as notas da tabela estão marcadas; liberando GERAR.")

        # V6: tira a "foto" das abas ANTES de clicar em GERAR. Antes ela era tirada depois do
        # clique e uma aba aberta rápido demais seria confundida com uma aba antiga.
        ids_antes = {id(p) for p in (self.context.pages if self.context else [])}

        # V8: liga a captura do PDF ANTES do clique (a requisição do PDF acontece logo depois).
        self._limpar_capturas()
        self._capturar_ativo = True
        try:
            self.log("🖨️ MC1: opções selecionadas; clicando em GERAR...")
            botao_gerar.click()
            self.log("✅ MC1: GERAR clicado; aguardando PDF...")

            # QUINTO: somente depois do GERAR aguardamos a aba do PDF e imprimimos.
            self.gerar_e_imprimir_popup_apos_gerar(ids_antes, esperado, tipos_esperados, canal_veiculo=canal_veiculo)
        finally:
            self._capturar_ativo = False
            self._limpar_capturas()

    # ------------------------------------------------------------------
    # V8: captura do PDF direto da resposta do navegador
    # ------------------------------------------------------------------
    def _limpar_capturas(self) -> None:
        """Apaga os PDFs temporários capturados e zera o controle de duplicados."""
        for caminho in list(self._pdfs_capturados):
            try:
                os.remove(caminho)
            except Exception:
                pass
        self._pdfs_capturados = []
        self._hashes_pdf = set()
        self._urls_pdf = set()
        self._respostas_pdf = 0
        self._falhas_captura_rede = 0

    def _planejar_pdfs(self, canal_veiculo: str = "") -> tuple[Optional[int], list]:
        """
        Lê, nas linhas MARCADAS da tabela, os ícones das colunas NF, Pix e Boleto.
        Cada coluna com pelo menos um sinal verde gera UMA aba/PDF.
        Para canal ASE: gera exclusivamente Nota Fiscal (ignora boleto e pix).

        Retorna (quantidade_esperada, nomes_dos_tipos). Se não der para ter certeza,
        retorna (None, ...) e a espera usa o modo conservador (silêncio longo).
        """
        try:
            r = self.frame_obj().evaluate(_JS_LER_DOCUMENTOS)
        except Exception as exc:
            self.log(f"⚠️ MC1: não consegui ler os ícones NF/Pix/Boleto ({exc}); espera no modo conservador.")
            return None, []

        if not r or not r.get("ok"):
            motivo = (r or {}).get("motivo", "resposta vazia")
            self.log(f"⚠️ MC1: não consegui ler os ícones NF/Pix/Boleto ({motivo}); espera no modo conservador.")
            return None, []

        linhas = r.get("linhas") or []
        marcadas = [l for l in linhas if l.get("selecionada")]
        usadas = marcadas or linhas
        if not usadas:
            self.log("⚠️ MC1: a tabela não tem linhas para conferir os ícones; espera no modo conservador.")
            return None, []
        if not marcadas:
            self.log(f"⚠️ MC1: nenhuma linha aparece marcada; conferi as {len(usadas)} linha(s) da tabela.")

        is_ase = str(canal_veiculo).strip().upper() == "ASE"
        if is_ase:
            rotulos = (("nf", "NF"),)
            self.log("ℹ️ MC1 (Canal ASE): planejamento restrito à Nota Fiscal (não aguarda retorno de Pix nem Boleto).")
        else:
            rotulos = (("nf", "NF"), ("pix", "Pix"), ("boleto", "Boleto"))
        verdes = {k: sum(1 for l in usadas if l.get(k) == "V") for k, _ in rotulos}
        incertos = {k: sum(1 for l in usadas if l.get(k) == "?") for k, _ in rotulos}
        tipos = [nome for k, nome in rotulos if verdes[k] > 0]

        resumo = " | ".join(f"{nome} ✓ {verdes[k]}/{len(usadas)}" for k, nome in rotulos)
        self.log(f"🔎 MC1: {len(usadas)} nota(s) marcada(s) — {resumo}.")

        # Uma coluna sem nenhum verde reconhecido mas com ícones que não entendi pode esconder
        # um PDF: nesse caso não afirmo a quantidade.
        duvida = [nome for k, nome in rotulos if verdes[k] == 0 and incertos[k] > 0]
        if duvida:
            self.log(
                "⚠️ MC1: não reconheci o ícone de " + ", ".join(duvida)
                + " em algumas linhas; espera no modo conservador."
            )
            return None, tipos

        if not tipos:
            self.log("⚠️ MC1: nenhum sinal verde (NF/Pix/Boleto) nas linhas marcadas; espera no modo conservador.")
            return None, []

        self.log(f"🔎 MC1: devem abrir {len(tipos)} aba(s)/PDF(s): {' + '.join(tipos)}.")
        return len(tipos), tipos

    def _registrar_pdf_capturado(self, url_pdf: str, corpo: bytes) -> None:
        """Armazena PDF capturado uma única vez por conteúdo e contabiliza por URL."""
        if not corpo or corpo[:5] != b"%PDF-":
            return
        # Conta cada ENDEREÇO uma vez (cada aba tem um arquivo próprio); o conteúdo
        # idêntico é descartado só na hora de imprimir.
        if url_pdf not in self._urls_pdf:
            self._urls_pdf.add(url_pdf)
            self._respostas_pdf += 1
        impressao = hashlib.sha1(corpo).hexdigest()
        if impressao in self._hashes_pdf:
            self.log("ℹ️ MC1: PDF repetido ignorado (mesmo conteúdo já capturado).")
            return
        self._hashes_pdf.add(impressao)
        fd, caminho = tempfile.mkstemp(prefix="rpa_notas_", suffix=".pdf")
        with os.fdopen(fd, "wb") as arquivo:
            arquivo.write(corpo)
        self._pdfs_capturados.append(caminho)
        sufixo = f"…{url_pdf[-48:]}" if url_pdf else "(url indisponível)"
        self.log(
            f"📥 MC1: PDF #{self._respostas_pdf} capturado do navegador "
            f"({len(corpo) / 1024:.0f} KB) {sufixo}"
        )

    def _baixar_pdf_urllib_resiliente(
        self,
        url: str,
        headers_req: Optional[dict] = None,
        timeout_s: float = 120.0,
    ) -> tuple[int, dict[str, str], bytes]:
        """Baixa o PDF via urllib usando proxies do sistema, cookies do contexto e SSL permissivo."""
        headers_limpos: dict[str, str] = {}
        tem_cookie = False
        for chave, valor in (headers_req or {}).items():
            k_str = str(chave).strip()
            k_low = k_str.lower()
            if not k_str or k_str.startswith(":") or k_low in {"host", "content-length", "connection", "accept-encoding"}:
                continue
            if k_low == "cookie" and str(valor).strip():
                tem_cookie = True
            headers_limpos[k_str] = str(valor)

        headers_limpos.setdefault(
            "User-Agent",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        )
        headers_limpos.setdefault("Accept", "application/pdf,*/*")

        if not tem_cookie and self.context is not None:
            try:
                cookies_ctx = self.context.cookies([url])
                if cookies_ctx:
                    headers_limpos["Cookie"] = "; ".join(
                        f"{c['name']}={c['value']}" for c in cookies_ctx if c.get("name") is not None
                    )
            except Exception:
                pass

        try:
            ctx_ssl = ssl.create_default_context()
            ctx_ssl.check_hostname = False
            ctx_ssl.verify_mode = ssl.CERT_NONE
        except Exception:
            ctx_ssl = ssl._create_unverified_context()

        handlers = []
        try:
            proxies = urllib.request.getproxies()
            handlers.append(urllib.request.ProxyHandler(proxies) if proxies else urllib.request.ProxyHandler())
        except Exception:
            handlers.append(urllib.request.ProxyHandler())
        handlers.append(urllib.request.HTTPSHandler(context=ctx_ssl))
        handlers.append(urllib.request.HTTPCookieProcessor())
        opener = urllib.request.build_opener(*handlers)

        req = urllib.request.Request(url, headers=headers_limpos, method="GET")
        with opener.open(req, timeout=timeout_s) as resp:
            status = int(getattr(resp, "status", None) or resp.getcode() or 200)
            headers_resp = {
                str(k): str(v)
                for k, v in resp.headers.items()
                if str(k).lower() not in {"content-length", "content-encoding", "transfer-encoding"}
            }
            corpo = resp.read()
            if resp.headers.get("Content-Encoding", "").lower() == "gzip" or corpo[:2] == b"\x1f\x8b":
                try:
                    corpo = gzip.decompress(corpo)
                except Exception:
                    pass
            return status, headers_resp, corpo

    def _rota_pdf(self, route) -> None:
        """
        Intercepta a requisição do PDF feita pelo navegador. Busca o arquivo UMA vez,
        guarda uma cópia e entrega a mesma resposta ao navegador (a aba continua mostrando
        o PDF normalmente). Se o Node/Playwright rejeitar o SSL corporativo/intermediário,
        faz fallback imediato na mesma requisição via APIRequestContext/urllib sem perder o link único.
        """
        try:
            if not self._capturar_ativo or route.request.method.upper() != "GET":
                route.continue_()
                return
        except Exception:
            try:
                route.continue_()
            except Exception:
                pass
            return

        url_pdf = ""
        headers_req: dict[str, str] = {}
        try:
            url_pdf = route.request.url or ""
            headers_req = dict(route.request.headers or {})
        except Exception:
            pass

        resposta = None
        corpo = None
        status_fb = 200
        headers_fb: dict[str, str] = {}

        try:
            resposta = route.fetch(timeout=120_000)
            corpo = resposta.body()
        except Exception as exc:
            resposta = None
            corpo = None
            self.log(f"⚠️ MC1: route.fetch falhou ({exc}); tentando fallback SSL/rede na mesma requisição...")
            if url_pdf.lower().startswith("http"):
                try:
                    if self.context is not None:
                        resp_ctx = self.context.request.get(
                            url_pdf,
                            timeout=120_000,
                            ignore_https_errors=True,
                        )
                        if resp_ctx.ok:
                            corpo_ctx = resp_ctx.body()
                            if corpo_ctx:
                                corpo = corpo_ctx
                                status_fb = int(resp_ctx.status or 200)
                                headers_fb = {
                                    str(k): str(v)
                                    for k, v in (resp_ctx.headers or {}).items()
                                    if str(k).lower() not in {"content-length", "content-encoding", "transfer-encoding"}
                                }
                except Exception as exc_ctx:
                    self.log(f"⚠️ MC1: fallback Playwright HTTPS falhou ({exc_ctx}); tentando urllib SSL resiliente...")

                if corpo is None:
                    try:
                        status_fb, headers_fb, corpo_url = self._baixar_pdf_urllib_resiliente(
                            url_pdf, headers_req=headers_req, timeout_s=120.0
                        )
                        if status_fb < 400 and corpo_url:
                            corpo = corpo_url
                    except Exception as exc_url:
                        self.log(f"⚠️ MC1: não consegui capturar o PDF pela rede ({exc_url}); seguindo sem cópia.")

            if corpo is None:
                self._falhas_captura_rede += 1
                try:
                    route.continue_()
                except Exception:
                    pass
                return

        try:
            self._registrar_pdf_capturado(url_pdf, corpo)
        except Exception as exc_salvar:
            self.log(f"⚠️ MC1: PDF recebido, mas não foi possível guardar a cópia ({exc_salvar}).")
        finally:
            try:
                if resposta is not None:
                    route.fulfill(response=resposta, body=corpo)
                else:
                    route.fulfill(status=status_fb, headers=headers_fb, body=corpo)
            except Exception as exc_fulfill:
                self.log(f"⚠️ MC1: falha ao devolver o PDF ao navegador ({exc_fulfill}).")

    def _abas_novas(self, ids_antes: set) -> list:
        """Abas abertas depois do GERAR (as de PDF)."""
        try:
            return [
                p for p in self.context.pages
                if id(p) not in ids_antes and not p.is_closed()
            ]
        except Exception:
            return []

    def _aguardar_pdfs(self, ids_antes: set, esperado: Optional[int]) -> None:
        """
        Espera os PDFs do GERAR chegarem (processando eventos do navegador).

        - Quantidade CONHECIDA (ícones NF/Pix/Boleto): espera até TIMEOUT_POPUP por todos
          e, depois do último, mais PDF_JANELA_ABAS segundos para pegar algum extra.
        - Quantidade DESCONHECIDA: depois do primeiro PDF, só para quando passar
          PDF_SILENCIO_SEM_ESPERADO segundos sem chegar nenhum novo.
        - Se a captura de rede falhou e as abas do PDF já abriram no navegador,
          libera o fallback após a janela curta em vez de travar por 240s.
        """
        inicio = time.time()
        limite = inicio + TIMEOUT_POPUP
        ultimo_aviso = inicio
        ultimo_evento = inicio
        vistos = 0
        falhas_vistas = 0
        abas_vistas = 0
        alvo = str(esperado) if esperado else "?"

        while time.time() < limite:
            verificar_continuacao(self.stop_event)
            agora = time.time()

            recebidos = self._respostas_pdf
            falhas_rede = self._falhas_captura_rede
            novas = self._abas_novas(ids_antes)
            if recebidos != vistos or falhas_rede != falhas_vistas or len(novas) != abas_vistas:
                vistos = recebidos
                falhas_vistas = falhas_rede
                abas_vistas = len(novas)
                ultimo_evento = agora

            completo = bool(esperado) and recebidos >= esperado
            if completo and agora - ultimo_evento >= PDF_JANELA_ABAS:
                return
            if not esperado and recebidos >= 1 and agora - ultimo_evento >= PDF_SILENCIO_SEM_ESPERADO:
                return

            if falhas_rede > 0 and len(novas) > 0:
                if esperado:
                    pronto_fallback = (
                        (len(novas) >= esperado and agora - ultimo_evento >= PDF_JANELA_ABAS)
                        or (agora - ultimo_evento >= PDF_SILENCIO_SEM_ESPERADO)
                    )
                else:
                    pronto_fallback = (
                        agora - ultimo_evento >= min(PDF_JANELA_ABAS + 4.0, PDF_SILENCIO_SEM_ESPERADO)
                    )
                if pronto_fallback:
                    self.log(
                        f"⚠️ MC1: captura de rede indisponível; liberando fallback direto após {agora - inicio:.1f}s "
                        f"com {len(novas)} aba(s) aberta(s)."
                    )
                    return

            if not completo and agora - ultimo_aviso >= 15:
                ultimo_aviso = agora
                self.log(
                    f"⏳ MC1: aguardando os PDFs... {recebidos}/{alvo} recebido(s) "
                    f"({agora - inicio:.0f}s de {TIMEOUT_POPUP:.0f}s)"
                )
            self._pausa(250)

    def _eh_danfe_nota_fiscal(self, caminho: str) -> bool:
        """Verifica se o PDF é comprovadamente uma Nota Fiscal Eletrônica (DANFE)."""
        try:
            import pypdfium2 as pdfium
            pdf = pdfium.PdfDocument(caminho)
            texto = ""
            for i in range(min(len(pdf), 3)):
                texto += " " + pdf[i].get_textpage().get_text_range()
            pdf.close()
            t_up = texto.upper()
            termos_danfe = [
                "DANFE",
                "DOCUMENTO AUXILIAR",
                "CHAVE DE ACESSO",
                "NOTA FISCAL ELETR",
                "NF-E",
                "NFE",
                "PROTOCOLO DE AUTORIZA",
            ]
            return any(termo in t_up for termo in termos_danfe)
        except Exception:
            return False

    def _eh_boleto_arquivo(self, caminho: str) -> bool:
        """Verifica se o arquivo PDF contém termos exclusivos de boleto bancário (e NÃO é DANFE)."""
        try:
            # Se for comprovadamente DANFE / Nota Fiscal, NUNCA é boleto!
            if self._eh_danfe_nota_fiscal(caminho):
                return False

            import pypdfium2 as pdfium
            pdf = pdfium.PdfDocument(caminho)
            texto = ""
            for i in range(min(len(pdf), 2)):
                texto += " " + pdf[i].get_textpage().get_text_range()
            pdf.close()
            t_up = texto.upper()
            termos_boleto = [
                "RECIBO DO SACADO",
                "RECIBO DO PAGADOR",
                "FICHA DE COMPENSAÇÃO",
                "FICHA DE COMPENSACAO",
                "LINHA DIGITÁVEL",
                "LINHA DIGITAVEL",
                "NOSSO NÚMERO",
                "NOSSO NUMERO",
                "AUTENTICAÇÃO MECÂNICA",
                "AUTENTICACAO MECANICA",
                "CEDENTE",
                "PAGÁVEL EM QUALQUER BANCO",
                "PAGAVEL EM QUALQUER BANCO",
            ]
            return any(termo in t_up for termo in termos_boleto)
        except Exception:
            pass
        return False

    def _imprimir_capturados(
        self,
        popups: list,
        esperado: Optional[int] = None,
        tipos: Optional[list] = None,
        canal_veiculo: str = "",
    ) -> None:
        """Imprime PDFs no modo normal. Para canal ASE: NUNCA imprime boletos (imprime exclusivamente Notas Fiscais)."""
        tipos = tipos or []
        capturas = list(self._pdfs_capturados)
        recebidos = self._respostas_pdf
        is_ase = str(canal_veiculo).strip().upper() == "ASE"

        # REGRA OFICIAL ASE: ASE NUNCA imprime boleto!
        if is_ase:
            arquivos_para_imprimir = []
            for c in capturas:
                if self._eh_danfe_nota_fiscal(c):
                    arquivos_para_imprimir.append(c)
                elif self._eh_boleto_arquivo(c):
                    self.log(f"🚫 MC1 (Canal ASE): descartando boleto bancário ({os.path.basename(c)}); boletos nunca são impressos para ASE.")
                else:
                    arquivos_para_imprimir.append(c)

            # Rede de segurança crítica: se capturou arquivos mas o filtro descartou tudo,
            # no ASE as notas precisam ser impressas (pois o modal já desmarca boletos)!
            if not arquivos_para_imprimir and capturas:
                self.log("⚠️ MC1 (Canal ASE): filtro de boleto descartou todos os arquivos, mas capturas foram realizadas. Mantendo o arquivo capturado como Nota Fiscal para garantir a impressão.")
                arquivos_para_imprimir = list(capturas)

            self.log(
                f"📄 MC1 (Canal ASE): {len(arquivos_para_imprimir)} Nota(s) Fiscal(is) selecionada(s) para impressão "
                f"({len(capturas) - len(arquivos_para_imprimir)} boleto(s) descartado(s))."
            )
        else:
            arquivos_para_imprimir = list(capturas)

        if not arquivos_para_imprimir:
            self.log("⚠️ MC1: nenhum documento na fila para envio à impressora.")
            return

        if MODO_TESTE_SEM_IMPRESSORA:
            self.log(
                f"🧪 TESTE SEM IMPRESSORA: {len(arquivos_para_imprimir)} PDF(s) validado(s) para teste; nenhum será impresso."
            )
        else:
            verificar_status_impressora(self.impressora_notas or None, self.log)
            self.log(
                f"📥 MC1: imprimindo {len(arquivos_para_imprimir)} PDF(s) "
                f"({recebidos} recebido(s) de {esperado if esperado else '?'} esperado(s))."
            )
        try:
            for indice, caminho in enumerate(arquivos_para_imprimir, start=1):
                verificar_continuacao(self.stop_event)
                if MODO_TESTE_SEM_IMPRESSORA:
                    guardar_pdf_teste(caminho, self.log, f"MC1_PDF_{indice:02d}")
                else:
                    self.impressao_iniciada = True
                    # CLASSIFICAÇÃO INTELIGENTE POR DOCUMENTO:
                    # - Nota Fiscal (DANFE): TAMANHO REAL (100% 1:1) conforme aprovado
                    # - Pix e Boletos: AJUSTAR À PÁGINA (Reduzir para caber, evitando o Pix gigante)
                    if self._eh_danfe_nota_fiscal(caminho):
                        escala_doc = "tamanho_real"
                        tipo_doc = "Nota Fiscal"
                    elif self._eh_boleto_arquivo(caminho):
                        escala_doc = "ajustar"
                        tipo_doc = "Boleto"
                    else:
                        escala_doc = "ajustar"
                        tipo_doc = "Pix/Comprovante"

                    paginas = imprimir_pdf_arquivo(caminho, self.log, self.impressora_notas or None, modo_escala=escala_doc)
                    detalhe = f"{paginas} página(s) [{tipo_doc} - {escala_doc}]" if paginas else f"PDF [{tipo_doc}]"
                    destino = obter_impressora_padrao_windows() or self.impressora_notas or "impressora padrão do Windows"
                    self.log(f"✅ MC1: PDF {indice}/{len(arquivos_para_imprimir)} ({detalhe}) enviado para '{destino}'.")
        finally:
            for popup in popups:
                try:
                    popup.close()
                except Exception:
                    pass
    def _pausa(self, ms: int, pagina=None) -> None:
        """
        Pausa que mantém o Playwright PROCESSANDO EVENTOS.

        A API síncrona do Playwright só recebe notícias do navegador (nova aba aberta,
        URL mudou, página fechada) enquanto está dentro de uma chamada dele. Com
        time.sleep() o programa dorme "surdo": o context.pages nunca é atualizado e a
        aba do PDF parece não existir, mesmo aberta na tela. page.wait_for_timeout()
        espera o mesmo tempo, mas deixa os eventos chegarem.
        """
        alvo = pagina if pagina is not None else self.page
        try:
            alvo.wait_for_timeout(ms)
        except Exception:
            time.sleep(ms / 1000.0)

    def gerar_e_imprimir_popup_apos_gerar(
        self,
        ids_antes: Optional[set] = None,
        esperado: Optional[int] = None,
        tipos: Optional[list] = None,
        canal_veiculo: str = "",
    ) -> None:
        """
        Aguarda as abas/PDFs criados pelo botão GERAR e imprime só depois que TODOS os
        esperados chegarem. O clique em GERAR acontece em selecionar_resultados_e_gerar_pdf().
        """
        if self.context is None or self.page is None:
            raise AutomacaoErro("Contexto Playwright não disponível.")

        verificar_continuacao(self.stop_event)
        if ids_antes is None:
            ids_antes = {id(p) for p in self.context.pages}
        tipos = tipos or []

        self._aguardar_pdfs(ids_antes, esperado)
        novas = self._abas_novas(ids_antes)

        if self._pdfs_capturados and (MODO_TESTE_SEM_IMPRESSORA or motor_impressao_pdf_disponivel()):
            self.log(
                f"📄 MC1: {len(novas)} aba(s) de PDF aberta(s) e "
                f"{self._respostas_pdf} PDF(s) recebido(s) após GERAR."
            )
            if self.vdesktop is not None and novas:
                self.vdesktop.move_new_browser_windows(retries=3, delay=0.20)
            self._imprimir_capturados(list(novas), esperado, tipos, canal_veiculo=canal_veiculo)
            self.preparar_foco(self.page)
            self.page.wait_for_timeout(500)
            self._fechar_mensagem_ok_mc1(timeout=1.0)
            return

        if not novas:
            raise AutomacaoErro(
                "O MC1 não abriu uma nova aba para o PDF após clicar em GERAR "
                f"dentro de {TIMEOUT_POPUP:.0f} segundos."
            )
        if not self._pdfs_capturados:
            self.log("⚠️ MC1: nenhum PDF foi capturado da rede; tentando o download direto da aba.")

        self.log(f"📄 MC1: {len(novas)} aba(s) de PDF detectada(s) após GERAR.")
        if self.vdesktop is not None:
            self.vdesktop.move_new_browser_windows(retries=3, delay=0.20)

        is_ase = str(canal_veiculo).strip().upper() == "ASE"
        for idx_pop, popup in enumerate(list(novas), start=1):
            if is_ase and len(novas) > 1 and idx_pop == 1:
                self.log("ℹ️ MC1 (Canal ASE): fechando a 1ª aba (boleto) sem imprimir conforme regra ASE.")
                try: popup.close()
                except Exception: pass
                continue
            self.imprimir_popup_auto(popup)

        self.preparar_foco(self.page)
        self.page.wait_for_timeout(500)

    def _url_pdf(self, popup) -> str:
        """Espera a aba do PDF sair do about:blank e devolve o endereço real."""
        fim = time.time() + 30
        url = ""
        while time.time() < fim:
            try:
                url = popup.url or ""
            except Exception:
                url = ""
            if url.lower().startswith("http"):
                return url
            self._pausa(250, popup)
        return url

    def _baixar_pdf_para_arquivo(self, popup) -> str:
        """Baixa o PDF da aba aberta (mesmos cookies da sessão) para um arquivo temporário."""
        url = self._url_pdf(popup)
        if not url.lower().startswith("http"):
            raise AutomacaoErro("A aba do PDF não carregou um endereço válido.")

        corpo = b""
        erro_pw = None
        try:
            resposta = self.context.request.get(url, timeout=90_000, ignore_https_errors=True)
            if not resposta.ok:
                raise AutomacaoErro(f"O download do PDF falhou (HTTP {resposta.status}).")
            corpo = resposta.body()
        except AutomacaoErro:
            raise
        except Exception as exc_pw:
            erro_pw = exc_pw
            self.log(f"⚠️ MC1: download direto Playwright falhou ({exc_pw}); tentando urllib SSL resiliente...")

        if not corpo:
            try:
                status_fb, _hdrs_fb, corpo_fb = self._baixar_pdf_urllib_resiliente(url, timeout_s=90.0)
                if status_fb >= 400:
                    raise AutomacaoErro(f"O download do PDF falhou (HTTP {status_fb}).")
                corpo = corpo_fb
            except AutomacaoErro:
                raise
            except Exception as exc_url:
                if erro_pw is not None:
                    raise AutomacaoErro(
                        f"Falha no download do PDF (Playwright: {erro_pw} | urllib: {exc_url})."
                    ) from exc_url
                raise

        if not corpo.startswith(b"%PDF"):
            raise AutomacaoErro("A resposta do MC1 não é um PDF válido.")

        fd, caminho = tempfile.mkstemp(prefix="rpa_notas_", suffix=".pdf")
        with os.fdopen(fd, "wb") as arquivo:
            arquivo.write(corpo)
        self.log(f"📥 MC1: PDF baixado ({len(corpo) / 1024:.0f} KB).")
        return caminho

    def imprimir_popup_auto(self, popup) -> None:
        """
        Imprime o PDF diretamente na impressora padrão do Windows, sem abrir diálogos do navegador.
        Depois que a impressão começa, nenhuma falha dispara repetição (evita duplicar notas).
        """
        verificar_continuacao(self.stop_event)

        if MODO_TESTE_SEM_IMPRESSORA:
            caminho_teste = None
            try:
                caminho_teste = self._baixar_pdf_para_arquivo(popup)
                destino, tamanho = guardar_pdf_teste(caminho_teste, self.log, "MC1_PDF_FALLBACK")
                self.log(
                    f"✅ TESTE MC1: PDF validado ({tamanho / 1024:.0f} KB) e guardado em '{destino}'. "
                    "Nenhum job de impressão foi enviado."
                )
            finally:
                try:
                    popup.close()
                except Exception:
                    pass
                if caminho_teste:
                    try:
                        os.remove(caminho_teste)
                    except Exception:
                        pass
            return

        caminho = None
        if not motor_impressao_pdf_disponivel():
            raise AutomacaoErro(
                "nenhum motor de impressão silenciosa instalado. "
                "Instale pypdfium2 + pillow ou coloque SumatraPDF.exe ao lado do programa. "
                "O fluxo foi bloqueado para NÃO abrir a tela 'Salvar saída da impressão'."
            )
        caminho = self._baixar_pdf_para_arquivo(popup)

        try:
            self.impressao_iniciada = True
            escala_doc = "tamanho_real" if self._eh_danfe_nota_fiscal(caminho) else "ajustar"
            tipo_doc = "Nota Fiscal" if escala_doc == "tamanho_real" else "Pix/Boleto"
            paginas = imprimir_pdf_arquivo(caminho, self.log, self.impressora_notas or None, modo_escala=escala_doc)
            detalhe = f"{paginas} página(s) [{tipo_doc} - {escala_doc}]" if paginas else f"PDF [{tipo_doc}]"
            destino = obter_impressora_padrao_windows() or self.impressora_notas or "impressora padrão do Windows"
            self.log(f"✅ MC1: {detalhe} enviado(s) diretamente para '{destino}'.")
        finally:
            try:
                popup.close()
            except Exception:
                pass
            try:
                os.remove(caminho)
            except Exception:
                pass

    def verificar_heartbeat_sessao(self, usuario: str = "", senha: str = "", dominio: str = "") -> bool:
        """Verifica se a sessão do portal MC1 permanece ativa e responsiva antes da próxima placa."""
        try:
            if self.page is None or self.page.is_closed():
                self.log("⚠️ Heartbeat MC1: página fechada ou indisponível; recuperando sessão...")
                self.recuperar_sessao(usuario, senha, dominio)
                return False

            url_atual = str(self.page.url or "").lower()
            if any(k in url_atual for k in ("login", "logoff", "timeout", "sessaoexpirada", "expired")):
                self.log("⚠️ Heartbeat MC1: sessão expirada ou na tela de login; restabelecendo...")
                self.recuperar_sessao(usuario, senha, dominio)
                return False

            frame = self.frame_principal()
            if frame is None:
                self.log("⚠️ Heartbeat MC1: frame principal inacessível; restabelecendo...")
                self.recuperar_sessao(usuario, senha, dominio)
                return False

            return True
        except Exception as exc:
            self.log(f"⚠️ Heartbeat MC1: instabilidade detectada ({exc}); recuperando sessão...")
            try:
                self.recuperar_sessao(usuario, senha, dominio)
            except Exception:
                pass
            return False

    def processar_notas_por_placa(
        self,
        placa: str,
        usuario: str,
        senha: str,
        dominio: str,
        canais_sem_placa: Optional[list[str]] = None,
        canal_veiculo: str = "",
    ) -> None:
        """MC1: imprime notas por placa; SEM PLACA usa o CANAL para filtrar as rotas retornadas."""
        placa = normalizar(placa)
        busca_sem_placa = placa == "SEM PLACA"
        if placa_indisponivel(placa) and not busca_sem_placa:
            raise AutomacaoErro(
                f"Placa inválida/ausente ('{placa or '(vazia)'}'). Pesquisa MC1 bloqueada para evitar "
                "selecionar documentos de outros veículos."
            )
        if busca_sem_placa:
            canais_sem_placa = list(dict.fromkeys(normalizar(c) for c in (canais_sem_placa or []) if normalizar(c)))
            if not canais_sem_placa or any(c not in {"ASE", "TRAD"} for c in canais_sem_placa):
                raise AutomacaoErro(
                    "MC1 SEM PLACA: não há CANAL ASE/TRAD válido para filtrar as rotas. "
                    "A seleção/PDF foi bloqueada para evitar imprimir documentos de outro canal."
                )
            self.log(
                "🧭 MC1 SEM PLACA: a pesquisa será filtrada por CANAL — "
                + ", ".join(canais_sem_placa)
                + ". ASE = rotas 5000–6000; TRAD = rotas 7000–8000."
            )
        else:
            canais_sem_placa = None

        self.impressao_iniciada = False

        self.verificar_heartbeat_sessao(usuario, senha, dominio)
        self.preparar_foco(self.page)

        is_trad = str(canal_veiculo).strip().upper() == "TRAD" or (
            bool(canais_sem_placa) and any("TRAD" in str(c).upper() for c in canais_sem_placa)
        )
        if is_trad and not self._trad_filtro_configurado:
            self.log("🚚 MC1 (Canal TRAD): primeiro veículo TRAD da sessão detectado. Aplicando filtro 'Tipo de Rota' = 'Pre-venda'...")
            self._configurar_filtro_trad_prevenda()
            self._trad_filtro_configurado = True

        self.log(
            f"🔎 MC1: pesquisando PLACA '{placa}' — data de entrega = "
            f"{self.data_entrega.strftime('%d/%m/%Y')}."
        )
        quantidade = self.pesquisar(placa)
        self.log(
            f"☑️ MC1: {quantidade} resultado(s) carregado(s) para a PLACA '{placa}'. "
            + ("Agora vou filtrar e marcar somente as rotas permitidas pelo CANAL." if busca_sem_placa
               else "Somente agora vou marcar tudo e conferir NF/Pix/Boleto.")
        )
        self.selecionar_resultados_e_gerar_pdf(canais_sem_placa=canais_sem_placa, canal_veiculo=canal_veiculo)
        self.log(
            f"✅ MC1: {'PDFs gerados/validados (TESTE SEM IMPRESSORA)' if MODO_TESTE_SEM_IMPRESSORA else 'notas da placa ' + repr(placa) + ' impressas.'}"
        )

    def recuperar_sessao(self, usuario: str, senha: str, dominio: str) -> None:
        """Recupera o portal; se o processo do navegador caiu, recria-o pelo padrão do Windows."""
        self.log("♻️ Recuperando a sessão do sistema...")
        try:
            pagina_fechada = self.page is None or self.page.is_closed()
        except Exception:
            pagina_fechada = True
        if not self._browser_conectado() or self.context is None or pagina_fechada:
            self._reconectar_navegador_padrao(esperar=True)
        self.fazer_login(usuario, senha, dominio)
        # Uma recuperação pode recriar a página/modal; só nesse caso reconfiguramos as opções.
        self._pdf_opcoes_configuradas = False
        self._pdf_modo_configurado = None
        self._trad_filtro_configurado = False
        self.preparar_pagina()

    def fechar(self) -> None:
        try:
            self._limpar_capturas()
        except Exception:
            pass

        try:
            if self.context is not None:
                self.context.close()
        except Exception:
            pass
        finally:
            self.context = None

        try:
            if self.browser is not None:
                self.browser.close()
        except Exception:
            pass
        finally:
            self.browser = None

        try:
            if self.playwright is not None:
                self.playwright.stop()
        except Exception:
            pass
        finally:
            self.playwright = None
            self.page = None


# =========================================================
# MOTOR PRINCIPAL
# =========================================================
# V10.21 — TRATATIVA DE PENDÊNCIAS
# Quando o MC1 não consegue concluir as notas de um veículo, a automação NÃO para: pula para o
# próximo e, ao final, devolve a lista dos veículos pulados/com erro (no log e em um CSV).
PASTA_RELATORIOS = APP_DIR / "RELATORIOS"
# Se o MC1 falhar de forma inesperada (não "sem notas") em tantos veículos SEGUIDOS, algo está
# quebrado (navegador/sessão): interrompe em vez de percorrer a planilha inteira falhando.
MAX_FALHAS_MC1_CONSECUTIVAS = 3

SITUACAO_SEM_PLACA = "PULADO - sem placa"
SITUACAO_SEM_NOTAS = "SEM NOTAS NO MC1"
SITUACAO_ERRO_MC1 = "ERRO NO MC1"
SITUACAO_ERRO_ESPELHO = "ERRO NA IMPRESSÃO DO ESPELHO"
SITUACAO_NAO_PROCESSADO = "NAO PROCESSADO"


def gerar_relatorio_pendencias(pendencias: list[dict[str, str]], log: LogFn) -> Optional[str]:
    """Escreve no log a lista final de veículos que precisam de atenção e salva um CSV (abre no Excel)."""
    if not pendencias:
        log("✅ RELATÓRIO FINAL: nenhum veículo pendente — todos foram processados.")
        return None

    log("=" * 78)
    log(f"📋 RELATÓRIO FINAL — {len(pendencias)} VEÍCULO(S) PRECISAM DE ATENÇÃO:")
    for numero, p in enumerate(pendencias, start=1):
        log(
            f"   {numero:>2}. {p['veiculo']} | placa {p['placa']} | {p['situacao']} | {p['motivo']}"
        )

    try:
        PASTA_RELATORIOS.mkdir(parents=True, exist_ok=True)
        caminho = PASTA_RELATORIOS / f"PENDENCIAS_{time.strftime('%Y%m%d_%H%M%S')}.csv"
        # utf-8-sig + ponto e vírgula: o Excel em português abre com acentos e colunas corretos.
        with caminho.open("w", encoding="utf-8-sig", newline="") as arquivo:
            escritor = csv.writer(arquivo, delimiter=";")
            escritor.writerow(
                ["Veiculo (V2)", "Placa", "Canal", "Linha(s) da planilha", "Espelho do Excel", "Situacao", "Motivo"]
            )
            for p in pendencias:
                escritor.writerow(
                    [p["veiculo"], p["placa"], p["canal"], p["linhas"], p["espelho"], p["situacao"], p["motivo"]]
                )
        log(f"📄 Relatório salvo em: {caminho}")
        return str(caminho)
    except Exception as exc:
        log(f"⚠️ Não consegui salvar o relatório em arquivo ({exc}); a lista acima no log continua válida.")
        return None


def executar_automacao(
    caminho_excel: str,
    aba_principal: str,
    aba_rotas: str,
    usuario: str,
    senha: str,
    dominio: str,
    log_callback: Optional[LogFn] = None,
    progress_callback: Optional[ProgressFn] = None,
    stop_event: Optional[threading.Event] = None,
    impressora_espelhos: str = "",
    impressora_notas: str = "",
    usar_area_virtual: bool = True,
    data_entrega: Optional[str] = None,
    navegador_mc1: str = "auto",
    filtro_canal: str = "TODOS",
    veiculo_inicial: str = "",
    modo_escala: str = "tamanho_real",
) -> dict[str, Any]:
    """
    Fluxo PRINCIPAL por VEÍCULO/PLACA.

    Para cada veículo, na ordem em que aparece na BASE IMP.:
        1. Usa o valor de V2 diretamente como entrada do macro Ctrl+B.
        2. O macro processa o espelho do veículo sem consulta à CONTAGEM DE CESTOS.
        3. Depois da etapa do espelho, pesquisa a PLACA no MC1 usando a data escolhida no painel.
        4. Aguarda resultados, marca tudo, confere NF/Pix/Boleto e só então usa PDF -> opções -> GERAR -> impressão.
        5. Depois de concluir o MC1 do veículo, abre nova aba limpa antes do próximo.

    Isso evita misturar veículos e evita pesquisar o mesmo veículo/placa várias vezes
    quando a placa aparece repetida na BASE IMP.
    """
    def log(msg: str) -> None:
        print(msg, flush=True)
        if log_callback:
            log_callback(msg)

    if not usuario or not str(usuario).strip():
        raise AutomacaoErro(
            "Usuário não informado. Preencha o usuário no painel antes de iniciar."
        )

    if not senha:
        raise AutomacaoErro(
            "Senha não informada. Preencha a senha no painel ou configure MC1_SENHA."
        )

    if data_entrega:
        try:
            texto_data = str(data_entrega).strip()
            if "/" in texto_data:
                partes = [int(parte) for parte in texto_data.split("/")]
                if len(partes) != 3:
                    raise ValueError("formato esperado DD/MM/AAAA")
                data_entrega_obj = date(partes[2], partes[1], partes[0])
            else:
                data_entrega_obj = date.fromisoformat(texto_data)
        except Exception as exc:
            raise AutomacaoErro(
                f"Data de entrega inválida '{data_entrega}'. Use DD/MM/AAAA."
            ) from exc
    else:
        data_entrega_obj = date.today() + timedelta(days=1)

    vdesktop = VirtualDesktopController(usar_area_virtual, log)
    excel = ExcelController(caminho_excel, aba_principal, aba_rotas, log, impressora_espelhos, vdesktop)
    site = SiteController(
        log, stop_event, impressora_notas, vdesktop,
        data_entrega=data_entrega_obj, navegador_mc1=navegador_mc1,
        modo_escala=modo_escala,
    )
    if MODO_TESTE_SEM_IMPRESSORA:
        log("🧪 MODO TESTE SEM IMPRESSORA: nenhum espelho ou PDF será enviado para uma impressora.")
        log("🧪 TESTE V10.21: a UserForm do Ctrl+B será mantida aberta e reutilizada entre veículos para evitar reexecutar o macro a cada V2.")
        log("☑️ V10.20: a cada veículo as notas da tabela do MC1 são marcadas e conferidas (marcadas == total) antes de PDF/GERAR.")
        log("📋 V10.21: veículo sem notas/com erro no MC1 é PULADO; no final sai o relatório de pendências (log + CSV em RELATORIOS).")
        log("🧭 V10.26: SEM PLACA imprime espelho normalmente; no MC1 filtra ASE 5000–6000 e TRAD 7000–8000, verificando a seleção antes do PDF.")
        log(f"📁 PDFs gerados pelo MC1 serão guardados em: {PASTA_SAIDA_TESTE}")
    else:
        log(f"🖨️ Impressão: será usada a impressora padrão do Windows '{resolver_impressora_saida()}'.")
    log(f"📅 Data de entrega escolhida para o MC1: {data_entrega_obj.strftime('%d/%m/%Y')}.")

    inicio_execucao = time.time()
    estatisticas = {
        "linhas": 0,
        "veiculos": 0,
        "excel_ok": 0,
        "espelhos": 0,
        "excel_falha": 0,
        "site_ok": 0,
        "site_falha": 0,
        "itens_falha": 0,
        "pendencias": 0,
        "pendencias_resumo": [],
        "relatorio_pendencias": "",
    }

    # V10.21 — controle de pendências (veículos pulados/com erro) para o relatório final.
    pendencias: list[dict[str, str]] = []
    ordem_relatorio: list[str] = []
    grupos_relatorio: dict[str, dict[str, Any]] = {}
    tratados: set[str] = set()
    motivo_interrupcao = ""
    falhas_mc1_consecutivas = 0
    rotulo_espelho_ok = "preparado (teste)" if MODO_TESTE_SEM_IMPRESSORA else "impresso"

    def registrar_pendencia(veiculo: str, situacao: str, motivo: str, espelho: Optional[str] = None) -> None:
        grupo_p = grupos_relatorio.get(veiculo, {})
        pendencias.append({
            "veiculo": veiculo,
            "placa": str(grupo_p.get("placa") or "-"),
            "canal": ", ".join(grupo_p.get("canais", [])) or "-",
            "linhas": ", ".join(map(str, grupo_p.get("linhas", []))) or "-",
            "espelho": espelho if espelho is not None else rotulo_espelho_ok,
            "situacao": situacao,
            "motivo": " ".join(str(motivo).split()),
        })

    try:
        verificar_continuacao(stop_event)
        vdesktop.prepare()
        excel.abrir()

        registros_originais = excel.carregar_registros()
        filtro_normalizado = normalizar(filtro_canal or "TODOS")
        if filtro_normalizado in {"TODOS", "AMBOS", "AMBOS (ASE + TRAD)", "TODOS OS CANAIS"}:
            filtro_normalizado = "TODOS"
            registros = list(registros_originais)
        elif filtro_normalizado in {"ASE", "SOMENTE ASE"}:
            filtro_normalizado = "ASE"
            registros = [r for r in registros_originais if normalizar(r[1]) == "ASE"]
        elif filtro_normalizado in {"TRAD", "SOMENTE TRAD"}:
            filtro_normalizado = "TRAD"
            registros = [r for r in registros_originais if normalizar(r[1]) == "TRAD"]
        else:
            raise AutomacaoErro(f"Filtro de canal não reconhecido: '{filtro_canal}'.")

        log(
            f"🔎 Filtro de CANAL selecionado: {filtro_normalizado}. "
            f"Registros encontrados: {len(registros)} de {len(registros_originais)}."
        )
        if not registros:
            raise AutomacaoErro(
                f"Nenhum registro válido encontrado para o filtro CANAL '{filtro_normalizado}' "
                f"na aba '{aba_principal}'."
            )

        # ---------------------------------------------------------
        # AGRUPAMENTO POR VEÍCULO (V2)
        # ---------------------------------------------------------
        # BASE IMP.
        #   A = CANAL
        #   B = V2 (texto enviado diretamente ao macro Ctrl+B para imprimir o espelho do veículo)
        #   C = PLACA (usada somente para pesquisar as notas do MC1)
        # Em nenhum canal consultamos a planilha/relatório CONTAGEM DE CESTOS.
        grupos: dict[str, dict[str, Any]] = {}
        ordem_veiculos: list[str] = []

        for linha_excel, canal, rota_v2, placa in registros:
            canal = normalizar(canal)
            veiculo_v2 = normalizar(rota_v2)
            placa = normalizar(placa)

            if not veiculo_v2:
                raise AutomacaoErro(
                    f"Linha {linha_excel}: V2/veículo vazio. "
                    "Não é possível determinar o espelho do veículo."
                )
            if not placa:
                raise AutomacaoErro(
                    f"Linha {linha_excel}: placa vazia. "
                    "Não é possível determinar as notas do MC1."
                )

            if veiculo_v2 not in grupos:
                grupos[veiculo_v2] = {
                    "linhas": [],
                    "canais": [],
                    "placas": [],
                    "placa": placa,
                }
                ordem_veiculos.append(veiculo_v2)

            grupo = grupos[veiculo_v2]
            grupo["linhas"].append(linha_excel)
            if canal not in grupo["canais"]:
                grupo["canais"].append(canal)
            if placa not in grupo["placas"]:
                grupo["placas"].append(placa)

            # O mesmo V2 com placas diferentes é ambíguo: não é seguro decidir
            # qual placa deve ser usada no MC1. Interrompemos antes de imprimir
            # notas potencialmente pertencentes a outro veículo.
            if grupo["placa"] != placa:
                raise AutomacaoErro(
                    f"V2 '{veiculo_v2}' aparece associado a mais de uma placa: "
                    f"{', '.join(grupo['placas'])}. "
                    "Corrija a BASE IMP. antes de iniciar a impressão. "
                    "Nenhuma nota será escolhida por tentativa."
                )

        if not ordem_veiculos:
            raise AutomacaoErro("Nenhum veículo/V2 válido foi montado a partir da BASE IMP.")

        # Permite começar a partir de um V2 escolhido no painel (inclusive).
        # Os veículos anteriores ficam fora do relatório porque foram intencionalmente ignorados.
        veiculo_inicial_normalizado = normalizar(veiculo_inicial)
        if veiculo_inicial_normalizado:
            indice_inicio = next(
                (i for i, nome in enumerate(ordem_veiculos) if normalizar(nome) == veiculo_inicial_normalizado),
                None,
            )
            if indice_inicio is None:
                raise AutomacaoErro(
                    f"O veículo inicial '{veiculo_inicial}' não foi encontrado entre os veículos "
                    f"do filtro CANAL '{filtro_normalizado}'. Atualize a lista ou escolha outro V2."
                )
            if indice_inicio > 0:
                log(
                    f"⏭️ Início solicitado em '{ordem_veiculos[indice_inicio]}': "
                    f"{indice_inicio} veículo(s) anterior(es) serão ignorados nesta execução."
                )
            ordem_veiculos = ordem_veiculos[indice_inicio:]

        estatisticas["veiculos"] = len(ordem_veiculos)
        estatisticas["linhas"] = sum(len(grupos[v].get("linhas", [])) for v in ordem_veiculos)
        grupos_relatorio.update({v: grupos[v] for v in ordem_veiculos})
        ordem_relatorio.extend(ordem_veiculos)
        log(
            f"🚛 Veículos únicos a processar: {len(ordem_veiculos)} "
            f"(CANAL={filtro_normalizado}; início={'primeiro' if not veiculo_inicial_normalizado else veiculo_inicial_normalizado}; "
            f"ordem V2: {', '.join(ordem_veiculos)})"
        )

        # V10.15: não abrir CONTAGEM DE CESTOS. O macro Ctrl+B recebe V2 diretamente
        # e é responsável por processar o espelho do veículo inteiro.
        log("🪞 V10.15: os espelhos serão enviados diretamente de V2 ao macro Ctrl+B; CONTAGEM DE CESTOS não será acessado.")

        # =========================================================
        # PROCESSAMENTO: UM VEÍCULO COMPLETO POR VEZ
        # =========================================================
        site_iniciado = False
        total_veiculos = len(ordem_veiculos)

        # O MC1 só é iniciado depois que o primeiro veículo tiver seus espelhos concluídos.
        for indice_veiculo, veiculo_v2 in enumerate(ordem_veiculos, start=1):
            verificar_continuacao(stop_event)

            grupo = grupos[veiculo_v2]
            canais = list(grupo["canais"])
            placas = list(grupo["placas"])
            placa = str(grupo["placa"])
            linhas_veiculo = list(grupo["linhas"])

            log("=" * 78)
            log(
                f"🚛 VEÍCULO {indice_veiculo}/{total_veiculos}: {veiculo_v2} "
                f"| placa MC1: {placa} "
                f"| canal(is): {', '.join(canais) or '-'} "
                f"| linha(s): {', '.join(map(str, linhas_veiculo))}"
            )

            # SEM PLACA: imprimir o espelho como de costume; no MC1 pesquisar SEM PLACA e filtrar rotas pelo CANAL.
            # Outros marcadores de placa ausente (vazio, N/A, etc.) continuam sendo pulados por segurança.
            if placa_indisponivel(placa) and placa != "SEM PLACA":
                motivo_sem_placa = (
                    f"coluna PLACA = '{placa or '(vazia)'}'; espelho e notas MC1 não foram processados "
                    "porque a placa está vazia ou usa um marcador diferente de SEM PLACA"
                )
                log(
                    f"⏭️ VEÍCULO {veiculo_v2} PULADO: placa '{placa or '(vazia)'}'. "
                    "Como não é SEM PLACA nem uma placa válida, não serão impressos espelhos nem acessado o MC1."
                )
                estatisticas["itens_falha"] += 1
                estatisticas["site_falha"] += 1
                registrar_pendencia(
                    veiculo_v2,
                    SITUACAO_SEM_PLACA,
                    motivo_sem_placa,
                    espelho="PULADO - nenhum espelho enviado",
                )
                tratados.add(veiculo_v2)
                if progress_callback:
                    progress_callback(indice_veiculo, total_veiculos)
                if indice_veiculo < total_veiculos:
                    log("➡️ Avançando para o próximo veículo sem imprimir espelho nem pesquisar no MC1.")
                    time.sleep(INTERVALO_ENTRE_VEICULOS)
                continue

            # -----------------------------------------------------
            # DETERMINAÇÃO DOS ESPELHOS — V2 DIRETO AO MACRO
            # -----------------------------------------------------
            # O usuário confirmou que o macro Ctrl+B recebe o identificador V2
            # e imprime o espelho do veículo inteiro. Não consultamos CONTAGEM DE CESTOS.
            canais_aceitos = {"ASE", "TRAD"}
            canais_nao_suportados = [canal for canal in canais if canal not in canais_aceitos]
            if canais_nao_suportados:
                raise AutomacaoErro(
                    f"Veículo '{veiculo_v2}' possui canal(is) não suportado(s): {canais_nao_suportados}."
                )

            rotas_espelhos = [veiculo_v2]
            if MODO_TESTE_SEM_IMPRESSORA:
                log(
                    f"🧪 V2 DIRETO: '{veiculo_v2}' será digitado no macro Ctrl+B para validar o formulário; "
                    "o botão IMPRIMIR será pulado (sem CONTAGEM DE CESTOS e sem job real)."
                )
            else:
                log(
                    f"🪞 V2 DIRETO: '{veiculo_v2}' será digitado uma vez no macro Ctrl+B "
                    "para imprimir o espelho completo do veículo (sem consultar CONTAGEM DE CESTOS)."
                )

            if progress_callback:
                progress_callback(indice_veiculo - 1, total_veiculos)

            # -----------------------------------------------------
            # ETAPA 1: TODOS OS ESPELHOS DO VEÍCULO
            # -----------------------------------------------------
            log(f"🪞 ETAPA 1/2 — ESPelhos do veículo {veiculo_v2}")
            espelhos_veiculo = 0
            falhas_espelhos_veiculo = 0
            erro_espelho = ""
            falha_excel_contabilizada = False

            try:
                excel.reabrir_se_necessario()
                jobs_espelhos_antes = set()
                if not MODO_TESTE_SEM_IMPRESSORA:
                    # Snapshot dos jobs existentes para aguardar somente os jobs que este veículo adicionar.
                    jobs_espelhos_antes = excel.ids_jobs_fila_espelhos()
                log(
                    f"🪞 Excel: iniciando macro CTRL+B para {len(rotas_espelhos)} espelho(s) "
                    f"do veículo {veiculo_v2}."
                )
                espelhos_veiculo = excel.imprimir_rotas_com_macro_ctrl_b(
                    rotas_espelhos,
                    veiculo_v2,
                    stop_event,
                )
                # O MC1 só começa depois de a fila dos espelhos ficar concluída (modo normal),
                # ou depois do intervalo de estabilização (modo teste sem jobs reais).
                excel.aguardar_espelhos_concluidos(veiculo_v2, jobs_espelhos_antes, stop_event)
                estatisticas["excel_ok"] += espelhos_veiculo
                estatisticas["espelhos"] += espelhos_veiculo
                if MODO_TESTE_SEM_IMPRESSORA:
                    log(
                        f"✅ TESTE: formulário do veículo {veiculo_v2} foi preparado e fechado "
                        "sem enviar impressão real."
                    )
                else:
                    log(
                        f"✅ Excel: todos os {espelhos_veiculo} espelho(s) do veículo "
                        f"{veiculo_v2} foram enviados para impressão."
                    )
            except Exception as exc:
                erro_espelho = str(exc) or exc.__class__.__name__
                # V9: aproveita a contagem parcial (antes aparecia "0/N" mesmo com espelhos já impressos).
                espelhos_veiculo = max(
                    espelhos_veiculo,
                    int(getattr(excel, "ultimo_total_impressos", 0) or 0),
                )
                falhas_espelhos_veiculo = len(rotas_espelhos) - espelhos_veiculo
                falhas_espelhos_veiculo = max(1, falhas_espelhos_veiculo)
                estatisticas["excel_falha"] += falhas_espelhos_veiculo
                falha_excel_contabilizada = True
                log(
                    f"❌ Excel: não foi possível concluir todos os espelhos de {veiculo_v2}: {exc}"
                )

            rotulo_resumo = "preparados para teste (sem imprimir)" if MODO_TESTE_SEM_IMPRESSORA else "impressos"
            log(
                f"📋 RESUMO ESPELHOS {veiculo_v2}: "
                f"{espelhos_veiculo}/{len(rotas_espelhos)} {rotulo_resumo}"
                + (f" | falhas={falhas_espelhos_veiculo}" if falhas_espelhos_veiculo else "")
            )

            verificar_continuacao(stop_event)

            # Se o espelho falhou, registrar a pendência e seguir ao próximo V2.
            # Não acessar o MC1 para este veículo para evitar imprimir notas sem espelho.
            if espelhos_veiculo != len(rotas_espelhos) or falhas_espelhos_veiculo:
                quantidade_falhas_espelho = max(1, falhas_espelhos_veiculo)
                estatisticas["itens_falha"] += quantidade_falhas_espelho
                if not falha_excel_contabilizada:
                    estatisticas["excel_falha"] += quantidade_falhas_espelho
                descricao = "preparado(s)" if MODO_TESTE_SEM_IMPRESSORA else "impresso(s)"
                motivo_falha_espelho = (
                    f"somente {espelhos_veiculo}/{len(rotas_espelhos)} espelho(s) foram {descricao}; "
                    f"falhas contabilizadas={max(1, falhas_espelhos_veiculo)}. "
                    f"Detalhe: {erro_espelho or 'a rotina não confirmou a conclusão da impressão'}"
                )
                registrar_pendencia(
                    veiculo_v2,
                    SITUACAO_ERRO_ESPELHO,
                    motivo_falha_espelho,
                    espelho=f"{espelhos_veiculo}/{len(rotas_espelhos)} — falha",
                )
                tratados.add(veiculo_v2)
                if progress_callback:
                    progress_callback(indice_veiculo, total_veiculos)
                log(
                    f"⛔ VEÍCULO {veiculo_v2} FALHOU no espelho do Excel: {erro_espelho}. Acionando Supervisor IA..."
                )
                raise AutomacaoErro(
                    f"Falha ao imprimir espelho do veículo {veiculo_v2} no Excel: {motivo_falha_espelho}"
                )

            if MODO_TESTE_SEM_IMPRESSORA:
                log(
                    f"✅ TESTE: formulário do veículo {veiculo_v2} preparado com sucesso, sem impressão real. "
                    "Liberando a etapa de geração/validação dos PDFs do MC1."
                )
            else:
                log(
                    f"✅ TODOS os {len(rotas_espelhos)} espelho(s) do veículo {veiculo_v2} "
                    "foram impressos com sucesso. Liberando etapa de notas no MC1."
                )

            # -----------------------------------------------------
            # ETAPA 2: NOTAS DO VEÍCULO NO MC1
            # -----------------------------------------------------
            if not site_iniciado:
                site.iniciar()
                site.fazer_login(usuario, senha, dominio)
                site.preparar_pagina()
                site_iniciado = True
                log("🌐 MC1 iniciado somente após a conclusão dos espelhos do primeiro veículo.")

            log(f"📄 ETAPA 2/2 — NOTAS MC1 do veículo {veiculo_v2}")
            log(
                f"🚛 MC1: pesquisando a PLACA '{placa}' "
                f"com a data de entrega {data_entrega_obj.strftime('%d/%m/%Y')}."
            )
            if placa == "SEM PLACA":
                log(
                    "🧭 MC1 SEM PLACA: o espelho já foi processado; vou selecionar por CANAL: "
                    + ", ".join(canais)
                    + ". ASE = 5000–6000; TRAD = 7000–8000."
                )

            notas_ok = False
            sem_notas = False
            erro_final = ""
            for tentativa in range(1, 3):
                verificar_continuacao(stop_event)
                try:
                    site.processar_notas_por_placa(
                        placa,
                        usuario,
                        senha,
                        dominio,
                        canais_sem_placa=canais if placa == "SEM PLACA" else None,
                        canal_veiculo=canais[0] if canais else "",
                    )
                    notas_ok = True
                    estatisticas["site_ok"] += 1
                    log(
                        f"✅ MC1 do veículo {veiculo_v2} / placa {placa}: "
                        + ("PDFs gerados/validados para teste; nenhuma impressão enviada." if MODO_TESTE_SEM_IMPRESSORA else "notas impressas.")
                    )
                    break
                except SemNotasMC1 as exc:
                    # Resultado determinístico: não há o que repetir nem sessão a recuperar.
                    log(f"⚠️ MC1: sem notas disponíveis para a placa {placa}: {exc}")
                    sem_notas = True
                    erro_final = str(exc)
                    break
                except Exception as exc:
                    if parar_solicitado(stop_event):
                        raise  # o usuário clicou em PARAR: não é falha do veículo
                    log(
                        f"⚠️ MC1: falha nas notas da placa {placa} "
                        f"(tentativa {tentativa}/2): {exc}"
                    )
                    erro_final = str(exc)
                    if site.impressao_iniciada:
                        log(
                            "🛑 MC1: a impressão já foi iniciada; não vou tentar novamente para evitar duplicação. Confira a fila."
                        )
                        erro_final += " (a impressão já havia sido iniciada: confira a fila antes de reimprimir)"
                        break
                    if tentativa < 2:
                        try:
                            site.recuperar_sessao(usuario, senha, dominio)
                        except Exception as recovery_exc:
                            log(f"❌ Falha ao recuperar sessão do MC1: {recovery_exc}")

            if not notas_ok:
                # V10.21: NÃO interrompe a automação. Registra, deixa o MC1 pronto e segue para o próximo.
                estatisticas["site_falha"] += 1
                estatisticas["itens_falha"] += 1
                if sem_notas:
                    situacao = SITUACAO_SEM_NOTAS
                    falhas_mc1_consecutivas = 0  # o MC1 está funcionando; só não há notas
                    log(
                        f"⛔ MC1: veículo {veiculo_v2} / placa {placa} SEM NOTAS disponíveis — "
                        "PULADO; entra no relatório final."
                    )
                else:
                    situacao = SITUACAO_ERRO_MC1
                    falhas_mc1_consecutivas += 1
                    log(
                        f"⛔ MC1: veículo {veiculo_v2} / placa {placa} falhou nas 2 tentativas: {erro_final}"
                    )
                    registrar_pendencia(veiculo_v2, situacao, erro_final or "falha não detalhada")
                    # DISPARA ERRO PARA ACIONAR IMEDIATAMENTE O SUPERVISOR IA!
                    raise AutomacaoErro(
                        f"Falha técnica nas notas do veículo {veiculo_v2} (placa '{placa}') no MC1: {erro_final}"
                    )

            falhas_mc1_consecutivas = 0
            tratados.add(veiculo_v2)
            if progress_callback:
                progress_callback(indice_veiculo, total_veiculos)

            log(
                f"🏁 VEÍCULO {veiculo_v2} FINALIZADO — "
                f"espelhos={espelhos_veiculo}/{len(rotas_espelhos)} | "
                f"notas_mc1=OK | placa={placa}"
            )

            # Mantém a mesma instância, janela e página do MC1 durante toda a execução.
            # O próximo veículo seguirá pelo Excel; depois, pesquisar() substituirá a placa
            # anterior no campo Pesquisar sem abrir/fechar o navegador ou refazer o login.
            if site_iniciado:
                log("🌐 MC1: navegador e sessão mantidos abertos; mantendo a janela do seu navegador entre veículos.")
                log("↩️ Excel: retornando ao fluxo do próximo veículo; o MC1 ficará aberto em segundo plano.")
                if indice_veiculo < total_veiculos:
                    log(f"⏳ Aguardando {INTERVALO_ENTRE_VEICULOS:.1f}s antes de iniciar os espelhos do próximo veículo...")
                    time.sleep(INTERVALO_ENTRE_VEICULOS)

            log("➡️ Avançando para o próximo veículo; a próxima placa será preenchida no mesmo campo Pesquisar do MC1.")

        verificar_continuacao(stop_event)
        duracao_total_lote = time.time() - inicio_execucao
        min_tot = int(duracao_total_lote // 60)
        seg_tot = int(duracao_total_lote % 60)

        # Contagens detalhadas por canal
        total_ase = sum(1 for p in ordem_relatorio if "ASE" in str(grupos_relatorio.get(p, {}).get("canais", [])))
        total_trad = max(0, estatisticas["site_ok"] - total_ase)

        bloco_executivo = f"""
======================================================================
📊 RELATÓRIO EXECUTIVO - LOTE DE PROCESSAMENTO FINALIZADO
======================================================================
⏱️ Tempo Total de Execução: {min_tot:02d}m {seg_tot:02d}s
🚗 Veículos Concluídos: {estatisticas['site_ok']}/{estatisticas['veiculos']}
   • Canal ASE: {total_ase} veículo(s)
   • Canal TRAD / Outros: {total_trad} veículo(s)
📄 Documentos Faturados / Impressos:
   • Espelhos Excel: {estatisticas['espelhos']}
   • Veículos MC1 OK: {estatisticas['site_ok']}
   • Boletos Bancários para ASE: 0 (estritamente suprimidos pela Regra ASE)
📋 Pendências Registradas: {len(pendencias)}
✅ Status Final da Operação: CONCLUÍDO COM SUCESSO
======================================================================
"""
        log(bloco_executivo)

        # Salva o relatório executivo em pasta relatorios/
        try:
            pasta_relatorios = BASE_DIR / "relatorios"
            pasta_relatorios.mkdir(parents=True, exist_ok=True)
            ts_rel = datetime.now().strftime("%Y%m%d_%H%M%S")
            arq_rel = pasta_relatorios / f"relatorio_executivo_{ts_rel}.txt"
            arq_rel.write_text(bloco_executivo.strip(), encoding="utf-8")
            log(f"📁 Relatório executivo salvo em: {arq_rel}")
        except Exception:
            pass

        return estatisticas

    except BaseException as exc_interrupcao:
        # Guarda o motivo para o relatório e deixa o erro seguir normalmente.
        motivo_interrupcao = str(exc_interrupcao) or exc_interrupcao.__class__.__name__
        raise

    finally:
        # V10.21: relatório final — também quando a execução é interrompida (PARAR ou erro).
        # Mutar `estatisticas` aqui é visível a quem recebeu o dicionário retornado.
        try:
            for veiculo_restante in ordem_relatorio:
                if veiculo_restante not in tratados:
                    registrar_pendencia(
                        veiculo_restante,
                        SITUACAO_NAO_PROCESSADO,
                        f"automação interrompida: {motivo_interrupcao}" if motivo_interrupcao else "automação interrompida",
                        espelho="-",
                    )
            estatisticas["pendencias"] = len(pendencias)
            estatisticas["pendencias_resumo"] = [
                f"{p['veiculo']} ({p['placa']}) — {p['situacao']}" for p in pendencias
            ]
            estatisticas["relatorio_pendencias"] = gerar_relatorio_pendencias(pendencias, log) or ""
        except Exception as exc_relatorio:
            log(f"⚠️ Não consegui montar o relatório de pendências: {exc_relatorio}")
        site.fechar()
        excel.fechar()
        vdesktop.cleanup()

def carregar_config_automacao() -> dict[str, Any]:
    try:
        if CONFIG_AUTOMACAO.is_file():
            dados = json.loads(CONFIG_AUTOMACAO.read_text(encoding="utf-8"))
            return dados if isinstance(dados, dict) else {}
    except Exception:
        pass
    return {}


def _dpapi_proteger_texto(texto: str) -> str:
    """Protege texto com DPAPI do Windows, vinculando-o ao perfil atual do Windows."""
    if os.name != "nt":
        raise RuntimeError("A proteção de credenciais só está disponível no Windows.")
    texto_bytes = str(texto).encode("utf-8")
    if not texto_bytes:
        return ""

    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_ubyte))]

    buffer_entrada = ctypes.create_string_buffer(texto_bytes)
    blob_entrada = DATA_BLOB(len(texto_bytes), ctypes.cast(buffer_entrada, ctypes.POINTER(ctypes.c_ubyte)))
    blob_saida = DATA_BLOB()
    crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(DATA_BLOB), wintypes.LPCWSTR, ctypes.POINTER(DATA_BLOB),
        ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    sucesso = crypt32.CryptProtectData(
        ctypes.byref(blob_entrada), "Automacao MC1 RPA - credencial MC1",
        None, None, None, 0x1, ctypes.byref(blob_saida),
    )
    if not sucesso:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        dados_protegidos = ctypes.string_at(blob_saida.pbData, blob_saida.cbData)
        return base64.b64encode(dados_protegidos).decode("ascii")
    finally:
        if blob_saida.pbData:
            kernel32.LocalFree(ctypes.cast(blob_saida.pbData, ctypes.c_void_p))


def _dpapi_desproteger_texto(texto_protegido: str) -> str:
    """Desprotege credencial DPAPI no mesmo perfil do Windows que a protegeu."""
    if os.name != "nt":
        raise RuntimeError("A proteção de credenciais só está disponível no Windows.")
    from ctypes import wintypes
    dados_protegidos = base64.b64decode(str(texto_protegido).encode("ascii"), validate=True)
    if not dados_protegidos:
        return ""

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_ubyte))]

    buffer_entrada = ctypes.create_string_buffer(dados_protegidos)
    blob_entrada = DATA_BLOB(len(dados_protegidos), ctypes.cast(buffer_entrada, ctypes.POINTER(ctypes.c_ubyte)))
    blob_saida = DATA_BLOB()
    crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(DATA_BLOB), ctypes.POINTER(ctypes.c_wchar_p), ctypes.POINTER(DATA_BLOB),
        ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    sucesso = crypt32.CryptUnprotectData(
        ctypes.byref(blob_entrada), None, None, None, None, 0x1, ctypes.byref(blob_saida),
    )
    if not sucesso:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        dados = ctypes.string_at(blob_saida.pbData, blob_saida.cbData)
        return dados.decode("utf-8")
    finally:
        if blob_saida.pbData:
            kernel32.LocalFree(ctypes.cast(blob_saida.pbData, ctypes.c_void_p))


def salvar_preferencia_credenciais(
    lembrar: bool,
    usuario: Optional[str] = None,
    senha: Optional[str] = None,
) -> tuple[bool, str]:
    """Salva/remova credenciais conforme opção explícita; a senha nunca fica em texto puro."""
    try:
        dados = carregar_config_automacao()
        dados["lembrar_credenciais"] = bool(lembrar)
        for chave in ("usuario", "senha", "password", "senha_mc1", "MC1_USUARIO", "MC1_SENHA"):
            dados.pop(chave, None)

        if not lembrar:
            dados.pop("usuario_mc1_salvo", None)
            dados.pop("senha_mc1_dpapi", None)
        elif usuario is not None and senha is not None:
            usuario_limpo = str(usuario).strip()
            senha_texto = str(senha)
            if not usuario_limpo or not senha_texto:
                return False, "Preencha o usuário e a senha antes de salvá-los."
            dados["usuario_mc1_salvo"] = usuario_limpo
            dados["senha_mc1_dpapi"] = _dpapi_proteger_texto(senha_texto)

        CONFIG_AUTOMACAO.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
        return True, ""
    except Exception as exc:
        return False, str(exc)


def carregar_credenciais_salvas(configuracao: Optional[dict[str, Any]] = None) -> tuple[str, str, bool]:
    """Retorna (usuário, senha, erro_dpapi) somente quando a opção está ativa."""
    dados = configuracao if isinstance(configuracao, dict) else carregar_config_automacao()
    if not bool(dados.get("lembrar_credenciais", False)):
        return "", "", False
    usuario = str(dados.get("usuario_mc1_salvo") or "").strip()
    senha_protegida = str(dados.get("senha_mc1_dpapi") or "")
    if not usuario and not senha_protegida:
        return "", "", False
    if not usuario or not senha_protegida:
        return "", "", True
    try:
        senha = _dpapi_desproteger_texto(senha_protegida)
        if not senha:
            return "", "", True
        return usuario, senha, False
    except Exception:
        return "", "", True



def salvar_config_automacao(
    usar_area_virtual: bool,
    data_entrega: Optional[str] = None,
    navegador_mc1: Optional[str] = None,
    modo_escala_impressao: Optional[str] = None,
) -> None:
    try:
        dados = carregar_config_automacao()
        dados["area_virtual"] = bool(usar_area_virtual)
        if data_entrega:
            dados["data_entrega"] = str(data_entrega)
        if navegador_mc1 is not None:
            dados["navegador_mc1"] = str(navegador_mc1)
        if modo_escala_impressao is not None:
            dados["impressao_modo_escala"] = str(modo_escala_impressao)
        CONFIG_AUTOMACAO.write_text(
            json.dumps(dados, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


# =========================================================
# PAINEL CUSTOMTKINTER (COM COMPONENTES TK AUXILIARES POR COMPATIBILIDADE)
# =========================================================
def ctk_label_compat(master, **kwargs):
    bg = kwargs.pop("bg", kwargs.pop("background", "#f0f0f0"))
    fg = kwargs.pop("fg", kwargs.pop("foreground", "#243447"))
    variable = kwargs.pop("textvariable", None)
    kwargs.pop("activebackground", None)
    kwargs.pop("cursor", None)
    if variable is not None:
        kwargs.setdefault("text", str(variable.get()))
    kwargs.setdefault("bg_color", bg)
    kwargs.setdefault("fg_color", "transparent")
    kwargs.setdefault("text_color", fg)
    widget = ctk.CTkLabel(master, **kwargs)
    if variable is not None:
        try:
            variable.trace_add("write", lambda *_args, w=widget, v=variable: w.configure(text=str(v.get())))
        except Exception:
            pass
    return widget


def ctk_entry_compat(master, **kwargs):
    bg = kwargs.pop("bg", kwargs.pop("background", "#f0f0f0"))
    kwargs.pop("fg", None)
    kwargs.pop("insertbackground", None)
    kwargs.pop("highlightthickness", None)
    kwargs.pop("relief", None)
    kwargs.pop("bd", None)
    kwargs.setdefault("bg_color", bg)
    kwargs.setdefault("fg_color", "#ffffff")
    kwargs.setdefault("border_color", "#b7c5d6")
    kwargs.setdefault("text_color", "#1e293b")
    if "width" in kwargs and isinstance(kwargs["width"], (int, float)):
        kwargs["width"] = max(90, int(kwargs["width"] * 8.5))
    if kwargs.get("state") == "readonly":
        kwargs["state"] = "disabled"
    return ctk.CTkEntry(master, **kwargs)


def ctk_button_compat(master, **kwargs):
    bg = kwargs.pop("bg", kwargs.pop("background", "#1f4e79"))
    fg = kwargs.pop("fg", kwargs.pop("foreground", "#ffffff"))
    hover = kwargs.pop("activebackground", None)
    kwargs.pop("cursor", None)
    kwargs.pop("padx", None)
    kwargs.pop("pady", None)
    kwargs.pop("relief", None)
    kwargs.pop("bd", None)
    kwargs.setdefault("fg_color", bg)
    kwargs.setdefault("hover_color", hover or bg)
    kwargs.setdefault("text_color", fg)
    kwargs.setdefault("corner_radius", 8)
    if "width" in kwargs and isinstance(kwargs["width"], (int, float)):
        kwargs["width"] = max(28, int(kwargs["width"] * 8))
    return ctk.CTkButton(master, **kwargs)


def ctk_checkbox_compat(master, **kwargs):
    bg = kwargs.pop("bg", kwargs.pop("background", "#f0f0f0"))
    kwargs.pop("activebackground", None)
    kwargs.pop("cursor", None)
    kwargs.setdefault("bg_color", bg)
    kwargs.setdefault("fg_color", "#1f4e79")
    kwargs.setdefault("hover_color", "#2e7d32")
    kwargs.setdefault("text_color", "#243447")
    kwargs.setdefault("corner_radius", 5)
    return ctk.CTkCheckBox(master, **kwargs)


def ctk_frame_compat(master, **kwargs):
    bg = kwargs.pop("bg", kwargs.pop("background", "#f0f0f0"))
    kwargs.pop("padx", None)
    kwargs.pop("pady", None)
    return ctk.CTkFrame(master, fg_color=bg, corner_radius=10, **kwargs)


class CTkSectionFrame:
    """Cartão CustomTkinter com título e um contêiner interno para os controles."""
    def __init__(self, master, **kwargs):
        self.title_text = kwargs.pop("text", "")
        title_font = kwargs.pop("font", ("Segoe UI", 10, "bold"))
        bg = kwargs.pop("bg", kwargs.pop("background", "#f0f0f0"))
        padx = kwargs.pop("padx", 10)
        pady = kwargs.pop("pady", 8)
        self.outer = ctk.CTkFrame(
            master,
            fg_color=bg,
            corner_radius=10,
            border_width=1,
            border_color="#d4deea",
            **kwargs,
        )
        self.title_label = ctk.CTkLabel(
            self.outer,
            text=self.title_text,
            font=title_font,
            text_color="#1f4e79",
            fg_color=bg,
            anchor="w",
        )
        self.title_label.pack(anchor="w", padx=12, pady=(8, 0))
        self.content = ctk.CTkFrame(self.outer, fg_color=bg, corner_radius=6)
        self.content.pack(fill="both", expand=True, padx=padx, pady=pady)

    def pack(self, *args, **kwargs):
        return self.outer.pack(*args, **kwargs)

    def grid(self, *args, **kwargs):
        return self.outer.grid(*args, **kwargs)

    def place(self, *args, **kwargs):
        return self.outer.place(*args, **kwargs)

    def grid_columnconfigure(self, *args, **kwargs):
        return self.content.grid_columnconfigure(*args, **kwargs)

    def grid_rowconfigure(self, *args, **kwargs):
        return self.content.grid_rowconfigure(*args, **kwargs)


class PainelAutomacao:
    def __init__(self, root):
        self.root = root
        self.executando = False
        self.root.title("Automação MC1 - RPA")
        # Geometria adaptativa: ajusta automaticamente para caber em telas menores (notebooks 768p) ou Full HD
        largura_tela = self.root.winfo_screenwidth()
        altura_tela = self.root.winfo_screenheight()
        largura = min(1360, max(1000, largura_tela - 60))
        altura = min(850, max(600, altura_tela - 90))
        self.root.geometry(f"{largura}x{altura}")
        self.root.minsize(1000, 580)
        # Atalho de emergência: pressione Esc para solicitar a parada segura da automação
        self.root.bind("<Escape>", lambda _e: self.parar_automacao() if self.executando else None)
        try:
            self.root.configure(fg_color="#12458a")
        except Exception:
            pass
        self.root.protocol("WM_DELETE_WINDOW", self.fechar_janela)

        # Imagem de fundo opcional (mantida fora do repositório).
        self._imagem_fundo_original = None
        self._imagem_fundo_ctk = None
        self._label_fundo = None
        try:
            caminho_fundo = caminho_recurso(IMAGEM_FUNDO_NOME)
            if caminho_fundo.is_file():
                with Image.open(caminho_fundo) as img:
                    self._imagem_fundo_original = img.convert("RGB").copy()
                self._imagem_fundo_ctk = ctk.CTkImage(
                    light_image=self._imagem_fundo_original,
                    dark_image=self._imagem_fundo_original,
                    size=(300, 300),
                )
                self._label_fundo = ctk.CTkLabel(
                    self.root,
                    image=self._imagem_fundo_ctk,
                    text="",
                    width=300,
                    height=300,
                    fg_color="transparent",
                )
                self._label_fundo.place(relx=0.77, rely=0.31, anchor="nw")
                self._label_fundo.lower()
        except Exception as exc:
            print(f"Aviso: não foi possível carregar a imagem de fundo opcional: {exc}", file=sys.stderr)

        # Área rolável CustomTkinter: todos os controles principais entram neste painel.
        self.main_scroll = ctk.CTkScrollableFrame(
            self.root,
            orientation="vertical",
            fg_color="#f0f0f0",
            corner_radius=12,
            scrollbar_button_color="#1f4e79",
            scrollbar_button_hover_color="#b71c1c",
        )
        self.main_scroll.place(relx=0.01, rely=0.015, relwidth=0.74, relheight=0.97)

        # Ícone opcional da janela em runtime.
        try:
            caminho_icone = caminho_recurso(ICONE_NOME)
            if caminho_icone.is_file():
                self.root.iconbitmap(str(caminho_icone))
        except Exception as exc:
            print(f"Aviso: não foi possível carregar o ícone opcional: {exc}", file=sys.stderr)

        config_auto = carregar_config_automacao()
        self.caminho_excel = tk.StringVar()
        self.filtro_canal = tk.StringVar(value="Ambos (ASE + TRAD)")
        self.veiculo_inicial = tk.StringVar(value="(Primeiro veículo)")
        self.registros_veiculos_planilha: list[tuple[str, str]] = []
        self.aba_principal = tk.StringVar(value=ABA_PRINCIPAL_PADRAO)
        self.usuario = tk.StringVar(value=USUARIO_PADRAO)
        self.senha = tk.StringVar(value=SENHA_PADRAO)
        self.dominio = tk.StringVar(value=DOMINIO_PADRAO or str(config_auto.get("dominio_mc1") or "").strip())
        # Uma única impressora para tudo: sempre a que o Windows tem como padrão.
        impressora_padrao_windows = obter_impressora_padrao_windows()
        self.impressora_espelhos = tk.StringVar(value=impressora_padrao_windows)
        self.impressora_notas = tk.StringVar(value=impressora_padrao_windows)
        self.impressora_compacta = tk.StringVar(value=impressora_padrao_windows)
        self.impressoras_disponiveis: list[str] = [impressora_padrao_windows] if impressora_padrao_windows else []
        self.compact_paths: list[str] = []
        self.compact_window: Optional[tk.Toplevel] = None
        self.compact_listbox = None
        self.compact_status = None
        self.compact_print_button = None
        self.compact_printing = False
        config_auto = carregar_config_automacao()
        lembrar_salvo = bool(config_auto.get("lembrar_credenciais", False))
        usuario_salvo, senha_salva, erro_credencial_salva = carregar_credenciais_salvas(config_auto)
        if erro_credencial_salva:
            salvar_preferencia_credenciais(False)
            lembrar_salvo = False
            usuario_salvo, senha_salva = "", ""
        elif not lembrar_salvo:
            # Sem consentimento explícito, remover qualquer credencial residual e iniciar vazio.
            salvar_preferencia_credenciais(False)
            usuario_salvo, senha_salva = "", ""
        self.lembrar_credenciais = tk.BooleanVar(value=lembrar_salvo)
        self._erro_credencial_salva = erro_credencial_salva
        self.usuario.set(usuario_salvo if lembrar_salvo else "")
        self.senha.set(senha_salva if lembrar_salvo else "")
        # A escolha de navegador do config antigo é ignorada; o padrão do Windows é obrigatório.
        _tipo_padrao, _valor_padrao, nome_padrao_browser = detectar_navegador_padrao_windows()
        rotulo_padrao_browser = nome_padrao_browser or "Navegador padrão do Windows (não identificado)"
        self.browser_saved_choice = "windows_default"
        self.browser_options = {rotulo_padrao_browser: "windows_default"}
        self.navegador_mc1 = tk.StringVar(value=rotulo_padrao_browser)
        self.usar_area_virtual = tk.BooleanVar(value=bool(config_auto.get("area_virtual", True)))
        modo_salvo = str(config_auto.get("impressao_modo_escala", "tamanho_real")).strip().lower()
        rotulo_escala_padrao = "Ajustar à Página (Reduzir para caber)" if "ajustar" in modo_salvo else "Tamanho Real (100% - Padrão Danfe/Boleto)"
        self.modo_escala_impressao = tk.StringVar(value=rotulo_escala_padrao)
        data_salva = str(config_auto.get("data_entrega") or "").strip()
        try:
            data_inicial = date.fromisoformat(data_salva) if data_salva else (date.today() + timedelta(days=1))
        except ValueError:
            data_inicial = date.today() + timedelta(days=1)
        self.data_entrega_mc1 = tk.StringVar(value=data_inicial.strftime("%d/%m/%Y"))
        self.status = tk.StringVar(value="Pronto para iniciar")
        self.progresso = tk.DoubleVar(value=0)

        self.stop_event = threading.Event()
        self.thread_automacao: Optional[threading.Thread] = None
        self.executando = False

        self.criar_widgets()
        self.atualizar_impressoras(logar=False)

    def criar_widgets(self):
        bg = "#f0f0f0"

        ctk_label_compat(
            self.main_scroll,
            text="Painel de Automação MC1 RPA",
            font=("Segoe UI", 17, "bold"),
            bg=bg,
            fg="#1f4e79",
        ).pack(pady=(15, 4))

        ctk_label_compat(
            self.main_scroll,
            text="Selecione a planilha, filtre por CANAL (ASE/TRAD) e defina o V2 inicial. Impressora e navegador seguem o padrão do Windows.",
            font=("Segoe UI", 9, "bold"), bg=bg, fg="#b71c1c", wraplength=900,
        ).pack(pady=(0, 8))

        frame_arquivo = CTkSectionFrame(
            self.main_scroll,
            text=" 📁 Planilha Excel ",
            font=("Segoe UI", 10, "bold"),
            bg=bg,
            padx=10,
            pady=10,
        )
        frame_arquivo.pack(fill="x", padx=20, pady=5)

        self.entry_arquivo = ctk_entry_compat(
            frame_arquivo.content,
            textvariable=self.caminho_excel,
            font=("Segoe UI", 9),
            state="readonly",
        )
        self.entry_arquivo.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk_button_compat(
            frame_arquivo.content,
            text="Escolher...",
            command=self.escolher_arquivo,
            bg="#2e7d32",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
            padx=12,
        ).pack(side="left")

        frame_filtro = CTkSectionFrame(
            self.main_scroll,
            text=" 🚚 Filtro de CANAL e veículo inicial ",
            font=("Segoe UI", 10, "bold"),
            bg=bg,
            padx=10,
            pady=8,
        )
        frame_filtro.pack(fill="x", padx=20, pady=5)

        ctk_label_compat(frame_filtro.content, text="CANAL:", bg=bg).grid(row=0, column=0, sticky="w", pady=4)
        self.combo_filtro_canal = ttk.Combobox(
            frame_filtro.content,
            textvariable=self.filtro_canal,
            state="readonly",
            width=27,
            values=("Ambos (ASE + TRAD)", "Somente ASE", "Somente TRAD"),
        )
        self.combo_filtro_canal.grid(row=0, column=1, padx=8, pady=4, sticky="w")
        self.combo_filtro_canal.bind("<<ComboboxSelected>>", lambda _e: self.atualizar_opcoes_veiculos())

        ctk_label_compat(frame_filtro.content, text="Começar a partir de V2:", bg=bg).grid(row=0, column=2, sticky="w", padx=(12, 0), pady=4)
        self.combo_veiculo_inicial = ttk.Combobox(
            frame_filtro.content,
            textvariable=self.veiculo_inicial,
            state="readonly",
            width=28,
            values=("(Primeiro veículo)",),
        )
        self.combo_veiculo_inicial.grid(row=0, column=3, padx=8, pady=4, sticky="ew")
        ctk_button_compat(
            frame_filtro.content,
            text="Carregar veículos",
            command=lambda: self.carregar_veiculos_para_filtro(mostrar_erro=True),
            bg="#607d8b",
            fg="white",
            font=("Segoe UI", 8, "bold"),
            cursor="hand2",
        ).grid(row=0, column=4, padx=(4, 0), pady=4, sticky="ew")
        ctk_label_compat(
            frame_filtro.content,
            text="O veículo escolhido é incluído na execução. Os anteriores serão ignorados. SEM PLACA imprime espelho e filtra no MC1: ASE 5000–6000; TRAD 7000–8000. Outros marcadores de placa ausente são pulados.",
            bg=bg, fg="#555555", font=("Segoe UI", 8), wraplength=900, justify="left",
        ).grid(row=1, column=0, columnspan=5, sticky="w", pady=(3, 0))
        frame_filtro.grid_columnconfigure(3, weight=1)

        frame_login = CTkSectionFrame(
            self.main_scroll,
            text=" 🔐 Acesso ao sistema ",
            font=("Segoe UI", 10, "bold"),
            bg=bg,
            padx=10,
            pady=10,
        )
        frame_login.pack(fill="x", padx=20, pady=8)

        ctk_label_compat(frame_login.content, text="Usuário:", bg=bg).grid(row=0, column=0, sticky="w", pady=3)
        self.entry_usuario = ctk_entry_compat(frame_login.content, textvariable=self.usuario, width=25)
        self.entry_usuario.grid(row=0, column=1, padx=8, pady=3, sticky="w")
        self.entry_usuario.bind("<FocusOut>", lambda _event: self.salvar_credenciais_se_marcado())

        ctk_label_compat(frame_login.content, text="Senha:", bg=bg).grid(row=0, column=2, sticky="w", pady=3)
        self.entry_senha = ctk_entry_compat(frame_login.content, textvariable=self.senha, width=25, show="*")
        self.entry_senha.grid(row=0, column=3, padx=8, pady=3, sticky="w")
        self.entry_senha.bind("<FocusOut>", lambda _event: self.salvar_credenciais_se_marcado())

        ctk_label_compat(frame_login.content, text="Domínio:", bg=bg).grid(row=1, column=0, sticky="w", pady=3)
        ctk_entry_compat(frame_login.content, textvariable=self.dominio, width=25).grid(row=1, column=1, padx=8, pady=3, sticky="w")

        ctk_checkbox_compat(
            frame_login.content,
            text="Lembrar usuário e senha neste computador (senha protegida pelo Windows)",
            variable=self.lembrar_credenciais,
            command=self.alternar_lembrar_credenciais,
            bg=bg, activebackground=bg, font=("Segoe UI", 9, "bold"),
        ).grid(row=2, column=0, columnspan=4, sticky="w", pady=(7, 2))
        ctk_label_compat(
            frame_login.content,
            text="Desmarcado: ao abrir a automação, usuário e senha ficam vazios e não são guardados.",
            bg=bg, fg="#555555", font=("Segoe UI", 8),
        ).grid(row=3, column=0, columnspan=4, sticky="w")

        frame_abas = CTkSectionFrame(
            self.main_scroll,
            text=" ⚙️ Configurações das Abas ",
            font=("Segoe UI", 10, "bold"),
            bg=bg,
            padx=10,
            pady=10,
        )
        frame_abas.pack(fill="x", padx=20, pady=8)

        ctk_label_compat(frame_abas.content, text="Aba Principal:", bg=bg).grid(row=0, column=0, sticky="w", pady=3)
        ctk_entry_compat(frame_abas.content, textvariable=self.aba_principal, width=30).grid(row=0, column=1, padx=8, pady=3, sticky="w")

        ctk_label_compat(
            frame_abas.content,
            text="Espelho: V2 vai direto ao macro Ctrl+B; o relatório CONTAGEM DE CESTOS não será acessado.",
            bg=bg, fg="#2e7d32", font=("Segoe UI", 9, "bold"),
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=5)

        frame_data = CTkSectionFrame(
            self.main_scroll,
            text=" 📅 Data de Entrega do MC1 ",
            font=("Segoe UI", 10, "bold"),
            bg=bg,
            padx=10,
            pady=8,
        )
        frame_data.pack(fill="x", padx=20, pady=6)
        ctk_label_compat(frame_data.content, text="O MC1 usará esta data para pesquisar as notas:", bg=bg).pack(side="left")
        self.entry_data_entrega = ctk_entry_compat(
            frame_data.content, textvariable=self.data_entrega_mc1, width=14,
            font=("Segoe UI", 10, "bold"), justify="center", state="readonly",
        )
        self.entry_data_entrega.pack(side="left", padx=10)
        ctk_button_compat(
            frame_data.content, text="📅 Escolher data", command=self.abrir_calendario_data,
            bg="#607d8b", fg="white", font=("Segoe UI", 9, "bold"), cursor="hand2",
        ).pack(side="left")

        frame_impressoras = CTkSectionFrame(
            self.main_scroll, text=" 🖨️ Impressora e Navegador Padrão do Windows ",
            font=("Segoe UI", 10, "bold"), bg=bg, padx=10, pady=8,
        )
        frame_impressoras.pack(fill="x", padx=20, pady=6)

        ctk_label_compat(frame_impressoras.content, text="Impressora Padrão:", bg=bg).grid(row=0, column=0, sticky="w", pady=4)
        self.combo_espelhos = ttk.Combobox(
            frame_impressoras.content, textvariable=self.impressora_espelhos, state="disabled", width=44, values=self.impressoras_disponiveis
        )
        self.combo_espelhos.grid(row=0, column=1, padx=8, pady=4, sticky="ew")

        ctk_button_compat(
            frame_impressoras.content, text="🔄 Atualizar padrão", command=self.atualizar_impressoras, state="normal",
            bg="#607d8b", fg="white", font=("Segoe UI", 9, "bold"), cursor="hand2",
        ).grid(row=0, column=2, padx=(6, 4), pady=4, sticky="ew")

        ctk_button_compat(
            frame_impressoras.content, text="⚙️ Preferências da Impressora",
            command=self.abrir_preferencias_impressao,
            bg="#607d8b", fg="white", font=("Segoe UI", 9, "bold"), cursor="hand2",
        ).grid(row=0, column=3, padx=(4, 0), pady=4, sticky="ew")

        ctk_label_compat(
            frame_impressoras.content,
            text="Todas as impressões (Espelhos do Excel, Notas do MC1 e Impressão Compacta) usam exclusivamente a impressora padrão do Windows. Use 'Preferências da Impressora' para ajustar duplex (frente e verso), papel ou bandeja.",
            bg=bg, fg="#555555", font=("Segoe UI", 8), wraplength=900, justify="left",
        ).grid(row=1, column=0, columnspan=4, sticky="w", pady=(2, 4))

        ctk_label_compat(frame_impressoras.content, text="Navegador do MC1:", bg=bg).grid(row=2, column=0, sticky="w", pady=(6, 3))
        self.combo_navegadores = ttk.Combobox(
            frame_impressoras.content,
            textvariable=self.navegador_mc1,
            state="disabled",
            width=44,
            values=list(self.browser_options.keys()),
        )
        self.combo_navegadores.grid(row=2, column=1, padx=8, pady=(6, 3), sticky="ew")
        ctk_label_compat(
            frame_impressoras.content,
            text="Perfil persistente dedicado ao RPA (mantém cookies/sessão do MC1 salvos sem interferir no seu perfil pessoal).",
            bg=bg, fg="#555555", font=("Segoe UI", 8), wraplength=480, justify="left",
        ).grid(row=2, column=2, columnspan=2, sticky="w", pady=(6, 3))

        ctk_label_compat(frame_impressoras.content, text="Escala de Impressão:", bg=bg).grid(row=3, column=0, sticky="w", pady=(6, 3))
        self.combo_escala = ttk.Combobox(
            frame_impressoras.content,
            textvariable=self.modo_escala_impressao,
            state="readonly",
            width=44,
            values=[
                "Tamanho Real (100% - Padrão Danfe/Boleto)",
                "Ajustar à Página (Reduzir para caber)",
            ],
        )
        self.combo_escala.grid(row=3, column=1, padx=8, pady=(6, 3), sticky="ew")
        self.combo_escala.bind("<<ComboboxSelected>>", lambda _e: salvar_config_automacao(
            self.usar_area_virtual.get(),
            data_entrega=None,
            modo_escala_impressao="ajustar" if "ajustar" in str(self.modo_escala_impressao.get()).lower() else "tamanho_real"
        ))
        ctk_label_compat(
            frame_impressoras.content,
            text="Ultra HD 600 DPI: nitidez máxima em códigos de barras e fontes. 'Tamanho Real' mantém escala 1:1 sem distorção.",
            bg=bg, fg="#1b5e20", font=("Segoe UI", 8, "bold"), wraplength=480, justify="left",
        ).grid(row=3, column=2, columnspan=2, sticky="w", pady=(6, 3))
        frame_impressoras.grid_columnconfigure(1, weight=1)
        frame_impressoras.grid_columnconfigure(2, weight=0)
        frame_impressoras.grid_columnconfigure(3, weight=0)

        frame_execucao = CTkSectionFrame(
            self.main_scroll, text=" 🖥️ Modo de execução ",
            font=("Segoe UI", 10, "bold"), bg=bg, padx=10, pady=8,
        )
        frame_execucao.pack(fill="x", padx=20, pady=8)

        ctk_checkbox_compat(
            frame_execucao.content,
            text="Executar em uma Área de Trabalho Virtual separada (recomendado)",
            variable=self.usar_area_virtual,
            command=lambda: salvar_config_automacao(
                self.usar_area_virtual.get(), self._data_entrega_iso(silencioso=True)
            ),
            bg=bg, activebackground=bg,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        ctk_label_compat(
            frame_execucao.content,
            text="O Excel e o navegador do MC1 são movidos para uma área virtual chamada 'Automação MC1 RPA'. "
                 "Sua área de trabalho atual permanece livre para uso.",
            bg=bg, fg="#555555", font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(3, 0))

        frame_controle = ctk_frame_compat(self.main_scroll, bg=bg)
        frame_controle.pack(fill="x", padx=20, pady=8)

        self.btn_iniciar = ctk_button_compat(
            frame_controle,
            text="▶ INICIAR AUTOMAÇÃO",
            command=self.iniciar_automacao,
            bg="#1f4e79",
            fg="white",
            font=("Segoe UI", 11, "bold"),
            cursor="hand2",
            padx=18,
            pady=9,
        )
        self.btn_iniciar.pack(side="left")

        self.btn_parar = ctk_button_compat(
            frame_controle,
            text="■ PARAR",
            command=self.parar_automacao,
            state="disabled",
            bg="#b71c1c",
            fg="white",
            font=("Segoe UI", 11, "bold"),
            cursor="hand2",
            padx=18,
            pady=9,
        )
        self.btn_parar.pack(side="left", padx=8)

        self.btn_compacta = ctk_button_compat(
            frame_controle,
            text=("🧪 IMPRESSÃO COMPACTA (TESTE)" if MODO_TESTE_SEM_IMPRESSORA else "🖨️ IMPRESSÃO COMPACTA"),
            command=self.abrir_impressao_compacta,
            bg="#00838f",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            cursor="hand2",
            padx=12,
            pady=9,
        )
        self.btn_compacta.pack(side="left", padx=(0, 8))

        self.btn_supervisor_ia = ctk_button_compat(
            frame_controle,
            text="🤖 SUPERVISOR IA",
            command=self.abrir_supervisor_manual,
            bg="#4a148c",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            cursor="hand2",
            padx=12,
            pady=9,
        )
        self.btn_supervisor_ia.pack(side="left", padx=(0, 8))

        self.btn_ajuda = ctk_button_compat(
            frame_controle,
            text="💡 AJUDA / PEDIR UPDATE (IA)",
            command=self.abrir_chat_ajuda,
            bg="#00695c",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            cursor="hand2",
            padx=12,
            pady=9,
        )
        self.btn_ajuda.pack(side="left", padx=(0, 8))

        ctk_label_compat(
            frame_controle,
            textvariable=self.status,
            bg=bg,
            fg="#333333",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="right")

        self.progress = ctk.CTkProgressBar(
            self.main_scroll,
            height=12,
            width=730,
            fg_color="#d8e2ef",
            progress_color="#2e7d32",
            corner_radius=8,
        )
        self.progress.set(0)
        self.progress.pack(padx=20, pady=(0, 8))

        frame_log = CTkSectionFrame(
            self.main_scroll,
            text=" 📋 Log de Execução ",
            font=("Segoe UI", 10, "bold"),
            bg=bg,
            padx=10,
            pady=10,
        )
        frame_log.pack(fill="both", expand=True, padx=20, pady=(0, 15))

        self.txt_log = tk.Text(
            frame_log.content,
            height=10,
            font=("Consolas", 9),
            bg="#1e1e1e",
            fg="#d4d4d4",
            insertbackground="white",
        )
        self.txt_log.pack(side="left", fill="both", expand=True)

        scroll = tk.Scrollbar(frame_log.content, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")

    def _data_entrega_iso(self, silencioso: bool = False) -> str:
        """Valida a data do painel e devolve YYYY-MM-DD para o motor MC1."""
        texto = self.data_entrega_mc1.get().strip()
        try:
            dia, mes, ano = [int(parte) for parte in texto.split("/")]
            escolhida = date(ano, mes, dia)
            return escolhida.isoformat()
        except Exception as exc:
            if silencioso:
                return ""
            raise ValueError("Escolha uma data válida no calendário no formato DD/MM/AAAA.") from exc

    def abrir_calendario_data(self):
        """Abre um calendário interativo feito com Tkinter, sem dependências externas."""
        if self.executando:
            messagebox.showwarning("Data de Entrega", "Não é possível alterar a data durante a automação.")
            return
        try:
            data_atual = date.fromisoformat(self._data_entrega_iso())
        except Exception:
            data_atual = date.today() + timedelta(days=1)

        estado = {"ano": data_atual.year, "mes": data_atual.month}
        janela = tk.Toplevel(self.root)
        janela.title("Selecionar Data de Entrega — MC1")
        janela.resizable(False, False)
        janela.transient(self.root)
        janela.configure(bg="#f0f0f0")
        janela.grab_set()

        cabecalho = tk.Frame(janela, bg="#1f4e79", padx=10, pady=10)
        cabecalho.pack(fill="x")
        tk.Button(
            cabecalho, text="◀", width=3, command=lambda: mover_mes(-1),
            bg="#ffffff", cursor="hand2",
        ).pack(side="left")
        titulo_mes = tk.StringVar()
        tk.Label(
            cabecalho, textvariable=titulo_mes, bg="#1f4e79", fg="white",
            font=("Segoe UI", 12, "bold"), width=19,
        ).pack(side="left", padx=8)
        tk.Button(
            cabecalho, text="▶", width=3, command=lambda: mover_mes(1),
            bg="#ffffff", cursor="hand2",
        ).pack(side="right")

        grade = tk.Frame(janela, bg="#f0f0f0", padx=10, pady=10)
        grade.pack()
        nomes_dias = ("Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom")
        for coluna, nome in enumerate(nomes_dias):
            tk.Label(
                grade, text=nome, width=4, bg="#f0f0f0", fg="#1f4e79",
                font=("Segoe UI", 9, "bold"),
            ).grid(row=0, column=coluna, padx=2, pady=(0, 5))

        nomes_meses = (
            "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
            "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
        )

        def selecionar_dia(dia_escolhido: int):
            escolhida = date(estado["ano"], estado["mes"], dia_escolhido)
            self.data_entrega_mc1.set(escolhida.strftime("%d/%m/%Y"))
            salvar_config_automacao(self.usar_area_virtual.get(), escolhida.isoformat())
            self.log(f"📅 Data de Entrega do MC1 selecionada no painel: {escolhida.strftime('%d/%m/%Y')}.")
            janela.destroy()

        def renderizar_calendario():
            titulo_mes.set(f"{nomes_meses[estado['mes'] - 1]} {estado['ano']}")
            for widget in grade.grid_slaves():
                if int(widget.grid_info().get("row", 0)) > 0:
                    widget.destroy()
            semanas = calendar.monthcalendar(estado["ano"], estado["mes"])
            selecionada = None
            try:
                selecionada = date.fromisoformat(self._data_entrega_iso())
            except Exception:
                pass
            hoje = date.today()
            for linha, semana in enumerate(semanas, start=1):
                for coluna, numero in enumerate(semana):
                    if not numero:
                        tk.Label(grade, text="", width=4, bg="#f0f0f0").grid(
                            row=linha, column=coluna, padx=2, pady=2
                        )
                        continue
                    cor = "#d9edf7" if selecionada == date(estado["ano"], estado["mes"], numero) else "#ffffff"
                    if hoje == date(estado["ano"], estado["mes"], numero):
                        cor = "#c8e6c9"
                    tk.Button(
                        grade, text=str(numero), width=4, bg=cor, cursor="hand2",
                        command=lambda dia=numero: selecionar_dia(dia),
                    ).grid(row=linha, column=coluna, padx=2, pady=2)

        def mover_mes(delta: int):
            indice = estado["ano"] * 12 + (estado["mes"] - 1) + delta
            estado["ano"], mes_zero = divmod(indice, 12)
            estado["mes"] = mes_zero + 1
            renderizar_calendario()

        tk.Label(
            janela, text="Clique em um dia para definir a data de entrega.",
            bg="#f0f0f0", fg="#555555", font=("Segoe UI", 9),
        ).pack(padx=10, pady=(0, 12))
        renderizar_calendario()

    def abrir_preferencias_impressao(self, _perfil: str = ""):
        impressora = obter_impressora_padrao_windows()
        if not impressora:
            messagebox.showwarning(
                "Preferências de impressão",
                "O Windows não tem uma impressora padrão definida.",
                parent=self.root,
            )
            return
        try:
            abrir_preferencias_impressora_windows(impressora)
            self.log(
                f"⚙️ Preferências da impressora padrão abertas: '{impressora}'. "
                "As opções disponíveis dependem do driver instalado no Windows."
            )
            self.status.set(f"Preferências abertas para: {impressora}")
        except Exception as exc:
            messagebox.showerror("Preferências de impressão", str(exc), parent=self.root)

    def atualizar_impressoras(self, logar: bool = True):
        """Atualiza a indicação do painel; não lista nem permite escolher outros destinos."""
        if MODO_TESTE_SEM_IMPRESSORA:
            self.impressoras_disponiveis = []
            for var in (self.impressora_espelhos, self.impressora_notas, self.impressora_compacta):
                var.set("")
            for combo in (
                getattr(self, "combo_espelhos", None), getattr(self, "combo_notas", None),
                getattr(self, "combo_compacta", None), getattr(self, "combo_compacta_principal", None),
            ):
                if combo is not None:
                    try:
                        combo.configure(values=[], state="disabled")
                    except Exception:
                        pass
            if logar:
                self.log("🧪 TESTE SEM IMPRESSORA: não será enviado nenhum trabalho para impressão.")
            return

        try:
            padrao = obter_impressora_padrao_windows()
        except Exception as exc:
            padrao = ""
            if logar:
                self.log(f"⚠️ Não foi possível consultar a impressora padrão do Windows: {exc}")

        self.impressoras_disponiveis = [padrao] if padrao else []
        for var in (self.impressora_espelhos, self.impressora_notas, self.impressora_compacta):
            var.set(padrao)

        for combo in (
            getattr(self, "combo_espelhos", None), getattr(self, "combo_notas", None),
            getattr(self, "combo_compacta", None), getattr(self, "combo_compacta_principal", None),
        ):
            if combo is not None:
                try:
                    combo.configure(values=([padrao] if padrao else []), state="disabled")
                except Exception:
                    pass

        if logar:
            if padrao:
                self.log(f"🖨️ Padrão atual do Windows: '{padrao}'. A automação não trocará essa configuração.")
            else:
                self.log("⚠️ O Windows não tem uma impressora padrão definida.")
                messagebox.showwarning(
                    "Impressora padrão do Windows",
                    "Defina uma impressora padrão nas Configurações do Windows antes de imprimir.",
                    parent=self.root,
                )

    def abrir_impressao_compacta(self):
        if self.executando or self.compact_printing:
            messagebox.showwarning("Impressão Compacta", "Aguarde a automação/impressão atual terminar.")
            return
        if self.compact_window is not None and self.compact_window.winfo_exists():
            self.compact_window.deiconify()
            self.compact_window.lift()
            return
        if not MODO_TESTE_SEM_IMPRESSORA:
            self.atualizar_impressoras(logar=False)
            if not obter_impressora_padrao_windows():
                messagebox.showerror(
                    "Impressão Compacta",
                    "O Windows não tem uma impressora padrão definida. Configure-a no Windows e tente novamente.",
                )
                return

        win = tk.Toplevel(self.root)
        self.compact_window = win
        win.title("IMPRESSÃO COMPACTA — TESTE SEM IMPRESSORA" if MODO_TESTE_SEM_IMPRESSORA else "IMPRESSÃO COMPACTA — MC1 RPA")
        win.geometry("860x600")
        win.minsize(720, 480)
        win.configure(bg="#f0f0f0")
        win.transient(self.root)
        win.protocol("WM_DELETE_WINDOW", self.fechar_janela_compacta)

        tk.Label(
            win, text="IMPRESSÃO COMPACTA", font=("Segoe UI", 16, "bold"),
            bg="#f0f0f0", fg="#1f4e79",
        ).pack(pady=(14, 4))
        tk.Label(
            win,
            text=("Selecione um ou vários PDFs. Esta versão de teste valida os arquivos, não envia nada para impressora e fecha o aplicativo ao terminar." if MODO_TESTE_SEM_IMPRESSORA else "Selecione um ou vários PDFs. Eles serão enviados em sequência para a impressora padrão do Windows."),
            bg="#f0f0f0", fg="#444444", wraplength=810,
        ).pack(padx=16, pady=(0, 12))

        frame_imp = tk.LabelFrame(win, text="🧪 Impressora desativada no modo de teste" if MODO_TESTE_SEM_IMPRESSORA else "🖨️ Impressora", bg="#f0f0f0", padx=10, pady=8)
        frame_imp.pack(fill="x", padx=16, pady=(0, 10))
        tk.Label(frame_imp, text=("Não é necessária" if MODO_TESTE_SEM_IMPRESSORA else "Padrão do Windows:"), bg="#f0f0f0").pack(side="left")
        self.combo_compacta = ttk.Combobox(
            frame_imp, textvariable=self.impressora_compacta, state="disabled", width=55,
            values=self.impressoras_disponiveis,
        )
        self.combo_compacta.pack(side="left", fill="x", expand=True, padx=8)
        tk.Button(
            frame_imp, text=("Desativado" if MODO_TESTE_SEM_IMPRESSORA else "Atualizar padrão"),
            command=lambda: self.atualizar_impressoras(), cursor="hand2",
            state=("disabled" if MODO_TESTE_SEM_IMPRESSORA else "normal"),
        ).pack(side="left")

        frame_arquivos = tk.LabelFrame(win, text=("📄 Arquivos PDF para validar" if MODO_TESTE_SEM_IMPRESSORA else "📄 Arquivos PDF para imprimir"), bg="#f0f0f0", padx=10, pady=10)
        frame_arquivos.pack(fill="both", expand=True, padx=16, pady=6)
        self.compact_listbox = tk.Listbox(
            frame_arquivos, selectmode=tk.EXTENDED, font=("Segoe UI", 9),
            activestyle="dotbox", height=14,
        )
        scroll = tk.Scrollbar(frame_arquivos, orient="vertical", command=self.compact_listbox.yview)
        self.compact_listbox.configure(yscrollcommand=scroll.set)
        self.compact_listbox.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        frame_files_buttons = tk.Frame(win, bg="#f0f0f0")
        frame_files_buttons.pack(fill="x", padx=16, pady=(5, 8))
        tk.Button(
            frame_files_buttons, text="＋ Adicionar PDFs", command=self.adicionar_pdfs_compacta,
            bg="#2e7d32", fg="white", cursor="hand2", font=("Segoe UI", 9, "bold"), padx=10,
        ).pack(side="left")
        tk.Button(
            frame_files_buttons, text="Remover selecionados", command=self.remover_pdfs_compacta,
            cursor="hand2", padx=10,
        ).pack(side="left", padx=7)
        tk.Button(
            frame_files_buttons, text="Limpar lista", command=self.limpar_pdfs_compacta,
            cursor="hand2", padx=10,
        ).pack(side="left")

        self.compact_status = tk.StringVar(value="Nenhum arquivo adicionado.")
        tk.Label(win, textvariable=self.compact_status, bg="#f0f0f0", fg="#444444").pack(anchor="w", padx=18, pady=(2, 7))
        self.compact_print_button = tk.Button(
            win, text=("🧪 VALIDAR PDFs E FECHAR APP" if MODO_TESTE_SEM_IMPRESSORA else "🖨️ IMPRIMIR TODOS E FECHAR APP"), command=self.iniciar_impressao_compacta,
            bg="#1f4e79", fg="white", font=("Segoe UI", 11, "bold"), cursor="hand2", padx=16, pady=9,
        )
        self.compact_print_button.pack(pady=(0, 14))

        win.bind("<Control-o>", lambda _e: self.adicionar_pdfs_compacta())
        win.bind("<Delete>", lambda _e: self.remover_pdfs_compacta())
        self._atualizar_lista_compacta()

    def fechar_janela_compacta(self):
        if self.compact_printing:
            messagebox.showwarning("Impressão Compacta", "A impressão está em andamento; aguarde terminar.")
            return
        if self.compact_window is not None:
            try:
                self.compact_window.destroy()
            except Exception:
                pass
        self.compact_window = None
        self.compact_listbox = None

    def adicionar_pdfs_compacta(self):
        caminhos = filedialog.askopenfilenames(
            parent=self.compact_window,
            title="Selecione um ou vários arquivos PDF",
            filetypes=[("Arquivos PDF", "*.pdf")],
            initialdir=str(Path.home()),
        )
        if not caminhos:
            return
        adicionados = 0
        for caminho in caminhos:
            caminho = os.path.abspath(caminho)
            if caminho not in self.compact_paths:
                self.compact_paths.append(caminho)
                adicionados += 1
        self._atualizar_lista_compacta()
        if self.compact_status is not None:
            self.compact_status.set(f"{len(self.compact_paths)} arquivo(s) na fila; {adicionados} novo(s) adicionado(s).")

    def remover_pdfs_compacta(self):
        if self.compact_listbox is None:
            return
        indices = list(self.compact_listbox.curselection())
        for idx in reversed(indices):
            if 0 <= idx < len(self.compact_paths):
                self.compact_paths.pop(idx)
        self._atualizar_lista_compacta()

    def limpar_pdfs_compacta(self):
        if self.compact_printing:
            return
        self.compact_paths.clear()
        self._atualizar_lista_compacta()

    def _atualizar_lista_compacta(self):
        if self.compact_listbox is None:
            return
        try:
            self.compact_listbox.delete(0, "end")
            for caminho in self.compact_paths:
                self.compact_listbox.insert("end", caminho)
            if self.compact_status is not None:
                self.compact_status.set(f"{len(self.compact_paths)} arquivo(s) selecionado(s).")
        except tk.TclError:
            pass

    def iniciar_impressao_compacta(self):
        if self.compact_printing:
            return
        if not self.compact_paths:
            messagebox.showwarning("Impressão Compacta", "Adicione pelo menos um arquivo PDF.", parent=self.compact_window)
            return
        impressora = ""
        if not MODO_TESTE_SEM_IMPRESSORA:
            try:
                impressora = resolver_impressora_saida(self.log)
                self.impressora_compacta.set(impressora)
            except AutomacaoErro as exc:
                messagebox.showerror("Impressão Compacta", str(exc), parent=self.compact_window)
                return
        faltantes = [p for p in self.compact_paths if not os.path.isfile(p)]
        if faltantes:
            messagebox.showerror("Impressão Compacta", "Alguns arquivos não existem mais:\n\n" + "\n".join(faltantes), parent=self.compact_window)
            return
        nao_pdf = [p for p in self.compact_paths if Path(p).suffix.lower() != ".pdf"]
        if nao_pdf:
            messagebox.showerror("Impressão Compacta", "Este modo silencioso aceita somente arquivos PDF.", parent=self.compact_window)
            return
        if not MODO_TESTE_SEM_IMPRESSORA and not motor_impressao_pdf_disponivel():
            messagebox.showerror(
                "Motor de impressão não encontrado",
                "Para imprimir PDFs sem diálogo, instale pypdfium2 + pillow ou coloque SumatraPDF.exe junto do programa.",
                parent=self.compact_window,
            )
            return
        if MODO_TESTE_SEM_IMPRESSORA:
            pergunta = f"Validar {len(self.compact_paths)} PDF(s) sem enviar qualquer impressão?\n\nDepois da validação, o aplicativo será fechado."
            titulo_confirmacao = "Confirmar teste de PDFs"
        else:
            pergunta = f"Enviar {len(self.compact_paths)} PDF(s) para:\n\n{impressora}\n\nAo terminar, o aplicativo será fechado. Continuar?"
            titulo_confirmacao = "Confirmar impressão"
        if not messagebox.askyesno(titulo_confirmacao, pergunta, parent=self.compact_window):
            return

        self.compact_printing = True
        if self.compact_print_button is not None:
            self.compact_print_button.configure(state="disabled", text=("Validando PDFs..." if MODO_TESTE_SEM_IMPRESSORA else "Imprimindo..."))
        self._configurar_botoes_compacta("disabled")
        fila = list(self.compact_paths)
        self.compact_status.set(f"Validando 0/{len(fila)} arquivo(s) sem impressora..." if MODO_TESTE_SEM_IMPRESSORA else f"Enviando 0/{len(fila)} arquivo(s) para '{impressora}'...")
        if MODO_TESTE_SEM_IMPRESSORA:
            self.log(f"🧪 TESTE COMPACTO: validando {len(fila)} PDF(s); nenhum job será enviado.")
        else:
            self.log(f"🖨️ Impressão Compacta: iniciando {len(fila)} PDF(s) na impressora '{impressora}'.")
        threading.Thread(
            target=self._trabalhar_impressao_compacta,
            args=(fila, impressora),
            daemon=True,
        ).start()

    def _trabalhar_impressao_compacta(self, fila: list[str], impressora: str):
        try:
            for idx, caminho in enumerate(fila, start=1):
                if not os.path.isfile(caminho):
                    raise AutomacaoErro(f"O arquivo deixou de existir antes de imprimir: {caminho}")
                if MODO_TESTE_SEM_IMPRESSORA:
                    with open(caminho, "rb") as arquivo:
                        assinatura = arquivo.read(5)
                    if assinatura != b"%PDF-":
                        raise AutomacaoErro(f"Arquivo inválido ou não é PDF: {caminho}")
                    self.log(f"✅ TESTE COMPACTO: PDF validado {idx}/{len(fila)} — {Path(caminho).name}; sem impressão real.")
                    status = f"Validado {idx}/{len(fila)}: {Path(caminho).name}"
                else:
                    self.log(f"🖨️ Impressão Compacta: enviando {idx}/{len(fila)} — {caminho}")
                    escala_compacta = "ajustar" if "ajustar" in str(self.modo_escala_impressao.get()).lower() else "tamanho_real"
                    paginas = imprimir_pdf_arquivo(caminho, self.log, impressora, modo_escala=escala_compacta)
                    desc = f"{paginas} página(s)" if paginas else "enviado para a fila"
                    self.log(f"✅ Impressão Compacta: {Path(caminho).name} {desc} em '{impressora}'.")
                    status = f"Enviado {idx}/{len(fila)}: {Path(caminho).name}"
                self.root.after(0, lambda texto=status: self._atualizar_status_compacta(texto))
                time.sleep(0.2)
            self.root.after(0, lambda n=len(fila), imp=impressora: self._finalizar_impressao_compacta(n, imp))
        except Exception as exc:
            detalhe = str(exc)
            self.log(f"❌ Impressão Compacta falhou: {detalhe}")
            self.root.after(0, lambda erro=detalhe: self._falha_impressao_compacta(erro))

    def _atualizar_status_compacta(self, texto: str):
        if self.compact_status is not None:
            try:
                self.compact_status.set(texto)
            except tk.TclError:
                pass

    def _finalizar_impressao_compacta(self, quantidade: int, impressora: str):
        self.compact_printing = False
        if MODO_TESTE_SEM_IMPRESSORA:
            titulo = "Validação Compacta concluída"
            mensagem = f"{quantidade} PDF(s) válido(s).\n\nNenhum job foi enviado para uma impressora. O aplicativo será fechado agora."
        else:
            titulo = "Impressão Compacta concluída"
            mensagem = f"{quantidade} PDF(s) enviado(s) para a fila de impressão em:\n\n{impressora}\n\nO aplicativo será fechado agora."
        messagebox.showinfo(
            titulo,
            mensagem,
            parent=self.compact_window if self.compact_window is not None else self.root,
        )
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def _configurar_botoes_compacta(self, estado: str):
        """Habilita/desabilita recursivamente os botões dentro do painel compacto."""
        if self.compact_window is None:
            return
        def visitar(widget):
            for filho in widget.winfo_children():
                try:
                    if isinstance(filho, tk.Button):
                        if estado == "normal" and filho is self.compact_print_button:
                            filho.configure(state="normal", text=("🧪 VALIDAR PDFs E FECHAR APP" if MODO_TESTE_SEM_IMPRESSORA else "🖨️ IMPRIMIR TODOS E FECHAR APP"))
                        else:
                            filho.configure(state=estado)
                    visitar(filho)
                except tk.TclError:
                    pass
        try:
            visitar(self.compact_window)
        except tk.TclError:
            pass

    def _falha_impressao_compacta(self, erro: str):
        self.compact_printing = False
        if self.compact_print_button is not None:
            try:
                self.compact_print_button.configure(state="normal", text=("🧪 VALIDAR PDFs E FECHAR APP" if MODO_TESTE_SEM_IMPRESSORA else "🖨️ IMPRIMIR TODOS E FECHAR APP"))
            except tk.TclError:
                pass
        if self.compact_window is not None:
            self._configurar_botoes_compacta("normal")
            self._atualizar_status_compacta("Falha ao validar PDFs; confira os detalhes do erro." if MODO_TESTE_SEM_IMPRESSORA else "Falha ao imprimir; confira os detalhes do erro.")
        messagebox.showerror("Falha no Teste Compacto" if MODO_TESTE_SEM_IMPRESSORA else "Falha na Impressão Compacta", erro, parent=self.compact_window or self.root)

    def escolher_arquivo(self):
        caminho = filedialog.askopenfilename(
            title="Escolha a planilha Excel",
            filetypes=[
                ("Arquivos Excel", "*.xlsx *.xlsm *.xlsb *.xls"),
                ("Todos os arquivos", "*.*"),
            ],
            initialdir=str(BASE_DIR),
        )
        if caminho:
            self.caminho_excel.set(caminho)
            self.log(f"✅ Arquivo selecionado: {os.path.basename(caminho)}")
            self.carregar_veiculos_para_filtro(mostrar_erro=False)

    def _filtro_canal_escolhido(self) -> str:
        rotulo = self.filtro_canal.get().strip()
        if rotulo == "Somente ASE":
            return "ASE"
        if rotulo == "Somente TRAD":
            return "TRAD"
        return "TODOS"

    def atualizar_opcoes_veiculos(self):
        if not hasattr(self, "combo_veiculo_inicial"):
            return
        filtro = self._filtro_canal_escolhido()
        opcoes: list[str] = ["(Primeiro veículo)"]
        vistos: set[str] = set()
        for canal, veiculo in self.registros_veiculos_planilha:
            if filtro != "TODOS" and canal != filtro:
                continue
            if veiculo and veiculo not in vistos:
                vistos.add(veiculo)
                opcoes.append(veiculo)
        escolha_atual = self.veiculo_inicial.get()
        self.combo_veiculo_inicial.configure(values=opcoes)
        self.veiculo_inicial.set(escolha_atual if escolha_atual in opcoes else "(Primeiro veículo)")

    def carregar_veiculos_para_filtro(self, mostrar_erro: bool = True):
        caminho = self.caminho_excel.get().strip()
        if not caminho or not os.path.isfile(caminho):
            if mostrar_erro:
                messagebox.showwarning("Carregar veículos", "Escolha primeiro a planilha Excel.")
            return
        if getattr(self, "_carregando_veiculos", False):
            return

        aba = self.aba_principal.get().strip() or ABA_PRINCIPAL_PADRAO
        self._carregando_veiculos = True
        self.status.set("Carregando lista de veículos da planilha...")

        def _worker():
            try:
                registros = ler_canais_veiculos_planilha(caminho, aba)
            except Exception as exc:
                erro_msg = str(exc)
                def _on_err():
                    self._carregando_veiculos = False
                    self.registros_veiculos_planilha = []
                    self.atualizar_opcoes_veiculos()
                    self.status.set("Pronto para iniciar")
                    self.log(f"⚠️ Não foi possível carregar a lista de veículos para o painel: {erro_msg}")
                    if mostrar_erro:
                        messagebox.showerror("Carregar veículos", erro_msg, parent=self.root)
                self.root.after(0, _on_err)
                return

            def _on_ok():
                self._carregando_veiculos = False
                self.registros_veiculos_planilha = registros
                self.atualizar_opcoes_veiculos()
                veiculos = len({v for _canal, v in self.registros_veiculos_planilha})
                self.status.set("Pronto para iniciar")
                self.log(
                    f"📋 Lista de veículos atualizada: {veiculos} V2 distinto(s) lido(s) em segundo plano."
                )
                if not veiculos and mostrar_erro:
                    messagebox.showwarning(
                        "Carregar veículos",
                        "Não encontrei V2 válidos na aba informada. Confira o nome da aba e as colunas CANAL, V2 e PLACA.",
                        parent=self.root,
                    )
            self.root.after(0, _on_ok)

        threading.Thread(target=_worker, daemon=True).start()

    def obter_logs_recentes(self, n_linhas: int = 80) -> str:
        try:
            texto = self.txt_log.get("1.0", "end-1c")
            linhas = texto.splitlines()
            return "\n".join(linhas[-n_linhas:])
        except Exception:
            return ""

    def _tratar_falha_com_supervisor_ia(self, erro_msg: str, tb_str: str):
        logs = self.obter_logs_recentes(100)
        try:
            from ia_supervisor import abrir_supervisor_ia_se_solicitado
            janela = abrir_supervisor_ia_se_solicitado(
                parent=self.root,
                erro_msg=erro_msg,
                traceback_str=tb_str,
                logs_recentes=logs,
                perguntar_ao_usuario=True,
            )
            if not janela:
                messagebox.showerror("Erro na automação", erro_msg, parent=self.root)
        except Exception as exc:
            print(f"Aviso Supervisor IA: {exc}", file=sys.stderr)
            messagebox.showerror("Erro na automação", erro_msg, parent=self.root)

    def abrir_chat_ajuda(self):
        try:
            from ia_supervisor import JanelaChatAjudaIA
            JanelaChatAjudaIA(parent=self.root)
        except Exception as exc:
            messagebox.showerror(
                "Central de Ajuda IA",
                f"Não foi possível abrir o Assistente de Ajuda: {exc}",
                parent=self.root,
            )

    def abrir_supervisor_manual(self):
        logs = self.obter_logs_recentes(100)
        try:
            from ia_supervisor import JanelaSupervisorIA
            JanelaSupervisorIA(
                parent=self.root,
                erro_msg="Diagnóstico sob demanda solicitado pelo operador.",
                traceback_str="Nenhum traceback de erro no momento.",
                logs_recentes=logs,
            )
        except Exception as exc:
            messagebox.showerror("Supervisor IA", f"Não foi possível abrir o Supervisor IA: {exc}", parent=self.root)

    def log(self, mensagem: str):
        def _log():
            try:
                self.txt_log.insert("end", mensagem + "\n")
                # Mantém até 3.000 linhas mais recentes para preservar fluidez total da interface
                total_linhas = int(float(self.txt_log.index("end-1c")))
                if total_linhas > 3000:
                    self.txt_log.delete("1.0", f"{total_linhas - 2500}.0")
                self.txt_log.see("end")
            except tk.TclError:
                pass

        self.root.after(0, _log)

    def atualizar_progresso(self, atual: int, total: int):
        percentual = 0 if total <= 0 else (atual / total) * 100

        def _update():
            self.progresso.set(percentual)
            self.progress.set(max(0.0, min(1.0, percentual / 100.0)))
            self.status.set(f"Processando: {atual}/{total} ({percentual:.0f}%)")

        self.root.after(0, _update)

    def salvar_credenciais_se_marcado(self):
        """Salva as credenciais apenas quando o usuário habilitou explicitamente a opção."""
        if not self.lembrar_credenciais.get():
            return
        usuario = self.usuario.get().strip()
        senha = self.senha.get()
        if not usuario or not senha:
            return
        ok, erro = salvar_preferencia_credenciais(True, usuario, senha)
        if not ok:
            self.log(f"⚠️ Não foi possível salvar as credenciais protegidas: {erro}")

    def alternar_lembrar_credenciais(self):
        if self.lembrar_credenciais.get():
            usuario = self.usuario.get().strip()
            senha = self.senha.get()
            if usuario and senha:
                ok, erro = salvar_preferencia_credenciais(True, usuario, senha)
            else:
                ok, erro = salvar_preferencia_credenciais(True)
            if not ok:
                self.lembrar_credenciais.set(False)
                salvar_preferencia_credenciais(False)
                messagebox.showwarning(
                    "Não foi possível lembrar as credenciais",
                    "A senha não foi salva. Você ainda pode preencher as credenciais manualmente.\n\n"
                    f"Detalhe: {erro}",
                    parent=self.root,
                )
                return
            self.log("🔐 Opção de lembrar credenciais ativada; a senha será protegida pelo Windows.")
        else:
            self.usuario.set("")
            self.senha.set("")
            ok, erro = salvar_preferencia_credenciais(False)
            if not ok:
                messagebox.showwarning(
                    "Credenciais", f"Não consegui limpar a configuração salva: {erro}", parent=self.root
                )
            self.log("🔐 Opção desativada: usuário e senha foram apagados dos campos e não serão lembrados.")

    def iniciar_automacao(self):
        if self.executando:
            return
        if self.compact_printing:
            messagebox.showwarning("Impressão em andamento", "Aguarde a Impressão Compacta terminar.")
            return
        if self.compact_window is not None:
            try:
                if self.compact_window.winfo_exists():
                    messagebox.showwarning(
                        "Impressão Compacta aberta",
                        "Feche o painel IMPRESSÃO COMPACTA antes de iniciar a automação completa.",
                    )
                    return
            except tk.TclError:
                self.compact_window = None

        caminho = self.caminho_excel.get().strip()
        usuario = self.usuario.get().strip()
        senha = self.senha.get()
        dominio = self.dominio.get().strip()

        if not caminho:
            messagebox.showwarning("Aviso", "Escolha uma planilha Excel antes de iniciar!")
            return

        if not os.path.isfile(caminho):
            messagebox.showerror("Erro", "O arquivo selecionado não existe mais!")
            return

        confirmacao_copia = messagebox.askyesno(
            "Cópia temporária segura",
            "A automação criará uma CÓPIA TEMPORÁRIA da planilha e trabalhará somente nela.\n\n"
            "A planilha original ficará preservada. Ao terminar, a cópia será excluída automaticamente.\n\n"
            "Antes de continuar, salve e feche a planilha original no Excel para garantir que a cópia contenha os dados mais recentes.\n\n"
            "Deseja continuar?",
            parent=self.root,
        )
        if not confirmacao_copia:
            return

        if not usuario:
            messagebox.showwarning("Aviso", "Informe o usuário do sistema.")
            return

        if not senha:
            messagebox.showwarning("Aviso", "Informe a senha do sistema.")
            return

        if not dominio:
            messagebox.showwarning("Aviso", "Informe o domínio do sistema.")
            return

        # Validar a data selecionada no calendário antes de iniciar qualquer impressão.
        try:
            data_entrega_iso = self._data_entrega_iso()
        except ValueError as exc:
            messagebox.showwarning("Data de Entrega do MC1", str(exc))
            return
        # Não há escolha manual: o SiteController detecta de novo o padrão do Windows ao abrir/reconectar.
        navegador_mc1 = "windows_default"
        filtro_canal = self._filtro_canal_escolhido()
        veiculo_inicial = self.veiculo_inicial.get().strip()
        if veiculo_inicial == "(Primeiro veículo)":
            veiculo_inicial = ""
        salvar_config_automacao(self.usar_area_virtual.get(), data_entrega_iso)

        if MODO_TESTE_SEM_IMPRESSORA:
            # Sem impressora obrigatória: os espelhos só serão preparados e os PDFs do MC1 validados.
            impressora_espelhos = ""
            impressora_notas = ""
            self.log("🧪 TESTE SEM IMPRESSORA: seleção de impressoras ignorada.")
        else:
            # Impressora padrão do Windows; ignora configurações antigas por tipo de documento.
            try:
                impressora_espelhos = resolver_impressora_saida(self.log)
                impressora_notas = impressora_espelhos
                self.impressora_espelhos.set(impressora_espelhos)
                self.impressora_notas.set(impressora_espelhos)
                self.impressora_compacta.set(impressora_espelhos)
                if "print to pdf" in impressora_espelhos.lower():
                    if not messagebox.askyesno(
                        "Impressora Virtual Detectada",
                        f"A impressora padrão do Windows é '{impressora_espelhos}'.\n\n"
                        "Ela NÃO imprime em papel físico e abrirá a janela 'Salvar Saída da Impressão' no Excel para cada veículo, o que pausa a automação até que um arquivo seja salvo.\n\n"
                        "Se você quer IMPRIMIR DIRETO em papel, conecte sua impressora física, defina-a como padrão no Windows e clique no botão '🔄 Atualizar padrão'.\n\n"
                        "Deseja prosseguir mesmo assim usando a impressão virtual em PDF?",
                        parent=self.root,
                    ):
                        return
            except AutomacaoErro as exc:
                messagebox.showerror("Impressora padrão do Windows", str(exc), parent=self.root)
                return

        usar_area_virtual = bool(self.usar_area_virtual.get())
        if usar_area_virtual and not PYVDA_AVAILABLE:
            messagebox.showerror(
                "Área de Trabalho Virtual",
                "O modo em segundo plano exige o pacote pyvda.\n\n"
                "Instale com:\npython -m pip install -U pyvda",
            )
            return

        # Somente guardar credenciais quando a opção estiver marcada explicitamente.
        if self.lembrar_credenciais.get():
            cred_ok, cred_erro = salvar_preferencia_credenciais(True, usuario, senha)
            if not cred_ok:
                messagebox.showwarning(
                    "Credenciais não salvas",
                    "A automação continuará desta vez, mas usuário e senha não puderam ser lembrados.\n\n"
                    f"Detalhe: {cred_erro}",
                    parent=self.root,
                )
                self.lembrar_credenciais.set(False)
                salvar_preferencia_credenciais(False)
        else:
            salvar_preferencia_credenciais(False)

        salvar_config_automacao(usar_area_virtual)

        self.executando = True
        self.stop_event.clear()
        self.progresso.set(0)
        self.progress.set(0)
        self.status.set("Iniciando...")
        self.txt_log.delete("1.0", "end")
        self.btn_iniciar.configure(state="disabled", fg_color="#888888")
        self.btn_parar.configure(state="normal")
        self.log("🚀 Iniciando automação...")
        try:
            from ia_supervisor import descarregar_ollama_ram
            threading.Thread(target=lambda: descarregar_ollama_ram(encerrar_processo=True), daemon=True).start()
        except Exception:
            pass

        self.thread_automacao = threading.Thread(
            target=self.rodar_automacao,
            args=(caminho, usuario, senha, dominio, impressora_espelhos, impressora_notas,
                  usar_area_virtual, data_entrega_iso, navegador_mc1, filtro_canal, veiculo_inicial),
            daemon=True,
        )
        self.thread_automacao.start()

    def parar_automacao(self):
        if not self.executando:
            return

        self.stop_event.set()
        self.status.set("Parando após a etapa atual...")
        self.log("🛑 Solicitação de parada enviada. A automação encerrará com segurança na próxima verificação.")
        self.btn_parar.configure(state="disabled")

    def rodar_automacao(
        self, caminho: str, usuario: str, senha: str, dominio: str,
        impressora_espelhos: str, impressora_notas: str, usar_area_virtual: bool,
        data_entrega: str, navegador_mc1: str = "auto",
        filtro_canal: str = "TODOS", veiculo_inicial: str = "",
    ):
        caminho_temporario = ""
        co_init = False
        try:
            try:
                pythoncom.CoInitialize()
                co_init = True
            except Exception:
                pass
            caminho_temporario = criar_copia_temporaria_planilha(caminho, self.log)
            escala_escolhida = "ajustar" if "ajustar" in str(self.modo_escala_impressao.get()).lower() else "tamanho_real"
            resultado = executar_automacao(
                caminho_excel=caminho_temporario,
                aba_principal=self.aba_principal.get().strip(),
                aba_rotas="", 
                usuario=usuario,
                senha=senha,
                dominio=dominio,
                log_callback=self.log,
                progress_callback=self.atualizar_progresso,
                stop_event=self.stop_event,
                impressora_espelhos=impressora_espelhos,
                impressora_notas=impressora_notas,
                usar_area_virtual=usar_area_virtual,
                data_entrega=data_entrega,
                navegador_mc1=navegador_mc1,
                filtro_canal=filtro_canal,
                veiculo_inicial=veiculo_inicial,
                modo_escala=escala_escolhida,
            )

            self.log(f"✅ Resultado final: {resultado}")
            pendencias_n = int(resultado.get("pendencias") or 0)
            self.root.after(
                0, lambda: self.status.set("Concluído com pendências" if pendencias_n else "Concluído")
            )
            texto_final = (
                ("Automação finalizada com PENDÊNCIAS.\n\n" if pendencias_n else "Automação finalizada com sucesso.\n\n")
                + f"Linhas: {resultado['linhas']}\n"
                f"{'Espelhos preparados (teste)' if MODO_TESTE_SEM_IMPRESSORA else 'Espelhos Excel'}: {resultado['espelhos']}\n"
                f"Falhas Excel: {resultado['excel_falha']}\n"
                f"Site OK: {resultado['site_ok']}\n"
                f"Site falhas: {resultado['site_falha']}"
            )
            if pendencias_n:
                resumo = list(resultado.get("pendencias_resumo") or [])
                texto_final += f"\n\nVeículos que precisam de atenção ({pendencias_n}):\n"
                texto_final += "\n".join(f"• {linha}" for linha in resumo[:15])
                if len(resumo) > 15:
                    texto_final += f"\n… e mais {len(resumo) - 15} (veja o relatório)."
                if resultado.get("relatorio_pendencias"):
                    texto_final += f"\n\nRelatório salvo em:\n{resultado['relatorio_pendencias']}"
            caixa = messagebox.showwarning if pendencias_n else messagebox.showinfo
            self.root.after(0, lambda: caixa("Concluído", texto_final))
        except AutomacaoErro as exc:
            erro_capturado = str(exc)
            tb_formatado = traceback.format_exc()
            self.log(f"⚠️ {erro_capturado}")
            if self.stop_event.is_set():
                self.root.after(0, lambda: self.status.set("Interrompido"))
            else:
                self.root.after(0, lambda: self.status.set("Erro"))
                self.root.after(
                    0,
                    lambda err=erro_capturado, tb=tb_formatado: self._tratar_falha_com_supervisor_ia(err, tb),
                )
        except Exception as exc:
            erro_capturado = str(exc)
            tb_formatado = traceback.format_exc()
            self.log(f"❌ Erro inesperado: {exc}")
            self.log(tb_formatado)
            self.root.after(0, lambda: self.status.set("Erro inesperado"))
            self.root.after(
                0,
                lambda err=erro_capturado, tb=tb_formatado: self._tratar_falha_com_supervisor_ia(err, tb),
            )
        finally:
            # execute_automacao fecha SiteController e ExcelController em seu finally antes de retornar.
            if caminho_temporario:
                excluir_copia_temporaria_planilha(caminho_temporario, self.log)
            if co_init:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            self.executando = False
            self.root.after(0, lambda: self.btn_iniciar.configure(state="normal", fg_color="#1f4e79"))
            self.root.after(0, lambda: self.btn_parar.configure(state="disabled"))

    def fechar_janela(self):
        if self.executando:
            messagebox.showwarning(
                "Automação em execução",
                "Pare a automação antes de fechar o painel.",
            )
            return
        if self.compact_printing:
            messagebox.showwarning(
                "Impressão em andamento",
                "Aguarde a Impressão Compacta terminar antes de fechar o aplicativo.",
            )
            return
        self.root.destroy()


# =========================================================
# ENTRY POINT
# =========================================================
def main():
    try:
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        root = ctk.CTk()
    except Exception as exc:
        print(f"Não foi possível iniciar a interface CustomTkinter: {exc}", file=sys.stderr)
        raise

    def _safe_report_callback_exception(exc, val, tb):
        err = "".join(traceback.format_exception(exc, val, tb))
        try:
            if sys.stderr:
                sys.stderr.write(err)
        except Exception:
            pass
    root.report_callback_exception = _safe_report_callback_exception

    app = PainelAutomacao(root)
    root.mainloop()


if __name__ == "__main__":
    main()
