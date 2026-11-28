"""hotpatch_engine.py - Mecanismo de Auto-Atualização Remota e Hot-Patching (OTA)
Permite que robôs distribuídos pelo Brasil recebam atualizações e patches em tempo real
após aprovação do administrador por e-mail, sem precisar de compilador nem Python no cliente.
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import sys
import threading
import time
import urllib.error
import ssl
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional, Tuple

BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent
PASTA_PATCHES = BASE_DIR / "patches_ativos"
ARQUIVO_CONFIG = BASE_DIR / "config_automacao.json"

CHAVE_SECRETA_NUVEM = os.getenv("OTA_AUTH_SECRET", "").strip()
USER_AGENT_PADRAO = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)


def obter_segredo_nuvem() -> str:
    """Lê o segredo do Worker da config local ou da variável de ambiente OTA_AUTH_SECRET."""
    if ARQUIVO_CONFIG.is_file():
        try:
            cfg = json.loads(ARQUIVO_CONFIG.read_text(encoding="utf-8"))
            seg = str(cfg.get("worker_auth_secret", "") or "").strip()
            if seg:
                return seg
        except Exception:
            pass
    return os.getenv("OTA_AUTH_SECRET", CHAVE_SECRETA_NUVEM).strip()


def _headers_nuvem() -> dict[str, str]:
    headers = {
        "Content-Type": "application/json",
        "User-Agent": USER_AGENT_PADRAO,
    }
    seg = obter_segredo_nuvem()
    if seg:
        headers["X-OTA-Secret"] = seg
    return headers


def garantir_pasta_patches() -> Path:
    PASTA_PATCHES.mkdir(parents=True, exist_ok=True)
    return PASTA_PATCHES



def _obter_ssl_context():
    """Retorna SSLContext resiliente para HTTPS no Windows."""
    try:
        return ssl._create_unverified_context()
    except Exception:
        return None


def carregar_config() -> dict:
    if ARQUIVO_CONFIG.is_file():
        try:
            with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def obter_url_servidor_nuvem() -> str:
    """Obtém a URL do servidor na nuvem (Cloudflare Workers ou servidor próprio)."""
    cfg = carregar_config()
    return cfg.get("url_servidor_nuvem", "").strip().rstrip("/")


def obter_identificador_maquina() -> str:
    """Retorna uma identificação amigável da máquina do operador (ex: Nome do PC / Usuário)."""
    nome_pc = os.environ.get("COMPUTERNAME", "PC-DESCONHECIDO")
    usuario = os.environ.get("USERNAME", "Operador")
    return f"{usuario} @ {nome_pc}"


# =========================================================
# COMUNICAÇÃO COM O SERVIDOR DE NUVEM
# =========================================================
def registrar_incidente_remoto(
    url_servidor: str,
    erro_msg: str,
    diagnostico: str = "",
    explicacao_patch: str = "",
    trecho_original: str = "",
    trecho_corrigido: str = "",
    screenshot_b64: Optional[str] = None,
    operador: Optional[str] = None,
    traceback_str: Optional[str] = None,
    logs_recentes: Optional[str] = None,
    contexto_codigo: Optional[str] = None,
    tipo: str = "INCIDENTE",
) -> Tuple[bool, str, Optional[str], Optional[dict]]:
    """Envia o incidente para o servidor na nuvem.
    Se diagnostico/trecho_corrigido estiverem vazios, a própria Nuvem executa o Gemini Flash!
    Retorna (sucesso, mensagem_ou_erro, incidente_id, dados_completos)."""
    if not url_servidor:
        return False, "URL do servidor de nuvem não configurada.", None, None

    if not operador:
        operador = obter_identificador_maquina()

    payload = {
        "operador": operador,
        "tipo": tipo,
        "erro_msg": erro_msg,
        "diagnostico": diagnostico or "",
        "explicacao_patch": explicacao_patch or "",
        "trecho_original": trecho_original or "",
        "trecho_corrigido": trecho_corrigido or "",
        "traceback_str": traceback_str or "",
        "logs_recentes": logs_recentes or "",
        "contexto_codigo": contexto_codigo or "",
        "screenshot_b64": screenshot_b64 or "",
        "timestamp": datetime.utcnow().isoformat(),
    }

    try:
        dados_bytes = json.dumps(payload).encode("utf-8")
        req = urllib.request.Request(
            f"{url_servidor}/api/incidente",
            data=dados_bytes,
            headers=_headers_nuvem(),
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=85, context=_obter_ssl_context()) as resp:
            resultado = json.loads(resp.read().decode("utf-8"))
            incidente_id = resultado.get("incidente_id")
            dados = resultado.get("dados")
            return True, "Incidente registrado na nuvem com sucesso!", incidente_id, dados
    except urllib.error.HTTPError as http_err:
        erro_txt = http_err.read().decode("utf-8", errors="replace")
        return False, f"Erro no servidor (HTTP {http_err.code}): {erro_txt}", None, None
    except Exception as exc:
        return False, f"Falha de conexão com a nuvem: {exc}", None, None


def consultar_status_incidente(url_servidor: str, incidente_id: str) -> Tuple[str, Optional[dict]]:
    """Consulta o status da aprovação na nuvem (PENDENTE, APROVADO, REJEITADO)."""
    try:
        headers = {"User-Agent": USER_AGENT_PADRAO}
        seg = obter_segredo_nuvem()
        if seg:
            headers["X-OTA-Secret"] = seg
        req = urllib.request.Request(
            f"{url_servidor}/api/incidente/{incidente_id}",
            headers=headers,
            method="GET",
        )
        with urllib.request.urlopen(req, timeout=12, context=_obter_ssl_context()) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
            status = dados.get("status", "PENDENTE").upper()
            return status, dados
    except Exception:
        return "PENDENTE", None


def aguardar_aprovacao_remota_loop(
    url_servidor: str,
    incidente_id: str,
    timeout_segundos: int = 600,
    intervalo_poll: int = 4,
    status_callback: Optional[Callable[[str], None]] = None,
    stop_event: Optional[threading.Event] = None,
) -> Tuple[bool, str, Optional[dict]]:
    """Aguarda em loop até que o administrador clique em Aprovar no e-mail ou o timeout expire."""
    inicio = time.time()
    while (time.time() - inicio) < timeout_segundos:
        if stop_event and stop_event.is_set():
            return False, "Operação cancelada pelo operador local.", None

        tempo_decorrido = int(time.time() - inicio)
        restante = max(0, timeout_segundos - tempo_decorrido)
        minutos = restante // 60
        segundos = restante % 60

        if status_callback:
            status_callback(
                f"Aguardando aprovação do administrador no e-mail... (Expira em {minutos:02d}:{segundos:02d})"
            )

        status, dados = consultar_status_incidente(url_servidor, incidente_id)
        if status == "APROVADO":
            return True, "Patch APROVADO pelo administrador no e-mail!", dados
        elif status == "REJEITADO":
            return False, "Patch REJEITADO pelo administrador.", dados

        time.sleep(intervalo_poll)

    return False, "Tempo de espera pela aprovação esgotado (timeout).", None


# =========================================================
# APLICAÇÃO DE HOT-PATCH DINÂMICO NO CLIENTE
# =========================================================
def _obter_arquivo_alvo_padrao() -> Path:
    candidatos = [
        BASE_DIR / "_internal" / "AutomacaoMC1_V10_26_5_2_RPA.py",
        BASE_DIR / "AutomacaoMC1_V10_26_5_2_RPA.py",
        Path(__file__).resolve().parent / "_internal" / "AutomacaoMC1_V10_26_5_2_RPA.py",
        Path(__file__).resolve().parent / "AutomacaoMC1_V10_26_5_2_RPA.py",
    ]
    for c in candidatos:
        if c.is_file():
            return c
    return BASE_DIR / "_internal" / "AutomacaoMC1_V10_26_5_2_RPA.py"


def aplicar_hotpatch_local(
    incidente_id: str,
    trecho_original: str,
    trecho_corrigido: str,
    arquivo_alvo: Optional[Path] = None,
) -> Tuple[bool, str]:
    if arquivo_alvo is None:
        arquivo_alvo = _obter_arquivo_alvo_padrao()
    """Aplica a correção diretamente no código local e salva no histórico de patches ativos.
    Não requer compilador nem Python instalado na máquina do cliente!"""
    garantir_pasta_patches()

    # 1. Salvar arquivo do patch em patches_ativos/
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    arquivo_patch = PASTA_PATCHES / f"patch_{timestamp}_{incidente_id}.json"
    dados_patch = {
        "incidente_id": incidente_id,
        "timestamp": timestamp,
        "arquivo_alvo": arquivo_alvo.name,
        "trecho_original": trecho_original,
        "trecho_corrigido": trecho_corrigido,
        "status": "APLICADO",
    }
    try:
        arquivo_patch.write_text(json.dumps(dados_patch, indent=2, ensure_ascii=False), encoding="utf-8")
    except Exception as exc:
        return False, f"Falha ao registrar patch no disco: {exc}"

    # 2. Se o arquivo alvo existir (em modo script ou acessível ao lado do EXE), atualizar direto
    if arquivo_alvo.is_file():
        try:
            conteudo = arquivo_alvo.read_text(encoding="utf-8", errors="replace")
            conteudo_norm = conteudo.replace("\r\n", "\n")
            orig_norm = trecho_original.replace("\r\n", "\n").strip()
            corr_norm = trecho_corrigido.replace("\r\n", "\n")

            if orig_norm in conteudo_norm:
                # Backup
                backup = arquivo_alvo.with_name(f"{arquivo_alvo.name}.bak_{timestamp}")
                shutil.copy2(arquivo_alvo, backup)

                novo = conteudo_norm.replace(orig_norm, corr_norm, 1)
                novo_final = novo.replace("\n", "\r\n") if "\r\n" in conteudo else novo
                arquivo_alvo.write_text(novo_final, encoding="utf-8")
                return True, "Hot-patch aplicado com sucesso no script principal!"
        except Exception as exc:
            return False, f"Falha ao modificar script no cliente: {exc}"

    return True, "Patch registrado e pronto para ativação dinâmica no runtime!"
