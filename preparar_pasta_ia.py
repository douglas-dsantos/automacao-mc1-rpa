"""preparar_pasta_ia.py - Cria e popula a subpasta opcional 'IA/' (Ollama Portátil Leve + Modelo Qwen)
para distribuição junto ao executável em notebooks de 8 GB de RAM (Intel Graphics).

Diferencial de Engenharia:
- Usa HTTP Range Requests para baixar APENAS a fatia de 39.7 MB do pacote oficial do Ollama Windows
  (executável + runners de CPU Alder Lake AVX2 + Vulkan), pulando 1.48 GB de DLLs Nvidia CUDA no servidor!
- Baixa o modelo escolhido (qwen2.5-coder:3b ou qwen3:4b) diretamente dentro de IA/models/.
"""

import os
import struct
import subprocess
import sys
import time
import urllib.request
import zlib
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
PASTA_IA = BASE_DIR / "IA"
PASTA_MODELS = PASTA_IA / "models"
URL_OLLAMA_ZIP = "https://github.com/ollama/ollama/releases/latest/download/ollama-windows-amd64.zip"


def baixar_e_extrair_ollama_leve_via_range(url: str, pasta_destino: Path):
    print("\n[1/2] Consultando Central Directory do Ollama via HTTP Range (pulando 1.48 GB de CUDA)...")
    req = urllib.request.Request(url, method="HEAD", headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        final_url = resp.geturl()
        total_size = int(resp.headers.get("Content-Length", 0))

    tail_size = min(131072, total_size)
    req_tail = urllib.request.Request(
        final_url,
        headers={"User-Agent": "Mozilla/5.0", "Range": f"bytes={total_size - tail_size}-{total_size - 1}"}
    )
    with urllib.request.urlopen(req_tail, timeout=15) as resp:
        tail = resp.read()

    eocd_pos = tail.rfind(b"PK\x05\x06")
    _, _, _, _, _, cd_size, cd_offset, _ = struct.unpack("<4sHHHHIIH", tail[eocd_pos:eocd_pos+22])

    req_dir = urllib.request.Request(
        final_url,
        headers={"User-Agent": "Mozilla/5.0", "Range": f"bytes={cd_offset}-{cd_offset + cd_size - 1}"}
    )
    with urllib.request.urlopen(req_dir, timeout=15) as resp:
        dir_bytes = resp.read()

    entries = []
    pos = 0
    while pos < len(dir_bytes):
        if dir_bytes[pos:pos+4] != b"PK\x01\x02":
            break
        comp_method = struct.unpack("<H", dir_bytes[pos+10:pos+12])[0]
        comp_size, uncomp_size, fname_len, extra_len, comment_len = struct.unpack("<IIHHH", dir_bytes[pos+20:pos+34])
        local_offset = struct.unpack("<I", dir_bytes[pos+42:pos+46])[0]
        fname = dir_bytes[pos+46:pos+46+fname_len].decode("utf-8", errors="replace")
        if not fname.startswith("lib/ollama/cuda_") and not fname.endswith("/"):
            entries.append((fname, comp_method, comp_size, uncomp_size, local_offset))
        pos += 46 + fname_len + extra_len + comment_len

    entries_main = [e for e in entries if e[4] >= 1000000000]
    min_offset = min(e[4] for e in entries_main)
    slice_len = (cd_offset - min_offset)
    print(f"      Baixando APENAS o motor CPU + Vulkan + ollama.exe ({slice_len / (1024*1024):.1f} MB em vez de {total_size / (1024*1024):.1f} MB)...")

    req_slice = urllib.request.Request(
        final_url,
        headers={"User-Agent": "Mozilla/5.0", "Range": f"bytes={min_offset}-{cd_offset - 1}"}
    )
    with urllib.request.urlopen(req_slice, timeout=120) as resp:
        chunk_data = resp.read()

    for fname, comp_method, comp_size, uncomp_size, local_offset in entries_main:
        rel = local_offset - min_offset
        lh_fname_len, lh_extra_len = struct.unpack("<HH", chunk_data[rel+26:rel+30])
        data_start = rel + 30 + lh_fname_len + lh_extra_len
        comp_bytes = chunk_data[data_start:data_start + comp_size]
        raw_bytes = comp_bytes if comp_method == 0 else zlib.decompress(comp_bytes, -zlib.MAX_WBITS)
        dest_file = pasta_destino / fname
        dest_file.parent.mkdir(parents=True, exist_ok=True)
        dest_file.write_bytes(raw_bytes)
        print(f"      Extraído: {fname} ({len(raw_bytes) / (1024*1024):.2f} MB)")


def main():
    print("=" * 70)
    print(" PREPARADOR DA PASTA OPCIONAL 'IA/' (OLLAMA PORTÁTIL SOB DEMANDA)")
    print(" Otimizado para Notebooks Intel Core i5 12ª Geração • 8 GB RAM")
    print("=" * 70)
    print("\nEscolha qual modelo deseja deixar pronto dentro da pasta IA/models:")
    print("  [1] qwen2.5-coder:3b  (Recomendado - Especialista em Código/RPA, ~1.9 GB, mais leve na RAM)")
    print("  [2] qwen3:4b          (Qwen 3 4B - Raciocínio geral avançado, ~2.5 GB)")
    escolha = input("\nDigite 1 ou 2 [Padrão = 1]: ").strip() if sys.stdin.isatty() else "1"
    modelo = "qwen3:4b" if escolha == "2" else "qwen2.5-coder:3b"

    PASTA_IA.mkdir(parents=True, exist_ok=True)
    PASTA_MODELS.mkdir(parents=True, exist_ok=True)

    ollama_exe = PASTA_IA / "ollama.exe"
    if not ollama_exe.is_file():
        baixar_e_extrair_ollama_leve_via_range(URL_OLLAMA_ZIP, PASTA_IA)
    else:
        print("\n[1/2] ollama.exe já está presente na pasta IA/.")

    if not ollama_exe.is_file():
        print("\nERRO: ollama.exe não foi encontrado após a extração.")
        sys.exit(1)

    print(f"\n[2/2] Iniciando servidor temporário para baixar o modelo '{modelo}' em IA/models...")
    env = os.environ.copy()
    env["OLLAMA_HOST"] = "127.0.0.1:11435"
    env["OLLAMA_MODELS"] = str(PASTA_MODELS.resolve())

    proc_srv = subprocess.Popen(
        [str(ollama_exe), "serve"],
        cwd=str(PASTA_IA),
        env=env,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    time.sleep(3.0)
    try:
        subprocess.run([str(ollama_exe), "pull", modelo], cwd=str(PASTA_IA), env=env, check=True)
        print("\n" + "=" * 70)
        print(f" SUCESSO! A pasta '{PASTA_IA}' está pronta com o modelo {modelo}!")
        print(" Para distribuir com IA Local, basta copiar a pasta 'IA' para dentro")
        print(" da pasta principal do executável (ex.: 'AutomacaoMC1_RPA/IA/' ou 'AutomacaoMDFe_V2_4/IA/').")
        print(" Se não copiar a pasta 'IA', o programa funcionará normalmente sem ela!")
        print("=" * 70)
    finally:
        proc_srv.terminate()
        try:
            proc_srv.wait(timeout=3)
        except Exception:
            proc_srv.kill()


if __name__ == "__main__":
    main()
