<div align="center">

# 🤖 Automação MC1 RPA (`V10.26.5.2`)

**Orquestração desktop + web para emissão isolada de espelhos de rota no Excel e impressão silenciosa de DANFEs, Pix e Boletos no portal MC1.**

[![CI](https://github.com/douglas-dsantos/automacao-mc1-rpa/actions/workflows/ci.yml/badge.svg)](https://github.com/douglas-dsantos/automacao-mc1-rpa/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white)
![Windows](https://img.shields.io/badge/Platform-Windows%20COM%20%7C%20Win32-0078D6?logo=windows&logoColor=white)
![Playwright](https://img.shields.io/badge/Web%20Automation-Playwright-2EAD33?logo=playwright&logoColor=white)
![Cloudflare Workers](https://img.shields.io/badge/OTA%20Cloud-Cloudflare%20Workers-F38020?logo=cloudflare&logoColor=white)
![AI-Assisted](https://img.shields.io/badge/Co--Developed%20with-AI%20Assistance-8A2BE2?logo=openai&logoColor=white)

</div>

> [!NOTE]
> **Transparência sobre autoria e IA:** Este projeto foi concebido e validado com **desenvolvimento assistido por Inteligência Artificial (AI-Assisted Engineering)** — combinando requisitos reais de logística/faturamento, testes operacionais e decisões arquiteturais do autor com geração, refatoração e depuração aceleradas por IA.

---

## 🎯 O que o projeto faz

A **Automação MC1 RPA** elimina o processo manual e repetitivo de alternar entre planilhas `.xlsb` com macros VBA e o portal web MC1 / WTM WinThor, processando **um veículo (`V2`) completo por vez** para evitar mistura de cargas ou impressões duplicadas:

| Frente | Tecnologia | Responsabilidade |
| :--- | :--- | :--- |
| **Espelhos no Excel** | `pywin32` (Excel COM) + API Win32 (`F3 Server`) | Abre cópia temporária `__AUTOMACAO_TEMP_`, dispara macro `Ctrl+B` e preenche/imprime a rota sem usar mouse/teclado global. |
| **Notas no Portal MC1** | `Playwright` (navegador padrão + perfil isolado) | Faz login, aplica CD e Data de Entrega, pesquisa por placa (ou `SEM PLACA`), filtra canal `ASE`/`TRAD` e dispara `PDF -> GERAR`. |
| **Impressão Silenciosa** | `pypdfium2` + `Pillow` + Windows GDI / `SumatraPDF` | Intercepta os PDFs na rede, diferencia DANFE (`Tamanho Real 1:1`) de Boleto/Pix (`Ajustar`) e **suprime boletos no canal `ASE`**. |
| **Supervisor IA & OTA** | Ollama / Gemini / Copilot + Cloudflare Worker + Resend | Captura traceback/screenshot em falhas, gera diagnóstico + patch e aplica correções em `patches_ativos/` após aprovação por e-mail. |
| **Planilha Enxuta** | PowerShell + Excel COM (`planilha_enxuta/`) | Cria cópia `.xlsb` leve mantendo apenas abas e tabelas obrigatórias (`TB_NFS`, `TB_ROTEIRO_ASE`) e o projeto VBA. |

---

## 🗺️ Fluxo Passo a Passo da Automação

```mermaid
flowchart TD
    A["1. Painel CustomTkinter + Config DPAPI"] --> B["2. Cópia temporária __AUTOMACAO_TEMP_ da planilha"]
    B --> C["3. Leitura da aba BASE IMP. (CANAL, V2, PLACA) e agrupamento por V2"]
    C --> D{"4. Placa válida ou 'SEM PLACA'?"}
    D -- "Vazia / N/A" --> P["Pular veículo e registrar pendência"]
    D -- "Sim" --> E["5. Etapa 1/2: Excel COM abre UserForm Ctrl+B via Win32 F3 Server"]
    E --> F["6. Preenche V2, clica IMPRIMIR, fecha UserForm e aguarda fila do spooler"]
    F -- "Falha no espelho" --> IA["Registrar pendência + Acionar Supervisor IA"]
    F -- "Concluído" --> G["7. Etapa 2/2: Playwright loga no MC1, define CD, Data e Auto Serviço"]
    G --> H{"8. Canal / Tipo de busca"}
    H -- "TRAD 1ª vez" --> H1["Aplica filtro Tipo de Rota = Pre-venda"]
    H -- "SEM PLACA" --> H2["Marca rotas por faixa via .lever (ASE 5000-6000 / TRAD 7000-8000)"]
    H -- "Placa normal" --> H3["Marca todas as linhas e valida marcadas == total"]
    H1 --> I["9. Abrir modal PDF: ASE (NF+Pix, sem Boleto) vs TRAD (NF+Boleto+Pix)"]
    H2 --> I
    H3 --> I
    I --> J["10. Clicar GERAR -> Interceptar PDFs da rede / fallback urllib"]
    J --> K["11. Classificar PDFs: DANFE (Tamanho Real) / Boleto e Pix (Ajustar); descartar boleto se ASE"]
    K --> L["12. Imprimir silenciosamente (Windows GDI 300/600 DPI ou SumatraPDF)"]
    L --> M{"Próximo V2?"}
    M -- "Sim" --> D
    M -- "Não" --> N["13. Salvar Relatório Executivo + CSV de Pendências e limpar cópia/desktop virtual"]
```

<details>
<summary><strong>📖 Detalhamento técnico das etapas (clique para expandir)</strong></summary>

1. **Inicialização e Segurança Local (`PainelAutomacao`):**
   - Carrega `config_automacao.json` ou variáveis de ambiente (`MC1_URL`, `MC1_DOMINIO`, `MC1_UNIDADE`, `MC1_SENHA`, `OTA_AUTH_SECRET`).
   - Protege credenciais marcadas em *"Lembrar credenciais"* usando **Windows DPAPI** (`_dpapi_proteger_texto`).
   - Permite escolher filtro de **Canal** (`TODOS`, `ASE`, `TRAD`), **Data de Entrega**, **Veículo inicial (`V2`)**, impressora física e isolamento em **Área Virtual** (`VirtualDesktopController` via `pyvda`).
2. **Isolamento do Excel & Leitura de `BASE IMP.`:**
   - Gera cópia temporária `__AUTOMACAO_TEMP_` preservando extensão/macros e abre em instância Excel controlada.
   - Lê `CANAL`, `V2` e `PLACA`; bloqueia a execução se o mesmo `V2` apontar para placas diferentes (regra anti-ambiguidade).
3. **Etapa 1/2 — Espelho no Excel (`ExcelController`):**
   - Tira snapshot dos jobs da impressora (`ids_jobs_fila_espelhos`).
   - Dispara o macro `BT_MENU_IMPRIMIR_ESPELHO_ROTA` (`MC1_MACRO_ESPELHO`), captura o container MSForms `F3 Server`, digita `V2` via mensagens Win32 (`WM_SETTEXT`/`WM_CHAR`) e aciona `IMPRIMIR`, fechando a UserForm logo em seguida para nunca acumular rotas.
   - Aguarda a conclusão dos jobs adicionados no spooler antes de liberar o MC1. Se já clicou em `IMPRIMIR`, bloqueia retry automático para impedir impressão duplicada.
4. **Etapa 2/2 — Portal MC1 Web (`SiteController`):**
   - Iniciado apenas após concluir o espelho do 1º veículo. Verifica sessão/iframe `externalFormFrame` e autentica quando necessário.
   - Configura **Centro de Distribuição**, **Data de Entrega (`#dateDistribution`)**, canal **Auto Serviço** e ícone de lista azul.
   - Antes de cada placa, valida `verificar_heartbeat_sessao()`; se expirada, executa `recuperar_sessao()`.
   - Na busca `SEM PLACA`, filtra via `.lever` nativo apenas rotas `5000–6000` (`ASE`) ou `7000–8000` (`TRAD`), bloqueando caso qualquer rota fora da faixa permaneça marcada.
   - Intercepta PDFs de resposta HTTP ao clicar em `GERAR` (ou baixa da nova aba com cookies da sessão) e envia ao spooler Windows GDI (`HALFTONE`) ou `SumatraPDF.exe`.
5. **Supervisor IA & Hot-Patch OTA:**
   - Em exceções técnicas, `JanelaSupervisorIA` envia traceback + log + screenshot para diagnóstico local (**Ollama** portátil em `IA/`), **Gemini**, **Azure Copilot** ou **Cloudflare Worker** (`POST /api/incidente` autenticado por `X-OTA-Secret`).
   - O administrador recebe e-mail via **Resend** com botões `/aprovar` e `/rejeitar`; ao aprovar, `hotpatch_engine.py` aplica o patch em `patches_ativos/`.

</details>

---

## 📂 Arquitetura de Arquivos

<details>
<summary><strong>🗺️ Ver todos os arquivos e módulos do repositório</strong></summary>

| Caminho | Papel |
| :--- | :--- |
| `AutomacaoMC1_V10_26_5_2_RPA.py` | Motor principal (Excel COM, Win32 F3 Server, Playwright MC1, spooler GDI/Sumatra, UI CustomTkinter e DPAPI). |
| `ia_supervisor.py` | UI do Supervisor IA, chat técnico com busca web/telemetria, gerenciador de Ollama portátil (`IA/`) e alertas Resend/Discord/Nuvem. |
| `hotpatch_engine.py` | Comunicação com servidor central OTA, polling de aprovação e aplicação segura de patches. |
| `supervisor_externo.py` | Watchdog externo que executa a automação como subprocesso e abre diagnóstico automático em queda. |
| `preparar_pasta_ia.py` / `.bat` | Baixa Ollama portátil e modelo local configurado (`ollama_model`, padrão `qwen2.5-coder:3b`). |
| `planilha_enxuta/` | Redutor `.xlsb` via PowerShell + Excel COM mantendo `BASE IMP.`, `ESPELHO NFS`, `RELATÓRIO NFS`, `ROTEIRO ASE`, `MACROS` e VBA. |
| `servidor_nuvem/worker/` | Cloudflare Worker (`src/index.js`, `wrangler.jsonc`, `test_local.mjs`) com KV `INCIDENTES_KV` e rotas `/api/status`, `/api/chat`, `/api/incidente`, `/aprovar`, `/rejeitar`. |
| `servidor_nuvem/server.py` | Relay HTTP Python equivalente para hospedagem própria. |
| `config_automacao.example.json` | Modelo sanitizado de configuração local. |
| `AutomacaoMC1_RPA.spec` / `.bat` | Empacotamento PyInstaller para `dist\AutomacaoMC1_RPA\AutomacaoMC1_RPA.exe`. |

</details>

---

## ⚙️ Configuração e Execução Rápida

### 1. Variáveis e `config_automacao.json`

```powershell
copy config_automacao.example.json config_automacao.json
```

<details>
<summary><strong>🔑 Tabela de parâmetros (`config_automacao.json` e variáveis de ambiente)</strong></summary>

| Chave JSON | Variável de Ambiente | Descrição |
| :--- | :--- | :--- |
| `url_sistema` | `MC1_URL` | URL de login do portal MC1 |
| `dominio_mc1` | `MC1_DOMINIO` | Domínio de autenticação |
| `unidade_mc1` | `MC1_UNIDADE` | Texto exato do Centro de Distribuição |
| — | `MC1_SENHA` | Senha opcional via ambiente |
| — | `MC1_MACRO_ESPELHO` | Macro do espelho (padrão `BT_MENU_IMPRIMIR_ESPELHO_ROTA`) |
| — | `MC1_TIMEOUT_PDF` | Timeout em segundos aguardando PDFs (padrão `240`) |
| — | `RPA_SUMATRA` | Caminho opcional para `SumatraPDF.exe` |
| `url_servidor_nuvem` | — | Endpoint do Worker Cloudflare ou `server.py` |
| `worker_auth_secret` | `OTA_AUTH_SECRET` | Segredo enviado no header `X-OTA-Secret` |

</details>

### 2. Instalação, Testes e Build

```powershell
# Dependências Windows + Playwright
python -m pip install -r requirements.txt
playwright install
python AutomacaoMC1_V10_26_5_2_RPA.py

# Gerar executável Windows
CRIAR_EXE_MC1_V10_26_5_2_RPA.bat
```

```bash
# Testes do Worker Cloudflare (Linux/Windows/CI)
cd servidor_nuvem/worker
node --check src/index.js test_local.mjs && node test_local.mjs
```

---

## 🤖 Desenvolvimento Assistido por IA & Papel do Autor

Este repositório faz parte de um portfólio construído sob metodologia **AI-Assisted Software Engineering**:
- **Papel humano (Autor):** levantamento das regras reais de negócio e exceções operacionais (separação `ASE` vs `TRAD`, tratamento de `SEM PLACA`, prevenção de duplicidade no `Ctrl+B` e no spooler), definição dos fluxos, testes em operação real no Windows/Excel/MC1, revisão e saneamento de segurança para publicação.
- **Papel da IA:** aceleração da implementação em Python/Playwright/Win32/Cloudflare Workers, escrita de testes automatizados, refatorações estruturais e geração desta documentação.
