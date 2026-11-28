/**
 * MC1 RPA - Servidor Central (Cloudflare Worker)
 *
 * Toda IA e todas as chaves ficam AQUI, nunca no .exe do operador:
 *   - OTA_AUTH_SECRET -> secret (npx wrangler secret put OTA_AUTH_SECRET)
 *   - GEMINI_API_KEY  -> secret (npx wrangler secret put GEMINI_API_KEY)
 *   - RESEND_API_KEY  -> secret (npx wrangler secret put RESEND_API_KEY)
 *   - AI              -> binding do Workers AI (GLM-4.7-Flash, plano gratuito)
 *   - INCIDENTES_KV   -> KV para persistir incidentes/aprovacoes
 *
 * Ordem de IA no chat:      1) GLM-4.7-Flash (Workers AI, gratis)  2) Gemini (fallback)
 * Ordem de IA no incidente: 1) Gemini (aceita screenshot, JSON)    2) GLM-4.7-Flash (fallback)
 */

const EMAIL_DESTINO_PADRAO = "";

const MODELO_WORKERS_AI = "@cf/zai-org/glm-4.7-flash";
// Ordem para CHAT (rapido e economico)
const MODELOS_GEMINI_CHAT = ["gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-3-flash-preview"];
// Ordem para INCIDENTES / GERACAO DE CODIGO (prioriza raciocinio arquitetural senior)
const MODELOS_GEMINI_CODIGO = ["gemini-3.8-flash", "gemini-3-flash-preview", "gemini-3.5-flash-lite"];
const NOMES_MODELOS = {
  "@cf/zai-org/glm-4.7-flash": "GLM-4.7-Flash (Zhipu AI) via Cloudflare Workers AI",
  "gemini-3.8-flash": "Gemini 3.8 Flash (Google) via API Gemini [Modo Senior]",
  "gemini-3-flash-preview": "Gemini 3 Flash Preview (Google) via API Gemini",
  "gemini-3.5-flash-lite": "Gemini 3.5 Flash-Lite (Google) via API Gemini",
};

const MAX_BODY_BYTES = 600_000; // screenshot em base64 + contexto
const PRAZO_TOTAL_MS = 65_000; // permite tempo suficiente para raciocinio profundo HIGH (cliente espera ~75s)
const TTL_INCIDENTE_S = 86400;
const incidentesMemoria = new Map(); // so usado se o KV nao estiver vinculado (nao persiste entre instancias)

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type, Authorization, User-Agent, X-OTA-Secret",
};

// =========================================================================
// ROTEAMENTO
// =========================================================================
export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const path = url.pathname;

    if (request.method === "OPTIONS") return new Response(null, { headers: CORS });

    const rotaApi = path.startsWith("/api/");
    if (rotaApi) {
      const esperado = String(env.OTA_AUTH_SECRET || "").trim();
      if (!esperado) {
        return json({ ok: false, erro: "OTA_AUTH_SECRET nao configurado no Worker." }, 500);
      }
      if (!comparaSegura(request.headers.get("X-OTA-Secret") || "", esperado)) {
        return json({ ok: false, erro: "Acesso nao autorizado (X-OTA-Secret ausente ou invalido)." }, 401);
      }
    }

    try {
      if (request.method === "GET" && path === "/api/status") {
        return json({
          ok: true,
          workers_ai: Boolean(env.AI),
          gemini_configurado: Boolean(env.GEMINI_API_KEY),
          resend_configurado: Boolean(env.RESEND_API_KEY),
          kv_vinculado: Boolean(env.INCIDENTES_KV),
          modelo_chat_principal: MODELO_WORKERS_AI,
          modelos_chat_fallback: MODELOS_GEMINI_CHAT,
          modelos_codigo_senior: MODELOS_GEMINI_CODIGO,
        });
      }

      if (request.method === "POST" && path === "/api/test-thinking") {
        const body = await lerJson(request);
        const modelo = body.modelo || "gemini-3.8-flash";
        const nivel = body.nivel || "high";
        const payload = {
          contents: [{ parts: [{ text: "Diga 'TESTE PENSAMENTO HIGH OK' e explique em 1 frase seu raciocínio." }] }],
          generationConfig: {
            temperature: 0.2,
            ...montarThinkingConfig(modelo, nivel),
          },
        };
        const txt = await chamarGemini(env.GEMINI_API_KEY, modelo, payload);
        return json({ ok: true, modelo, nivel, resposta: txt });
      }

      if (request.method === "POST" && path === "/api/chat") {
        const body = await lerJson(request);
        const r = await responderChat(body, env);
        return json({ ok: true, resposta: r.resposta, modelo: r.modelo, modelo_nome: NOMES_MODELOS[r.modelo] || r.modelo });
      }

      if (request.method === "POST" && path === "/api/incidente") {
        const body = await lerJson(request);
        return json(await registrarIncidente(body, env, url.origin));
      }

      if (request.method === "GET" && path.startsWith("/api/incidente/")) {
        const dados = await kvGet(env, path.split("/").pop());
        if (!dados) return json({ status: "NAO_ENCONTRADO" }, 404);
        const { token, ...publico } = dados; // nunca devolve o token de aprovacao ao cliente
        return json(publico);
      }

      if (path === "/aprovar" || path === "/rejeitar") {
        return await tratarDecisao(request, env, url, path === "/aprovar");
      }
    } catch (err) {
      const status = err instanceof ErroHttp ? err.status : 500;
      return json({ ok: false, erro: err.message || String(err) }, status);
    }

    return new Response("Servidor Central de Auto-Recuperacao RPA Ativo", {
      headers: { "Content-Type": "text/plain; charset=utf-8" },
    });
  },
};

// =========================================================================
// CHAT
// =========================================================================
async function responderChat(body, env) {
  const mensagem = String(body.mensagem || "").trim().slice(0, 8000);
  if (!mensagem) throw new ErroHttp(400, "Mensagem vazia.");

  const historico = normalizarHistorico(body.historico, mensagem);
  const contexto = String(body.contexto_codigo || "").slice(0, 16000);
  const telemetria = [String(body.telemetria || "").slice(0, 3000), calcularTelemetriaMatematica(mensagem)]
    .filter(Boolean)
    .join("\n\n");
  const operador = String(body.operador || "").slice(0, 80);
  const falhas = [];
  const inicio = Date.now();

  // 1) GLM-4.7-Flash no Workers AI (franquia gratuita diaria)
  // enable_thinking: false responde em ~2-4s e economiza ~80% dos Neurons diarios
  if (env.AI) {
    try {
      const sistema = montarPromptSistema(NOMES_MODELOS[MODELO_WORKERS_AI], contexto, telemetria, operador);
      const messages = [{ role: "system", content: sistema }, ...historico];
      const r = await env.AI.run(MODELO_WORKERS_AI, {
        messages,
        max_tokens: 2048,
        temperature: 0.3,
        chat_template_kwargs: { enable_thinking: false },
      });
      const texto = extrairTextoWorkersAI(r);
      if (texto) return { resposta: texto, modelo: MODELO_WORKERS_AI };
      falhas.push("workers-ai: resposta vazia");
    } catch (e) {
      falhas.push(`workers-ai: ${e.message || e}`);
    }
  }

  // 2) Gemini (fallback) - respeita um prazo total para o cliente nao estourar o timeout
  if (env.GEMINI_API_KEY) {
    for (const modelo of MODELOS_GEMINI_CHAT) {
      if (Date.now() - inicio > PRAZO_TOTAL_MS) { falhas.push(`${modelo}: pulado (prazo total esgotado)`); break; }
      try {
        const sistema = montarPromptSistema(NOMES_MODELOS[modelo], contexto, telemetria, operador);
        const contents = historico.map((t) => ({
          role: t.role === "assistant" ? "model" : "user",
          parts: [{ text: t.content }],
        }));
        const texto = await chamarGemini(env.GEMINI_API_KEY, modelo, {
          systemInstruction: { parts: [{ text: sistema }] },
          contents,
          generationConfig: { temperature: 0.4, maxOutputTokens: 3000 },
        });
        if (texto) return { resposta: texto, modelo };
        falhas.push(`${modelo}: resposta vazia`);
      } catch (e) {
        falhas.push(`${modelo}: ${e.message || e}`);
      }
    }
  }

  console.error("Chat sem resposta:", falhas.join(" | "));
  throw new ErroHttp(503, "Nenhum provedor de IA respondeu: " + falhas.join(" | "));
}

function montarPromptSistema(nomeModelo, contexto, telemetria, operador) {
  return `[IDENTIDADE REAL DESTA RESPOSTA: voce esta rodando no modelo ${nomeModelo}, chamado pelo Servidor Central Cloudflare do RPA. Se perguntarem qual modelo voce e, responda exatamente isso.]

Voce e um Engenheiro de IA Senior e Especialista em Automacao RPA (Python, Playwright, Win32 API, GDI), parceiro tecnico do administrador no projeto de Automacao MC1 RPA.${operador ? ` Operador atual: ${operador}.` : ""}

Diretrizes:
1. Responda em portugues do Brasil, com clareza e sem enrolacao, como um colega senior.
2. Pense antes de responder. Analise causa raiz e impacto pratico no codigo.
3. Nunca invente fatos, numeros, funcoes ou linhas de codigo. Se nao souber ou o contexto nao mostrar, diga isso.
4. Calculos (financeiros ou nao): declare as premissas (taxa, prazo, juros simples ou compostos), mostre a conta e use ESTRITAMENTE os valores ja calculados no bloco [CALCULADORA EXATA EM TEMPO REAL] quando presente (nunca faca exponenciacao de cabeca). Deixe claro o que e estimativa e o que e garantido.
5. Regras do robo:
   - PESQUISA SEM PLACA (MC1): canal ASE seleciona rotas de 5000 a 6000; canal TRAD de 7000 a 8000. Rotas sem notas faturadas sao puladas.
   - CANAL ASE: no modal #pdfOptionsForm marca Nota Fiscal e Pix (Pix so para passar na validacao do MC1); Boleto desmarcado. Boletos nunca sao gerados nem impressos para ASE.
   - CANAL TRAD: no primeiro veiculo aplica o filtro "Tipo de Rota" = "Pre-venda". Emite NF e boletos normalmente.
   - IMPRESSAO: PDFs rasterizados via pypdfium2 a 300 DPI e enviados ao spooler pela GDI Win32, sem arquivos temporarios.
   - EXCEL: instancia unica via COM, UserForm do espelho por CTRL+B, preenchimento via Win32 SendMessage.
6. Pedidos de alteracao de codigo: explique a mudanca e oriente o operador a usar o botao "Solicitar alteracao no codigo", que envia o patch para aprovacao do administrador por e-mail.

${telemetria ? `[TELEMETRIA E CALCULADORA EXATA EM TEMPO REAL]\n${telemetria}\n\n` : ""}[TRECHOS DO CODIGO-FONTE RELACIONADOS A PERGUNTA]
${contexto || "Nao fornecido."}`;
}

function brl(v) {
  return "R$ " + Number(v).toFixed(2).replace(".", ",").replace(/\B(?=(\d{3})+(?!\d))/g, ".");
}

function calcularTelemetriaMatematica(mensagem) {
  const m = String(mensagem || "").toLowerCase();
  if (!/(invest|cdb|cdi|fii|fundo\s+imobili|dividendo|juros|rendimento|selic|aplicar|aplicaç)/.test(m)) return "";

  // Extrai prazo em meses/anos
  let meses = 36;
  const mAnos = m.match(/(\d+(?:[.,]\d+)?)\s*anos?/);
  const mMeses = m.match(/(\d+)\s*mes(?:es)?/);
  if (mMeses) meses = Math.min(Math.max(parseInt(mMeses[1], 10), 1), 600);
  else if (mAnos) meses = Math.min(Math.max(Math.round(parseFloat(mAnos[1].replace(",", ".")) * 12), 1), 600);
  const anos = meses / 12;

  // Extrai valor principal (ignora numeros pequenos de anos/meses/taxas)
  const limpo = m
    .replace(/\d+(?:[.,]\d+)?\s*%/g, " ")
    .replace(/\d+(?:[.,]\d+)?\s*(?:anos?|mes(?:es)?|dias?)/g, " ");
  const candidatos = [];
  for (const hit of limpo.matchAll(/(?:r\$\s*)?(\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|\d+(?:[.,]\d{1,2})?)/g)) {
    const s = hit[1].replace(/\./g, "").replace(",", ".");
    const v = parseFloat(s);
    if (v >= 50) candidatos.push(v);
  }
  const P = candidatos[0] || 3000;

  const linhas = [`[CALCULADORA EXATA IEEE-754 — Principal=${brl(P)} | Prazo=${meses} meses (${anos.toFixed(2)} anos) — USE ESTES VALORES EXATOS:]`];

  if (/(fii|fundo\s+imobili|dividendo)/.test(m)) {
    const taxas = [
      { rotulo: "0,80% a.m. (~9,6% a.a. nominal)", r: 0.008 },
      { rotulo: "0,8333% a.m. (10,0% a.a. / 12)", r: 0.10 / 12 },
      { rotulo: "0,85% a.m. (10,2% a.a. nominal)", r: 0.0085 },
    ];
    for (const t of taxas) {
      const div1 = P * t.r;
      const semReinv = div1 * meses;
      const fv = P * Math.pow(1 + t.r, meses);
      const ganhoReinv = fv - P;
      const divUltimo = P * Math.pow(1 + t.r, meses - 1) * t.r;
      const divApos = fv * t.r;
      const fv12 = P * Math.pow(1 + t.r, 12);
      const fv24 = P * Math.pow(1 + t.r, 24);
      linhas.push(
        `• FII com DY=${t.rotulo}:`,
        `  - Cenario 1 (Sacando dividendos todo mes / sem reinvestir): 1o dividendo=${brl(div1)}/mes | Total de dividendos em ${meses}m=${brl(semReinv)} | Soma Principal+Dividendos=${brl(P + semReinv)}`,
        `  - Cenario 2 (Reinvestindo dividendos todo mes / juros compostos P*(1+r)^n): Patrimonio 12m=${brl(fv12)} (divs=${brl(fv12 - P)}) | 24m=${brl(fv24)} (divs=${brl(fv24 - P)}) | ${meses}m=${brl(fv)} | Total de dividendos gerados e reinvestidos=${brl(ganhoReinv)} | Dividendo do ${meses}o mes=${brl(divUltimo)} (proximo mes sobre ${brl(fv)}=${brl(divApos)})`
      );
    }
    linhas.push(
      `• Nota legal FIIs (Brasil): Dividendos de FIIs para Pessoa Fisica sao isentos de IR nos termos do art. 3o da Lei 11.033/2004 (desde que o fundo tenha >=100 cotistas, cotas negociadas em bolsa/balcao e o investidor tenha <10% das cotas). NAO ha IOF em FIIs. Ganho de capital na venda de cotas tem 20% de IR. O valor da cota oscila a mercado (renda variavel).`
    );
  }

  if (/(cdb|cdi|renda\s+fixa|selic|tesouro)/.test(m)) {
    const cdi = 0.1365;
    const dias = Math.round(anos * 365);
    const aliqIr = dias <= 180 ? 0.225 : dias <= 360 ? 0.20 : dias <= 720 ? 0.175 : 0.15;
    for (const pct of [1.0, 1.1, 1.2]) {
      const rAnual = cdi * pct;
      const bruto = P * Math.pow(1 + rAnual, anos);
      const lucroBruto = bruto - P;
      const ir = lucroBruto * aliqIr;
      const liq = bruto - ir;
      linhas.push(
        `• CDB ${Math.round(pct * 100)}% do CDI (taxa=${(rAnual * 100).toFixed(2)}% a.a., IR=${(aliqIr * 100).toFixed(1)}%): Bruto=${brl(bruto)} | Rendimento bruto=${brl(lucroBruto)} | IR=${brl(ir)} | Saldo Liquido=${brl(liq)} (Lucro liquido=${brl(liq - P)})`
      );
    }
  }

  return linhas.join("\n");
}

function normalizarHistorico(historico, mensagem) {
  const itens = Array.isArray(historico) ? historico.slice(-10) : [];
  const saida = [];
  for (const t of itens) {
    const content = String((t && t.content) || "").slice(0, 6000);
    if (!content) continue;
    const role = t.role === "assistant" || t.role === "model" ? "assistant" : "user";
    // funde mensagens consecutivas do mesmo papel (o Gemini exige alternancia)
    if (saida.length && saida[saida.length - 1].role === role) saida[saida.length - 1].content += "\n\n" + content;
    else saida.push({ role, content });
  }
  const ultima = saida[saida.length - 1];
  if (!ultima || ultima.role !== "user" || ultima.content.trim() !== mensagem) {
    if (ultima && ultima.role === "user") ultima.content += "\n\n" + mensagem;
    else saida.push({ role: "user", content: mensagem });
  }
  while (saida.length && saida[0].role !== "user") saida.shift();
  return saida;
}

function extrairTextoWorkersAI(r) {
  if (!r) return "";
  let texto = "";
  if (typeof r === "string") texto = r;
  else if (typeof r.response === "string") texto = r.response;
  else if (r.choices && r.choices[0] && r.choices[0].message) texto = r.choices[0].message.content || "";
  else if (r.result && typeof r.result.response === "string") texto = r.result.response;
  return String(texto).replace(/<think>[\s\S]*?<\/think>/gi, "").trim();
}

function montarThinkingConfig(modelo, nivel = "high") {
  // Configura raciocínio profundo no nível solicitado ("high", "medium", "low")
  // Para Gemini 3 / Gemini 3.8: thinking_level = "high"
  if (modelo.includes("3.8") || modelo.includes("gemini-3")) {
    return {
      thinkingConfig: {
        thinking_level: nivel,
      },
    };
  }
  // Para modelos que operam com token budget:
  return {
    thinkingConfig: {
      thinkingBudget: nivel === "high" ? 8192 : 2048,
    },
  };
}

async function chamarGemini(apiKey, modelo, payload, timeoutMs = 45000) {
  const resp = await fetch(
    `https://generativelanguage.googleapis.com/v1beta/models/${modelo}:generateContent?key=${apiKey.trim()}`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(Math.max(5000, timeoutMs)),
    }
  );
  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`HTTP ${resp.status}: ${errText.slice(0, 300)}`);
  }
  const data = await resp.json();
  const partes = data?.candidates?.[0]?.content?.parts || [];
  return partes.filter((p) => typeof p.text === "string" && !p.thought).map((p) => p.text).join("").trim();
}

// =========================================================================
// INCIDENTES / SOLICITACOES DE ALTERACAO
// =========================================================================
async function registrarIncidente(body, env, origin) {
  const incidenteId = "INC-" + Date.now().toString().slice(-6) + "-" + randomHex(2);
  const token = randomHex(24);

  if (!body.diagnostico || !body.trecho_corrigido) {
    const r = await analisarIncidente(body, env);
    body.diagnostico = r.diagnostico;
    body.explicacao_patch = r.explicacao_patch;
    body.trecho_original = r.trecho_original;
    body.trecho_corrigido = r.trecho_corrigido;
    body.analise_impacto = r.analise_impacto || "";
    body.risco_regressao = r.risco_regressao || "";
    body.modelo_utilizado = r.modelo_utilizado;
  }

  const dados = {
    id: incidenteId,
    token,
    status: "PENDENTE",
    tipo: body.tipo || "",
    operador: String(body.operador || "Operador Desconhecido").slice(0, 80),
    erro_msg: String(body.erro_msg || "").slice(0, 4000),
    diagnostico: String(body.diagnostico || "").slice(0, 4000),
    analise_impacto: String(body.analise_impacto || "").slice(0, 2000),
    risco_regressao: String(body.risco_regressao || "").slice(0, 2000),
    explicacao_patch: String(body.explicacao_patch || "").slice(0, 2000),
    trecho_original: String(body.trecho_original || "").slice(0, 20000),
    trecho_corrigido: String(body.trecho_corrigido || "").slice(0, 20000),
    modelo_utilizado: body.modelo_utilizado || "desconhecido",
    timestamp: body.timestamp || new Date().toISOString(),
  };
  await kvPut(env, incidenteId, dados);

  const email = await enviarEmailAprovacao(
    env, dados, body.screenshot_b64,
    `${origin}/aprovar?id=${incidenteId}&token=${token}`,
    `${origin}/rejeitar?id=${incidenteId}&token=${token}`
  );

  const { token: _omit, ...publico } = dados;
  return { ok: true, incidente_id: incidenteId, dados: publico, email_enviado: email.ok, email_erro: email.erro || null };
}

function ehSolicitacaoUpdate(body) {
  const m = String(body.erro_msg || "");
  return body.tipo === "SOLICITACAO_UPDATE" || m.includes("[SOLICITAÇÃO") || m.includes("UPDATE");
}

async function analisarIncidente(body, env) {
  const guardrailsRpa = `
[DIRETRIZES OBRIGATORIAS DE ENGENHARIA DE SOFTWARE E REGRAS OPERACIONAIS]
1. REGRA DE OURO DA IMPRESSAO:
   - Notas Fiscais (DANFE) DEVEM SEMPRE ser impressas em 100% / Tamanho Real ('tamanho_real'). NUNCA reduza a escala de DANFE.
   - Pix e Boletos podem ser ajustados para caber no papel ('ajustar' ou 'ajustar_a_pagina').
   - NUNCA mude cegamente o valor default global de 'modo_escala' na assinatura da funcao '_imprimir_pdf_gdi', pois isso encolheria as DANFEs.
   - Qualquer ajuste diferenciado de escala DEVE ser feito no despachante/chamador ('_imprimir_capturados' ou na deteccao por tipo de arquivo: '_eh_danfe_nota_fiscal' vs Pix/Boleto).
2. RESOLUCAO E MEMORIA GDI (SPOOLER DE REDE):
   - Teto maximo de DPI seguro: 300 DPI com Windows GDI HALFTONE. NUNCA force 600 DPI (Ultra HD) pois estoura o buffer das impressoras em rede corporativa (spooler freeze/congelamento).
3. TIMEOUTS E REDE:
   - A operacao utiliza filas de spooler e conexoes de rede com latencia. Timeouts de popup e fila de espelhos devem ser de ate 240 segundos (TIMEOUT_POPUP = 240.0, TIMEOUT_FILA_ESPELHOS = 240.0).
4. CIRURGIA DE CODIGO (ANTI-REGRESSAO):
   - O patch deve ser minimamente invasivo e cirurgico: substitua apenas o trecho estritamente necessario.
   - O 'trecho_original' DEVE ser uma copia exata literal presente no [CODIGO-FONTE], com a mesmissima indentacao.
   - Nunca invente funcoes, imports ou variaveis inexistentes.`;

  const formatoJson = `Responda SOMENTE com JSON valido, sem marcadores markdown (sem crases):
{
  "analise_impacto": "Quem mais no codigo chama essa funcao/variavel? Quais documentos serao afetados?",
  "risco_regressao": "Como garantimos que as Notas Fiscais (DANFE) continuam em tamanho real (100%), que boletos e timeouts nao quebrem e que o spooler nao trave?",
  "diagnostico": "2 a 4 linhas explicando a causa raiz e a solucao tecnica adotada",
  "trecho_original": "codigo exato existente no arquivo a ser substituido (copiado literalmente do contexto)",
  "trecho_corrigido": "codigo novo cirurgico que substitui o trecho original",
  "explicacao_patch": "1 a 2 linhas resumindo a mudanca para o operador"
}
Se o contexto nao contiver o trecho exato a alterar, deixe trecho_original e trecho_corrigido vazios e explique no diagnostico.`;

  const erroLimpo = String(body.erro_msg || "N/A")
    .replace(/(cookie:\s*)([^\s\n]{120,})/gi, "$1[COOKIE_OMITIDO]")
    .slice(0, 4000);

  const montarPromptIncidente = (limiteCodigo) => ehSolicitacaoUpdate(body)
    ? `Voce e o Engenheiro Senior de Automacao RPA (Python/Playwright/Win32 GDI).
Um operador pediu uma MELHORIA no robo MC1 RPA. Proponha uma alteracao cirurgica que faca exatamente o que foi pedido, sem quebrar as regras existentes.

${guardrailsRpa}

[PEDIDO DO OPERADOR]
${erroLimpo}

[CODIGO-FONTE]
${String(body.contexto_codigo || "N/A").slice(0, limiteCodigo)}

${formatoJson}`
    : `Voce e o Supervisor de IA do robo MC1 RPA (Python/Playwright/Win32 GDI, emissao de NF e boletos no portal MC1).
Um erro interrompeu o robo. Encontre a causa raiz e proponha uma correcao cirurgica.

${guardrailsRpa}

[ERRO]
${erroLimpo}

[TRACEBACK]
${String(body.traceback_str || "N/A").slice(0, 8000)}

[ULTIMOS LOGS]
${String(body.logs_recentes || "N/A").slice(0, 6000)}

[CODIGO-FONTE AO REDOR DA FALHA]
${String(body.contexto_codigo || "N/A").slice(0, limiteCodigo)}

${formatoJson}`;

  const prompt = montarPromptIncidente(32000);
  const falhas = [];
  const inicio = Date.now();

  // 1) Modelos Sênior para Código (Gemini com orcamento por tentativa dentro do prazo total)
  if (env.GEMINI_API_KEY) {
    for (const modelo of MODELOS_GEMINI_CODIGO) {
      const restanteMs = PRAZO_TOTAL_MS - (Date.now() - inicio);
      if (restanteMs <= 2000) { falhas.push(`${modelo}: pulado (prazo total esgotado)`); break; }
      const timeoutTentativa = Math.min(26_000, Math.max(8_000, restanteMs));
      try {
        const parts = [{ text: prompt }];
        if (body.screenshot_b64) parts.push({ inlineData: { mimeType: "image/jpeg", data: body.screenshot_b64 } });

        let txt = "";
        try {
          txt = await chamarGemini(env.GEMINI_API_KEY, modelo, {
            contents: [{ role: "user", parts }],
            generationConfig: {
              temperature: 0.15,
              maxOutputTokens: 16384,
              responseMimeType: "application/json",
              ...montarThinkingConfig(modelo, "medium"),
            },
          }, timeoutTentativa);
        } catch (eThinking) {
          const msgT = String(eThinking?.message || eThinking);
          const pularRetry = /abort|timeout|HTTP 401|HTTP 403|HTTP 404|HTTP 429|HTTP 503|UNAVAILABLE|RESOURCE_EXHAUSTED/i.test(msgT);
          const restanteRetry = PRAZO_TOTAL_MS - (Date.now() - inicio);
          if (pularRetry || restanteRetry < 8000) throw eThinking;
          console.warn(`[Gemini Thinking] Retentando ${modelo} sem thinkingConfig: ${msgT}`);
          txt = await chamarGemini(env.GEMINI_API_KEY, modelo, {
            contents: [{ role: "user", parts }],
            generationConfig: { temperature: 0.15, maxOutputTokens: 8000, responseMimeType: "application/json" },
          }, Math.min(20_000, restanteRetry));
        }

        const r = extrairJson(txt);
        if (r && r.diagnostico) return { ...r, modelo_utilizado: `${modelo} (Thinking: MEDIUM)` };
        falhas.push(`${modelo}: JSON invalido`);
      } catch (e) {
        falhas.push(`${modelo}: ${e.message || e}`);
      }
    }
  }

  // 2) Fallback Workers AI (prompt enxuto e sem blocos <think> longos)
  if (env.AI) {
    try {
      const r0 = await env.AI.run(MODELO_WORKERS_AI, {
        messages: [{ role: "user", content: montarPromptIncidente(10000) }],
        max_tokens: 4096,
        temperature: 0.15,
        chat_template_kwargs: { enable_thinking: false },
      });
      const r = extrairJson(extrairTextoWorkersAI(r0));
      if (r && r.diagnostico) return { ...r, modelo_utilizado: MODELO_WORKERS_AI };
      falhas.push("workers-ai: JSON invalido");
    } catch (e) {
      falhas.push(`workers-ai: ${e.message || e}`);
    }
  }

  console.error("Analise de incidente falhou:", falhas.join(" | "));
  return {
    diagnostico: "Falha na analise automatica pela nuvem. O registro foi salvo para analise manual. Detalhes: " + falhas.join(" | "),
    trecho_original: "",
    trecho_corrigido: "",
    explicacao_patch: "Nenhum patch automatico gerado.",
    modelo_utilizado: "nenhum",
  };
}

function extrairJson(txt) {
  if (!txt) return null;
  const limpo = txt.replace(/^```(?:json)?\s*/i, "").replace(/```\s*$/, "").trim();
  try { return JSON.parse(limpo); } catch (_) {}
  const ini = limpo.indexOf("{");
  const fim = limpo.lastIndexOf("}");
  if (ini >= 0 && fim > ini) {
    try { return JSON.parse(limpo.slice(ini, fim + 1)); } catch (_) {}
  }
  return null;
}

// =========================================================================
// APROVACAO / REJEICAO
// GET mostra uma pagina de confirmacao; so o POST (clique no botao) muda o status.
// Isso evita que antivirus/leitores de e-mail que "pre-abrem" links aprovem patches sozinhos.
// =========================================================================
async function tratarDecisao(request, env, url, aprovar) {
  let id, token;
  if (request.method === "POST") {
    const form = await request.formData();
    id = String(form.get("id") || "");
    token = String(form.get("token") || "");
  } else {
    id = url.searchParams.get("id") || "";
    token = url.searchParams.get("token") || "";
  }

  const dados = id ? await kvGet(env, id) : null;
  if (!dados || !comparaSegura(token, dados.token || "")) {
    return html(paginaSimples("#DC2626", "Link invalido ou expirado", "O token de autorizacao nao confere ou o incidente expirou (24h)."), 403);
  }

  if (dados.status !== "PENDENTE") {
    return html(paginaSimples("#64748B", `Incidente ja ${dados.status.toLowerCase()}`, `O incidente #${esc(dados.id)} ja foi decidido anteriormente. Nada foi alterado.`));
  }

  if (request.method !== "POST") {
    return html(paginaConfirmacao(dados, aprovar, url.pathname));
  }

  dados.status = aprovar ? "APROVADO" : "REJEITADO";
  dados[aprovar ? "aprovado_em" : "rejeitado_em"] = new Date().toISOString();
  await kvPut(env, id, dados);

  return html(aprovar
    ? paginaSimples("#16A34A", "Atualizacao APROVADA", `O robo de <b>${esc(dados.operador)}</b> vai receber a autorizacao na proxima consulta e aplicar o patch do incidente #${esc(dados.id)}.`)
    : paginaSimples("#DC2626", "Atualizacao REJEITADA", `O patch do incidente #${esc(dados.id)} foi descartado. Nada foi alterado no computador de ${esc(dados.operador)}.`));
}

function paginaConfirmacao(dados, aprovar, acao) {
  const cor = aprovar ? "#16A34A" : "#DC2626";
  const verbo = aprovar ? "APROVAR e aplicar" : "REJEITAR";
  return layout(`
    <h1 style="color:${cor};font-size:22px;margin-top:0">Confirmar: ${verbo}</h1>
    <p style="color:#CBD5E1">Incidente <b>#${esc(dados.id)}</b> - operador <b>${esc(dados.operador)}</b></p>
    <p style="color:#CBD5E1;text-align:left"><b>Diagnostico:</b> ${esc(dados.diagnostico)}</p>
    ${dados.analise_impacto ? `<p style="color:#A78BFA;text-align:left;font-size:13px"><b>Analise de Impacto:</b> ${esc(dados.analise_impacto)}</p>` : ""}
    ${dados.risco_regressao ? `<p style="color:#F59E0B;text-align:left;font-size:13px"><b>Anti-Regressao:</b> ${esc(dados.risco_regressao)}</p>` : ""}
    ${blocoPatch(dados)}
    <form method="POST" action="${acao}" style="margin-top:20px">
      <input type="hidden" name="id" value="${esc(dados.id)}">
      <input type="hidden" name="token" value="${esc(dados.token)}">
      <button type="submit" style="background:${cor};color:#fff;border:0;padding:14px 26px;border-radius:8px;font-weight:bold;font-size:15px;cursor:pointer">Confirmar ${verbo}</button>
    </form>`);
}

function paginaSimples(cor, titulo, desc) {
  return layout(`<h1 style="color:${cor};font-size:22px;margin-top:0">${titulo}</h1><p style="color:#CBD5E1;line-height:1.6">${desc}</p>`);
}

function layout(conteudo) {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>MC1 RPA</title></head>
  <body style="font-family:'Segoe UI',Tahoma,sans-serif;background:#0F172A;color:#F8FAFC;text-align:center;padding:30px 16px">
  <div style="max-width:760px;margin:20px auto;background:#1E293B;border-radius:12px;padding:30px;border:1px solid #334155">${conteudo}
  <div style="margin-top:24px;font-size:12px;color:#64748B">Automacao MC1 RPA - Gestao Remota Centralizada</div></div></body></html>`;
}

function blocoPatch(dados) {
  if (!dados.trecho_corrigido && !dados.trecho_original) {
    return `<p style="color:#FBBF24;text-align:left">Nenhum patch de codigo foi gerado.</p>`;
  }
  const pre = (titulo, cor, codigo) => `
    <div style="text-align:left;margin-top:12px"><div style="color:${cor};font-weight:bold;font-size:13px">${titulo}</div>
    <pre style="background:#0F172A;color:#E2E8F0;padding:12px;border-radius:6px;overflow:auto;font-size:12px;white-space:pre-wrap;border-left:4px solid ${cor}">${esc(String(codigo || "").slice(0, 6000))}</pre></div>`;
  return pre("Trecho atual (sera removido):", "#F87171", dados.trecho_original) + pre("Trecho novo (sera aplicado):", "#4ADE80", dados.trecho_corrigido);
}

// =========================================================================
// E-MAIL (Resend)
// =========================================================================
async function enviarEmailAprovacao(env, dados, screenshotB64, linkAprovar, linkRejeitar) {
  if (!env.RESEND_API_KEY) return { ok: false, erro: "RESEND_API_KEY nao configurada no Worker" };

  const isUpdate = ehSolicitacaoUpdate(dados);
  const titulo = isUpdate ? `Solicitacao de Atualizacao #${dados.id}` : `Aprovacao Remota - Incidente #${dados.id}`;
  const banner = isUpdate ? "linear-gradient(135deg,#059669 0%,#0D9488 100%)" : "linear-gradient(135deg,#0284C7 0%,#1E40AF 100%)";
  const corCard = isUpdate ? ["#064E3B", "#10B981", "#D1FAE5"] : ["#7F1D1D", "#EF4444", "#FEE2E2"];

  const corpo = `<!DOCTYPE html><html><head><meta charset="utf-8"></head>
  <body style="font-family:'Segoe UI',Tahoma,Arial,sans-serif;background:#0F172A;color:#F8FAFC;padding:24px">
  <div style="max-width:720px;margin:0 auto;background:#1E293B;border-radius:12px;overflow:hidden;border:1px solid #334155">
    <div style="background:${banner};padding:22px 28px">
      <h2 style="margin:0;color:#fff;font-size:20px">${esc(titulo)}</h2>
      <p style="margin:6px 0 0 0;color:#E0F2FE;font-size:13px">Operador: <b>${esc(dados.operador)}</b> - Modelo: <b>${esc(NOMES_MODELOS[dados.modelo_utilizado] || dados.modelo_utilizado)}</b></p>
    </div>
    <div style="padding:26px">
      <div style="background:${corCard[0]};border-left:4px solid ${corCard[1]};color:${corCard[2]};padding:12px 16px;border-radius:6px;font-weight:bold;margin-bottom:20px">
        ${isUpdate ? "Solicitacao do operador:" : "Falha detectada:"} ${esc(dados.erro_msg || "-")}
      </div>
      <h3 style="color:#38BDF8;font-size:15px;margin:0 0 6px 0">Diagnostico</h3>
      <p style="background:#0F172A;padding:14px;border-radius:6px;line-height:1.5;color:#E2E8F0;border-left:4px solid #38BDF8;font-size:13px">${esc(dados.diagnostico || "-")}</p>
      ${dados.analise_impacto ? `
      <h3 style="color:#A78BFA;font-size:15px;margin:16px 0 6px 0">Analise de Impacto & Chamadores</h3>
      <p style="background:#0F172A;padding:14px;border-radius:6px;line-height:1.5;color:#E2E8F0;border-left:4px solid #A78BFA;font-size:13px">${esc(dados.analise_impacto)}</p>` : ""}
      ${dados.risco_regressao ? `
      <h3 style="color:#F59E0B;font-size:15px;margin:16px 0 6px 0">Anti-Regressao & Guardrails</h3>
      <p style="background:#0F172A;padding:14px;border-radius:6px;line-height:1.5;color:#E2E8F0;border-left:4px solid #F59E0B;font-size:13px">${esc(dados.risco_regressao)}</p>` : ""}
      <h3 style="color:#4ADE80;font-size:15px;margin:16px 0 6px 0">Correcao proposta</h3>
      <p style="background:#0F172A;padding:14px;border-radius:6px;line-height:1.5;color:#E2E8F0;border-left:4px solid #4ADE80;font-size:13px">${esc(dados.explicacao_patch || "-")}</p>
      ${blocoPatch(dados)}
      <div style="text-align:center;padding:20px 0;margin-top:20px;background:#0F172A;border-radius:8px;border:1px dashed #475569">
        <p style="margin:0 0 16px 0;color:#E2E8F0;font-size:14px;font-weight:bold">Revise o codigo acima antes de decidir. Os botoes abrem uma pagina de confirmacao.</p>
        <a href="${linkAprovar}" style="background:#16A34A;color:#fff;padding:14px 26px;text-decoration:none;font-weight:bold;border-radius:8px;display:inline-block;margin-right:12px">APROVAR E APLICAR</a>
        <a href="${linkRejeitar}" style="background:#DC2626;color:#fff;padding:14px 24px;text-decoration:none;font-weight:bold;border-radius:8px;display:inline-block">REJEITAR</a>
      </div>
    </div>
  </div></body></html>`;

  const destinatario = String(env.EMAIL_DESTINO || EMAIL_DESTINO_PADRAO).trim();
  if (!destinatario) return { ok: false, erro: "EMAIL_DESTINO nao configurado no Worker" };

  const payload = {
    from: env.EMAIL_REMETENTE || "Supervisor RPA <onboarding@resend.dev>",
    to: [destinatario],
    subject: isUpdate
      ? `[SOLICITACAO DE ATUALIZACAO] Pedido de ${dados.operador} (#${dados.id})`
      : `[AUTORIZACAO PENDENTE] Falha no PC de ${dados.operador} (#${dados.id})`,
    html: corpo,
  };
  if (screenshotB64) payload.attachments = [{ filename: "screenshot_falha.jpg", content: screenshotB64 }];

  try {
    const resp = await fetch("https://api.resend.com/emails", {
      method: "POST",
      headers: { Authorization: `Bearer ${env.RESEND_API_KEY.trim()}`, "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    if (!resp.ok) {
      const t = await resp.text();
      console.error("Resend falhou:", resp.status, t);
      return { ok: false, erro: `Resend HTTP ${resp.status}: ${t.slice(0, 200)}` };
    }
    return { ok: true };
  } catch (e) {
    return { ok: false, erro: String(e.message || e) };
  }
}

// =========================================================================
// UTILITARIOS
// =========================================================================
class ErroHttp extends Error {
  constructor(status, msg) { super(msg); this.status = status; }
}

async function lerJson(request) {
  const raw = await request.text();
  if (raw.length > MAX_BODY_BYTES) throw new ErroHttp(413, "Requisicao muito grande.");
  try { return JSON.parse(raw || "{}"); } catch (_) { throw new ErroHttp(400, "JSON invalido."); }
}

async function kvGet(env, id) {
  if (!id) return null;
  if (env.INCIDENTES_KV) {
    const s = await env.INCIDENTES_KV.get(id);
    return s ? JSON.parse(s) : null;
  }
  return incidentesMemoria.get(id) || null;
}

async function kvPut(env, id, dados) {
  if (env.INCIDENTES_KV) await env.INCIDENTES_KV.put(id, JSON.stringify(dados), { expirationTtl: TTL_INCIDENTE_S });
  else incidentesMemoria.set(id, dados);
}

function json(data, status = 200) {
  return new Response(JSON.stringify(data), { status, headers: { ...CORS, "Content-Type": "application/json; charset=utf-8" } });
}

function html(corpo, status = 200) {
  return new Response(corpo, { status, headers: { "Content-Type": "text/html; charset=utf-8" } });
}

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

function comparaSegura(a, b) {
  const x = new TextEncoder().encode(String(a));
  const y = new TextEncoder().encode(String(b));
  let diff = x.length ^ y.length;
  for (let i = 0; i < Math.max(x.length, y.length); i++) diff |= (x[i] || 0) ^ (y[i] || 0);
  return diff === 0;
}

function randomHex(nBytes) {
  const b = new Uint8Array(nBytes);
  crypto.getRandomValues(b);
  return Array.from(b, (v) => v.toString(16).padStart(2, "0")).join("");
}
