// Teste local do Worker com env simulado (sem Cloudflare). Uso: node test_local.mjs
import worker from "./src/index.js";

const kv = new Map();
let aiCalls = 0;
const env = {
  OTA_AUTH_SECRET: "test-secret-local",
  EMAIL_DESTINO: "admin@example.com",
  AI: {
    async run(model, input) {
      aiCalls++;
      const ultima = input.messages[input.messages.length - 1].content;
      if (ultima.includes("Responda SOMENTE com JSON")) {
        return { choices: [{ message: { content: '```json\n{"diagnostico":"Timeout curto <script>","trecho_original":"TIMEOUT = 5","trecho_corrigido":"TIMEOUT = 15","explicacao_patch":"Aumenta o timeout."}\n```' } }] };
      }
      const sys = input.messages[0].content;
      const ident = sys.match(/rodando no modelo ([^,]+),/)[1];
      return { choices: [{ message: { content: `<think>pensando</think>Sou o ${ident}.` } }] };
    },
  },
  INCIDENTES_KV: {
    async get(k) { return kv.get(k) ?? null; },
    async put(k, v) { kv.set(k, v); },
  },
};
const H = { "X-OTA-Secret": "test-secret-local", "Content-Type": "application/json" };
const base = "https://seu-worker.workers.dev";
const call = (path, init = {}) => worker.fetch(new Request(base + path, init), env);
let falhas = 0;
const ok = (cond, msg) => { console.log((cond ? "PASS " : "FAIL ") + msg); if (!cond) falhas++; };

// 1. auth
let r = await call("/api/chat", { method: "POST", body: "{}" });
ok(r.status === 401, "sem X-OTA-Secret -> 401");

// 2. status
r = await call("/api/status", { headers: H });
let j = await r.json();
ok(j.workers_ai === true && j.gemini_configurado === false && j.kv_vinculado === true, "status reporta bindings");

// 3. chat com historico contendo a mensagem atual
r = await call("/api/chat", { method: "POST", headers: H, body: JSON.stringify({
  mensagem: "qual modelo?", historico: [{ role: "assistant", content: "Ola" }, { role: "user", content: "qual modelo?" }],
}) });
j = await r.json();
ok(r.status === 200 && j.modelo === "@cf/zai-org/glm-4.7-flash", "chat usa GLM-4.7-Flash");
ok(j.resposta === "Sou o GLM-4.7-Flash (Zhipu AI) via Cloudflare Workers AI." , "identidade dinamica e <think> removido: " + j.resposta);

// 4. chat vazio
r = await call("/api/chat", { method: "POST", headers: H, body: JSON.stringify({ mensagem: "" }) });
ok(r.status === 400, "mensagem vazia -> 400");

// 5. chat sem nenhum provedor (mas com segredo configurado)
r = await worker.fetch(
  new Request(base + "/api/chat", { method: "POST", headers: H, body: JSON.stringify({ mensagem: "oi" }) }),
  { OTA_AUTH_SECRET: "test-secret-local" }
);
ok(r.status === 503, "sem provedores -> 503");

// 5b. worker sem OTA_AUTH_SECRET configurado bloqueia com 500
r = await worker.fetch(
  new Request(base + "/api/chat", { method: "POST", headers: H, body: JSON.stringify({ mensagem: "oi" }) }),
  {}
);
ok(r.status === 500, "sem OTA_AUTH_SECRET no env -> 500");

// 6. incidente (GLM fallback, sem Resend)
r = await call("/api/incidente", { method: "POST", headers: H, body: JSON.stringify({
  operador: "Teste", tipo: "SOLICITACAO_UPDATE", erro_msg: "[SOLICITAÇÃO] aumentar timeout", contexto_codigo: "TIMEOUT = 5",
}) });
j = await r.json();
const id = j.incidente_id;
ok(j.ok && id && j.dados.trecho_corrigido === "TIMEOUT = 15" && j.dados.token === undefined, "incidente registrado sem vazar token");
ok(j.email_enviado === false && /RESEND_API_KEY/.test(j.email_erro), "sem Resend -> email_enviado=false com motivo");

const token = JSON.parse(kv.get(id)).token;

// 7. GET aprovar mostra confirmacao e NAO aprova
r = await call(`/aprovar?id=${id}&token=${token}`);
let html = await r.text();
ok(r.status === 200 && html.includes('method="POST"') && html.includes("&lt;script&gt;"), "GET /aprovar mostra confirmacao com HTML escapado");
ok(JSON.parse(kv.get(id)).status === "PENDENTE", "GET nao muda status");

// 8. token errado
r = await call(`/aprovar?id=${id}&token=errado`);
ok(r.status === 403, "token invalido -> 403");

// 9. POST aprova
const fd = new FormData(); fd.set("id", id); fd.set("token", token);
r = await call("/aprovar", { method: "POST", body: fd });
ok(r.status === 200 && JSON.parse(kv.get(id)).status === "APROVADO", "POST /aprovar aprova");

// 10. polling nao devolve token
r = await call(`/api/incidente/${id}`, { headers: H });
j = await r.json();
ok(j.status === "APROVADO" && j.token === undefined, "polling devolve status sem token");

// 11. segunda decisao bloqueada
const fd2 = new FormData(); fd2.set("id", id); fd2.set("token", token);
r = await call("/rejeitar", { method: "POST", body: fd2 });
ok(JSON.parse(kv.get(id)).status === "APROVADO", "nao pode rejeitar depois de aprovado");

console.log(falhas ? `\n${falhas} FALHA(S)` : "\nTODOS OS TESTES PASSARAM");
if (falhas) process.exitCode = 1;
process.exit(falhas ? 1 : 0);

