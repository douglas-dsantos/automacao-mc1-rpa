"""server.py - Servidor em Python para Aprovação Remota de Patches (FastAPI / HTTP Standard)
Pode ser executado localmente ou hospedado gratuitamente no Render.com / Railway / Koyeb.
Recebe incidentes dos clientes, envia e-mail com botões e autoriza a atualização.
"""

from __future__ import annotations

import base64
import json
import os
import sys
import threading
import time
import urllib.request
from datetime import datetime
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

PORTA = int(os.environ.get("PORT", 8080))
EMAIL_DESTINO = os.environ.get("EMAIL_DESTINO", "").strip()
EMAIL_REMETENTE = os.environ.get("EMAIL_REMETENTE", "Supervisor RPA <onboarding@resend.dev>").strip()
RESEND_API_KEY = os.environ.get("RESEND_API_KEY", "")

# Armazenamento em memória dos incidentes
incidentes = {}


def enviar_email_aprovacao_resend(body, id_incidente, link_aprovar, link_rejeitar, resend_key):
    if not resend_key or not EMAIL_DESTINO:
        return
    html = f"""
    <!DOCTYPE html>
    <html>
    <head><meta charset="utf-8"></head>
    <body style="font-family: 'Segoe UI', Tahoma, Arial, sans-serif; background-color: #0F172A; color: #F8FAFC; padding: 24px;">
      <div style="max-width: 680px; margin: 0 auto; background-color: #1E293B; border-radius: 12px; overflow: hidden; box-shadow: 0 8px 24px rgba(0,0,0,0.5); border: 1px solid #334155;">
        <div style="background: linear-gradient(135deg, #0284C7 0%, #1E40AF 100%); padding: 22px 28px;">
          <h2 style="margin: 0; color: #FFFFFF; font-size: 20px;">🚨 [Aprovação Remota] Incidente #{id_incidente}</h2>
          <p style="margin: 6px 0 0 0; color: #BAE6FD; font-size: 13px;">Operador: <b>{body.get('operador')}</b></p>
        </div>
        <div style="padding: 26px;">
          <div style="background-color: #7F1D1D; border-left: 4px solid #EF4444; color: #FEE2E2; padding: 12px 16px; border-radius: 6px; font-weight: bold; margin-bottom: 20px;">
            Falha: {body.get('erro_msg', '')[:300]}
          </div>
          <h3 style="color: #38BDF8; font-size: 15px; margin: 0 0 6px 0;">🔍 Diagnóstico (Gemini Flash):</h3>
          <p style="background-color: #0F172A; padding: 14px; border-radius: 6px; line-height: 1.5; color: #E2E8F0; border-left: 4px solid #38BDF8; margin-bottom: 20px; font-size: 13px;">
            {body.get('diagnostico', '')}
          </p>
          <h3 style="color: #4ADE80; font-size: 15px; margin: 0 0 6px 0;">💡 Correção Proposta (Patch):</h3>
          <p style="background-color: #0F172A; padding: 14px; border-radius: 6px; line-height: 1.5; color: #E2E8F0; border-left: 4px solid #4ADE80; margin-bottom: 24px; font-size: 13px;">
            {body.get('explicacao_patch', '')}
          </p>
          <div style="text-align: center; padding: 20px 0; background-color: #0F172A; border-radius: 8px; border: 1px dashed #475569;">
            <p style="margin: 0 0 16px 0; color: #E2E8F0; font-size: 14px; font-weight: bold;">
              Deseja autorizar a aplicação desta correção no computador de {body.get('operador')}?
            </p>
            <a href="{link_aprovar}" style="background-color: #16A34A; color: #FFFFFF; padding: 14px 26px; text-decoration: none; font-weight: bold; border-radius: 8px; display: inline-block; margin-right: 12px; font-size: 14px;">
              ✅ APROVAR E APLICAR NO CLIENTE
            </a>
            <a href="{link_rejeitar}" style="background-color: #DC2626; color: #FFFFFF; padding: 14px 24px; text-decoration: none; font-weight: bold; border-radius: 8px; display: inline-block; font-size: 14px;">
              ❌ REJEITAR
            </a>
          </div>
        </div>
      </div>
    </body>
    </html>
    """
    payload = {
        "from": EMAIL_REMETENTE,
        "to": [EMAIL_DESTINO],
        "subject": f"🚨 [AUTORIZAÇÃO PENDENTE] Falha no PC de {body.get('operador')} (#{id_incidente})",
        "html": html,
    }
    if body.get("screenshot_b64"):
        payload["attachments"] = [{"filename": "screenshot_falha.jpg", "content": body.get("screenshot_b64")}]

    try:
        dados_bytes = json.dumps(payload).encode("utf-8")
        req = urllib.request.Request(
            "https://api.resend.com/emails",
            data=dados_bytes,
            headers={
                "Authorization": f"Bearer {resend_key.strip()}",
                "Content-Type": "application/json",
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/124.0.0.0",
            },
            method="POST",
        )
        urllib.request.urlopen(req, timeout=20)
    except Exception as exc:
        print(f"Erro ao enviar e-mail pelo servidor: {exc}", file=sys.stderr)


class ServidorHandler(BaseHTTPRequestHandler):
    def _enviar_json(self, status_code: int, dados: dict):
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(json.dumps(dados).encode("utf-8"))

    def _enviar_html(self, status_code: int, html_str: str):
        self.send_response(status_code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(html_str.encode("utf-8"))

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, Authorization, User-Agent, X-OTA-Secret")
        self.end_headers()

    def do_POST(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/incidente":
            segredo = os.environ.get("OTA_AUTH_SECRET", "").strip()
            if segredo and self.headers.get("X-OTA-Secret", "") != segredo:
                self._enviar_json(401, {"ok": False, "erro": "Não autorizado"})
                return
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8"))

            incidente_id = "INC-" + str(int(time.time()))[-6:]
            token_seguro = os.urandom(16).hex()

            incidentes[incidente_id] = {
                "id": incidente_id,
                "token": token_seguro,
                "status": "PENDENTE",
                "operador": body.get("operador", "Operador"),
                "dados": body,
                "timestamp": datetime.now().isoformat(),
            }

            host = self.headers.get("Host", f"localhost:{PORTA}")
            proto = "https" if "https" in self.headers.get("X-Forwarded-Proto", "") else "http"
            link_aprovar = f"{proto}://{host}/aprovar?id={incidente_id}&token={token_seguro}"
            link_rejeitar = f"{proto}://{host}/rejeitar?id={incidente_id}&token={token_seguro}"

            # Enviar e-mail em thread para responder rápido
            threading.Thread(
                target=enviar_email_aprovacao_resend,
                args=(body, incidente_id, link_aprovar, link_rejeitar, RESEND_API_KEY),
                daemon=True,
            ).start()

            self._enviar_json(200, {"ok": True, "incidente_id": incidente_id})
        else:
            self._enviar_json(404, {"erro": "Não encontrado"})

    def do_GET(self):
        parsed = urlparse(self.path)
        params = parse_qs(parsed.query)

        # Polling do status
        if parsed.path.startswith("/api/incidente/"):
            incidente_id = parsed.path.split("/")[-1]
            inc = incidentes.get(incidente_id)
            if inc:
                self._enviar_json(200, {"status": inc["status"], "id": incidente_id})
            else:
                self._enviar_json(404, {"status": "NAO_ENCONTRADO"})
            return

        # Ação de Aprovação por e-mail
        if parsed.path == "/aprovar":
            id_inc = params.get("id", [""])[0]
            token = params.get("token", [""])[0]
            inc = incidentes.get(id_inc)
            if inc and inc["token"] == token:
                inc["status"] = "APROVADO"
                html = f"""
                <html><body style="font-family:sans-serif; text-align:center; padding:50px; background:#0F172A; color:#F8FAFC;">
                <h1 style="color:#16A34A;">✅ Atualização Aprovada com Sucesso!</h1>
                <p>O robô de <b>{inc['operador']}</b> recebeu a autorização e o patch está sendo instalado agora automaticamente no computador dele.</p>
                </body></html>
                """
                self._enviar_html(200, html)
            else:
                self._enviar_html(403, "<h1>Token inválido ou expirado.</h1>")
            return

        # Ação de Rejeição por e-mail
        if parsed.path == "/rejeitar":
            id_inc = params.get("id", [""])[0]
            token = params.get("token", [""])[0]
            inc = incidentes.get(id_inc)
            if inc and inc["token"] == token:
                inc["status"] = "REJEITADO"
                html = f"""
                <html><body style="font-family:sans-serif; text-align:center; padding:50px; background:#0F172A; color:#F8FAFC;">
                <h1 style="color:#DC2626;">❌ Atualização Rejeitada</h1>
                <p>O chamado #{id_inc} foi descartado. Nenhuma modificação foi feita no computador de {inc['operador']}.</p>
                </body></html>
                """
                self._enviar_html(200, html)
            else:
                self._enviar_html(403, "<h1>Token inválido ou expirado.</h1>")
            return

        self._enviar_html(200, "<h1>Servidor RPA Cloud Relay Ativo 🚀</h1>")


if __name__ == "__main__":
    server = HTTPServer(("0.0.0.0", PORTA), ServidorHandler)
    print(f"Servidor Cloud Relay rodando na porta {PORTA}...")
    server.serve_forever()
