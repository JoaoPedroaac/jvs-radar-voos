import json
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path
from flask import Flask, jsonify, render_template_string, request
import requests

BASE_DIR = Path(__file__).resolve().parent
SECRET_PATH = BASE_DIR / "telegram_secret.json"
SCANNER_PATH = BASE_DIR / "scanner.py"

app = Flask(__name__)

PAGE_HTML = """<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Conectar iPhone ao JVS Alerta de Voos (Telegram 24/7)</title>
<style>
    :root { --bg:#090d16; --card:#131b2e; --box:#0b101d; --border:rgba(59,130,246,0.3); --text:#f8fafc; --muted:#94a3b8; --blue:#3b82f6; --green:#10b981; }
    * { box-sizing:border-box; margin:0; padding:0; font-family:'Segoe UI',system-ui,sans-serif; }
    body { background:var(--bg); color:var(--text); padding:30px; max-width:920px; margin:0 auto; }
    h1 { font-size:1.5rem; margin-bottom:6px; }
    .sub { color:var(--muted); font-size:0.9rem; margin-bottom:22px; }
    .card { background:var(--card); border:1px solid var(--border); border-radius:14px; padding:22px; margin-bottom:18px; display:flex; flex-direction:column; gap:14px; }
    .step-badge { background:var(--blue); color:#fff; font-weight:800; font-size:0.75rem; padding:4px 10px; border-radius:6px; width:fit-content; }
    .qr-row { display:flex; gap:20px; align-items:center; flex-wrap:wrap; }
    .qr-box { background:#fff; padding:10px; border-radius:10px; }
    input { width:100%; background:var(--box); border:1px solid rgba(148,163,184,0.25); color:#fff; padding:12px 14px; border-radius:9px; font-size:0.95rem; }
    .btn { background:var(--green); color:#052e16; border:none; padding:13px 20px; border-radius:9px; font-weight:800; font-size:0.95rem; cursor:pointer; }
    .btn:hover { filter:brightness(1.1); }
    .status { padding:14px; border-radius:10px; background:var(--box); font-size:0.9rem; line-height:1.5; display:none; }
    code { background:#0b101d; color:#fde047; padding:3px 7px; border-radius:5px; }
</style>
</head>
<body>
    <h1>📲 JVS Alerta de Voos no seu iPhone (24h / Madrugada / Fim de Semana)</h1>
    <div class="sub">Por que Telegram + GitHub Cloud? Porque o WhatsApp bloqueia bots não-oficiais e exige PC ligado, enquanto o Telegram + GitHub Actions é <strong>100% gratuito, nunca bloqueia e roda 24h na nuvem mesmo com seu notebook desligado após as 18:00!</strong></div>

    <div class="card">
        <span class="step-badge">PASSO 1 NO SEU IPHONE (30 SEGUNDOS)</span>
        <div class="qr-row">
            <div class="qr-box">
                <img src="https://api.qrserver.com/v1/create-qr-code/?size=135x135&data=https://t.me/BotFather" alt="QR BotFather" width="135" height="135" />
            </div>
            <div style="flex:1; line-height:1.65; font-size:0.92rem;">
                1. Aponte a câmera do seu iPhone para o QR Code ao lado (ou abra <strong>@BotFather</strong> no Telegram).<br>
                2. Envie <code>/newbot</code>, escolha qualquer nome (ex: <code>JVS Voos</code>) e um usuário terminando em <code>bot</code> (ex: <code>jvsvoos_joao_bot</code>).<br>
                3. Copie o <strong>Token</strong> que o BotFather te mandar, clique no link do seu novo bot que ele gerou e toque em <strong>COMEÇAR (Start)</strong> no iPhone! *(Se quiser receber num grupo, adicione o bot no grupo e mande um "oi" lá).*
            </div>
        </div>
    </div>

    <div class="card">
        <span class="step-badge">PASSO 2 — VINCULAR E RECEBER AS OFERTAS AGORA NO IPHONE</span>
        <label style="font-size:0.85rem; color:var(--muted);">Cole aqui o Token do @BotFather:</label>
        <input type="text" id="tokenInput" placeholder="Ex: 7482910394:AAHxyz..." value="{{ saved_token }}" />
        <button class="btn" onclick="connectBot()">🚀 Detectar Meu iPhone Automaticamente & Enviar Ofertas Agora!</button>
        <div id="statusBox" class="status"></div>
    </div>

    <div class="card" id="cloudCard" style="display: {{ 'flex' if saved_chat else 'none' }};">
        <span class="step-badge" style="background:#8b5cf6;">PASSO 3 — ATIVAR VARREDURA 24/7 COM PC DESLIGADO (18:00 ÀS 08:00)</span>
        <div style="font-size:0.9rem; line-height:1.6;">
            Já deixei o robô de nuvem pronto em <code>JVS\\VOO\\.github\\workflows\\radar_voos_24h.yml</code>!<br>
            Para ele rodar de madrugada e fim de semana com seu PC desligado:<br>
            1. Crie um repositório privado gratuito no seu GitHub (ex: <code>jvs-radar-voos</code>) e suba a pasta <code>JVS\\VOO</code>.<br>
            2. Em <strong>Settings ➔ Secrets and variables ➔ Actions</strong> do repositório, adicione estes 2 Secrets:<br>
            • <code>TELEGRAM_BOT_TOKEN</code> = <code id="secToken">{{ saved_token }}</code><br>
            • <code>TELEGRAM_CHAT_ID</code> = <code id="secChat">{{ saved_chat }}</code>
        </div>
    </div>

<script>
async function connectBot() {
    const token = document.getElementById('tokenInput').value.trim();
    const box = document.getElementById('statusBox');
    box.style.display = 'block';
    box.style.color = '#fde047';
    box.innerHTML = '⏳ Procurando sua mensagem no Bot e disparando as ofertas "Saiu, Pegou!" para o seu iPhone...';

    const res = await fetch('/api/connect', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({ token })
    });
    const data = await res.json();
    if (data.ok) {
        box.style.color = '#34d399';
        box.innerHTML = `✅ <strong>Conectado com sucesso a ${data.chat_title} (Chat ID: ${data.chat_id})!</strong><br>Olhe a tela do seu iPhone agora: já enviei as ofertas excelentes atuais no formato de cards com botão de emissão!`;
        document.getElementById('secToken').innerText = token;
        document.getElementById('secChat').innerText = data.chat_id;
        document.getElementById('cloudCard').style.display = 'flex';
    } else {
        box.style.color = '#fca5a5';
        box.innerHTML = '❌ ' + data.error;
    }
}
</script>
</body>
</html>
"""

@app.route("/")
def index():
    sec = {}
    if SECRET_PATH.exists():
        try:
            sec = json.loads(SECRET_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return render_template_string(
        PAGE_HTML,
        saved_token=sec.get("bot_token", ""),
        saved_chat=sec.get("chat_id", ""),
    )

@app.route("/api/connect", methods=["POST"])
def api_connect():
    data = request.get_json(force=True)
    token = (data.get("token") or "").strip()
    if ":" not in token:
        return jsonify({"ok": False, "error": "Token inválido. Copie o token completo enviado pelo @BotFather (formato 123456:ABC...)."})

    try:
        r = requests.get(f"https://api.telegram.org/bot{token}/getUpdates", timeout=10).json()
    except Exception as e:
        return jsonify({"ok": False, "error": f"Erro de conexão com Telegram: {e}"})

    if not r.get("ok"):
        return jsonify({"ok": False, "error": "O Telegram recusou esse Token. Verifique se copiou inteiro."})

    results = r.get("result") or []
    if not results:
        return jsonify({
            "ok": False,
            "error": "Ainda não recebi seu 'Start/Oi' no bot! Abra o seu novo bot no Telegram do iPhone, toque em COMEÇAR (ou envie 'oi') e clique neste botão novamente!"
        })

    # Pick most recent chat (private or group)
    last_msg = results[-1].get("message") or results[-1].get("my_chat_member") or results[-1].get("channel_post") or {}
    chat = last_msg.get("chat") or {}
    chat_id = str(chat.get("id") or "")
    chat_title = chat.get("title") or chat.get("first_name") or "Seu iPhone"

    if not chat_id:
        return jsonify({"ok": False, "error": "Envie uma mensagem 'oi' para o seu bot no iPhone e tente novamente."})

    SECRET_PATH.write_text(
        json.dumps({"bot_token": token, "chat_id": chat_id, "chat_title": chat_title}, indent=2),
        encoding="utf-8",
    )

    # Immediately send welcome + trigger live deal dispatch!
    requests.post(
        f"https://api.telegram.org/bot{token}/sendMessage",
        json={
            "chat_id": chat_id,
            "text": "🔥 <b>JVS Alerta de Voos Conectado!</b>\nEnviando agora as ofertas <b>SAIU, PEGOU!</b> ativas neste minuto...",
            "parse_mode": "HTML",
        },
        timeout=10,
    )
    subprocess.Popen([sys.executable, str(SCANNER_PATH), "--background", "--test-telegram"])

    return jsonify({"ok": True, "chat_id": chat_id, "chat_title": chat_title})


if __name__ == "__main__":
    threading.Timer(1.0, lambda: webbrowser.open("http://127.0.0.1:5088")).start()
    app.run(host="127.0.0.1", port=5088, debug=False, use_reloader=False)
