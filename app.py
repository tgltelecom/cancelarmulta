"""
app.py — Backend CancelarMulta.com.br
Fluxo: Formulário → Mercado Pago → Webhook → Gera Recurso → Envia E-mail

Dependências: pip install flask mercadopago python-docx sib-api-v3-sdk python-dotenv pdfplumber
"""

import os
import re
import io
import json
import hmac
import hashlib
import logging
import time
from datetime import datetime

import mercadopago
import sib_api_v3_sdk
from sib_api_v3_sdk.rest import ApiException
from flask import Flask, request, jsonify, redirect, render_template_string, url_for
from dotenv import load_dotenv

from recurso import gerar_recurso

load_dotenv()

# ─────────────────────────────────────────────
# Estatísticas de funil (reset ao reiniciar)
# ─────────────────────────────────────────────
STATS = {
    'started_at': int(time.time()),
    'leads': 0,
    'mp_redirects': 0,
    'approved': 0,
    'docs_generated': 0,
    'emails_sent': 0,
    'obrigado': 0,
    'aguardando': 0,
}


app = Flask(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────
# CORS — permite que cancelarmulta.com.br chame a API
# ─────────────────────────────────────────────
@app.after_request
def add_cors(response):
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type, Authorization"
    return response

@app.route("/extrair-pdf", methods=["OPTIONS"])
@app.route("/processar-pdf", methods=["OPTIONS"])
@app.route("/checkout", methods=["OPTIONS"])
def cors_preflight():
    return "", 204

# ─────────────────────────────────────────────
# Configuração via variáveis de ambiente (.env)
# ─────────────────────────────────────────────
MP_ACCESS_TOKEN = os.environ["MP_ACCESS_TOKEN"]
MP_WEBHOOK_SECRET = os.environ.get("MP_WEBHOOK_SECRET", "")
BREVO_API_KEY = os.environ["BREVO_API_KEY"]
EMAIL_REMETENTE = os.environ.get("EMAIL_REMETENTE", "noreply@cancelarmulta.com.br")
NOME_REMETENTE = os.environ.get("NOME_REMETENTE", "CancelarMulta")
BASE_URL = os.environ.get("BASE_URL", "https://cancelarmulta.com.br")
# URL do backend Railway - usada para webhook e paginas de retorno do MP
BACKEND_URL = os.environ.get("BACKEND_URL", "https://web-production-1925e.up.railway.app")

PRECOS = {
    "bafometro": 99.90,
    "default": 49.00,
}

def preco_para(infracao: str) -> float:
    return PRECOS.get(infracao, PRECOS["default"])

sdk = mercadopago.SDK(MP_ACCESS_TOKEN)

# ─────────────────────────────────────────────
# ROTA 1: Recebe o formulário e cria pagamento
# ─────────────────────────────────────────────
@app.route("/checkout", methods=["POST"])
def checkout():
    dados = {
        "nome": request.form.get("nome", "").strip(),
        "email": request.form.get("email", "").strip().lower(),
        "cpf": request.form.get("cpf", "").strip(),
        "auto": request.form.get("auto", "").strip(),
        "placa": request.form.get("placa", "").strip().upper(),
        "data_infracao": request.form.get("data", "").strip(),
        "estado": request.form.get("estado", "").strip().upper(),
        "infracao": request.form.get("infracao", "outro").strip(),
        "descricao_extra": request.form.get("descricao_extra", "").strip(),
        "equipamento": request.form.get("equipamento", "").strip(),
        "serie_equipamento": request.form.get("serie_equipamento", "").strip(),
        "velocidade_medida": request.form.get("velocidade_medida", "").strip(),
        "velocidade_limite": request.form.get("velocidade_limite", "").strip(),
    }

    campos_obrigatorios = ["nome", "email", "auto", "placa", "estado"]
    for campo in campos_obrigatorios:
        if not dados.get(campo):
            return jsonify({"erro": f"Campo obrigatório ausente: {campo}"}), 400

    log.info(f"Novo pedido: auto={dados['auto']} placa={dados['placa']} email={dados['email']}")
    STATS['leads'] += 1

    preco = preco_para(dados["infracao"])
    label_tipo = "Bafômetro" if dados["infracao"] == "bafometro" else "Multa de Trânsito"

    preference_data = {
        "items": [
            {
                "title": f"Recurso Administrativo — {label_tipo} — Auto {dados['auto']}",
                "quantity": 1,
                "unit_price": preco,
                "currency_id": "BRL",
                }
        ],
        "payer": {
            "name": dados["nome"],
            "email": dados["email"],
        },
        "metadata": dados,
        "back_urls": {
            "success": f"{BACKEND_URL}/obrigado",
            "failure": f"{BASE_URL}/?erro=pagamento",
            "pending": f"{BACKEND_URL}/aguardando",
            },
        "auto_return": "approved",
        "notification_url": f"{BACKEND_URL}/webhook/mercadopago",
        "statement_descriptor": "CANCELARMULTA",
        "expires": False,
    }

    result = sdk.preference().create(preference_data)

    if result["status"] not in (200, 201):
        log.error(f"Erro ao criar preferência MP: {result}")
        return jsonify({"erro": "Erro ao iniciar pagamento. Tente novamente."}), 500

    init_point = result["response"]["init_point"]
    log.info(f"Preferência criada: {result['response']['id']} → {init_point}")
    STATS['mp_redirects'] += 1

    return redirect(init_point)

# ─────────────────────────────────────────────
# ROTA 1b: Processa PDF da Notificação de Autuação
# ─────────────────────────────────────────────
@app.route("/extrair-pdf", methods=["POST"])
@app.route("/processar-pdf", methods=["POST"])  # alias legado
def processar_pdf():
    """Extrai dados da Notificação de Autuação (PDF) do DETRAN."""
    if "pdf" not in request.files:
        return jsonify({"sucesso": False, "erro": "Nenhum arquivo enviado"}), 400

    arquivo = request.files["pdf"]
    if not arquivo.filename.lower().endswith(".pdf"):
        return jsonify({"sucesso": False, "erro": "Arquivo deve ser PDF"}), 400

    try:
        import pdfplumber

        pdf_bytes = arquivo.read()
        pdf_io = io.BytesIO(pdf_bytes)

        texto = ""
        with pdfplumber.open(pdf_io) as pdf:
            for page in pdf.pages:
                texto += (page.extract_text() or "") + "\n"

        if not texto.strip():
            return jsonify({"sucesso": False, "erro": "Não foi possível extrair texto do PDF"}), 422

        dados = extrair_dados_notificacao(texto)
        log.info(f"PDF processado: {dados}")
        return jsonify({"sucesso": True, "dados": dados})

    except ImportError:
        log.error("pdfplumber não instalado")
        return jsonify({"sucesso": False, "erro": "Biblioteca PDF não disponível"}), 500
    except Exception as e:
        log.error(f"Erro ao processar PDF: {e}", exc_info=True)
        return jsonify({"sucesso": False, "erro": "Erro ao processar PDF"}), 500


def extrair_dados_notificacao(texto: str) -> dict:
    """Extrai campos estruturados de uma Notificação de Autuação do DETRAN."""
    dados = {}

    # Auto de infração
    m = re.search(r'(?:auto(?:\s+de\s+infra[çc][aã]o)?|n[oº°]\.?\s*(?:do\s+)?auto)[:\s]+([A-Z]?\d{6,12})', texto, re.IGNORECASE)
    if not m:
        m = re.search(r'\b([A-Z]{1,2}\d{8,10})\b', texto)
    if m:
        dados["auto"] = m.group(1).strip()

    # Placa — Mercosul (ABC1D23) ou antigo (ABC-1234 / ABC1234)
    m = re.search(r'\b([A-Z]{3}[-\s]?\d[A-Z0-9]\d{2})\b', texto)
    if m:
        dados["placa"] = re.sub(r'[-\s]', '', m.group(1))

    # Data da infração
    m = re.search(
        r'(?:data\s+(?:da\s+)?infra[çc][aã]o|data\s+hora)[:\s]+(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})',
        texto, re.IGNORECASE
    )
    if not m:
        m = re.search(r'(?:data)[:\s]+(\d{2}/\d{2}/\d{4})', texto, re.IGNORECASE)
    if m:
        raw = m.group(1)
        partes = re.split(r'[/\-]', raw)
        if len(partes) == 3:
            dia, mes, ano = partes
            if len(ano) == 2:
                ano = "20" + ano
            dados["data_infracao"] = f"{ano}-{mes.zfill(2)}-{dia.zfill(2)}"

    # Código da infração (5 dígitos)
    mapa_codigos = {
        "74550": "velocidade_20_50",
        "74630": "velocidade_ate_20",
        "74720": "velocidade_acima_50",
        "55411": "celular",
        "60501": "sinal",
        "55250": "estacionamento",
        "51851": "cnh_vencida",
        "60402": "ultrapassagem",
        "51571": "bafometro",
    }
    m = re.search(r'(?:c[oó]digo|enquadramento)[:\s]+(\d{5})', texto, re.IGNORECASE)
    if not m:
        for cod in mapa_codigos:
            if cod in texto:
                dados["codigo_infracao"] = cod
                dados["infracao"] = mapa_codigos[cod]
                break
    if m:
        cod = m.group(1)
        dados["codigo_infracao"] = cod
        dados["infracao"] = mapa_codigos.get(cod, "outro")

    # Estado (DETRAN)
    m = re.search(r'\bDETRAN[/\-]?([A-Z]{2})\b', texto)
    if not m:
        m = re.search(
            r'\b(SP|RJ|MG|RS|PR|SC|BA|GO|PE|CE|AM|PA|MA|ES|RN|AL|PB|MT|MS|RO|SE|AC|AP|RR|TO|DF|PI)\b',
            texto
        )
    if m:
        dados["estado"] = m.group(1)

    # Dados técnicos do equipamento
    m = re.search(r'(?:n[oº°]\.?\s*(?:do\s+)?equipamento|equipamento\s+n[oº°]?)[:\s]+([A-Z0-9\-\/]{3,30})', texto, re.IGNORECASE)
    if not m:
        m = re.search(r'(?:equipamento|fabricante|marca)[:\s]+([^\n]{5,80})', texto, re.IGNORECASE)
    if m:
        dados["num_equipamento"] = m.group(1).strip()

    m = re.search(r'(?:n[oº°]\.?\s*(?:de\s+)?s[eé]rie|serie\s+n[oº°]?)[:\s]+([A-Z0-9\-]{4,30})', texto, re.IGNORECASE)
    if m:
        dados["serie_equipamento"] = m.group(1).strip()

    # Velocidades (para infração de velocidade)
    m = re.search(r'(?:velocidade\s+(?:medida|aferida|registrada|real))[:\s]+(\d+)\s*km', texto, re.IGNORECASE)
    if m:
        dados["velocidade_medida"] = m.group(1)

    m = re.search(r'(?:velocidade\s+(?:considerada|adotada))[:\s]+(\d+)\s*km', texto, re.IGNORECASE)
    if m:
        dados["velocidade_considerada"] = m.group(1)

    m = re.search(r'(?:velocidade\s+(?:regulamentada|m[aá]xima|permitida|limite))[:\s]+(\d+)\s*km', texto, re.IGNORECASE)
    if m:
        dados["velocidade_limite"] = m.group(1)

    # Local da infração
    m = re.search(r'(?:local\s+(?:da\s+)?infra[çc][aã]o|endere[çc]o\s+(?:do\s+)?local)[:\s]+([^\n]{5,120})', texto, re.IGNORECASE)
    if m:
        dados["local_infracao"] = m.group(1).strip()

    # Validade da aferição (para recurso de radar)
    m = re.search(r'(?:validade\s+(?:da\s+)?aferi[çc][aã]o|certif\w+\s+valid)[:\s]+(\d{1,2}/\d{1,2}/\d{2,4})', texto, re.IGNORECASE)
    if m:
        dados["validade_aferição"] = m.group(1)

    # Prazo limite para recurso (30 dias após data da infração)
    if "data_infracao" in dados:
        try:
            from datetime import datetime, timedelta
            dt = datetime.strptime(dados["data_infracao"], "%Y-%m-%d")
            prazo = dt + timedelta(days=30)
            dados["data_limite_recurso"] = prazo.strftime("%d/%m/%Y")
        except Exception:
            pass

    return dados


# ─────────────────────────────────────────────
# ROTA 2: Webhook do Mercado Pago
# ─────────────────────────────────────────────
@app.route("/webhook/mercadopago", methods=["POST"])
def webhook_mp():
    if MP_WEBHOOK_SECRET:
        sig_header = request.headers.get("x-signature", "")
        sig_id = request.headers.get("x-request-id", "")
        try:
            parts = dict(p.split("=", 1) for p in sig_header.split(","))
            ts = parts.get("ts", "")
            v1 = parts.get("v1", "")
            manifest = f"id:{sig_id};request-id:{sig_id};ts:{ts};"
            expected = hmac.new(MP_WEBHOOK_SECRET.encode(), manifest.encode(), hashlib.sha256).hexdigest()
            if not hmac.compare_digest(expected, v1):
                log.warning("Assinatura do webhook inválida")
                return jsonify({"erro": "Assinatura inválida"}), 401
        except Exception as e:
            log.warning(f"Erro ao verificar assinatura: {e}")

    payload = request.get_json(silent=True) or {}
    log.info(f"Webhook recebido: {payload.get('type')} id={payload.get('data', {}).get('id')}")

    if payload.get("type") != "payment":
        return jsonify({"ok": True}), 200

    payment_id = payload.get("data", {}).get("id")
    if not payment_id:
        return jsonify({"ok": True}), 200

    payment_result = sdk.payment().get(payment_id)
    if payment_result["status"] != 200:
        log.error(f"Erro ao buscar pagamento {payment_id}")
        return jsonify({"erro": "Pagamento não encontrado"}), 404

    payment = payment_result["response"]
    status = payment.get("status")

    log.info(f"Pagamento {payment_id}: status={status}")

    if status != "approved":
        return jsonify({"ok": True}), 200

    STATS['approved'] += 1
    dados = payment.get("metadata", {})
    if not dados or not dados.get("email"):
        log.error(f"Metadata vazia para pagamento {payment_id}")
        return jsonify({"erro": "Dados do cliente ausentes"}), 400

    try:
        docx_bytes = gerar_recurso(dados)
        log.info(f"Recurso gerado para auto={dados.get('auto')} ({len(docx_bytes)} bytes)")
        STATS['docs_generated'] += 1
    except Exception as e:
        log.error(f"Erro ao gerar recurso: {e}", exc_info=True)
        return jsonify({"erro": "Erro ao gerar recurso"}), 500

    try:
        enviar_recurso_email(
            destinatario_email=dados["email"],
            destinatario_nome=dados.get("nome", "Cliente"),
            auto=dados.get("auto", "—"),
            placa=dados.get("placa", "—"),
            docx_bytes=docx_bytes,
        )
        log.info(f"E-mail enviado para {dados['email']}")
        STATS['emails_sent'] += 1
    except Exception as e:
        log.error(f"Erro ao enviar e-mail: {e}", exc_info=True)

    return jsonify({"ok": True}), 200


# ─────────────────────────────────────────────
# Envio de e-mail via Brevo
# ─────────────────────────────────────────────
def enviar_recurso_email(destinatario_email, destinatario_nome, auto, placa, docx_bytes):
    import base64

    configuration = sib_api_v3_sdk.Configuration()
    configuration.api_key["api-key"] = BREVO_API_KEY
    api_instance = sib_api_v3_sdk.TransactionalEmailsApi(sib_api_v3_sdk.ApiClient(configuration))

    nome_arquivo = f"Recurso_Multa_{auto.replace(' ', '_')}.docx"
    conteudo_b64 = base64.b64encode(docx_bytes).decode("utf-8")

    html_body = f"""
<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
  <div style="background: #0F1A0F; padding: 24px 32px;">
    <h1 style="color: #fff; margin: 0; font-size: 22px;">CancelarMulta</h1>
  </div>
  <div style="padding: 32px; background: #fff; border: 1px solid #E2E0D8;">
    <h2 style="color: #1A1A18; font-size: 18px;">Olá, {destinatario_nome.split()[0]}!</h2>
    <p style="color: #5F5E5A; line-height: 1.7;">
      Seu recurso administrativo está pronto e segue em anexo neste e-mail.
    </p>
    <div style="background: #F9F9F8; border-left: 4px solid #0F1A0F; padding: 16px 20px; margin: 20px 0; border-radius: 4px;">
      <strong>Auto de infração:</strong> {auto}<br>
      <strong>Placa:</strong> {placa.upper()}
    </div>
    <h3 style="color: #1A1A18; font-size: 15px;">O que fazer agora?</h3>
    <ol style="color: #5F5E5A; line-height: 2;">
      <li>Abra o arquivo <strong>{nome_arquivo}</strong> (anexo deste e-mail)</li>
      <li>Leia o recurso e confira seus dados</li>
      <li>Imprima e assine o documento</li>
      <li>Protocole no DETRAN do seu estado (presencialmente ou pelo portal online)</li>
    </ol>
    <p style="color: #5F5E5A; font-size: 13px;">
      ⚠️ <strong>Atenção:</strong> Você tem 30 dias da data de notificação para protocolar o recurso.
      Não pague a multa antes de protocolar — o pagamento implica reconhecimento da infração.
    </p>
    <div style="text-align: center; margin-top: 28px;">
      <a href="https://cancelarmulta.com.br" style="background: #0F1A0F; color: #fff;
         padding: 12px 28px; border-radius: 6px; text-decoration: none; font-weight: bold;">
        Voltar ao site
      </a>
    </div>
  </div>
  <div style="padding: 16px 32px; background: #F9F9F8; text-align: center;
       border: 1px solid #E2E0D8; border-top: none; font-size: 12px; color: #9B9A94;">
        CancelarMulta.com.br · Não garantimos o resultado do recurso
        </div>
</div>
"""

    send_smtp_email = sib_api_v3_sdk.SendSmtpEmail(
        to=[{"email": destinatario_email, "name": destinatario_nome}],
        sender={"email": EMAIL_REMETENTE, "name": NOME_REMETENTE},
        subject=f"Seu recurso de multa está pronto — Auto {auto}",
        html_content=html_body,
        bcc=[{"email": "guilherme@tgltelecom.com.br"}],
        attachment=[{
            "content": conteudo_b64,
            "name": nome_arquivo,
        }],
    )

    api_instance.send_transac_email(send_smtp_email)


# ─────────────────────────────────────────────
# Páginas de retorno do Mercado Pago
# ─────────────────────────────────────────────
TEMPLATE_OBRIGADO = """
<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Pagamento confirmado — CancelarMulta</title>
  <style>
    body { font-family: -apple-system, sans-serif; background: #F9F9F8; display: flex;
           align-items: center; justify-content: center; min-height: 100vh; margin: 0; }
    .card { background: #fff; border: 1px solid #E2E0D8; border-radius: 12px;
            padding: 48px 40px; max-width: 480px; text-align: center; }
    h1 { font-size: 24px; color: #1A1A18; margin-bottom: 8px; }
    p { color: #5F5E5A; line-height: 1.7; margin-bottom: 20px; }
    a { display: inline-block; background: #0F1A0F; color: #fff;
        padding: 12px 28px; border-radius: 8px; text-decoration: none; font-weight: 600; }
  </style>
<!-- Google Ads Conversion -->
<script async src="https://www.googletagmanager.com/gtag/js?id=AW-18294989174"></script>
<script>
window.dataLayer = window.dataLayer || [];
function gtag(){dataLayer.push(arguments);}
gtag('js', new Date());
gtag('config', 'AW-18294989174');
gtag('event', 'conversion', {'send_to': 'AW-18294989174/zQqCCNPhnsocEPbC3ZNE', 'value': 49.0, 'currency': 'BRL'});
</script>
</head>
<body>
  <div class="card">
    <div style="font-size:52px;margin-bottom:16px">✅</div>
    <h1>Pagamento confirmado!</h1>
    <p>Seu recurso está sendo gerado e será enviado para o seu e-mail em até 30 minutos.</p>
    <p>Fique de olho na caixa de entrada (e no spam, por garantia).</p>
    <a href="/">Voltar ao início</a>
  </div>
</body>
</html>
"""

TEMPLATE_AGUARDANDO = """
<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Aguardando confirmação — CancelarMulta</title>
  <style>
    body { font-family: -apple-system, sans-serif; background: #F9F9F8; display: flex;
           align-items: center; justify-content: center; min-height: 100vh; margin: 0; }
    .card { background: #fff; border: 1px solid #E2E0D8; border-radius: 12px;
            padding: 48px 40px; max-width: 480px; text-align: center; }
    h1 { font-size: 22px; color: #1A1A18; }
    p { color: #5F5E5A; line-height: 1.7; }
  </style>
</head>
<body>
  <div class="card">
    <div style="font-size:48px">⏳</div>
    <h1>Pagamento em processamento</h1>
    <p>Seu pagamento está sendo confirmado. Assim que aprovado, enviaremos o recurso para o seu e-mail.</p>
    <p>Isso pode levar alguns minutos dependendo do método de pagamento.</p>
  </div>
</body>
</html>
"""

@app.route("/obrigado")
def obrigado():
    payment_id = request.args.get('payment_id') or request.args.get('collection_id')
    status = request.args.get('status') or request.args.get('collection_status')
    preference_id = request.args.get('preference_id')
    log.info(f"[CONVERSAO] /obrigado: payment_id={payment_id} status={status} pref={preference_id}")
    STATS['obrigado'] += 1
    return render_template_string(TEMPLATE_OBRIGADO)

@app.route("/aguardando")
def aguardando():
    payment_id = request.args.get('payment_id') or request.args.get('collection_id')
    status = request.args.get('status') or request.args.get('collection_status')
    preference_id = request.args.get('preference_id')
    log.info(f"[AGUARDANDO] /aguardando: payment_id={payment_id} status={status} pref={preference_id}")
    STATS['aguardando'] += 1
    return render_template_string(TEMPLATE_AGUARDANDO)

# ─────────────────────────────────────────────
# Health check
# ─────────────────────────────────────────────
@app.route("/stats")
def stats_endpoint():
    return jsonify({**STATS, 'uptime_seconds': int(time.time()) - STATS['started_at']})

# ─────────────────────────────────────────────
@app.route("/health")
def health():
    return jsonify({"status": "ok", "ts": datetime.utcnow().isoformat()})

# ─────────────────────────────────────────────
# Inicialização
# ─────────────────────────────────────────────
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "false").lower() == "true"
    app.run(host="0.0.0.0", port=port, debug=debug)
