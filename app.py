"""
app.py — Backend CancelarMulta.com.br
Fluxo: Formulário → Mercado Pago → Webhook → Gera Recurso → Envia E-mail

Dependências: pip install flask mercadopago python-docx sib-api-v3-sdk python-dotenv
"""

import os
import json
import hmac
import hashlib
import logging
from datetime import datetime

import mercadopago
import sib_api_v3_sdk
from sib_api_v3_sdk.rest import ApiException
from flask import Flask, request, jsonify, redirect, render_template_string, url_for
from dotenv import load_dotenv

from recurso import gerar_recurso

load_dotenv()

app = Flask(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────
# Configuração via variáveis de ambiente (.env)
# ─────────────────────────────────────────────
MP_ACCESS_TOKEN   = os.environ["MP_ACCESS_TOKEN"]       # Token Mercado Pago
MP_WEBHOOK_SECRET = os.environ.get("MP_WEBHOOK_SECRET", "")  # Segredo do webhook (opcional mas recomendado)
BREVO_API_KEY     = os.environ["BREVO_API_KEY"]         # Chave API Brevo (e-mail)
EMAIL_REMETENTE   = os.environ.get("EMAIL_REMETENTE", "noreply@cancelarmulta.com.br")
NOME_REMETENTE    = os.environ.get("NOME_REMETENTE", "CancelarMulta")
BASE_URL          = os.environ.get("BASE_URL", "https://cancelarmulta.com.br")

# Tabela de preços por tipo de infração
PRECOS = {
    "bafometro": 99.90,   # Infração mais complexa — preço diferenciado
    "default":   49.00,   # Todas as demais infrações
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
        "nome":          request.form.get("nome", "").strip(),
        "email":         request.form.get("email", "").strip().lower(),
        "cpf":           request.form.get("cpf", "").strip(),
        "auto":          request.form.get("auto", "").strip(),
        "placa":         request.form.get("placa", "").strip().upper(),
        "data_infracao": request.form.get("data", "").strip(),
        "estado":        request.form.get("estado", "").strip().upper(),
        "infracao":      request.form.get("infracao", "outro").strip(),
    }

    # Validação básica
    campos_obrigatorios = ["nome", "email", "auto", "placa", "estado"]
    for campo in campos_obrigatorios:
        if not dados.get(campo):
            return jsonify({"erro": f"Campo obrigatório ausente: {campo}"}), 400

    log.info(f"Novo pedido: auto={dados['auto']} placa={dados['placa']} email={dados['email']}")

    # Determina preço conforme tipo de infração
    preco = preco_para(dados["infracao"])
    label_tipo = "Bafômetro" if dados["infracao"] == "bafometro" else "Multa de Trânsito"

    # Criar preferência de pagamento no Mercado Pago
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
        "metadata": dados,  # Guarda os dados para usar no webhook
        "back_urls": {
            "success": f"{BASE_URL}/obrigado",
            "failure": f"{BASE_URL}/?erro=pagamento",
            "pending": f"{BASE_URL}/aguardando",
        },
        "auto_approve": False,
        "notification_url": f"{BASE_URL}/webhook/mercadopago",
        "statement_descriptor": "CANCELARMULTA",
        "expires": False,
    }

    result = sdk.preference().create(preference_data)

    if result["status"] not in (200, 201):
        log.error(f"Erro ao criar preferência MP: {result}")
        return jsonify({"erro": "Erro ao iniciar pagamento. Tente novamente."}), 500

    init_point = result["response"]["init_point"]
    log.info(f"Preferência criada: {result['response']['id']} → {init_point}")

    return redirect(init_point)


# ─────────────────────────────────────────────
# ROTA 2: Webhook do Mercado Pago
# ─────────────────────────────────────────────
@app.route("/webhook/mercadopago", methods=["POST"])
def webhook_mp():
    # Verificação de assinatura (se configurada)
    if MP_WEBHOOK_SECRET:
        sig_header = request.headers.get("x-signature", "")
        sig_id     = request.headers.get("x-request-id", "")
        try:
            parts  = dict(p.split("=", 1) for p in sig_header.split(","))
            ts     = parts.get("ts", "")
            v1     = parts.get("v1", "")
            manifest = f"id:{sig_id};request-id:{sig_id};ts:{ts};"
            expected = hmac.new(MP_WEBHOOK_SECRET.encode(), manifest.encode(), hashlib.sha256).hexdigest()
            if not hmac.compare_digest(expected, v1):
                log.warning("Assinatura do webhook inválida")
                return jsonify({"erro": "Assinatura inválida"}), 401
        except Exception as e:
            log.warning(f"Erro ao verificar assinatura: {e}")

    payload = request.get_json(silent=True) or {}
    log.info(f"Webhook recebido: {payload.get('type')} id={payload.get('data', {}).get('id')}")

    # Só processar pagamentos aprovados
    if payload.get("type") != "payment":
        return jsonify({"ok": True}), 200

    payment_id = payload.get("data", {}).get("id")
    if not payment_id:
        return jsonify({"ok": True}), 200

    # Buscar detalhes do pagamento
    payment_result = sdk.payment().get(payment_id)
    if payment_result["status"] != 200:
        log.error(f"Erro ao buscar pagamento {payment_id}")
        return jsonify({"erro": "Pagamento não encontrado"}), 404

    payment = payment_result["response"]
    status  = payment.get("status")

    log.info(f"Pagamento {payment_id}: status={status}")

    if status != "approved":
        # Pagamento pendente ou recusado — não processa
        return jsonify({"ok": True}), 200

    # Recupera os dados do cliente da metadata
    dados = payment.get("metadata", {})
    if not dados or not dados.get("email"):
        log.error(f"Metadata vazia para pagamento {payment_id}")
        return jsonify({"erro": "Dados do cliente ausentes"}), 400

    # Gera o recurso Word
    try:
        docx_bytes = gerar_recurso(dados)
        log.info(f"Recurso gerado para auto={dados.get('auto')} ({len(docx_bytes)} bytes)")
    except Exception as e:
        log.error(f"Erro ao gerar recurso: {e}", exc_info=True)
        return jsonify({"erro": "Erro ao gerar recurso"}), 500

    # Envia por e-mail
    try:
        enviar_recurso_email(
            destinatario_email=dados["email"],
            destinatario_nome=dados.get("nome", "Cliente"),
            auto=dados.get("auto", "—"),
            placa=dados.get("placa", "—"),
            docx_bytes=docx_bytes,
        )
        log.info(f"E-mail enviado para {dados['email']}")
    except Exception as e:
        log.error(f"Erro ao enviar e-mail: {e}", exc_info=True)
        # Não retorna erro — pagamento já foi aprovado. Log para retry manual.

    return jsonify({"ok": True}), 200


# ─────────────────────────────────────────────
# Envio de e-mail via Brevo (ex-Sendinblue)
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
        CancelarMulta.com.br · Não somos escritório de advocacia · Não garantimos o resultado do recurso
      </div>
    </div>
    """

    send_smtp_email = sib_api_v3_sdk.SendSmtpEmail(
        to=[{"email": destinatario_email, "name": destinatario_nome}],
        sender={"email": EMAIL_REMETENTE, "name": NOME_REMETENTE},
        subject=f"Seu recurso de multa está pronto — Auto {auto}",
        html_content=html_body,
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
    .icon { font-size: 52px; margin-bottom: 16px; }
    h1 { font-size: 24px; color: #1A1A18; margin-bottom: 8px; }
    p { color: #5F5E5A; line-height: 1.7; margin-bottom: 20px; }
    a { display: inline-block; background: #0F1A0F; color: #fff;
        padding: 12px 28px; border-radius: 8px; text-decoration: none; font-weight: 600; }
  </style>
</head>
<body>
  <div class="card">
    <div class="icon">✅</div>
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
    return render_template_string(TEMPLATE_OBRIGADO)


@app.route("/aguardando")
def aguardando():
    return render_template_string(TEMPLATE_AGUARDANDO)


# ─────────────────────────────────────────────
# Health check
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
