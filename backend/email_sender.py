"""
Envio de e-mail via SMTP usando as credenciais configuradas em variáveis de ambiente.

Variáveis de ambiente necessárias:
    SMTP_HOST     (padrão: smtp-mail.outlook.com)
    SMTP_PORT     (padrão: 587)
    SMTP_USER     endereço do remetente
    SMTP_PASSWORD senha do remetente
"""
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

SMTP_HOST = os.environ.get("SMTP_HOST", "smtp-mail.outlook.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587"))
SMTP_USER = os.environ.get("SMTP_USER", "")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD", "")


def send_docx(
    to_email: str,
    form_name: str,
    docx_bytes: bytes,
    docx_filename: str,
):
    """Envia o .docx gerado como anexo para to_email."""
    if not SMTP_USER or not SMTP_PASSWORD:
        raise RuntimeError(
            "Credenciais SMTP não configuradas. "
            "Defina SMTP_USER e SMTP_PASSWORD nas variáveis de ambiente."
        )

    msg = MIMEMultipart()
    msg["From"] = SMTP_USER
    msg["To"] = to_email
    msg["Subject"] = f"[DocFill] Nova resposta: {form_name}"

    body = (
        f"Uma nova resposta foi enviada para o formulário \"{form_name}\".\n\n"
        f"O documento preenchido está anexado a este e-mail.\n\n"
        f"— DocFill Online"
    )
    msg.attach(MIMEText(body, "plain", "utf-8"))

    part = MIMEBase("application", "octet-stream")
    part.set_payload(docx_bytes)
    encoders.encode_base64(part)
    part.add_header(
        "Content-Disposition",
        f'attachment; filename="{docx_filename}"',
    )
    msg.attach(part)

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
        server.ehlo()
        server.starttls()
        server.login(SMTP_USER, SMTP_PASSWORD)
        server.sendmail(SMTP_USER, to_email, msg.as_string())
