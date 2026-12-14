import requests
import logging
import mimetypes
import os
import base64
#from textwrap import dedent
from jinja2 import Environment, FileSystemLoader

# --- Variables de Entorno ---
service_n8n = os.getenv("service_n8n")
service_wsp = os.getenv("service_wsp")

webhook_wsp = os.getenv("webhook_wsp")
api_tracking = os.getenv("api_tracking")

webhook_correo = os.getenv("webhook_correo")
url_n8n_correo = f"{service_n8n}{webhook_correo}"

url_wsp_tracking = f"{service_wsp}{api_tracking}"

para_venv = os.getenv("para_wc")
para_lista = para_venv.split(",") if para_venv else []
copia_venv = os.getenv("copia_wc")
copias_lista = copia_venv.split(",") if copia_venv else []

ruta_plantilla = "/app/Codigo/Plantillas/Correo"
env = Environment(loader=FileSystemLoader(ruta_plantilla))

def enviar_error_general(ctx,palabra_clave,detalle_ramos,tipo_proc,evidencias_visuales=None):

    texto = 'el Neteo' if tipo_proc == 'NE' else f'la {palabra_clave}'

    logging.info("-----------------------------")

    template = env.get_template("error.html")

    html = template.render(
        titulo = f"⚠ Problemas en {texto}",
        cliente=ctx.cliente,
        ruc=ctx.ruc,
        detalle_ramos=detalle_ramos,
        evidencias_visuales=evidencias_visuales or []
    )

    polizas = ", ".join(
        str(x["poliza"])
        for x in detalle_ramos
    )

    payload = {
        "Para": para_lista,
        "Copia": copias_lista,
        "Asunto": f"Error en {texto} - Pólizas: {polizas}",
        "Mensaje": html
    }

    try:
        response = requests.post(url_n8n_correo,json=payload,timeout=30)

        if response.status_code in (200, 201, 204):
            logging.info(f"✅ Notificación enviada al equipo Jishu")
        else:
            logging.error(f"❌ Problemas en el envio de notificación al equipo Jishu - {response.status_code} - {response.text}")

    except Exception as e:
        logging.error(f"❌ Error enviando la notificación por el webhook, Motivo : {e}")

def _obtener_telefono(ramo):
    """Obtiene y normaliza el teléfono del ejecutivo o de emergencia con prefijo 51."""
    celular = ramo.celular if ramo.celular else os.getenv("celular_emergencia")

    if not celular or str(celular).strip().lower() == "none":
        logging.error("⚠️ No se pudo enviar WhatsApp: Teléfono del ejecutivo no está definido")
        return None

    telefono = str(celular).strip()
    if not telefono.startswith("51"):
        telefono = "51" + telefono
    return telefono

def enviar_mensaje_wsp(ramo,mensaje):

    logging.info("-----------------------------")
    logging.info(f"⌛ Enviando Notificación por WhatsApp")

    telefono = _obtener_telefono(ramo)
    if not telefono:
        return None

    payload = {
        "instance": os.getenv('instancia'),
        "number": telefono,
        "message": mensaje,
        "timeout_seconds": 300
    }

    try:
        response = requests.post(f"{url_wsp_tracking}/send",json=payload,timeout=30)
        response.raise_for_status()
        resultado = response.json()

        logging.info(
            f"✅ WhatsApp enviado a {telefono} | "
            f"Tracking ID: {resultado.get('tracking_id')}"
        )

        return resultado

    except requests.exceptions.RequestException as e:
        logging.error(f"❌ Error enviando WhatsApp: {e}")
        return None

def enviar_adjunto_wsp(ramo, ruta_archivo, mensaje=""):
    """Envía una imagen o archivo adjunto por WhatsApp en base64."""
    logging.info("-----------------------------")
    logging.info("⌛ Enviando Adjunto por WhatsApp")

    telefono = _obtener_telefono(ramo)
    if not telefono:
        return None

    if not ruta_archivo or not os.path.isfile(ruta_archivo):
        logging.error(f"⚠️ No se pudo enviar adjunto por WhatsApp: archivo no encontrado ({ruta_archivo})")
        return None

    nombre_archivo = os.path.basename(ruta_archivo)
    ext = os.path.splitext(nombre_archivo)[1].lower()
    mediatype = "image" if ext in (".png", ".jpg", ".jpeg", ".webp", ".gif") else "document"
    mimetype = mimetypes.guess_type(ruta_archivo)[0] or "application/octet-stream"

    with open(ruta_archivo, "rb") as f:
        media_base64 = base64.b64encode(f.read()).decode("utf-8")

    payload = {
        "instance": os.getenv("instancia"),
        "number": telefono,
        "mediatype": mediatype,
        "mimetype": mimetype,
        "filename": nombre_archivo,
        "media": media_base64,
        "caption": mensaje,
    }

    try:
        response = requests.post(f"{url_wsp_tracking}/send-media", json=payload, timeout=30)
        response.raise_for_status()
        resultado = response.json()

        logging.info(f"✅ Adjunto '{nombre_archivo}' enviado por WhatsApp a {telefono}")
        return resultado

    except requests.exceptions.RequestException as e:
        logging.error(f"❌ Error enviando adjunto por WhatsApp: {e}")
        return None
