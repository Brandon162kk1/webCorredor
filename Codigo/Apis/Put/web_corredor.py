import requests
import logging
import os
import json
#from dotenv import load_dotenv
from types import SimpleNamespace
from Apis.Post.webhook import enviar_adjunto_wsp
from LinuxDebian.Carpetas.rutas import obtener_imagenes_error_para_nota

#load_dotenv("/app/variables.env")

# --- Variables de Entorno ---
API_KEY = os.getenv("API_KEY")
API_BASE_URL = os.getenv("API_BASE_URL") 
PUERTO_HOST = os.getenv("PUERTO_HOST",API_BASE_URL)

#-- Header Global para autenticación (si es necesario) --
headers = {
    "X-Api-Key": API_KEY
}

def enviar_aviso_captcha(ramo):

    url = f"{API_BASE_URL}/api/plantilla-captcha/movimiento/{ramo.id_poliza}"

    payload = {
      "captchaRequerido": True
    }

    try:
        response = requests.put(url,json=payload,headers=headers,timeout=30)
        if response.status_code in (200, 201, 204):
            logging.info(f"✅ Aviso de captcha enviado correctamente al Movimiento {ramo.id_poliza}")
        else:
            logging.error(f"❌ Error enviando aviso de captcha " f"| Status {response.status_code} | Resp {response.text}")
    except Exception as e:
        logging.error(f"❌ Error conectando al API para enviar aviso de captcha | {e}")

def enviar_puerto(id_movimiento,puerto):

    url = f"{API_BASE_URL}/api/movimiento/{id_movimiento}/puerto-host"

    payload = {
        "puertoHost": f"{PUERTO_HOST}:{puerto}"
    }

    try:
        response = requests.put(url,json=payload,headers=headers,timeout=30)

        if response.status_code in (200, 201, 204):
            logging.info(f"✅ Puerto enviado registrado correctamente | Movimiento {id_movimiento}")
        else:
            logging.error(f"❌ Error registrando puerto | Movimiento {id_movimiento} " f"| Status {response.status_code} | Resp {response.text}")

    except Exception as e:
        logging.error(f"❌ Error conectando al API para registrar puerto | Movimiento {id_movimiento} | {e}")
 
def enviar_estaca(id_movimiento, ramo, afirmacion_constancia,afirmacion_proforma,mensaje):

    logging.info("-----------------------------")
    logging.info(f"⌛ Actualizando {mensaje} → {id_mov} ({ctx_ramo.ramo})")
    
    url = f"{API_BASE_URL}/api/movimiento/{id_movimiento}/estaca-ramo"

    payload = {
        "ramo": ramo,
        "estaca": afirmacion_constancia,
        "estacaProforma": afirmacion_proforma
    }

    try:
        response = requests.put(url,json=payload,headers=headers,timeout=30)

        if response.status_code in (200, 201, 204):
            logging.info(f"✅ Registro actualizado correctamente | Movimiento {id_movimiento} | Ramo {ramo}")
        else:
            logging.error(f"❌ Error actualizando registro | Movimiento {id_movimiento} " f"| Status {response.status_code} | Resp {response.text}")

    except Exception as e:
        logging.error(f"❌ Error conectando al API para actualizar | Movimiento {id_movimiento} | Ramo {ramo} | {e}")

def enviar_error_movimiento(id_movimiento, ctx_ramo, error, detalle_error,ruta_carpeta,const):

    logging.info("-----------------------------")
    logging.info(f"⌛ Enviando error '{ctx_ramo.ramo}' → {id_movimiento}")

    url = f"{API_BASE_URL}/api/movimiento/{id_movimiento}/error"

    imagenes = obtener_imagenes_error_para_nota(ruta_carpeta, const)

    payload = {
        "ramo": ctx_ramo.ramo,
        "error": error,
        "detalleError": str(detalle_error)
    }

    if imagenes:
        payload["imagenes"] = imagenes

    try:
        response = requests.put(url,json=payload,headers=headers,timeout=30)

        if response.status_code in (200, 201, 204):
            logging.info(f"✅ Error registrado correctamente | Movimiento {id_movimiento} | Ramo {ctx_ramo.ramo}")
        else:
            logging.error(f"❌ Problemas en el registro de error | Movimiento {id_movimiento} " f"| Status {response.status_code} | Resp {response.text}")

    except Exception as e:
        logging.error(f"❌ Error conectando al API para registrar 'errores' | Movimiento {id_movimiento} | Ramo {ctx_ramo.ramo} | {e}")

def _enviar_documento_wsp_fallback(ctx_ramo, ruta_pdf, tipoDocumento, ramo, id_movimiento):

    """Envía el PDF por WhatsApp cuando falla la subida por API."""
    ramo_obj = ctx_ramo if ctx_ramo is not None else SimpleNamespace(celular=None)
    mensaje = (
        f"⚠️ No se pudo subir {tipoDocumento} ({str(ramo).capitalize()}) "
        f"por API para el movimiento {id_movimiento} de WebCorredor. Se adjunta el documento."
    )
    enviar_adjunto_wsp(ramo_obj, ruta_pdf, mensaje)

def enviar_documentos(id_movimiento,ruta_pdf,ramo,tipoDocumento,ctx_ramo=None):
    
    logging.info("-----------------------------")
    logging.info(f"⌛ Enviando {tipoDocumento} '{ctx_ramo.ramo}' → {id_mov}")

    url = f"{API_BASE_URL}/api/movimiento/{id_movimiento}/subir-documentos"

    try:

        nombre_archivo_form = "documento_0"

        documentos_json = [
            {
                "tipoDocumento": tipoDocumento,
                "ramo": ramo.capitalize(), 
                "nombreArchivo": nombre_archivo_form
            }
        ]

        with open(ruta_pdf, "rb") as f:
            files = {
                nombre_archivo_form: (
                    os.path.basename(ruta_pdf),
                    f,
                    "application/pdf"
                )
            }

            data = {
                "documentosJson": json.dumps(documentos_json)
            }

            response = requests.put(
                url,
                files=files,
                headers=headers,
                data=data,
                timeout=30
            )

        if response.status_code in (200, 201, 204):
            logging.info(f"✅ {tipoDocumento} enviado correctamente | Movimiento {id_movimiento}")
        else:
            logging.error(
                f"❌ Error enviando {tipoDocumento} | Movimiento {id_movimiento} "
                f"| Status {response.status_code} | Resp {response.text}"
            )
            _enviar_documento_wsp_fallback(ctx_ramo, ruta_pdf, tipoDocumento, ramo, id_movimiento)

    except Exception as e:
        logging.error(f"❌ Error enviando documento | Movimiento {id_movimiento} | {e}")
        _enviar_documento_wsp_fallback(ctx_ramo, ruta_pdf, tipoDocumento, ramo, id_movimiento)

def update_password_cia(password,ramo):

    url = f"{API_BASE_URL}/api/movimiento/" #{id_movimiento}/error"

    payload = {
        "usuario": ramo.usuario,
        "password": password
    }

    try:
        response = requests.put(url,json=payload,headers=headers,timeout=30)

        if response.status_code in (200, 201, 204):
            logging.info(f"✅ Contraseña actualizada en WebCorredor")
        else:
            logging.error(f"❌ Problemas en actualizar la contraseña " f"| Status {response.status_code} | Resp {response.text}")

    except Exception as e:
        logging.error(f"❌ Error conectando al API para actualizar la contraseña | {e}")
