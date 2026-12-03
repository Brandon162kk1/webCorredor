# -*- coding: utf-8 -*-
# -- Froms Compañias ---
from Compañias.Mapfre.web import login_mapfre
from Compañias.Pacifico.SomosCorredores.web import login_pacifico
from Compañias.Positiva.web import login_positiva
from Compañias.Sanitas.SCTR.web import login_sanitas
from Compañias.Sanitas.VidaLey.Crecer.web import login_crecer
from Compañias.Sanitas.VidaLey.Protecta.web import login_protecta
# from Compañias.Rimac.SCTR.web_PortalWeb import realizar_solicitud_PortalWeb
from Plantillas.Crecer.generarplantilla import generarConstanciaInReCrecer,generarConstanciaWordCrecer
# -- Froms Apis ---
from Apis.Post.webhook import enviar_error_general
from Apis.Post.web_corredor import enviar_nota_movimiento
from Apis.Put.web_corredor import enviar_documentos,enviar_error_movimiento,enviar_estaca
from LinuxDebian.Ventana.ventana import enviar_puerto_por_ramos,configurar_password_vnc,restaurar_password_vnc
# -- Froms Configuración ---
from LinuxDebian.Carpetas.rutas import armar_ruta_archivos,asignar_error_trama,obtener_imagenes_para_correo_general,descargar_trama
from Chrome.google import abrirDriver
# -- Froms selenium ---
from selenium.webdriver.support.ui import WebDriverWait
# -- Imports --
import os,json,logging,sys,time,io
from pprint import pformat

if hasattr(sys.stdout, "buffer"):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

entorno = os.getenv("entorno","false").strip().lower() == "true"

def to_bool(value):
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    if isinstance(value, str):
        return value.strip().lower() in ("true", "1", "yes", "y")
    if isinstance(value, (int, float)):
        return value == 1
    return False

# ------------------ CLASES ---------------

class ContextoRPA:

    def __init__(self, data: dict):

        self.id_n8n = data ["id_n8n"]
        self.cliente = data["cliente"]
        self.correo = data["correo"]
        self.ruc = data["ruc"]
        self.giro = data["giro"]
        self.proceso = data["proceso"]
        self.tipo_mes = data["tipoMes"]

        self.salud = Salud(data)
        self.pension = Pension(data)
        self.vida = VidaLey(data)

    def __str__(self):
        data = {
            "Id_n8n" : self.id_n8n,
            "Cliente": self.cliente,
            "Correo": self.correo,
            "RUC": self.ruc,
            "Giro de Negocio": self.giro,
            "Proceso": self.proceso,
            "Tipo de Mes": self.tipo_mes,
            "Salud": self.salud.to_dict(ocultar_clave=True),
            "Pension": self.pension.to_dict(ocultar_clave=True),
            "Vida Ley": self.vida.to_dict(ocultar_clave=True),
        }
        return pformat(data)

class RamoBase:
    def __init__(self, activo: bool,proforma: bool, facturacion: bool, poliza: str):
        self.activo = activo
        self.proforma = proforma
        self.facturacion = facturacion
        self.poliza = str(poliza or "0")

    def tiene_poliza(self) -> bool:
        return self.poliza != "0"

    def debe_procesarse(self) -> bool:
        return not self.activo and self.tiene_poliza()

    def to_dict(self, ocultar_clave=False):
        data = self.__dict__.copy()
        if ocultar_clave and "clave" in data:
            data["clave"] = "****"
        return data

    def __str__(self):
        return (
            f"{self.ramo.capitalize()} ("
            f"Póliza: {self.poliza}, "
            f"Proforma: {self.proforma}, "
            f"Facturación Múltiple: {self.facturacion}, "
            f"Sede: {self.sede}, "
            f"Vigencia: {self.f_inicio} al {self.f_fin}"
            f")"
        )

class Salud(RamoBase):
    def __init__(self, data: dict):
        super().__init__(
            activo=to_bool(data.get("estacaSalud")),
            proforma=to_bool(data.get("estacaProformaSalud")),
            facturacion=to_bool(data.get("facturacionSalud")),
            poliza=data.get("poliza_salud")
        )

        self.ramo = data["ramoSalud"]
        self.compania = data["companiaSalud"]
        self.usuario = data["usuarioSalud"]
        self.clave = data["contraseniaSalud"]
        self.celular = data["celularSalud"]
        self.id_poliza = data["id_poliza_salud"]
        self.f_inicio = data["fInicioVigSalud"]
        self.f_fin = data["fFinVigSalud"]
        self.trama_97 = data["tramaSalud97"]
        self.trama = data["tramaSalud"]
        self.sede = data["sedeSalud"]

class Pension(RamoBase):
    def __init__(self, data: dict):
        super().__init__(
            activo=to_bool(data.get("estacaPension")),
            proforma=to_bool(data.get("estacaProformaPension")),
            facturacion=to_bool(data.get("facturacionPension")),
            poliza=data.get("poliza_pension")
        )

        self.ramo = data["ramoPension"]
        self.compania = data["companiaPension"]
        self.usuario = data["usuarioPension"]
        self.clave = data["contraseniaPension"]
        self.celular = data["celularPension"]
        self.id_poliza = data["id_poliza_pension"]
        self.f_inicio = data["fInicioVigPension"]
        self.f_fin = data["fFinVigPension"]
        self.trama_97 = data["tramaPension97"]
        self.trama = data["tramaPension"]
        self.sede = data["sedePension"]

class VidaLey(RamoBase):
    def __init__(self, data: dict):
        super().__init__(
            activo=to_bool(data.get("estacaVida")),
            proforma=to_bool(data.get("estacaProformaVida")),
            facturacion=to_bool(data.get("facturacionVida")),
            poliza=data.get("poliza_vida")
        )

        self.ramo = data["ramoVidaLey"]
        self.compania = data["companiaVida"]
        self.usuario = data["usuarioVida"]
        self.clave = data["contraseniaVida"]
        self.celular = data["celularVidaLey"]
        self.id_poliza = data["id_poliza_vida"]
        self.f_inicio = data["fInicioVigVida"]
        self.f_fin = data["fFinVigVida"]
        self.trama_97 = data["tramaVida97"]
        self.trama = data["tramaVida"]
        self.sede = data["sedeVida"]
      
def derivar_compania_sctr(driver,wait,list_polizas,compania_BA,ba_codigo,tipo_mes,ruta_archivos_x_inclu,
                          ruc_empresa,ejecutivo_responsable,tipo_proceso,palabra_clave,actividad,nombre_cliente,
                          ramo):

    # def ejecutar_rimac_portal_web():
    #     logging.info("✅ Compañía: Rímac - Portal Web")
    #     return realizar_solicitud_PortalWeb(driver,wait,list_polizas,tipo_mes,ruta_archivos_x_inclu,
    #                                         tipo_proceso,palabra_clave,ejecutivo_responsable,ba_codigo,
    #                                         nombre_cliente,ruc_empresa,ramo)

    def ejecutar_mapfre():
        logging.info("✅ Compañía: Mapfre")
        return login_mapfre(driver,wait,list_polizas,tipo_mes,ruta_archivos_x_inclu,
                                         tipo_proceso,palabra_clave,ejecutivo_responsable,ba_codigo,
                                         ba_codigo,nombre_cliente,ramo)

    def ejecutar_sanitas():

        urls = [os.getenv("login_url_sanitas_crecer"),os.getenv("login_url_sanitas_protecta")]
        logging.info(f"✅ Compañía: Sanitas")
        return login_sanitas(driver,wait,urls,list_polizas,tipo_mes,ruta_archivos_x_inclu,
                                          tipo_proceso,palabra_clave,ba_codigo,ramo)

    def ejecutar_lapositiva():
        logging.info("✅ Compañía: La Positiva")
        return login_positiva(driver,wait,list_polizas,ba_codigo,ba_codigo,tipo_mes,ruta_archivos_x_inclu,
                                              ruc_empresa,ejecutivo_responsable,palabra_clave,tipo_proceso,actividad,ramo)

    def ejecutar_pacifico():
        logging.info("✅ Compañía: Pacifico")
        return login_pacifico(driver,wait,list_polizas,tipo_mes,ruta_archivos_x_inclu,
                                           tipo_proceso,palabra_clave,ruc_empresa,ejecutivo_responsable,
                                           ba_codigo,ramo,nombre_cliente)

    dispatch = {
        'SANI': ejecutar_sanitas,
        'CREC': ejecutar_sanitas,
        'PROT': ejecutar_sanitas,
        'MAPF': ejecutar_mapfre,
        'LAPO': ejecutar_lapositiva,
        'PACI': ejecutar_pacifico,
        # 'RIMA': ejecutar_rimac_portal_web
    }

    if compania_BA not in dispatch:
        logging.error(f"❌ Compañía no reconocida: '{compania_BA}'")
        return False,False,"Compañía no reconocida","Revisar compañía"

    resultado = dispatch[compania_BA]()
    constancia,proforma,tipoError,detalleError = resultado
   
    return constancia,proforma,tipoError,detalleError

def derivar_compania_vidaley(driver,wait,list_polizas,compania_BB,ba_codigo,bb_codigo,tipo_mes, 
                             ruta_archivos_x_inclu,ruc_empresa,ejecutivo_responsable,palabra_clave, 
                             tipo_proceso,nombre_cliente,actividad,ramo):

    def ejecutar_mapfre():
        logging.info("✅ Compañía: Mapfre")
        return login_mapfre(driver,wait,list_polizas,tipo_mes,ruta_archivos_x_inclu,
                                         tipo_proceso,palabra_clave,ejecutivo_responsable,ba_codigo,
                                         bb_codigo,nombre_cliente,ramo)

    def ejecutar_crecer():
        logging.info("✅ Compañía: Crecer")

        if tipo_mes == 'MV':

            logging.info("✅ Tipo: Mes Vencido")
            # Por el momento se utilizara la misma plantilla para Inclusiones y Renovaciones (Ruc solo renovación)
            #return generarConstanciaInReCrecer(ruta_archivos_x_inclu,palabra_clave,nombre_cliente,ruc_empresa,ramo,tipo_proceso)
            return generarConstanciaWordCrecer(ruta_archivos_x_inclu,palabra_clave,nombre_cliente,ruc_empresa,ramo,tipo_proceso)

        else:
            logging.info("Tipo: Mes Adelantado")
            return login_crecer(driver,wait,tipo_proceso,ruta_archivos_x_inclu,ejecutivo_responsable,
                                   palabra_clave,ruc_empresa,tipo_mes,ramo)

    def ejecutar_protecta():
        logging.info("✅ Compañía: Protecta")

        return login_protecta(driver,wait,ruc_empresa,tipo_proceso,ruta_archivos_x_inclu,palabra_clave,tipo_mes,ramo)

    def ejecutar_lapositiva():
        logging.info("✅ Compañía: La Positiva")
        return login_positiva(driver,wait,list_polizas,ba_codigo,bb_codigo,tipo_mes,ruta_archivos_x_inclu,
                                           ruc_empresa,ejecutivo_responsable,palabra_clave,tipo_proceso,actividad,ramo)

    def ejecutar_pacifico():
        logging.info("✅ Compañía: Pacifico")
        return login_pacifico(driver,wait,list_polizas,tipo_mes,ruta_archivos_x_inclu,tipo_proceso,palabra_clave,
                                           ruc_empresa,ejecutivo_responsable,bb_codigo,ramo,nombre_cliente)

    dispatch = {
        'CREC': ejecutar_crecer,
        'PROT': ejecutar_protecta,
        'MAPF': ejecutar_mapfre,
        'LAPO': ejecutar_lapositiva,
        #'RIMA': ejecutar_rimac_SAS if tipo_mes == 'MV' else ejecutar_rimac_portal_web,
        'PACI': ejecutar_pacifico
    }

    if compania_BB not in dispatch:
        logging.error(f"❌ Compañía no reconocida: '{compania_BB}'")
        return False,False,"Compañía no reconocida","Revisar compañía"

    resultado = dispatch[compania_BB]()
    constancia,proforma,tipoError,detalleError = resultado
   
    return constancia,proforma,tipoError,detalleError

COMPANIA_ABREV_MAP = {
    'SANITAS': 'SANI',
    'CRECER': 'CREC',
    'PROTECTA': 'PROT',
    'MAPFRE': 'MAPF',
    'LA POSITIVA': 'LAPO',
    'PACIFICO': 'PACI',
    'RIMAC': 'RIMA',
    'UNIVERSAL': 'NING'
}

def ejecutar_proceso(data: dict, cerrar_driver: bool = True):

    ctx = ContextoRPA(data)
    driver = None
    vnc_password_configurada = False
    ruta_archivos_x_inclu = None
    tipo_proc = None
    palabra_clave = None
    conSCTR = False
    conVL = False
    endSCTR = False
    endVL = False
    tipoErrorSCTR = ""
    detalleErrorSCTR = ""
    tipoErrorVL = ""
    detalleErrorVL = ""

    match ctx.tipo_mes.upper():
        case 'ADELANTADO':
            tipo_mes = 'MA'
        case _:
            tipo_mes = 'MV'

    salud_proc = int(ctx.salud.debe_procesarse())
    pension_proc = int(ctx.pension.debe_procesarse())
    ba_codigo = str(salud_proc + (pension_proc * 2))

    def get_compania_abrev(nombre):
        return COMPANIA_ABREV_MAP.get(nombre, '')

    if ba_codigo in ('1','3'):
        compania_BA = get_compania_abrev(ctx.salud.compania)
    elif ba_codigo == '2':
        compania_BA = get_compania_abrev(ctx.pension.compania)
    else:
        compania_BA = 'NING'

    if not ctx.vida.debe_procesarse() :
        bb_codigo = '5'
        compania_BB = 'NING'
    else:
        bb_codigo = '4'
        compania_BB = get_compania_abrev(ctx.vida.compania)

    RAMOS = [
        {"ctx": ctx.salud},
        {"ctx": ctx.pension},
        {"ctx": ctx.vida}
    ]

    try:

        if ba_codigo == '0' and bb_codigo == '5':
            raise Exception("No hay pólizas para procesar")

        match ctx.proceso.upper():
            case 'INCLUSION':
                tipo_proc = 'IN'
                palabra_clave = 'Inclusion'
                tiempo = 150
            case 'RENOVACION':
                tipo_proc = 'RE'
                palabra_clave = 'Renovacion'
                tiempo = 300
            case 'NETEO':
                tipo_proc = 'NE'
                palabra_clave = 'Neteo'
                tiempo = 150
            case _:
                tipo_proc = 'DES'
                palabra_clave = 'Pendiente'
                tiempo = 90

        ruta_archivos_x_inclu = armar_ruta_archivos(tipo_proc,ba_codigo,bb_codigo,compania_BA,compania_BB,ctx,ctx.salud.poliza,ctx.pension.poliza,ctx.vida.poliza,entorno)

        if not entorno:
            logging.info(ctx)

        driver = abrirDriver(ruta_archivos_x_inclu)
        wait = WebDriverWait(driver,tiempo)

        logging.info("-----------------------------")

        for r in RAMOS:

            ctx_ramo = r["ctx"]

            if ctx_ramo.activo:
                continue

            tramas_a_descargar = [
                (ctx_ramo.trama, f"trama {ctx_ramo.ramo}"),
                (ctx_ramo.trama_97, f"trama 97 {ctx_ramo.ramo}")
            ]

            for url_trama, nombre_trama in tramas_a_descargar:
                if url_trama:
                    if not descargar_trama(driver, url_trama, nombre_trama, ruta_archivos_x_inclu):
                        tipoErrorSCTR, detalleErrorSCTR, tipoErrorVL, detalleErrorVL = asignar_error_trama(ctx_ramo)
                        raise Exception(f"No se pudo descargar la {nombre_trama}")

        logging.info("-----------------------------")
        logging.info("✅ Todas las tramas fueron descargadas correctamente")
        
        if entorno:
            if any(r["ctx"].id_poliza and not r["ctx"].activo for r in RAMOS):
                id_poliza_vnc = next(
                    (r["ctx"].id_poliza for r in RAMOS if r["ctx"].id_poliza and not r["ctx"].activo),
                    None,
                )
                if id_poliza_vnc:
                    vnc_password_configurada = configurar_password_vnc(f"{id_poliza_vnc}_agente")
                enviar_puerto_por_ramos(RAMOS)

        if tipo_proc and ba_codigo and bb_codigo and compania_BA and compania_BB and ctx.salud.poliza and ctx.pension.poliza and ctx.vida.poliza and tipo_mes:
            
            polizas_sctr = []
            contexto_sctr = None

            if ctx.salud.debe_procesarse():

                logging.info("-----------------------------")
                polizas_sctr.append(ctx.salud.poliza)
                logging.info(f"✅ {ctx.salud}")

            if ctx.pension.debe_procesarse():

                logging.info("-----------------------------")
                polizas_sctr.append(ctx.pension.poliza)
                logging.info(f"✅ {ctx.pension}")

            if polizas_sctr:

                logging.info("-----------------------------")
                logging.info(f"⌛ Procesando {palabra_clave} en SCTR ({' y '.join(polizas_sctr)})")

                #contexto_sctr = ctx.salud if ctx.salud.debe_procesarse() else ctx.pension
                contexto_sctr = ctx.pension if ctx.pension.debe_procesarse() else ctx.salud

                conSCTR,endSCTR,tipoErrorSCTR,detalleErrorSCTR = derivar_compania_sctr(driver,wait,polizas_sctr,
                                                                                       compania_BA,ba_codigo,tipo_mes,ruta_archivos_x_inclu,
                                                                                       ctx.ruc,ctx.correo,tipo_proc,palabra_clave,ctx.giro,
                                                                                       ctx.cliente,contexto_sctr)
           
            if ctx.vida.debe_procesarse():

                logging.info("-----------------------------")
                logging.info(f"⌛ Procesando {palabra_clave} en VIDA LEY - póliza {ctx.vida.poliza}")
                logging.info(f"✅ {ctx.vida}")

                conVL,endVL,tipoErrorVL,detalleErrorVL = derivar_compania_vidaley(driver,wait,[ctx.vida.poliza],compania_BB,
                                                                                  ba_codigo,bb_codigo,tipo_mes,ruta_archivos_x_inclu,ctx.ruc,
                                                                                  ctx.correo,palabra_clave,tipo_proc,ctx.cliente,ctx.giro,ctx.vida)

        else:
            raise Exception(f" Dato no válido -> {tipo_proc}-{ba_codigo}-{bb_codigo}-{compania_BA}-{compania_BB}-{ctx.salud.poliza}-{ctx.pension.poliza}-{ctx.vida.poliza}-{tipo_mes}")
         
    except Exception as e:
        print(f"⚠️ Conclusión: {e}", flush=True)
        logging.error(f"⚠️ Conclusión: {e}")
    finally:

        if vnc_password_configurada:
            restaurar_password_vnc()

        if driver and (entorno or cerrar_driver):
            try:
                driver.quit()
                logging.info(f"✅ ChromeDriver cerrado")
            except Exception as e:
                logging.warning(f"⚠️ Error al cerrar ChromeDriver: {e}")

        def obtener_error(ctx_ramo):
            if ctx_ramo.ramo == "VIDALEY":
                return tipoErrorVL, detalleErrorVL
            return tipoErrorSCTR, detalleErrorSCTR

        def enviar_estaca_si_aplica(id_mov, ctx_ramo, constancia, proforma):

            mensaje = None

            if tipo_mes == 'MV' and constancia and not proforma:
                mensaje = "Constancia"
            elif tipo_mes == 'MA' and constancia and proforma:
                mensaje = "Constancia + Proforma"
            elif tipo_mes == 'MA' and not constancia and proforma:
                mensaje = "Proforma"

            if mensaje:
                logging.info("-----------------------------")
                logging.info(f"⌛ Actualizando {mensaje} → {id_mov} ({ctx_ramo.ramo})")
                enviar_estaca(id_mov, ctx_ramo.ramo, constancia, proforma)

        def enviar_docs(id_mov,ctx_ramo,constancia,proforma):

            if constancia:
                archivo = os.path.join(ruta_archivos_x_inclu, f"{ctx_ramo.poliza}.pdf")
                logging.info(f"⌛ Enviando Constancia '{ctx_ramo.ramo}' → {id_mov}")
                enviar_documentos(id_mov, archivo, ctx_ramo.ramo, "Constancia")

            if proforma:
                archivo = os.path.join(ruta_archivos_x_inclu, f"endoso_{ctx_ramo.poliza}.pdf")
                logging.info(f"⌛ Enviando Endoso '{ctx_ramo.ramo}' → {id_mov}")
                enviar_documentos(id_mov, archivo, ctx_ramo.ramo, "Endoso")

        errores_detallados = []
        detalle_ramos = []

        id_mov_general = (ctx.salud.id_poliza or ctx.pension.id_poliza or ctx.vida.id_poliza)

        RAMOS = [
            {"ctx": ctx.salud, "constancia": conSCTR, "proforma": endSCTR},
            {"ctx": ctx.pension, "constancia": conSCTR, "proforma": endSCTR},
            {"ctx": ctx.vida, "constancia": conVL, "proforma": endVL}
        ]

        # aca
        if not entorno :

            for r in RAMOS:

                try:

                    ctx_ramo = r["ctx"]
                    constancia = r["constancia"]
                    proforma = r["proforma"]
                    id_mov = ctx_ramo.id_poliza

                    if not id_mov:
                        continue

                    enviar_estaca_si_aplica(id_mov,ctx_ramo,constancia,proforma)
                    time.sleep(2)
                    tipo_error, detalle_error = obtener_error(ctx_ramo)

                    if not (tipo_error and detalle_error):
                        enviar_docs(id_mov,ctx_ramo,constancia,proforma)
                        time.sleep(2)
                        continue

                    const = ("SCTR" if ctx_ramo.ramo in ("SALUD", "PENSION") else "VIDALEY")

                    enviar_error_movimiento(id_mov,ctx_ramo,tipo_error,detalle_error,ruta_archivos_x_inclu,const)

                    errores_detallados.append(f"{ctx_ramo.ramo.capitalize()} : {detalle_error}")

                    lista_tramas = []

                    if ctx_ramo.trama:
                        lista_tramas.append({
                            "nombre": f"{ctx_ramo.poliza}.xlsx",
                            "url": ctx_ramo.trama
                        })

                    if ctx_ramo.trama_97:
                        lista_tramas.append({
                            "nombre": f"{ctx_ramo.poliza}_97.xlsx",
                            "url": ctx_ramo.trama_97
                        })

                    detalle_ramos.append({
                        "ramo": ctx_ramo.ramo.capitalize(),
                        "poliza": ctx_ramo.poliza,
                        "vigencia": f"{ctx_ramo.f_inicio} al {ctx_ramo.f_fin}",
                        "compania": ctx_ramo.compania,
                        "sede": ctx_ramo.sede,
                        "error": detalle_error,
                        "tramas": lista_tramas
                    })

                    enviar_docs(id_mov,ctx_ramo,constancia,proforma)

                except Exception as e:
                    logging.warning(f"⚠️ Error al procesar los envios para {ctx_ramo.ramo} → {e}")
                finally:
                    time.sleep(2)

            if errores_detallados:

                # try:
                #     texto_errores = "\n".join(errores_detallados)
                #     enviar_nota_movimiento(id_mov_general,texto_errores,ctx.correo,ruta_archivos_x_inclu,const)
                # except Exception as e:
                #     logging.warning(f"⚠️ Fallo en registrar notas del movimiento :{e}")
                # finally:
                #     time.sleep(1)

                evidencias_visuales = []
                tiene_error_sctr = any(r.get("ramo") in ("Salud", "Pension") for r in detalle_ramos)
                tiene_error_vl = any(r.get("ramo") == "Vidaley" for r in detalle_ramos)

                if tiene_error_sctr:
                    img_sctr = obtener_imagenes_para_correo_general(ruta_archivos_x_inclu, "SCTR")
                    if img_sctr:
                        if ba_codigo == '3':
                            evidencias_visuales.append({
                                "titulo": "SCTR",
                                "imagen": img_sctr
                            })
                        elif ba_codigo == '1':
                            evidencias_visuales.append({
                                "titulo": "Salud",
                                "imagen": img_sctr
                            })
                        elif ba_codigo == '2':
                            evidencias_visuales.append({
                                "titulo": "Pension",
                                "imagen": img_sctr
                            })
                        else:
                            evidencias_visuales.append({
                                "titulo": "SCTR",
                                "imagen": img_sctr
                            })

                if tiene_error_vl:
                    img_vl = obtener_imagenes_para_correo_general(ruta_archivos_x_inclu, ("VL", "VIDALEY"))
                    if img_vl:
                        evidencias_visuales.append({
                            "titulo": "Vida Ley",
                            "imagen": img_vl
                        })
                    else:
                        logging.warning(f"⚠️ No se pudo adjuntar imagen de Vida Ley en evidencias_visuales.")

                try:
                    enviar_error_general(ctx,palabra_clave,detalle_ramos,tipo_proc,evidencias_visuales)
                except Exception as e:
                    logging.warning(f"⚠️ Fallo al enviar correo de notificación :{e}")
                finally:
                    time.sleep(1)

if __name__ == "__main__":
    raw_data = os.getenv("DATA")
    if not raw_data:
        raise RuntimeError("La variable de entorno DATA no está definida.")
    ejecutar_proceso(json.loads(raw_data), cerrar_driver=entorno)
