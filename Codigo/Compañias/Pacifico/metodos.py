#--- Froms ---
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from LinuxDebian.Ventana.ventana import bloquear_interaccion,desbloquear_interaccion,esperar_archivos_nuevos
from Compañias.Positiva.metodos import validar_pagina
from Chrome.google import tomar_capturar
from selenium.common.exceptions import NoAlertPresentException
from Apis.Put.web_corredor import enviar_aviso_captcha
#---- Import ---
import os
import logging
import time
import shutil

def cambiar_a_nueva_ventana(wait, driver, handles_antes, timeout=10):
    wait.until(lambda d: len(set(d.window_handles) - handles_antes) == 1)
    nueva = (set(driver.window_handles) - handles_antes).pop()
    driver.switch_to.window(nueva)
    return nueva

def volver_a_ventana(wait, driver, handle_objetivo, total_handles_esperados, timeout=10):
    wait.until(lambda d: len(d.window_handles) == total_handles_esperados)
    driver.switch_to.window(handle_objetivo)

def reentrar_frames(wait, driver):
    driver.switch_to.default_content()

    WebDriverWait(driver, 15).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )

    WebDriverWait(driver, 15).until(
        lambda d: len(d.find_elements(By.TAG_NAME, "frame")) > 0
    )

    wait.until(EC.frame_to_be_available_and_switch_to_it((By.NAME, "Principal")))
    wait.until(EC.frame_to_be_available_and_switch_to_it((By.NAME, "Contenido")))

def seleccionar_radio(id_radio,opcion,wait,driver):
    radio = wait.until(EC.element_to_be_clickable((By.ID, id_radio)))
    driver.execute_script("arguments[0].click();", radio)

    # esperar postback → el radio vuelva a existir y esté marcado
    wait.until(lambda d: d.find_element(By.ID, id_radio).is_selected())

    logging.info(f"✅ Radio {opcion} seleccionado")

def detectar_recaptcha(driver):

    try:
        WebDriverWait(driver, 10).until(
            EC.visibility_of_element_located(
                (By.XPATH, "//iframe[contains(@src,'recaptcha/api2/bframe')]")
            )
        )
        return True
    except TimeoutException:
        return False

def cerrar_popup(driver, ventana_principal, wait):
    try:
        wait.until(lambda d: len(d.window_handles) > 1)

        for ventana in driver.window_handles:
            if ventana != ventana_principal:
                driver.switch_to.window(ventana)
                driver.close()

        driver.switch_to.window(ventana_principal)

    except TimeoutException:
        pass

def manejar_alerta(driver):
    try:
        alert = driver.switch_to.alert
        texto = alert.text.strip()
        alert.accept()
        logging.warning(f"⚠️ Alerta detectada: {texto}")
        return texto
    except NoAlertPresentException:
        return None
