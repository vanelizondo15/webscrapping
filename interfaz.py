# -*- coding: utf-8 -*-
"""
Web Scraper HomeDepot (Preview funcional con GUI)
-----------------------------------------------
• GUI simple (PySimpleGUI) con un botón "Ejecutar"
• Busca términos en homedepot.com.mx y extrae Nombre, Precio y SKU
• Exporta a Excel en ~/Documents (o carpeta de usuario si no existe)
• Headless activable desde checkbox (por defecto ON)

Instalación rápida:
    pip install PySimpleGUI selenium webdriver-manager pandas openpyxl

"""

import os, sys, time, threading, queue, traceback
from pathlib import Path
from datetime import datetime

import PySimpleGUI as sg
import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager


# ---------- Configuración ----------
OUTPUT_BASE = Path.home() / "Documents"
OUTPUT_DIR = OUTPUT_BASE if OUTPUT_BASE.exists() else Path.home()

XPATHS = {
    "btn_ubicacion": '//span[contains(@class,"MuiButton-label") and contains(.,"Usar mi ubicación")]',
    "search_candidates": [
        '//input[@type="search"]',
        '//input[@name="q"]',
        '//input[contains(@class,"search") or contains(@id,"search")]',
        '//input[@id="mainSearch"]',
    ],
    "precio": '//p[contains(@class,"product-price")]',
    "nombre_listado": '//span[contains(@class,"product-name")]',
    "nombre_detalle": '//h1[contains(@class,"product-name")]',
    "sku_listado": '//span[contains(@class,"product-sku")]',
    "sku_detalle": '//p[contains(@class,"product-sku")]',
    # En resultados, los links de productos suelen estar en <a> con nombre:
    "link_items": '//a[contains(@href,"/p/") or contains(@class,"product") or contains(@class,"Product")]'
}


def build_driver(headless=True):
    opts = Options()
    # User-Agent y flags para evitar bloqueos comunes
    opts.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    if headless:
        # --headless=new es mejor en versiones recientes
        opts.add_argument("--headless=new")
        opts.add_argument("--window-size=1920,1080")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=opts
    )
    driver.set_page_load_timeout(60)
    return driver


def safe_click(driver, xpath, timeout=8):
    try:
        el = WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((By.XPATH, xpath)))
        el.click()
        time.sleep(0.8)
        return True
    except Exception:
        return False


def find_first_present(driver, xpath_list, timeout=10):
    """Prueba varios selectores y retorna el primer elemento que aparezca."""
    end = time.time() + timeout
    while time.time() < end:
        for xp in xpath_list:
            try:
                el = driver.find_element(By.XPATH, xp)
                if el.is_displayed():
                    return el
            except Exception:
                pass
        time.sleep(0.25)
    return None


def extract_results_on_page(driver, max_items, term, log):
    """Extrae items de la página actual (listado o detalle)."""
    rows = []

    # Intento 1: página de listado
    precios = driver.find_elements(By.XPATH, XPATHS["precio"])
    nombres = driver.find_elements(By.XPATH, XPATHS["nombre_listado"])
    skus = driver.find_elements(By.XPATH, XPATHS["sku_listado"])

    if len(nombres) == 0:
        # Intento 2: página de detalle (nombre en h1, sku en p)
        nombres = driver.find_elements(By.XPATH, XPATHS["nombre_detalle"])
        skus = driver.find_elements(By.XPATH, XPATHS["sku_detalle"])

    # Si hay links, será mejor “zappear” para obtener URL únicas
    links = driver.find_elements(By.XPATH, XPATHS["link_items"])
    urls = []
    seen = set()
    for a in links:
        try:
            href = a.get_attribute("href") or ""
            if href and "/p/" in href and href not in seen:
                urls.append(href)
                seen.add(href)
        except Exception:
            pass

    # Si no hay URLs, intentamos armar filas del listado actual
    if not urls and len(nombres) > 0:
        count = 0
        for i in range(min(len(nombres), max_items)):
            try:
                nombre = nombres[i].text.strip()
                precio = precios[i].text.strip() if i < len(precios) else ""
                sku = skus[i].text.strip() if i < len(skus) else ""
                rows.append({
                    "Fecha": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "Término": term,
                    "Nombre": nombre,
                    "SKU": sku.replace("SKU", "").replace(":", "").strip(),
                    "Precio": precio.replace("$", "").replace(",", "").strip(),
                    "URL": driver.current_url
                })
                count += 1
                if count >= max_items:
                    break
            except Exception:
                continue
        return rows

    # Si sí hay URLs, abrimos algunas (hasta max_items) y extraemos de detalle
    count = 0
    for href in urls[:max_items]:
        try:
            driver.execute_script("window.open(arguments[0], '_blank');", href)
            driver.switch_to.window(driver.window_handles[-1])

            # Esperar carga de nombre o precio
            WebDriverWait(driver, 15).until(
                EC.any_of(
                    EC.presence_of_element_located((By.XPATH, XPATHS["nombre_detalle"])),
                    EC.presence_of_element_located((By.XPATH, XPATHS["nombre_listado"]))
                )
            )

            # Volver a buscar elementos aquí
            precios = driver.find_elements(By.XPATH, XPATHS["precio"])
            nombres_d = driver.find_elements(By.XPATH, XPATHS["nombre_detalle"]) or driver.find_elements(By.XPATH, XPATHS["nombre_listado"])
            skus_d = driver.find_elements(By.XPATH, XPATHS["sku_detalle"]) or driver.find_elements(By.XPATH, XPATHS["sku_listado"])

            nombre = nombres_d[0].text.strip() if nombres_d else ""
            precio = precios[0].text.strip() if precios else ""
            sku = skus_d[0].text.strip() if skus_d else ""

            rows.append({
                "Fecha": datetime.now().strftime("%Y-%m-%d %H:%M"),
                "Término": term,
                "Nombre": nombre,
                "SKU": sku.replace("SKU", "").replace(":", "").strip(),
                "Precio": precio.replace("$", "").replace(",", "").strip(),
                "URL": href
            })
            count += 1
        except Exception as e:
            log(f"[WARN] No se pudo extraer {href}: {e}\n")
        finally:
            # Cerrar pestaña y volver
            try:
                driver.close()
                driver.switch_to.window(driver.window_handles[0])
            except Exception:
                pass

    return rows


def scrape_terms(terms, max_items, headless, log):
    driver = None
    all_rows = []
    try:
        driver = build_driver(headless=headless)
        driver.get("https://www.homedepot.com.mx/")

        # Intentar cerrar selector de ubicación si aparece
        safe_click(driver, XPATHS["btn_ubicacion"], timeout=6)

        for term in terms:
            term = term.strip()
            if not term:
                continue
            log(f"\n🔎 Buscando: {term}\n")

            # Buscar el input de búsqueda
            search_box = find_first_present(driver, XPATHS["search_candidates"], timeout=10)
            if not search_box:
                # Fuerza reload home e intenta de nuevo
                driver.get("https://www.homedepot.com.mx/")
                search_box = find_first_present(driver, XPATHS["search_candidates"], timeout=10)

            if not search_box:
                log("[ERROR] No se encontró la barra de búsqueda.\n")
                continue

            # Escribir término y Enter
            search_box.clear()
            search_box.send_keys(term)
            search_box.send_keys(Keys.RETURN)

            # Esperar resultados
            WebDriverWait(driver, 20).until(
                EC.any_of(
                    EC.presence_of_all_elements_located((By.XPATH, XPATHS["nombre_listado"])),
                    EC.presence_of_all_elements_located((By.XPATH, XPATHS["precio"])),
                    EC.presence_of_all_elements_located((By.XPATH, XPATHS["link_items"]))
                )
            )

            # Extraer algunos items
            rows = extract_results_on_page(driver, max_items=max_items, term=term, log=log)
            log(f"✅ {len(rows)} items extraídos para '{term}'.\n")
            all_rows.extend(rows)

            # Volver a home para el siguiente término
            driver.get("https://www.homedepot.com.mx/")

        # Guardar a Excel
        if all_rows:
            df = pd.DataFrame(all_rows)
            ts = datetime.now().strftime("%Y%m%d_%H%M")
            out = OUTPUT_DIR / f"HomeDepot_{ts}.xlsx"
            df.to_excel(out, index=False)
            log(f"\n💾 Archivo guardado: {out}\n")
        else:
            log("\n⚠️ No se extrajo información. Revisa términos o selectores.\n")

    except Exception as e:
        log(f"\n[ERROR] {e}\n{traceback.format_exc()}\n")
    finally:
        if driver:
            try: driver.quit()
            except Exception: pass


# ---------- GUI ----------
def main():
    sg.theme("Material2")

    layout = [
        [sg.Text("Web Scraper HomeDepot", font=("Segoe UI", 16, "bold"), justification="center", expand_x=True)],
        [sg.Text("Términos (separados por coma):"), sg.Input("varilla, malla electrosoldada", key="-TERMS-", expand_x=True)],
        [sg.Text("Máx. items por término:"), sg.Spin([i for i in range(1, 101)], initial_value=10, key="-MAX-"),
         sg.Checkbox("Headless (recomendado)", default=True, key="-HEADLESS-")],
        [sg.Button("▶ Ejecutar", key="-RUN-", size=(16,2), button_color=("white","#0D6EFD")),
         sg.Button("🗂 Abrir carpeta", key="-OPEN-", size=(14,2)),
         sg.Button("Salir", key="-EXIT-")],
        [sg.Multiline(size=(100, 24), key="-LOG-", autoscroll=True, disabled=True)]
    ]

    window = sg.Window("Scraper GUI - HomeDepot", layout, finalize=True)
    log_box = window["-LOG-"]

    def log(msg):
        log_box.update(log_box.get() + str(msg))
        window.refresh()

    worker = None

    def run_worker(terms, max_items, headless):
        scrape_terms(terms, max_items, headless, log)

    while True:
        ev, vals = window.read(timeout=200)
        if ev in (sg.WINDOW_CLOSED, "-EXIT-"):
            break
        if ev == "-OPEN-":
            try:
                os.startfile(str(OUTPUT_DIR))  # Windows
            except Exception:
                try:
                    # macOS / Linux
                    import subprocess
                    if sys.platform == "darwin":
                        subprocess.call(["open", str(OUTPUT_DIR)])
                    else:
                        subprocess.call(["xdg-open", str(OUTPUT_DIR)])
                except Exception:
                    pass
        if ev == "-RUN-":
            if worker and worker.is_alive():
                log("⏳ Ya hay una ejecución en curso.\n")
                continue
            terms = [t.strip() for t in vals["-TERMS-"].split(",")]
            max_items = int(vals["-MAX-"])
            headless = bool(vals["-HEADLESS-"])
            log("\n===========================\nIniciando scraping...\n")
            worker = threading.Thread(target=run_worker, args=(terms, max_items, headless), daemon=True)
            worker.start()

    window.close()


if __name__ == "__main__":
    main()
