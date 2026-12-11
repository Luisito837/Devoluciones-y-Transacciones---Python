import os
from playwright.sync_api import sync_playwright

import interfaz
from interfaz import popup
from navegadores import get_default_browser_path

URL = "https://s34.mobilvendor.com/"
URL_PANEL = "https://s34.mobilvendor.com/floresdistribuciones#/"
CONTEXTO = "floresdistribuciones"

USUARIO = "VBARRIOS"
CLAVE = "d@.kZU8M3dRJFrV"

browser_path = get_default_browser_path()

def esperar(pagina, selector, segundos=300):
    """Espera a que aparezca algo en la página.
    Si tarda más de 5 segundos, asumimos que salió un captcha."""
    try:
        pagina.wait_for_selector(selector, timeout=5000)
    except Exception:
        interfaz.popup("Catcha", "Parece que salió un captcha. Resuélvelo en el navegador. Si al terminar no avanza, da clic tú mismo en el botón.")
        pagina.wait_for_selector(selector, timeout=segundos * 1000)


def iniciar_sesion(pagina):
    
    print("Paso 1: contexto")
    pagina.fill("input[placeholder='Contexto']", CONTEXTO)
    pagina.click("button:has-text('Seleccionar')")
    esperar(pagina, "input[type='password']")

    print("Paso 2: usuario y contraseña")
    pagina.fill("input[placeholder*='mail']", USUARIO)
    pagina.fill("input[type='password']", CLAVE)

   
    try:
        casilla = pagina.locator("input[type='checkbox']").first
        if not casilla.is_checked():
            pagina.click("text=Recuérdame")
    except Exception:
        pass

    pagina.click("button:has-text('Iniciar sesión')")
    esperar(pagina, "input[placeholder='Código']")

    print("Paso 3: escribe el código en el navegador (marca Recuérdame) y da clic en Iniciar sesión")


with sync_playwright() as p:
    print("Abriendo el navegador...")
    popup_carga = interfaz.Splash(interfaz.tk.Tk())
    popup_carga.iniciar("Abriendo el navegador...")
    try:
        navegador = p.chromium.launch(executable_path=browser_path, headless=False,)
        popup_carga.destruir()
    except Exception:
        popup_carga.destruir()
        interfaz.error("Error", "No se pudo abrir el navegador. Asegúrate de tener un navegador instalado.")
        exit(1)

    # Si hay una sesión guardada, la usamos
    popup_sesion = interfaz.Splash(interfaz.tk.Tk())
    popup_sesion.iniciar("Probando sesión guardada...")
    if os.path.exists("sesion.json"):
        contexto = navegador.new_context(storage_state="sesion.json")
    else:
        contexto = navegador.new_context()
    pagina = contexto.new_page()

    # Probamos si la sesión guardada todavía sirve
    pagina.goto(URL_PANEL)
    try:
        pagina.wait_for_selector("text=Ventas de hoy", timeout=1000)
        popup_sesion.destruir()
        interfaz.popup("Sesión guardada", "Sesion Exitosa.")
    except Exception:
        popup_sesion.destruir()
        interfaz.error("Error", "No se pudo entrar con la sesión guardada. Se abrirá el navegador para iniciar sesión de nuevo.")
        pagina.goto(URL)
        iniciar_sesion(pagina)

    # Esperamos hasta 2 minutos a que cargue el panel
    print("Esperando el panel...")
    try:
        pagina.wait_for_selector("text=Ventas de hoy", timeout=120000)
        print("Login correcto, ya estamos dentro.")

        # El aviso "Leer" solo sale algunas veces, si no sale no pasa nada
        try:
            pagina.click("text=Leer", timeout=5000)
        except Exception:
            pass

        # Guardamos la sesión para reusarla
        contexto.storage_state(path="sesion.json")
        print("Sesión guardada en sesion.json")
        input("Presiona Enter para cerrar el navegador...")
    except Exception:
        interfaz.error("Error", "No se pudo entrar. Revisa usuario, clave o el código.")


    navegador.close()