from playwright.sync_api import sync_playwright

URL = "https://s34.mobilvendor.com/floresdistribuciones#/"

with sync_playwright() as p:
    navegador = p.chromium.launch(headless=False, channel="chrome")
    contexto = navegador.new_context(storage_state="sesion.json")
    pagina = contexto.new_page()
    pagina.goto(URL)

    try:
        pagina.wait_for_selector("text=Ventas de hoy", timeout=15000)
        print("Ya estamos dentro con la sesión guardada.")
    except Exception:
        print("La sesión venció. Corre otra vez login.py")

    input("Presiona Enter para cerrar el navegador...")
    navegador.close()