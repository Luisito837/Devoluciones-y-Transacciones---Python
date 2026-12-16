from __future__ import annotations

import sys
from pathlib import Path
from playwright.sync_api import sync_playwright

try:
    from . import interfaz
    from .fase1.config_manager import ConfigManager
    from .fase1.filters import strip_accents_upper
    from .navegadores import get_default_browser_path
except ImportError:
    _SRC_DIR = Path(__file__).resolve().parent
    _ROOT_DIR = _SRC_DIR.parent
    for _dir in (str(_SRC_DIR), str(_ROOT_DIR)):
        if _dir not in sys.path:
            sys.path.insert(0, _dir)
    import interfaz
    from navegadores import get_default_browser_path
    from src.fase1.config_manager import ConfigManager
    from src.fase1.filters import strip_accents_upper

URL = "https://s34.mobilvendor.com/"
URL_PANEL = "https://s34.mobilvendor.com/floresdistribuciones#/"
CONTEXTO = "floresdistribuciones"

USUARIO = "VBARRIOS"
CLAVE = "d@.kZU8M3dRJFrV"

SESSION_PATH = Path(__file__).resolve().parent / "sesion.json"


def _resolve_credentials() -> tuple[str, str]:
    """Obtiene usuario y clave de 'flores' desde config_contextos.json o usa valores base."""
    try:
        mgr = ConfigManager()
        if mgr.is_configured():
            contexts = mgr.load()
            for ctx in contexts:
                if strip_accents_upper(ctx.nombre) == "FLORES" and ctx.usuario and ctx.clave:
                    return ctx.usuario, ctx.clave
            if contexts and contexts[0].usuario and contexts[0].clave:
                return contexts[0].usuario, contexts[0].clave
    except Exception:
        pass
    return USUARIO, CLAVE


def esperar(pagina, selector: str, segundos: int = 300) -> None:
    """Espera a que aparezca algo en la página.
    Si tarda más de 5 segundos, asumimos que salió un captcha."""
    try:
        pagina.wait_for_selector(selector, timeout=5000)
    except Exception:
        interfaz.popup(
            "Captcha",
            "Parece que salió un captcha. Resuélvelo en el navegador. "
            "Si al terminar no avanza, da clic tú mismo en el botón.",
        )
        pagina.wait_for_selector(selector, timeout=segundos * 1000)


def iniciar_sesion(pagina, usuario: str = USUARIO, clave: str = CLAVE) -> None:
    print("Paso 1: contexto")
    pagina.fill("input[placeholder='Contexto']", CONTEXTO)
    pagina.click("button:has-text('Seleccionar')")
    esperar(pagina, "input[type='password']")

    print("Paso 2: usuario y contraseña")
    pagina.fill("input[placeholder*='mail']", usuario)
    pagina.fill("input[type='password']", clave)

    try:
        casilla = pagina.locator("input[type='checkbox']").first
        if not casilla.is_checked():
            pagina.click("text=Recuérdame")
    except Exception:
        pass

    pagina.click("button:has-text('Iniciar sesión')")
    esperar(pagina, "input[placeholder='Código']")

    print("Paso 3: escribe el código en el navegador (marca Recuérdame) y da clic en Iniciar sesión")


def _wait_until_browser_closed(navegador, contexto) -> None:
    """Mantiene abierto el navegador hasta que el usuario cierre todas sus ventanas."""
    while navegador.is_connected():
        open_pages = [page for page in contexto.pages if not page.is_closed()]
        if not open_pages:
            break
        try:
            open_pages[0].wait_for_timeout(500)
        except Exception:
            break


def _launch_browser(p, browser_path: str | None):
    """Lanza un navegador compatible con Chromium probando ruta detectada y respaldos."""
    attempts: list[dict] = []
    if browser_path:
        attempts.append({"headless": False, "executable_path": browser_path})
    attempts.extend(
        [
            {"headless": False, "channel": "chrome"},
            {"headless": False, "channel": "msedge"},
            {"headless": False},
        ]
    )
    last_exc: Exception | None = None
    for kwargs in attempts:
        try:
            return p.chromium.launch(**kwargs)
        except Exception as exc:
            last_exc = exc
    assert last_exc is not None
    raise last_exc


def abrir_mobilvendor() -> None:
    """Abre la página de Mobilvendor reutilizando sesión guardada o iniciando sesión."""
    browser_path = get_default_browser_path()
    usuario, clave = _resolve_credentials()

    tk_root = interfaz.tk.Tk()
    tk_root.withdraw()

    def _close_splash_root() -> None:
        try:
            if tk_root.winfo_exists():
                tk_root.destroy()
        except Exception:
            pass

    try:
        with sync_playwright() as p:
            print("Abriendo el navegador...")
            popup_carga = interfaz.Splash(tk_root)
            popup_carga.iniciar("Abriendo el navegador...")
            try:
                navegador = _launch_browser(p, browser_path)
                popup_carga.destruir()
            except Exception as exc:
                popup_carga.destruir()
                _close_splash_root()
                interfaz.error(
                    "Error",
                    "No se pudo abrir el navegador. Asegúrate de tener un navegador instalado.\n"
                    f"Detalle: {exc}",
                )
                return

            popup_sesion = interfaz.Splash(tk_root)
            popup_sesion.iniciar("Probando sesión guardada...")
            if SESSION_PATH.is_file():
                contexto = navegador.new_context(storage_state=str(SESSION_PATH))
            else:
                contexto = navegador.new_context()
            pagina = contexto.new_page()

            pagina.goto(URL_PANEL)
            try:
                pagina.wait_for_selector("text=Ventas de hoy", timeout=5000)
                popup_sesion.destruir()
                _close_splash_root()
                interfaz.popup("Sesión guardada", "Sesión exitosa.")
            except Exception:
                popup_sesion.destruir()
                _close_splash_root()
                interfaz.error(
                    "Sesión expirada",
                    "No se pudo entrar con la sesión guardada. Se abrirá el login para iniciar sesión de nuevo.",
                )
                pagina.goto(URL)
                iniciar_sesion(pagina, usuario=usuario, clave=clave)

            print("Esperando el panel...")
            try:
                pagina.wait_for_selector("text=Ventas de hoy", timeout=120000)
                print("Login correcto, ya estamos dentro.")

                try:
                    pagina.click("text=Leer", timeout=5000)
                except Exception:
                    pass

                contexto.storage_state(path=str(SESSION_PATH))
                print(f"Sesión guardada en {SESSION_PATH}")
                _wait_until_browser_closed(navegador, contexto)
            except Exception:
                interfaz.error("Error", "No se pudo entrar. Revisa usuario, clave o el código.")
            finally:
                try:
                    navegador.close()
                except Exception:
                    pass
    finally:
        _close_splash_root()


if __name__ == "__main__":
    abrir_mobilvendor()
