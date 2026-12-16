import os
import platform
import re
import shutil
import subprocess


CHROMIUM_EXECUTABLES_WIN = {
    "chrome.exe",
    "msedge.exe",
    "brave.exe",
    "opera.exe",
    "vivaldi.exe",
    "chromium.exe",
}


def _is_chromium_executable(path: str) -> bool:
    """Verifica que el ejecutable corresponda a un navegador basado en Chromium."""
    return os.path.basename(path).lower() in CHROMIUM_EXECUTABLES_WIN


def get_default_browser_path() -> str | None:
    system = platform.system()

    if system == "Windows":
        import winreg

        # 1) Intentar leer desde UserChoice -> ProgId -> shell\open\command
        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice",
            ) as key:
                prog_id, _ = winreg.QueryValueEx(key, "ProgId")

            with winreg.OpenKey(
                winreg.HKEY_CLASSES_ROOT,
                rf"{prog_id}\shell\open\command",
            ) as key:
                # "" y None leen el valor (Predeterminado); falla si solo existe DelegateExecute
                cmd, _ = winreg.QueryValueEx(key, "")

            if isinstance(cmd, str) and cmd.strip():
                match = re.search(r'"([^"]+)"', cmd)
                raw_path = match.group(1) if match else cmd.split()[0]
                expanded_path = os.path.expandvars(raw_path)
                if os.path.exists(expanded_path) and _is_chromium_executable(expanded_path):
                    return expanded_path
        except (FileNotFoundError, OSError, IndexError, ValueError):
            pass

        # 2) Respaldo: StartMenuInternet (solo navegadores compatibles con Chromium)
        for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(root, r"SOFTWARE\Clients\StartMenuInternet") as key:
                    browser_key, _ = winreg.QueryValueEx(key, "")
                if browser_key:
                    with winreg.OpenKey(
                        root,
                        rf"SOFTWARE\Clients\StartMenuInternet\{browser_key}\shell\open\command",
                    ) as cmd_key:
                        cmd, _ = winreg.QueryValueEx(cmd_key, "")
                    if isinstance(cmd, str) and cmd.strip():
                        raw_path = cmd.strip().strip('"')
                        expanded_path = os.path.expandvars(raw_path)
                        if os.path.exists(expanded_path) and _is_chromium_executable(expanded_path):
                            return expanded_path
            except (FileNotFoundError, OSError):
                continue

        # 3) Último respaldo: rutas habituales de instalación compatibles con Chromium
        common_paths = [
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe",
            r"%LOCALAPPDATA%\BraveSoftware\Brave-Browser\Application\brave.exe",
        ]
        for raw_path in common_paths:
            expanded_path = os.path.expandvars(raw_path)
            if os.path.exists(expanded_path):
                return expanded_path
        return None

    elif system == "Darwin":
        for name in ["Google Chrome", "Brave Browser", "Safari", "Firefox", "Microsoft Edge"]:
            path = f"/Applications/{name}.app/Contents/MacOS/{name}"
            if os.path.exists(path):
                return path
        return None

    else:  # Linux
        try:
            desktop = subprocess.check_output(
                ["xdg-settings", "get", "default-web-browser"], text=True
            ).strip()
            name = desktop.replace(".desktop", "").split("_")[-1]
            if path := shutil.which(name):
                return path
        except (FileNotFoundError, subprocess.CalledProcessError):
            pass

        for name in ["google-chrome", "brave-browser", "firefox", "chromium-browser", "microsoft-edge"]:
            if path := shutil.which(name):
                return path
        return None