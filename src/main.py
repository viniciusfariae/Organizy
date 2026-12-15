"""Ponto de entrada Desktop Híbrido do Organizy (Flask local + PyWebView + Atalho na 1ª abertura)."""

from __future__ import annotations

import ctypes
import logging
import os
import secrets
import socket
import sys
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Optional

from werkzeug.serving import make_server

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.app import create_app
from src.config_manager import get_project_root, get_resource_dir, is_frozen
from src.microsoft_account import create_desktop_shortcut, get_desktop_dir


_SINGLE_INSTANCE_MUTEX_HANDLE = None


def _acquire_single_instance_mutex() -> bool:
    """
    Garante que apenas 1 instância do Organizy rode por vez no Windows.
    Se já estiver aberto, traz a janela existente para frente e retorna False.
    """
    global _SINGLE_INSTANCE_MUTEX_HANDLE
    if sys.platform != "win32":
        return True
    try:
        kernel32 = ctypes.windll.kernel32
        user32 = ctypes.windll.user32
        handle = kernel32.CreateMutexW(None, False, "Local\\Organizy_Desktop_SingleInstance_Mutex")
        last_err = kernel32.GetLastError()
        _SINGLE_INSTANCE_MUTEX_HANDLE = handle
        if last_err == 183:  # ERROR_ALREADY_EXISTS
            hwnd = user32.FindWindowW(None, "Organizy")
            if hwnd:
                if user32.IsIconic(hwnd):
                    user32.ShowWindow(hwnd, 9)  # SW_RESTORE
                user32.SetForegroundWindow(hwnd)
            return False
    except Exception:
        pass
    return True


def _ensure_safe_stdio() -> None:
    """Evita erros em bibliotecas que escrevem em stdout/stderr no modo --noconsole."""
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")


def _set_windows_app_id() -> None:
    """Define AppUserModelID para exibir corretamente o ícone do Organizy na Barra de Tarefas."""
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "Organizy.Desktop.App.1"
            )
        except Exception:
            pass


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def _wait_server_ready(host: str, port: int, timeout: float = 5.0) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            with socket.create_connection((host, port), timeout=0.25):
                return
        except OSError:
            time.sleep(0.05)


def _ensure_desktop_shortcut(
    cfg_manager,
    desktop_dir: Optional[Path] = None,
    exe_path: Optional[Path] = None,
) -> Optional[Path]:
    """
    Ao abrir o Organizy.exe, garante que o atalho 'Organizy.lnk' exista na Área de Trabalho
    e aponte para o executável atual (recriando automaticamente se tiver sido apagado ou movido).
    """
    if os.environ.get("ORGANIZY_SKIP_SHORTCUT") == "1":
        return None

    if exe_path is None:
        if not is_frozen():
            return None
        resolved_exe = Path(sys.executable).resolve()
    else:
        resolved_exe = Path(exe_path).resolve()

    desk = Path(desktop_dir).resolve() if desktop_dir else get_desktop_dir().resolve()
    if resolved_exe.parent == desk:
        return None

    lnk_path = desk / "Organizy.lnk"
    gcfg = cfg_manager.load_global_config()
    if lnk_path.exists() and gcfg.get("desktop_shortcut_target") == str(resolved_exe):
        return lnk_path

    created = create_desktop_shortcut(
        target_exe=resolved_exe,
        shortcut_name="Organizy",
        icon_path=resolved_exe,
        desktop_dir=desk,
    )
    if created:
        cfg_manager.save_global_config(
            {
                "desktop_shortcut_created": True,
                "desktop_shortcut_target": str(resolved_exe),
            }
        )
    return created


class DesktopBridge:
    """Ponte Python <-> JavaScript para diálogos nativos de pastas e arquivos Excel do Windows."""

    def __init__(self) -> None:
        self._window = None

    def attach_window(self, window) -> None:
        self._window = window

    def select_folder(self, initial_dir: str = "") -> Optional[str]:
        import webview

        if self._window is None:
            return None

        start_dir = initial_dir if initial_dir and Path(initial_dir).exists() else ""
        dialog_type = (
            webview.FileDialog.FOLDER
            if hasattr(webview, "FileDialog") and hasattr(webview.FileDialog, "FOLDER")
            else getattr(webview, "FOLDER_DIALOG", 20)
        )
        result = self._window.create_file_dialog(dialog_type, directory=start_dir)
        if not result:
            return None
        if isinstance(result, (list, tuple)):
            return str(result[0]) if result else None
        return str(result)

    def select_excel_file(self, initial_dir: str = "") -> Optional[str]:
        import webview

        if self._window is None:
            return None

        start_dir = initial_dir if initial_dir and Path(initial_dir).exists() else ""
        dialog_type = (
            webview.FileDialog.OPEN
            if hasattr(webview, "FileDialog") and hasattr(webview.FileDialog, "OPEN")
            else getattr(webview, "OPEN_DIALOG", 10)
        )
        result = self._window.create_file_dialog(
            dialog_type,
            directory=start_dir,
            allow_multiple=False,
            file_types=("Planilhas Excel (*.xlsx)", "Todos os arquivos (*.*)"),
        )
        if not result:
            return None
        if isinstance(result, (list, tuple)):
            return str(result[0]) if result else None
        return str(result)

    def toggle_fullscreen(self) -> bool:
        """Alterna modo tela cheia nativo (acionado pela tecla F11)."""
        if self._window is None:
            return False
        try:
            self._window.toggle_fullscreen()
            return True
        except Exception:
            return False


class _FlaskServerThread(threading.Thread):
    def __init__(self, app, host: str, port: int) -> None:
        super().__init__(daemon=True)
        self.server = make_server(host, port, app, threaded=True)
        self.ctx = app.app_context()
        self.ctx.push()

    def run(self) -> None:
        self.server.serve_forever()

    def shutdown(self) -> None:
        self.server.shutdown()


def run_desktop_app() -> None:
    """Inicia o servidor local Flask, cria atalho na 1ª execução e abre a janela nativa do Organizy."""
    _ensure_safe_stdio()
    if not _acquire_single_instance_mutex():
        return
    _set_windows_app_id()
    logging.getLogger("werkzeug").setLevel(logging.ERROR)

    launch_nonce = secrets.token_urlsafe(32)
    app = create_app(launch_nonce=launch_nonce)
    _ensure_desktop_shortcut(app.config["CONFIG_MANAGER"])

    host = "127.0.0.1"
    port = _find_free_port()
    server_thread = _FlaskServerThread(app, host, port)
    server_thread.start()
    _wait_server_ready(host, port)

    import webview

    bridge = DesktopBridge()
    url = f"http://{host}:{port}/?launch={launch_nonce}"

    window = webview.create_window(
        title="Organizy",
        url=url,
        js_api=bridge,
        width=1380,
        height=860,
        min_size=(1060, 680),
        background_color="#070D19",
        text_select=True,
    )
    bridge.attach_window(window)

    icon_path = get_resource_dir() / "assets" / "app_icon.ico"
    localization = {
        "global.quitConfirmation": "Deseja realmente sair do Organizy?",
        "global.ok": "OK",
        "global.quit": "Sair",
        "global.cancel": "Cancelar",
        "global.saveFile": "Salvar arquivo",
    }

    start_kwargs = {
        "debug": False,
        "localization": localization,
    }
    if icon_path.exists():
        start_kwargs["icon"] = str(icon_path)

    try:
        try:
            webview.start(**start_kwargs)
        except TypeError:
            webview.start(debug=False)
    finally:
        try:
            app.config["DB_MANAGER"].close()
        except Exception:
            pass
        server_thread.shutdown()


def _handle_fatal_error(exc: BaseException) -> None:
    """Registra erro fatal em organizy_error.log e exibe alerta nativo no Windows (--noconsole)."""
    log_path = get_project_root() / "organizy_error.log"
    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        with log_path.open("a", encoding="utf-8") as fp:
            fp.write(f"\n=== {datetime.now().isoformat(timespec='seconds')} ===\n")
            fp.write("".join(traceback.format_exception(type(exc), exc, exc.__traceback__)))
    except Exception:
        pass
    if sys.platform == "win32":
        try:
            ctypes.windll.user32.MessageBoxW(
                None,
                f"Ocorreu um erro ao iniciar o Organizy:\n{exc}\n\nDetalhes gravados em:\n{log_path}",
                "Organizy — Erro na Inicialização",
                0x10,
            )
        except Exception:
            pass


if __name__ == "__main__":
    try:
        run_desktop_app()
    except Exception as fatal_exc:
        _handle_fatal_error(fatal_exc)
        raise
