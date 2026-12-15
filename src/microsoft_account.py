"""Integração nativa Windows para detecção estrita de contas Microsoft/OneDrive, Excel e atalho .lnk."""

from __future__ import annotations

import base64
import ctypes
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

if sys.platform == "win32":
    import winreg
else:
    winreg = None  # type: ignore[assignment]

_DETECT_LOCK = threading.Lock()
_EXCEL_INFO_CACHE: Optional[Dict[str, Any]] = None
_ACCOUNTS_CACHE: Optional[Tuple[float, Dict[str, Any]]] = None
_ACCOUNTS_CACHE_TTL_SEC = 4.0


def _read_reg_value(root, subkey: str, value_name: str) -> Optional[str]:
    if winreg is None:
        return None
    try:
        with winreg.OpenKey(root, subkey) as key:
            val, _ = winreg.QueryValueEx(key, value_name)
            return str(val).strip() if val is not None else None
    except OSError:
        return None


def _enum_subkeys(root, subkey: str) -> List[str]:
    if winreg is None:
        return []
    result: List[str] = []
    try:
        with winreg.OpenKey(root, subkey) as key:
            idx = 0
            while True:
                try:
                    result.append(winreg.EnumKey(key, idx))
                    idx += 1
                except OSError:
                    break
    except OSError:
        return []
    return result


def is_excel_available(force_refresh: bool = False) -> Dict[str, Any]:
    """Verifica se o Microsoft Excel está instalado no Windows (com cache em memória)."""
    global _EXCEL_INFO_CACHE
    if _EXCEL_INFO_CACHE is not None and not force_refresh:
        return dict(_EXCEL_INFO_CACHE)

    result: Dict[str, Any] = {"installed": False, "path": None}
    if winreg is not None:
        for reg_path in (
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
            r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
        ):
            exe = _read_reg_value(winreg.HKEY_LOCAL_MACHINE, reg_path, "")
            if exe:
                result = {"installed": True, "path": exe}
                break

    if not result["installed"]:
        which_excel = shutil.which("excel")
        if which_excel:
            result = {"installed": True, "path": which_excel}
        else:
            for candidate in (
                Path(r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE"),
                Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\EXCEL.EXE"),
            ):
                if candidate.exists():
                    result = {"installed": True, "path": str(candidate)}
                    break

    _EXCEL_INFO_CACHE = result
    return dict(result)


def detect_default_onedrive_root() -> Optional[str]:
    """Localiza a pasta raiz do OneDrive Pessoal do usuário Windows."""
    if winreg is not None:
        reg_folder = _read_reg_value(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\OneDrive\Accounts\Personal",
            "UserFolder",
        )
        if reg_folder and Path(reg_folder).exists():
            return str(Path(reg_folder).resolve())

    for env_key in ("OneDriveConsumer", "OneDrive"):
        val = os.environ.get(env_key)
        if val and Path(val).exists():
            return str(Path(val).resolve())

    home_od = Path.home() / "OneDrive"
    if home_od.exists():
        return str(home_od.resolve())
    return None


def detect_microsoft_accounts(force_refresh: bool = False) -> Dict[str, Any]:
    """
    Detecta estritamente contas Microsoft efetivamente conectadas ao OneDrive neste aparelho.
    Cada conta retornada possui obrigatoriamente seu próprio e-mail e sua própria pasta OneDrive exclusiva.
    """
    global _ACCOUNTS_CACHE
    now = time.monotonic()
    with _DETECT_LOCK:
        if not force_refresh and _ACCOUNTS_CACHE is not None:
            ts, cached_payload = _ACCOUNTS_CACHE
            if (now - ts) < _ACCOUNTS_CACHE_TTL_SEC:
                return {
                    **cached_payload,
                    "detected_accounts": [dict(a) for a in cached_payload["detected_accounts"]],
                    "primary_account": dict(cached_payload["primary_account"])
                    if cached_payload["primary_account"]
                    else None,
                }

    accounts_by_email: Dict[str, Dict[str, Any]] = {}
    used_folders: set[str] = set()
    excel_info = is_excel_available(force_refresh=force_refresh)

    if winreg is not None:
        # Fonte primária e autoritativa: Contas conectadas no OneDrive deste aparelho
        for sub in _enum_subkeys(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\OneDrive\Accounts"):
            base = rf"Software\Microsoft\OneDrive\Accounts\{sub}"
            email = _read_reg_value(winreg.HKEY_CURRENT_USER, base, "UserEmail")
            name = (
                _read_reg_value(winreg.HKEY_CURRENT_USER, base, "UserName")
                or _read_reg_value(winreg.HKEY_CURRENT_USER, base, "DisplayName")
            )
            folder = _read_reg_value(winreg.HKEY_CURRENT_USER, base, "UserFolder")
            if not email or "@" not in email or not folder:
                continue
            folder_path = Path(os.path.expandvars(folder).rstrip("\\/"))
            if not folder_path.exists():
                continue

            resolved_folder = str(folder_path.resolve())
            folder_key = resolved_folder.lower()
            email_key = email.lower()
            if folder_key in used_folders or email_key in accounts_by_email:
                continue

            used_folders.add(folder_key)
            source_label = "OneDrive Pessoal" if sub.lower() == "personal" else f"OneDrive ({sub})"
            accounts_by_email[email_key] = {
                "email": email,
                "display_name": name or email.split("@")[0].replace(".", " ").title(),
                "onedrive_root": resolved_folder,
                "source": source_label,
            }

        # Fallback seguro: se o OneDrive Pessoal está ativo via ambiente mas o registro OneDrive não trouxe UserEmail,
        # tenta cruzar com a identidade principal do Microsoft Office/Excel no mesmo aparelho (apenas se houver 1 pasta OneDrive livre)
        if not accounts_by_email:
            default_od = detect_default_onedrive_root()
            if default_od:
                for ver in ("16.0", "15.0"):
                    id_root = rf"Software\Microsoft\Office\{ver}\Common\Identity\Identities"
                    for sub in _enum_subkeys(winreg.HKEY_CURRENT_USER, id_root):
                        base = rf"{id_root}\{sub}"
                        email = _read_reg_value(winreg.HKEY_CURRENT_USER, base, "EmailAddress")
                        name = _read_reg_value(winreg.HKEY_CURRENT_USER, base, "FriendlyName")
                        if email and "@" in email:
                            accounts_by_email[email.lower()] = {
                                "email": email,
                                "display_name": name or email.split("@")[0].replace(".", " ").title(),
                                "onedrive_root": default_od,
                                "source": "Microsoft Office / OneDrive",
                            }
                            break
                    if accounts_by_email:
                        break

    detected_list = list(accounts_by_email.values())
    payload = {
        "detected_accounts": detected_list,
        "primary_account": detected_list[0] if detected_list else None,
        "excel_installed": excel_info["installed"],
        "excel_path": excel_info["path"],
        "default_onedrive_root": detected_list[0]["onedrive_root"] if detected_list else detect_default_onedrive_root(),
    }
    with _DETECT_LOCK:
        _ACCOUNTS_CACHE = (time.monotonic(), payload)
    return payload


def open_windows_microsoft_signin() -> bool:
    """Abre o OneDrive ou as Configurações de Contas Microsoft do Windows para conectar outra conta."""
    if sys.platform != "win32":
        return False

    # Tenta abrir o OneDrive (onde o usuário adiciona contas com pastas OneDrive próprias)
    onedrive_candidates = [
        Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "OneDrive" / "OneDrive.exe",
        Path(r"C:\Program Files\Microsoft OneDrive\OneDrive.exe"),
        Path(r"C:\Program Files (x86)\Microsoft OneDrive\OneDrive.exe"),
    ]
    for cand in onedrive_candidates:
        if cand.exists():
            try:
                subprocess.Popen([str(cand), "/settings"])
                return True
            except Exception:
                pass

    try:
        os.startfile("ms-settings:emailandaccounts")  # type: ignore[attr-defined]
        return True
    except Exception:
        return False


def _get_known_folder_desktop() -> Optional[Path]:
    """Consulta a API nativa SHGetKnownFolderPath(FOLDERID_Desktop) do Windows."""
    if sys.platform != "win32":
        return None
    try:
        folder_id = uuid.UUID("{B4BFCC3A-DB2C-424C-B029-7FE99A87C641}").bytes_le
        guid_buf = ctypes.create_string_buffer(folder_id, 16)
        path_ptr = ctypes.c_void_p()

        shell32 = ctypes.windll.shell32
        ole32 = ctypes.windll.ole32
        shell32.SHGetKnownFolderPath.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint32,
            ctypes.c_void_p,
            ctypes.POINTER(ctypes.c_void_p),
        ]
        shell32.SHGetKnownFolderPath.restype = ctypes.c_long
        ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]

        hr = shell32.SHGetKnownFolderPath(guid_buf, 0, None, ctypes.byref(path_ptr))
        if hr == 0 and path_ptr.value:
            try:
                raw_path = ctypes.wstring_at(path_ptr.value)
            finally:
                ole32.CoTaskMemFree(path_ptr.value)
            if raw_path:
                cand = Path(raw_path)
                if cand.exists():
                    return cand
    except Exception:
        pass
    return None


def get_desktop_dir() -> Path:
    """Resolve a pasta real da Área de Trabalho do usuário Windows (incluindo OneDrive Desktop)."""
    known_desk = _get_known_folder_desktop()
    if known_desk is not None:
        return known_desk

    if winreg is not None:
        for reg_val in ("{754AC886-DF64-4CBA-86B5-F7FBF4FBCEF5}", "Desktop"):
            desk = _read_reg_value(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders",
                reg_val,
            )
            if desk:
                expanded = Path(os.path.expandvars(desk))
                if expanded.exists():
                    return expanded

    od = detect_default_onedrive_root()
    if od:
        for name in ("Área de Trabalho", "Desktop"):
            cand = Path(od) / name
            if cand.exists():
                return cand

    for name in ("Área de Trabalho", "Desktop"):
        cand = Path.home() / name
        if cand.exists():
            return cand
    return Path.home()


def sanitize_folder_slug(text: str, fallback: str = "usuario") -> str:
    """Converte e-mail ou nome em slug seguro para nomes de pastas Windows/OneDrive."""
    clean = re.sub(r"[^A-Za-z0-9_-]+", "_", str(text or "").strip().lower())
    clean = clean.strip("_-")
    return clean[:60] or fallback


def create_desktop_shortcut(
    target_exe: Path,
    shortcut_name: str = "Organizy",
    icon_path: Optional[Path] = None,
    desktop_dir: Optional[Path] = None,
) -> Optional[Path]:
    """Cria um atalho .lnk nativo na Área de Trabalho apontando para target_exe (suporte total a Unicode/acentos)."""
    if sys.platform != "win32" or not target_exe.exists():
        return None

    desk = desktop_dir or get_desktop_dir()
    desk.mkdir(parents=True, exist_ok=True)
    lnk_path = desk / f"{shortcut_name}.lnk"

    def _ps_quote(p: Path) -> str:
        return str(p).replace("'", "''")

    icon_target = icon_path if (icon_path and icon_path.exists()) else target_exe
    ps_script = (
        "$ws = New-Object -ComObject WScript.Shell; "
        f"$sc = $ws.CreateShortcut('{_ps_quote(lnk_path)}'); "
        f"$sc.TargetPath = '{_ps_quote(target_exe)}'; "
        f"$sc.WorkingDirectory = '{_ps_quote(target_exe.parent)}'; "
        f"$sc.IconLocation = '{_ps_quote(icon_target)},0'; "
        "$sc.Description = 'Organizy - Uma nova visão de planejamento financeiro pessoal'; "
        "$sc.Save()"
    )
    encoded_cmd = base64.b64encode(ps_script.encode("utf-16le")).decode("ascii")
    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-EncodedCommand", encoded_cmd],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=15,
            creationflags=creation_flags,
        )
        return lnk_path if lnk_path.exists() else None
    except Exception:
        return None


def is_excel_running() -> bool:
    """Verifica se há algum processo EXCEL.EXE em execução no Windows."""
    if sys.platform != "win32":
        return False
    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        proc = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/NH"],
            capture_output=True,
            timeout=5,
            creationflags=creation_flags,
        )
        return b"excel.exe" in (proc.stdout or b"").lower()
    except Exception:
        return False


def close_excel_workbooks_or_process(
    target_dirs: List[Path],
    force_kill: bool = True,
    pending_dirs: Optional[List[Path]] = None,
) -> Dict[str, Any]:
    """
    Resolve bloqueio de planilhas abertas no Excel de forma segura e progressiva:
    1) Primeiro tenta fechar via COM apenas as planilhas pertencentes ao Organizy (preservando outras do usuário);
    2) Só finaliza EXCEL.EXE se AINDA restar arquivo/pasta do Organizy bloqueado (nunca fecha Excel alheio sem bloqueio).
    """
    if sys.platform != "win32":
        return {"closed_workbooks": 0, "killed_process": False, "excel_running": False}

    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    prefixes = [str(p.resolve()).lower().replace("'", "''") for p in target_dirs if p]
    prefixes_ps = "@(" + ",".join(f"'{p}'" for p in prefixes) + ")"

    closed_count = 0
    killed = False

    # Passo 1: Fecha via COM somente planilhas dentro dos diretórios do Organizy
    if is_excel_running() and prefixes:
        ps_com = (
            "$closed = 0; "
            f"$prefixes = {prefixes_ps}; "
            "try { "
            "  $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application'); "
            "  if ($excel) { "
            "    $excel.DisplayAlerts = $false; "
            "    $toClose = @(); "
            "    foreach ($wb in $excel.Workbooks) { "
            "      $full = ([string]$wb.FullName).ToLower(); "
            "      foreach ($pref in $prefixes) { "
            "        if ($full.StartsWith($pref)) { $toClose += $wb; break } "
            "      } "
            "    } "
            "    foreach ($wb in $toClose) { $wb.Close($false); $closed++ } "
            "    if ($excel.Workbooks.Count -eq 0) { $excel.Quit() } "
            "  } "
            "} catch {}; "
            "Write-Output $closed"
        )
        try:
            res = subprocess.run(
                ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_com],
                capture_output=True,
                timeout=8,
                creationflags=creation_flags,
            )
            out = (res.stdout or b"").decode("utf-8", errors="ignore").strip().splitlines()
            if out and out[-1].isdigit():
                closed_count = int(out[-1])
        except Exception:
            pass
        time.sleep(0.35)

    # Verifica se ainda há algum .xlsx bloqueado ou diretório pendente preso pelo Excel
    still_locked = False
    for d in target_dirs:
        if not d or not d.exists():
            continue
        for xlsx in d.rglob("*.xlsx"):
            try:
                with xlsx.open("r+b"):
                    pass
            except PermissionError:
                still_locked = True
                break
        if still_locked:
            break

    if not still_locked and pending_dirs:
        for pd in pending_dirs:
            if pd and pd.exists():
                still_locked = True
                break

    # Passo 2: Só finaliza EXCEL.EXE se realmente persistir bloqueio em arquivo/pasta do Organizy
    if force_kill and still_locked and is_excel_running():
        try:
            subprocess.run(
                ["taskkill", "/IM", "EXCEL.EXE", "/F"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=8,
                creationflags=creation_flags,
            )
            killed = True
            time.sleep(0.45)
        except Exception:
            pass

    return {
        "closed_workbooks": closed_count,
        "killed_process": killed,
        "excel_running": is_excel_running(),
    }
