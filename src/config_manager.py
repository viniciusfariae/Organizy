"""Gerenciamento centralizado multiusuário (sem PIN), isolamento estrito de OneDrive e segurança de caminhos."""

from __future__ import annotations

import copy
import gc
import json
import os
import re
import shutil
import stat
import sys
import threading
import time
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .microsoft_account import (
    detect_microsoft_accounts,
    is_excel_running,
    sanitize_folder_slug,
)

DEFAULT_BANKS = ["Bradesco", "Nubank"]
_RESERVED_BANK_NAMES = {
    "n/a",
    "físico",
    "fisico",
    "dinheiro físico",
    "dinheiro fisico",
    "espécie",
    "especie",
}
BANK_NAME_MAX_LEN = 40

SHEET_NAME_MAX_LEN = 25
_SHEET_NAME_PATTERN = re.compile(r"^[A-Za-zÀ-ÖØ-öø-ÿ0-9 _-]+$")
_SAFE_USER_ID_RE = re.compile(r"^usr_[a-z0-9_]{1,40}$")
_WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
}


def _get_forbidden_system_trees() -> Tuple[Path, ...]:
    """Diretórios críticos do sistema operacional onde nenhum banco de dados deve residir (nem em subpastas)."""
    candidates = [
        Path(r"C:\Windows"),
        Path(r"C:\Program Files"),
        Path(r"C:\Program Files (x86)"),
        Path(r"C:\ProgramData"),
    ]
    for env_key in ("SystemRoot", "WINDIR", "ProgramFiles", "ProgramFiles(x86)", "ProgramData"):
        raw = os.environ.get(env_key)
        if raw:
            candidates.append(Path(raw))
    resolved: List[Path] = []
    seen: set[str] = set()
    for p in candidates:
        try:
            rp = p.resolve()
        except OSError:
            rp = p
        key = str(rp).lower()
        if key not in seen:
            seen.add(key)
            resolved.append(rp)
    return tuple(resolved)


def _get_forbidden_exact_roots() -> Tuple[Path, ...]:
    """Raízes amplas do perfil do usuário que não devem ser usadas diretamente sem uma subpasta dedicada."""
    roots: List[Path] = [Path.home()]
    for env_key in ("APPDATA", "LOCALAPPDATA", "USERPROFILE"):
        raw = os.environ.get(env_key)
        if raw:
            roots.append(Path(raw))
    resolved: List[Path] = []
    seen: set[str] = set()
    for p in roots:
        try:
            rp = p.resolve()
        except OSError:
            rp = p
        key = str(rp).lower()
        if key not in seen:
            seen.add(key)
            resolved.append(rp)
    return tuple(resolved)


def _validate_safe_user_id(raw_uid: Any) -> str:
    uid = str(raw_uid or "").strip()
    if not _SAFE_USER_ID_RE.match(uid):
        raise PermissionError("Identificador de conta inválido ou corrompido.")
    return uid


def _sanitize_xlsx_basename(raw_filename: Any, fallback_name: str = "Planilha") -> str:
    text = str(raw_filename or "").strip()
    if "/" in text or "\\" in text or ":" in text or ".." in text or not text.lower().endswith(".xlsx"):
        safe_stem = validate_sheet_name(fallback_name)
        return f"{safe_stem}.xlsx"
    stem = Path(text).stem
    try:
        safe_stem = validate_sheet_name(stem)
    except ValueError:
        safe_stem = validate_sheet_name(fallback_name)
    return f"{safe_stem}.xlsx"


class FileLockedConflictError(RuntimeError):
    """Lançada quando uma planilha está aberta no Excel durante exclusão ou migração."""


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def get_resource_dir() -> Path:
    if is_frozen() and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / "src"
    return Path(__file__).resolve().parent


def get_project_root() -> Path:
    env_override = os.environ.get("ORGANIZY_ROOT")
    if env_override:
        return Path(env_override).resolve()

    if not is_frozen():
        return Path(__file__).resolve().parent.parent

    exe_dir = Path(sys.executable).resolve().parent
    if (exe_dir / "config.json").exists() or exe_dir.name.lower() == "organizy":
        return exe_dir

    nested = exe_dir / "Organizy"
    if (nested / "config.json").exists():
        return nested
    return exe_dir


def validate_sheet_name(raw_name: str) -> str:
    """Valida nome de planilha: 1..25 chars, sem caracteres especiais problemáticos."""
    clean = re.sub(r"\s+", " ", str(raw_name or "").strip())
    if not clean:
        raise ValueError("Informe um nome para a planilha.")
    if len(clean) > SHEET_NAME_MAX_LEN:
        raise ValueError(f"O nome da planilha deve ter no máximo {SHEET_NAME_MAX_LEN} caracteres.")
    if not _SHEET_NAME_PATTERN.match(clean):
        raise ValueError(
            "Use apenas letras, números, espaços, hífen (-) ou underline (_). "
            "Caracteres especiais não são permitidos no nome da planilha."
        )
    if clean.upper() in _WINDOWS_RESERVED_NAMES:
        raise ValueError("Este nome é reservado pelo Windows. Escolha outro nome para a planilha.")
    return clean


def _validate_closing_day(value: Any) -> Optional[int]:
    if value is None or str(value).strip() == "":
        return None
    try:
        day = int(value)
    except (TypeError, ValueError) as exc:
        raise ValueError("O dia de fechamento da fatura deve ser um número entre 1 e 31.") from exc
    if day < 1 or day > 31:
        raise ValueError("O dia de fechamento da fatura deve estar entre 1 e 31.")
    return day


def _atomic_write_json(path: Path, data: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_name(f".{path.name}.{os.getpid()}.{threading.get_ident()}.tmp")
    try:
        with tmp_path.open("w", encoding="utf-8") as fp:
            json.dump(data, fp, indent=2, ensure_ascii=False)
            fp.flush()
            os.fsync(fp.fileno())
        last_err: Optional[OSError] = None
        for attempt in range(4):
            try:
                os.replace(tmp_path, path)
                last_err = None
                break
            except PermissionError as exc:
                last_err = exc
                time.sleep(0.05 * (attempt + 1))
        if last_err is not None:
            raise last_err
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def _is_subpath(child: Path, parent: Path) -> bool:
    try:
        child.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def validate_writable_directory(raw_dir: str | Path) -> Path:
    """Valida que o diretório escolhido não é uma pasta crítica do sistema e possui permissão de escrita."""
    text = str(raw_dir or "").strip()
    if not text:
        raise ValueError("Informe um caminho de pasta válido.")
    target = Path(text).expanduser().resolve()

    # Bloqueia raiz do disco (ex.: C:\), árvores críticas do sistema e raízes diretas do perfil do usuário
    if target.parent == target:
        raise ValueError("Não utilize a raiz do disco como pasta de banco de dados. Escolha uma subpasta dedicada.")
    for forbidden in _get_forbidden_system_trees():
        if target == forbidden or _is_subpath(target, forbidden):
            raise ValueError(f"A pasta '{target}' é uma pasta protegida do sistema. Escolha outra pasta.")
    for exact_root in _get_forbidden_exact_roots():
        if target == exact_root:
            raise ValueError(f"Escolha uma subpasta dedicada dentro de '{target}' (ex.: Organizy_Dados).")

    try:
        target.mkdir(parents=True, exist_ok=True)
        probe = target / f".organizy_write_probe_{os.getpid()}.tmp"
        with probe.open("wb") as fp:
            fp.write(b"ok")
        probe.unlink()
    except OSError as exc:
        raise ValueError(f"Sem permissão de escrita na pasta '{target}': {exc}") from exc
    return target


def _handle_readonly_error(func, path, exc_info) -> None:
    """Remove atributo somente-leitura no Windows e tenta a operação novamente."""
    try:
        os.chmod(path, stat.S_IWRITE | stat.S_IREAD)
        func(path)
    except OSError:
        pass


def _check_directory_xlsx_unlocked(directory: Path) -> None:
    """Verifica se algum .xlsx dentro do diretório está bloqueado/aberto no Excel."""
    if not directory.exists():
        return
    for xlsx in directory.rglob("*.xlsx"):
        locked = False
        for attempt in range(4):
            try:
                with xlsx.open("r+b"):
                    locked = False
                    break
            except PermissionError:
                locked = True
                time.sleep(0.15 * (attempt + 1))
        if locked:
            raise FileLockedConflictError(
                f"O arquivo '{xlsx.name}' está aberto no Excel ou em uso por outro programa. "
                "Clique em 'Fechar Excel e Tentar Novamente' ou feche a planilha manualmente."
            )


def _rmtree_resilient(target: Path, retries: int = 5, delay: float = 0.25) -> bool:
    """
    Remove diretório limpando atributos somente-leitura e absorvendo locks transitórios do OneDrive.
    Retorna True se removido completamente, ou False se restou pasta temporariamente presa pelo OneDrive.
    """
    if not target.exists():
        return True
    gc.collect()
    for attempt in range(retries):
        try:
            shutil.rmtree(target, onerror=_handle_readonly_error)
            if not target.exists():
                return True
        except OSError:
            pass
        time.sleep(delay * (attempt + 1))

    # Tenta remover ao menos todos os arquivos internos destravados
    for item in sorted(target.rglob("*"), key=lambda p: len(p.parts), reverse=True):
        try:
            os.chmod(item, stat.S_IWRITE | stat.S_IREAD)
            if item.is_file() or item.is_symlink():
                item.unlink()
            elif item.is_dir():
                item.rmdir()
        except OSError:
            pass
    try:
        target.rmdir()
    except OSError:
        pass
    return not target.exists()


class ConfigManager:
    """Gerencia contas Microsoft conectadas neste aparelho, isolamento de OneDrive e planilhas."""

    def __init__(self, project_root: Path | str | None = None) -> None:
        self._lock = threading.RLock()
        self._global_cache: Optional[Tuple[int, int, Dict[str, Any]]] = None
        self._profile_cache: Dict[str, Tuple[int, int, Dict[str, Any]]] = {}
        self.project_root = Path(project_root).resolve() if project_root else get_project_root()
        self.config_path = self.project_root / "config.json"
        self.ensure_initialized()

    def _default_global_config(self) -> Dict[str, Any]:
        return {
            "app_name": "Organizy",
            "database_dir": str(self.project_root / "Banco_de_Dados"),
            "max_backups": 20,
            "desktop_shortcut_created": False,
            "active_user_id": None,
            "accounts": [],
            "pending_cleanup_dirs": [],
        }

    def ensure_initialized(self) -> Dict[str, Any]:
        self.project_root.mkdir(parents=True, exist_ok=True)
        if not self.config_path.exists():
            cfg = self._default_global_config()
            self.save_global_config(cfg)
            return cfg
        cfg = self.load_global_config()
        Path(cfg["database_dir"]).mkdir(parents=True, exist_ok=True)
        (Path(cfg["database_dir"]) / "usuarios").mkdir(parents=True, exist_ok=True)
        self.cleanup_pending_dirs()
        return cfg

    def cleanup_pending_dirs(self) -> int:
        """Remove diretórios residuais que estavam momentaneamente travados pelo OneDrive."""
        with self._lock:
            cfg = self.load_global_config()
            pending = list(cfg.get("pending_cleanup_dirs") or [])
            if not pending:
                return 0
            still_pending: List[str] = []
            cleaned = 0
            for raw in pending:
                p = Path(raw)
                if not p.exists():
                    cleaned += 1
                    continue
                if _rmtree_resilient(p, retries=2, delay=0.1):
                    cleaned += 1
                else:
                    still_pending.append(raw)
            if still_pending != pending:
                self.save_global_config({"pending_cleanup_dirs": still_pending})
            return cleaned

    def _schedule_background_cleanup(self, dirs: List[Path]) -> None:
        if not dirs:
            return
        with self._lock:
            cfg = self.load_global_config()
            pending = list(cfg.get("pending_cleanup_dirs") or [])
            for d in dirs:
                s = str(d.resolve())
                if s not in pending:
                    pending.append(s)
            self.save_global_config({"pending_cleanup_dirs": pending})

        def _worker():
            for wait_s in (2.0, 5.0, 10.0):
                time.sleep(wait_s)
                self.cleanup_pending_dirs()
                if not self.load_global_config().get("pending_cleanup_dirs"):
                    break

        threading.Thread(target=_worker, daemon=True, name="organizy-cleanup").start()

    def load_global_config(self) -> Dict[str, Any]:
        with self._lock:
            defaults = self._default_global_config()
            if not self.config_path.exists():
                self._global_cache = None
                return defaults
            try:
                st = self.config_path.stat()
                if (
                    self._global_cache is not None
                    and self._global_cache[0] == st.st_mtime_ns
                    and self._global_cache[1] == st.st_size
                ):
                    return copy.deepcopy(self._global_cache[2])
                with self.config_path.open("r", encoding="utf-8") as fp:
                    raw = json.load(fp)
            except (OSError, json.JSONDecodeError):
                return defaults

            merged = {**defaults, **raw}
            merged["max_backups"] = max(1, int(merged.get("max_backups", 20)))
            merged["desktop_shortcut_created"] = bool(merged.get("desktop_shortcut_created", False))

            raw_accounts = merged.get("accounts")
            accounts: List[Dict[str, Any]] = []
            if isinstance(raw_accounts, list):
                for item in raw_accounts:
                    if isinstance(item, dict) and _SAFE_USER_ID_RE.match(str(item.get("user_id") or "")):
                        accounts.append(item)
            merged["accounts"] = accounts

            active_id = merged.get("active_user_id")
            if active_id and not any(a.get("user_id") == active_id for a in accounts):
                merged["active_user_id"] = accounts[0]["user_id"] if accounts else None

            self._global_cache = (st.st_mtime_ns, st.st_size, copy.deepcopy(merged))
            return merged

    def save_global_config(self, updates: Dict[str, Any]) -> Dict[str, Any]:
        with self._lock:
            current = (
                self.load_global_config() if self.config_path.exists() else self._default_global_config()
            )
            merged = {**current, **updates}
            if "database_dir" in merged:
                merged["database_dir"] = str(Path(str(merged["database_dir"]).strip()).expanduser())
            merged["max_backups"] = max(1, int(merged.get("max_backups", 20)))

            db_dir = Path(merged["database_dir"])
            db_dir.mkdir(parents=True, exist_ok=True)
            (db_dir / "usuarios").mkdir(parents=True, exist_ok=True)
            _atomic_write_json(self.config_path, merged)
            try:
                st = self.config_path.stat()
                self._global_cache = (st.st_mtime_ns, st.st_size, copy.deepcopy(merged))
            except OSError:
                self._global_cache = None
            return copy.deepcopy(merged)

    def change_database_dir(self, new_dir: str | Path) -> Dict[str, Any]:
        """Valida escrita no novo diretório e migra os dados de usuarios/ preservando tudo."""
        with self._lock:
            validated = validate_writable_directory(new_dir)
            old_dir = self.database_dir.resolve()
            if validated == old_dir:
                return self.load_global_config()

            old_users = old_dir / "usuarios"
            new_users = validated / "usuarios"
            new_users.mkdir(parents=True, exist_ok=True)

            if old_users.exists():
                _check_directory_xlsx_unlocked(old_users)
                for item in old_users.rglob("*"):
                    rel = item.relative_to(old_users)
                    dest = new_users / rel
                    if item.is_dir():
                        dest.mkdir(parents=True, exist_ok=True)
                    else:
                        dest.parent.mkdir(parents=True, exist_ok=True)
                        if not dest.exists() or item.stat().st_mtime > dest.stat().st_mtime:
                            shutil.copy2(item, dest)

            self._profile_cache.clear()
            return self.save_global_config({"database_dir": str(validated)})

    # ------------------------------------------------------------------
    # Contas Microsoft (Apenas contas conectadas neste aparelho + OneDrive exclusivo)
    # ------------------------------------------------------------------
    def list_accounts_public(self) -> List[Dict[str, Any]]:
        cfg = self.load_global_config()
        active_id = cfg.get("active_user_id")
        return [
            self._public_account(acc, is_active=(acc["user_id"] == active_id))
            for acc in cfg["accounts"]
        ]

    def get_account(self, user_id: Optional[str] = None) -> Optional[Dict[str, Any]]:
        cfg = self.load_global_config()
        uid = user_id or cfg.get("active_user_id")
        if not uid:
            return None
        return next((a for a in cfg["accounts"] if a["user_id"] == uid), None)

    def get_active_account(self) -> Optional[Dict[str, Any]]:
        return self.get_account(None)

    def get_user_dir(self, user_id: Optional[str] = None) -> Path:
        acc = self.get_account(user_id)
        if not acc:
            raise PermissionError("Nenhuma conta Microsoft conectada.")
        safe_uid = _validate_safe_user_id(acc["user_id"])
        users_base = (Path(self.load_global_config()["database_dir"]) / "usuarios").resolve()
        udir = (users_base / safe_uid).resolve()
        if not _is_subpath(udir, users_base) or udir == users_base:
            raise PermissionError("Caminho de diretório de usuário inválido.")
        udir.mkdir(parents=True, exist_ok=True)
        (udir / "planilhas").mkdir(parents=True, exist_ok=True)
        (udir / "backups").mkdir(parents=True, exist_ok=True)
        return udir

    def get_user_onedrive_dir(self, user_id: Optional[str] = None) -> Optional[Path]:
        acc = self.get_account(user_id)
        if not acc:
            return None
        od_dir = acc.get("onedrive_organizy_dir")
        if not od_dir:
            return None
        p = Path(od_dir)
        try:
            p.mkdir(parents=True, exist_ok=True)
            (p / "backups").mkdir(parents=True, exist_ok=True)
            return p
        except OSError:
            return None

    def _compute_onedrive_user_dir(self, email: str, onedrive_root: str) -> str:
        slug = sanitize_folder_slug(email, fallback="usuario")
        od_user_dir = Path(onedrive_root).resolve() / "Organizy" / slug
        od_user_dir.mkdir(parents=True, exist_ok=True)
        (od_user_dir / "backups").mkdir(parents=True, exist_ok=True)
        return str(od_user_dir)

    def connect_device_account(
        self,
        email: str,
        detected_accounts: Optional[List[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        """
        Conecta ou adiciona uma conta Microsoft SOMENTE se ela estiver efetivamente conectada
        ao OneDrive deste aparelho com sua própria pasta OneDrive exclusiva.
        """
        clean_email = str(email or "").strip().lower()
        if not clean_email or "@" not in clean_email:
            raise ValueError("Selecione uma conta Microsoft conectada neste aparelho.")

        device_accounts = (
            detected_accounts
            if detected_accounts is not None
            else detect_microsoft_accounts(force_refresh=True)["detected_accounts"]
        )
        matched = next(
            (a for a in device_accounts if str(a.get("email", "")).strip().lower() == clean_email),
            None,
        )
        if not matched:
            raise PermissionError(
                f"A conta '{email}' não está conectada ao OneDrive deste computador. "
                "Conecte essa conta no OneDrive do Windows primeiro para poder adicioná-la ao Organizy."
            )

        od_root_raw = str(matched.get("onedrive_root") or "").strip()
        if not od_root_raw or not Path(od_root_raw).exists():
            raise PermissionError(
                f"A pasta do OneDrive da conta '{email}' não foi encontrada neste aparelho."
            )
        resolved_od_root = str(Path(od_root_raw).resolve())

        with self._lock:
            cfg = self.load_global_config()
            for acc in cfg["accounts"]:
                if acc["email"].lower() != clean_email:
                    other_root = str(acc.get("onedrive_root") or "").strip()
                    if other_root and str(Path(other_root).resolve()).lower() == resolved_od_root.lower():
                        raise PermissionError(
                            "Esta pasta do OneDrive já pertence a outro usuário vinculado. "
                            "Cada conta Microsoft deve utilizar o seu próprio OneDrive."
                        )

            existing = next((a for a in cfg["accounts"] if a["email"].lower() == clean_email), None)
            display_name = str(matched.get("display_name") or "").strip() or clean_email.split("@")[0].title()
            od_organizy_dir = self._compute_onedrive_user_dir(clean_email, resolved_od_root)

            if existing:
                existing["display_name"] = display_name
                existing["onedrive_root"] = resolved_od_root
                existing["onedrive_organizy_dir"] = od_organizy_dir
                cfg["active_user_id"] = existing["user_id"]
                self.save_global_config(cfg)
                self._ensure_user_profile(existing["user_id"])
                return self._public_account(existing, is_active=True)

            user_id = f"usr_{sanitize_folder_slug(clean_email.split('@')[0], 'u')[:16]}_{uuid.uuid4().hex[:6]}"
            account = {
                "user_id": user_id,
                "email": clean_email,
                "display_name": display_name,
                "onedrive_root": resolved_od_root,
                "onedrive_organizy_dir": od_organizy_dir,
                "source": matched.get("source", "OneDrive"),
                "created_at": datetime.now().isoformat(timespec="seconds"),
            }
            accounts = list(cfg["accounts"]) + [account]
            self.save_global_config({"accounts": accounts, "active_user_id": user_id})
            self._ensure_user_profile(user_id)
            return self._public_account(account, is_active=True)

    def switch_account(self, user_id: str) -> Dict[str, Any]:
        with self._lock:
            cfg = self.load_global_config()
            target = next((a for a in cfg["accounts"] if a["user_id"] == user_id), None)
            if not target:
                raise LookupError("Conta selecionada não encontrada.")
            self.save_global_config({"active_user_id": target["user_id"]})
            self._ensure_user_profile(target["user_id"])
            return self._public_account(target, is_active=True)

    def remove_account(
        self,
        user_id: str,
        delete_data: bool = False,
        confirmation_text: str = "",
    ) -> Dict[str, Any]:
        """
        Remove uma conta do Organizy verificando bloqueios antes de apagar:
        - delete_data=False: apaga vínculo e arquivos locais do app, preservando dados e backups no OneDrive.
        - delete_data=True: exige 'confirmar', apaga vínculo, arquivos locais E pasta Organizy no OneDrive.
        - Caso exista outra conta vinculada ao remover a conta ativa, a outra conta passa automaticamente a ser a conta principal ativada.
        """
        with self._lock:
            cfg = self.load_global_config()
            target = next((a for a in cfg["accounts"] if a["user_id"] == user_id), None)
            if not target:
                raise LookupError("Conta não encontrada.")

            if delete_data:
                if str(confirmation_text or "").strip().lower() != "confirmar":
                    raise ValueError(
                        'Digite exatamente "confirmar" para remover a conta e apagar todos os dados vinculados.'
                    )

            safe_uid = _validate_safe_user_id(target["user_id"])
            users_base = (Path(cfg["database_dir"]) / "usuarios").resolve()
            local_user_dir = (users_base / safe_uid).resolve()
            if not _is_subpath(local_user_dir, users_base) or local_user_dir == users_base:
                raise PermissionError("Caminho local da conta inválido.")
            onedrive_dir_str = str(target.get("onedrive_organizy_dir") or "").strip()
            od_root_str = str(target.get("onedrive_root") or "").strip()
            od_path = Path(onedrive_dir_str).resolve() if onedrive_dir_str else None
            if od_path and od_root_str:
                expected_od_base = (Path(od_root_str).resolve() / "Organizy").resolve()
                if not _is_subpath(od_path, expected_od_base) or od_path == expected_od_base:
                    od_path = None

            # Verifica ANTES de desvincular se alguma planilha está aberta no Excel
            _check_directory_xlsx_unlocked(local_user_dir)
            if delete_data and od_path:
                _check_directory_xlsx_unlocked(od_path)

            # Tenta remover diretórios de forma resiliente; se apenas o OneDrive segurar handle momentâneo
            # (sem Excel rodando), agenda limpeza automática em segundo plano sem travar o usuário!
            deferred: List[Path] = []
            local_deleted = True
            if local_user_dir.exists():
                local_deleted = _rmtree_resilient(local_user_dir)
                if not local_deleted:
                    if is_excel_running():
                        raise FileLockedConflictError(
                            f"Não foi possível apagar a pasta local '{local_user_dir.name}' porque o Excel está aberto. "
                            "Clique em 'Fechar Excel e Tentar Novamente' para resolver automaticamente."
                        )
                    deferred.append(local_user_dir)

            onedrive_deleted = False
            if delete_data and od_path and od_path.exists():
                onedrive_deleted = _rmtree_resilient(od_path)
                if not onedrive_deleted:
                    if is_excel_running():
                        raise FileLockedConflictError(
                            f"Não foi possível apagar a pasta do OneDrive '{od_path.name}' porque o Excel está aberto. "
                            "Clique em 'Fechar Excel e Tentar Novamente' para resolver automaticamente."
                        )
                    deferred.append(od_path)

            self._profile_cache.pop(user_id, None)

            # Remove o vínculo no config.json e promove automaticamente outra conta vinculada se houver
            remaining = [a for a in cfg["accounts"] if a["user_id"] != user_id]
            old_active = cfg.get("active_user_id")
            if not remaining:
                new_active = None
            elif old_active and old_active != user_id and any(a["user_id"] == old_active for a in remaining):
                new_active = old_active
            else:
                new_active = remaining[0]["user_id"]

            self.save_global_config({"accounts": remaining, "active_user_id": new_active})

            new_active_account = None
            if new_active:
                self._ensure_user_profile(new_active)
                promoted_raw = next((a for a in remaining if a["user_id"] == new_active), None)
                if promoted_raw:
                    new_active_account = self._public_account(promoted_raw, is_active=True)

            switched_active = bool(new_active and new_active != old_active)

        if deferred:
            self._schedule_background_cleanup(deferred)

        return {
            "removed_user_id": user_id,
            "removed_email": target["email"],
            "delete_data": bool(delete_data),
            "local_deleted": local_deleted,
            "onedrive_deleted": onedrive_deleted,
            "onedrive_preserved": not bool(delete_data),
            "onedrive_organizy_dir": onedrive_dir_str,
            "deferred_cleanup": len(deferred) > 0,
            "active_user_id": new_active,
            "switched_active": switched_active,
            "new_active_account": new_active_account,
            "remaining_count": len(remaining),
        }

    def validate_file_belongs_to_active_user(
        self,
        file_path: Path,
        detected_accounts: Optional[List[Dict[str, Any]]] = None,
    ) -> None:
        """Impede que uma conta utilize uma planilha localizada no OneDrive de outro usuário."""
        active = self.get_active_account()
        if not active:
            raise PermissionError("Nenhuma conta conectada.")

        active_email = active["email"].lower()
        active_od_root = Path(active["onedrive_root"]).resolve() if active.get("onedrive_root") else None
        resolved_file = file_path.resolve()

        cfg = self.load_global_config()
        other_roots: List[tuple[str, Path]] = []
        for acc in cfg["accounts"]:
            if acc["email"].lower() != active_email and acc.get("onedrive_root"):
                other_roots.append((acc["email"], Path(acc["onedrive_root"]).resolve()))

        device_accounts = (
            detected_accounts
            if detected_accounts is not None
            else detect_microsoft_accounts(force_refresh=True)["detected_accounts"]
        )
        for dacc in device_accounts:
            demail = str(dacc.get("email", "")).strip().lower()
            droot = str(dacc.get("onedrive_root") or "").strip()
            if demail and demail != active_email and droot:
                other_roots.append((demail, Path(droot).resolve()))

        for other_email, other_root in other_roots:
            if active_od_root and other_root == active_od_root:
                continue
            if _is_subpath(resolved_file, other_root):
                raise PermissionError(
                    f"Esta planilha está localizada no OneDrive de outro usuário ({other_email}). "
                    "Cada conta só pode utilizar planilhas do seu próprio OneDrive."
                )

    def sign_out_active(self) -> None:
        self.save_global_config({"active_user_id": None})

    def _public_account(self, acc: Dict[str, Any], is_active: bool = False) -> Dict[str, Any]:
        return {
            "user_id": acc["user_id"],
            "email": acc["email"],
            "display_name": acc["display_name"],
            "onedrive_root": acc.get("onedrive_root"),
            "onedrive_organizy_dir": acc.get("onedrive_organizy_dir"),
            "source": acc.get("source", "OneDrive"),
            "is_active": is_active,
            "created_at": acc.get("created_at"),
        }

    # ------------------------------------------------------------------
    # Perfil Isolado do Usuário
    # ------------------------------------------------------------------
    def _profile_path(self, user_id: Optional[str] = None) -> Path:
        return self.get_user_dir(user_id) / "profile.json"

    def _default_user_profile(self, user_id: str) -> Dict[str, Any]:
        return {
            "user_id": user_id,
            "active_sheet_id": None,
            "banks": list(DEFAULT_BANKS),
            "card_closing_days": {b: None for b in DEFAULT_BANKS},
            "sheets": [],
        }

    def _normalize_user_profile(self, user_id: str, raw: Dict[str, Any]) -> Dict[str, Any]:
        base = self._default_user_profile(user_id)
        merged = {**base, **raw}
        merged["user_id"] = user_id

        raw_banks = (
            raw.get("banks")
            if isinstance(raw, dict) and "banks" in raw and isinstance(raw.get("banks"), list)
            else list(DEFAULT_BANKS)
        )
        banks: List[str] = []
        seen = set()
        for b in raw_banks:
            clean = str(b).strip()
            if clean and clean.lower() not in _RESERVED_BANK_NAMES and clean.lower() not in seen:
                seen.add(clean.lower())
                banks.append(clean)
        merged["banks"] = banks

        raw_closing = merged.get("card_closing_days") or {}
        closing_lookup = {str(k).strip().lower(): v for k, v in raw_closing.items()}
        normalized_closing: Dict[str, Optional[int]] = {}
        for bank in banks:
            try:
                normalized_closing[bank] = _validate_closing_day(closing_lookup.get(bank.lower()))
            except ValueError:
                normalized_closing[bank] = None
        merged["card_closing_days"] = normalized_closing

        sheets: List[Dict[str, Any]] = []
        now = datetime.now()
        for s in merged.get("sheets", []):
            if not isinstance(s, dict) or not s.get("sheet_id"):
                continue
            sy = int(s.get("start_year", now.year))
            sm = max(1, min(12, int(s.get("start_month", now.month))))
            raw_years = s.get("years") or [sy]
            years = sorted({int(y) for y in raw_years if 1900 <= int(y) <= 2200}) or [sy]
            if sy not in years:
                years = sorted(set(years) | {sy})
            try:
                safe_name = validate_sheet_name(str(s.get("name") or "Planilha"))
            except ValueError:
                continue
            safe_filename = _sanitize_xlsx_basename(s.get("filename"), fallback_name=safe_name)
            sheets.append(
                {
                    "sheet_id": str(s["sheet_id"]),
                    "name": safe_name,
                    "filename": safe_filename,
                    "start_year": sy,
                    "start_month": sm,
                    "years": years,
                    "created_at": s.get("created_at") or datetime.now().isoformat(timespec="seconds"),
                }
            )
        merged["sheets"] = sheets

        active_sheet_id = merged.get("active_sheet_id")
        if active_sheet_id and not any(s["sheet_id"] == active_sheet_id for s in sheets):
            merged["active_sheet_id"] = sheets[0]["sheet_id"] if sheets else None
        elif not active_sheet_id and sheets:
            merged["active_sheet_id"] = sheets[0]["sheet_id"]
        return merged

    def _ensure_user_profile(self, user_id: str) -> Dict[str, Any]:
        with self._lock:
            p_path = self._profile_path(user_id)
            if not p_path.exists():
                prof = self._default_user_profile(user_id)
                _atomic_write_json(p_path, prof)
                try:
                    st = p_path.stat()
                    self._profile_cache[user_id] = (st.st_mtime_ns, st.st_size, copy.deepcopy(prof))
                except OSError:
                    self._profile_cache.pop(user_id, None)
                return copy.deepcopy(prof)
            return self.load_user_profile(user_id)

    def load_user_profile(self, user_id: Optional[str] = None) -> Dict[str, Any]:
        with self._lock:
            acc = self.get_account(user_id)
            if not acc:
                raise PermissionError("Nenhuma conta conectada.")
            uid = acc["user_id"]
            p_path = self._profile_path(uid)
            if not p_path.exists():
                return self._ensure_user_profile(uid)
            try:
                st = p_path.stat()
                cached = self._profile_cache.get(uid)
                if cached and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
                    return copy.deepcopy(cached[2])
                with p_path.open("r", encoding="utf-8") as fp:
                    raw = json.load(fp)
            except (OSError, json.JSONDecodeError):
                raw = {}
                st = None
            normalized = self._normalize_user_profile(uid, raw)
            if st is not None:
                self._profile_cache[uid] = (st.st_mtime_ns, st.st_size, copy.deepcopy(normalized))
            return copy.deepcopy(normalized)

    def save_user_profile(self, updates: Dict[str, Any], user_id: Optional[str] = None) -> Dict[str, Any]:
        with self._lock:
            acc = self.get_account(user_id)
            if not acc:
                raise PermissionError("Nenhuma conta conectada.")
            uid = acc["user_id"]
            current = self.load_user_profile(uid)
            merged = self._normalize_user_profile(uid, {**current, **updates})
            p_path = self._profile_path(uid)
            _atomic_write_json(p_path, merged)
            try:
                st = p_path.stat()
                self._profile_cache[uid] = (st.st_mtime_ns, st.st_size, copy.deepcopy(merged))
            except OSError:
                self._profile_cache.pop(uid, None)
            return copy.deepcopy(merged)

    # ------------------------------------------------------------------
    # Planilhas do Usuário Ativo
    # ------------------------------------------------------------------
    def get_active_sheet(self, user_id: Optional[str] = None) -> Optional[Dict[str, Any]]:
        prof = self.load_user_profile(user_id)
        sid = prof.get("active_sheet_id")
        if not sid:
            return None
        return next((s for s in prof["sheets"] if s["sheet_id"] == sid), None)

    def get_sheet_local_path(self, sheet: Dict[str, Any], user_id: Optional[str] = None) -> Path:
        sheets_dir = (self.get_user_dir(user_id) / "planilhas").resolve()
        safe_fname = _sanitize_xlsx_basename(sheet.get("filename"), fallback_name=str(sheet.get("name") or "Planilha"))
        target = (sheets_dir / safe_fname).resolve()
        if target.parent != sheets_dir:
            raise PermissionError("Nome de arquivo de planilha inválido.")
        return target

    def get_sheet_onedrive_path(self, sheet: Dict[str, Any], user_id: Optional[str] = None) -> Optional[Path]:
        od = self.get_user_onedrive_dir(user_id)
        if not od:
            return None
        od_resolved = od.resolve()
        safe_fname = _sanitize_xlsx_basename(sheet.get("filename"), fallback_name=str(sheet.get("name") or "Planilha"))
        target = (od_resolved / safe_fname).resolve()
        if target.parent != od_resolved:
            raise PermissionError("Caminho de planilha no OneDrive inválido.")
        return target

    def register_sheet(
        self,
        name: str,
        start_year: int,
        start_month: int,
        years: Optional[List[int]] = None,
        activate: bool = True,
        user_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        clean_name = validate_sheet_name(name)
        sy = int(start_year)
        sm = int(start_month)
        if sy < 1990 or sy > 2150:
            raise ValueError("Informe um ano válido entre 1990 e 2150.")
        if sm < 1 or sm > 12:
            raise ValueError("Informe um mês válido entre 1 e 12.")

        prof = self.load_user_profile(user_id)
        if any(s["name"].lower() == clean_name.lower() for s in prof["sheets"]):
            raise ValueError(f"Você já possui uma planilha chamada '{clean_name}'. Escolha outro nome.")

        year_list = sorted(set(years or [sy]) | {sy})
        sheet = {
            "sheet_id": f"sht_{uuid.uuid4().hex[:10]}",
            "name": clean_name,
            "filename": f"{clean_name}.xlsx",
            "start_year": sy,
            "start_month": sm,
            "years": year_list,
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
        sheets = list(prof["sheets"]) + [sheet]
        updates: Dict[str, Any] = {"sheets": sheets}
        if activate or not prof.get("active_sheet_id"):
            updates["active_sheet_id"] = sheet["sheet_id"]
        self.save_user_profile(updates, user_id=user_id)
        return sheet

    def select_sheet(self, sheet_id: str, user_id: Optional[str] = None) -> Dict[str, Any]:
        with self._lock:
            prof = self.load_user_profile(user_id)
            match = next((s for s in prof["sheets"] if s["sheet_id"] == sheet_id), None)
            if not match:
                raise LookupError("Planilha não encontrada na sua conta.")
            self.save_user_profile({"active_sheet_id": match["sheet_id"]}, user_id=user_id)
            return match

    def unregister_sheet(
        self,
        sheet_id: str,
        user_id: Optional[str] = None,
    ) -> Tuple[Dict[str, Any], Optional[Dict[str, Any]]]:
        """Remove o registro de uma planilha do perfil (exigindo ao menos 1 restante) e ativa outra se necessário."""
        with self._lock:
            prof = self.load_user_profile(user_id)
            sheets = list(prof["sheets"])
            target = next((s for s in sheets if s["sheet_id"] == sheet_id), None)
            if not target:
                raise LookupError("Planilha não encontrada na sua conta.")
            if len(sheets) <= 1:
                raise ValueError("Sua conta precisa manter pelo menos 1 planilha ativa.")

            remaining = [s for s in sheets if s["sheet_id"] != sheet_id]
            active_sid = prof.get("active_sheet_id")
            if active_sid == sheet_id or not any(s["sheet_id"] == active_sid for s in remaining):
                active_sid = remaining[0]["sheet_id"]
            self.save_user_profile(
                {"sheets": remaining, "active_sheet_id": active_sid},
                user_id=user_id,
            )
            new_active_sheet = next((s for s in remaining if s["sheet_id"] == active_sid), None)
            return target, new_active_sheet

    def update_active_sheet_meta(self, updates: Dict[str, Any], user_id: Optional[str] = None) -> Dict[str, Any]:
        with self._lock:
            prof = self.load_user_profile(user_id)
            sid = prof.get("active_sheet_id")
            if not sid:
                raise LookupError("Nenhuma planilha ativa selecionada.")
            new_sheets = []
            updated_sheet = None
            for s in prof["sheets"]:
                if s["sheet_id"] == sid:
                    s = {**s, **updates}
                    updated_sheet = s
                new_sheets.append(s)
            self.save_user_profile({"sheets": new_sheets}, user_id=user_id)
            return self.get_active_sheet(user_id) or updated_sheet  # type: ignore[return-value]

    # ------------------------------------------------------------------
    # Cartões & Fechamentos por Usuário
    # ------------------------------------------------------------------
    @staticmethod
    def _validate_bank_name(bank_name: Any) -> str:
        clean = str(bank_name or "").strip()
        if not clean or clean.lower() in _RESERVED_BANK_NAMES:
            raise ValueError("Informe um nome válido para o banco ou cartão (não use 'N/A' ou 'Físico').")
        if len(clean) > BANK_NAME_MAX_LEN:
            raise ValueError(f"O nome do cartão deve ter no máximo {BANK_NAME_MAX_LEN} caracteres.")
        return clean

    def add_bank(self, bank_name: str, closing_day: Any = None) -> Dict[str, Any]:
        clean = self._validate_bank_name(bank_name)
        validated_day = _validate_closing_day(closing_day)

        with self._lock:
            prof = self.load_user_profile()
            banks = list(prof["banks"])
            closing_map = dict(prof["card_closing_days"])

            existing = next((b for b in banks if b.lower() == clean.lower()), None)
            target_name = existing or clean
            if not existing:
                banks.append(clean)
            if validated_day is not None or target_name not in closing_map:
                closing_map[target_name] = validated_day

            saved = self.save_user_profile({"banks": banks, "card_closing_days": closing_map})
            return {
                "bank": target_name,
                "banks": saved["banks"],
                "card_closing_days": saved["card_closing_days"],
            }

    def set_card_closing_day(self, bank_name: str, closing_day: Any) -> Dict[str, Any]:
        clean = str(bank_name or "").strip()
        validated_day = _validate_closing_day(closing_day)
        with self._lock:
            prof = self.load_user_profile()
            match = next((b for b in prof["banks"] if b.lower() == clean.lower()), None)
            if not match:
                raise LookupError(f"Cartão '{bank_name}' não encontrado.")
            closing_map = dict(prof["card_closing_days"])
            closing_map[match] = validated_day
            saved = self.save_user_profile({"card_closing_days": closing_map})
            return {
                "bank": match,
                "closing_day": saved["card_closing_days"].get(match),
                "banks": saved["banks"],
                "card_closing_days": saved["card_closing_days"],
            }

    def preview_bank_update(
        self,
        old_name: str,
        new_name: Any = None,
        closing_day: Any = None,
        update_closing_day: bool = True,
    ) -> Dict[str, Any]:
        """Valida sem gravar a edição de um cartão, garantindo atomicidade antes de atualizar planilhas."""
        clean_old = str(old_name or "").strip()
        if not clean_old:
            raise ValueError("Cartão de origem inválido.")

        with self._lock:
            prof = self.load_user_profile()
            banks = list(prof["banks"])
            closing_map = dict(prof["card_closing_days"])

            match_idx = next((idx for idx, b in enumerate(banks) if b.lower() == clean_old.lower()), None)
            if match_idx is None:
                raise LookupError(f"Cartão '{old_name}' não encontrado.")

            current_name = banks[match_idx]
            target_name = current_name if new_name is None else self._validate_bank_name(new_name)

            conflict = next(
                (b for idx, b in enumerate(banks) if idx != match_idx and b.lower() == target_name.lower()),
                None,
            )
            if conflict:
                raise ValueError(f"Já existe um cartão cadastrado com o nome '{conflict}'.")

            current_day = closing_map.get(current_name)
            validated_day = _validate_closing_day(closing_day) if update_closing_day else current_day
            return {
                "old_name": current_name,
                "new_name": target_name,
                "renamed": current_name != target_name,
                "closing_day": validated_day,
            }

    def update_bank(
        self,
        old_name: str,
        new_name: Any = None,
        closing_day: Any = None,
        update_closing_day: bool = True,
    ) -> Dict[str, Any]:
        """Edita nome e/ou dia de fechamento de um cartão cadastrado, preservando sua ordem."""
        clean_old = str(old_name or "").strip()
        if not clean_old:
            raise ValueError("Cartão de origem inválido.")

        with self._lock:
            prof = self.load_user_profile()
            banks = list(prof["banks"])
            closing_map = dict(prof["card_closing_days"])

            match_idx = next((idx for idx, b in enumerate(banks) if b.lower() == clean_old.lower()), None)
            if match_idx is None:
                raise LookupError(f"Cartão '{old_name}' não encontrado.")

            current_name = banks[match_idx]
            target_name = current_name if new_name is None else self._validate_bank_name(new_name)

            # Evita colisão com outro cartão já cadastrado (permite mudar apenas maiúsculas/minúsculas do mesmo)
            conflict = next(
                (b for idx, b in enumerate(banks) if idx != match_idx and b.lower() == target_name.lower()),
                None,
            )
            if conflict:
                raise ValueError(f"Já existe um cartão cadastrado com o nome '{conflict}'.")

            current_day = closing_map.get(current_name)
            validated_day = _validate_closing_day(closing_day) if update_closing_day else current_day

            banks[match_idx] = target_name
            closing_map.pop(current_name, None)
            closing_map[target_name] = validated_day

            saved = self.save_user_profile({"banks": banks, "card_closing_days": closing_map})
            return {
                "old_name": current_name,
                "bank": target_name,
                "renamed": current_name != target_name,
                "closing_day": saved["card_closing_days"].get(target_name),
                "banks": saved["banks"],
                "card_closing_days": saved["card_closing_days"],
            }

    def delete_bank(self, bank_name: str) -> Dict[str, Any]:
        """Exclui um cartão cadastrado (permite ficar até com zero cartões cadastrados)."""
        clean = str(bank_name or "").strip()
        if not clean:
            raise ValueError("Informe o cartão a ser excluído.")

        with self._lock:
            prof = self.load_user_profile()
            banks = list(prof["banks"])
            closing_map = dict(prof["card_closing_days"])

            match = next((b for b in banks if b.lower() == clean.lower()), None)
            if not match:
                raise LookupError(f"Cartão '{bank_name}' não encontrado.")

            new_banks = [b for b in banks if b != match]
            closing_map.pop(match, None)

            saved = self.save_user_profile({"banks": new_banks, "card_closing_days": closing_map})
            return {
                "deleted_bank": match,
                "banks": saved["banks"],
                "card_closing_days": saved["card_closing_days"],
            }

    @property
    def database_dir(self) -> Path:
        return Path(self.load_global_config()["database_dir"])

    @property
    def max_backups(self) -> int:
        return int(self.load_global_config().get("max_backups", 20))

    @property
    def excel_path(self) -> Path:
        sheet = self.get_active_sheet()
        if not sheet:
            raise LookupError("Nenhuma planilha ativa para esta conta.")
        return self.get_sheet_local_path(sheet)

    @property
    def backups_dir(self) -> Path:
        return self.get_user_dir() / "backups"
