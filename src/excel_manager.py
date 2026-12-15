"""Camada de persistência Excel otimizada do Organizy (openpyxl puro, cache mtime, backups + OneDrive async)."""

from __future__ import annotations

import calendar
import io
import os
import re
import shutil
import threading
import time
import zipfile
from concurrent.futures import Future, ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .config_manager import ConfigManager, SHEET_NAME_MAX_LEN, validate_sheet_name
from .constants import (
    BASE_COLUMNS,
    BASE_SHEET,
    CALENDAR_COLUMNS,
    CALENDAR_SHEET,
    CATEGORIES_SHEET,
    CATEGORY_COLUMNS,
    DEFAULT_CATEGORIES,
    FALLBACK_PALETTE,
    MONTH_ABBR_PT,
    MONTH_NAMES_PT,
    PHYSICAL_ACCOUNT_LABEL,
    RECURRING_COLUMNS,
    RECURRING_SHEET,
    SUMMARY_COLUMNS,
    SUMMARY_SHEET,
    TRANSFER_COLUMNS,
    TRANSFERS_SHEET,
    WEEKDAY_NAMES_PT,
    format_month_sheet_name,
)
from .finance_engine import (
    add_months,
    build_transactions_from_payload,
    compute_rollover_series,
    normalize_recurring_payload,
    normalize_transaction_payload,
    normalize_transfer_payload,
    parse_date,
    parse_installment_numbers,
)


class ExcelLockedError(RuntimeError):
    """Lançada quando a planilha Excel está bloqueada/aberta no Microsoft Excel."""


# Estilos executivos reutilizáveis (alocados uma única vez)
_HEADER_FILL = PatternFill("solid", fgColor="0F172A")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TITLE_FILL = PatternFill("solid", fgColor="0F172A")
_TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
_KPI_LABEL_FILL = PatternFill("solid", fgColor="E2E8F0")
_KPI_LABEL_FONT = Font(name="Calibri", size=10, bold=True, color="334155")
_KPI_VALUE_FONT = Font(name="Calibri", size=12, bold=True, color="0F172A")
_INCOME_FILL = PatternFill("solid", fgColor="ECFDF5")
_INCOME_FONT = Font(name="Calibri", size=10, bold=True, color="047857")
_EXPENSE_FILL = PatternFill("solid", fgColor="FEF2F2")
_EXPENSE_FONT = Font(name="Calibri", size=10, bold=True, color="B91C1C")
_POSITIVE_FONT = Font(name="Calibri", size=12, bold=True, color="047857")
_NEGATIVE_FONT = Font(name="Calibri", size=12, bold=True, color="B91C1C")
_DATA_FONT = Font(name="Calibri", size=10, color="0F172A")
_TOTAL_FILL = PatternFill("solid", fgColor="F1F5F9")
_TOTAL_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
_THIN_SIDE = Side(style="thin", color="CBD5E1")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")

_CURRENCY_FMT = 'R$ #,##0.00;[Red]-R$ #,##0.00;"R$ "0.00'
_PERCENT_FMT = "0.00%"
_DATE_FMT = "dd/mm/yyyy"

# Larguras fixas otimizadas para abas estruturais (evita varrer milhares de células)
_BASE_COL_WIDTHS = [8, 18, 14, 8, 10, 14, 12, 22, 34, 18, 16, 10, 16, 16]
_CAT_COL_WIDTHS = [14, 24, 12, 12, 10]
_CAL_COL_WIDTHS = [14, 8, 10, 14, 11, 12, 15, 11, 8, 16, 15]
_SUM_COL_WIDTHS = [8, 10, 14, 26, 18, 18, 20, 24, 16]
_TRANSFER_COL_WIDTHS = [8, 14, 18, 18, 16, 36]
_RECURRING_COL_WIDTHS = [10, 12, 26, 32, 22, 16, 16, 16, 14, 12, 16, 10]
_MIRROR_COL_WIDTHS = [14, 13, 22, 34, 19, 16, 11, 16, 17, 9, 18]


def _is_empty_val(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, str) and not val.strip():
        return True
    return False


def _sanitize_imported_sheet_name(raw_stem: str, existing_names: List[str]) -> str:
    cleaned = re.sub(r"[^A-Za-zÀ-ÖØ-öø-ÿ0-9 _-]+", " ", str(raw_stem or ""))
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if not cleaned:
        cleaned = "Planilha Importada"
    base = cleaned[:SHEET_NAME_MAX_LEN].strip()
    existing_lower = {n.lower() for n in existing_names}
    if base.lower() not in existing_lower:
        return validate_sheet_name(base)
    for idx in range(2, 100):
        suffix = f" {idx}"
        cand = (base[: SHEET_NAME_MAX_LEN - len(suffix)].strip() + suffix).strip()
        if cand.lower() not in existing_lower:
            return validate_sheet_name(cand)
    return validate_sheet_name(f"Planilha {datetime.now().strftime('%H%M%S')}")


_FORMULA_PREFIXES = ("=", "+", "-", "@", "|", "\t", "\r", "\n")
_HEX_COLOR_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
_MAX_XLSX_FILE_BYTES = 50 * 1024 * 1024  # 50 MB comprimido
_MAX_XLSX_UNCOMPRESSED_BYTES = 200 * 1024 * 1024  # 200 MB descomprimido (anti-Zip Bomb)
_MAX_XLSX_ZIP_ENTRIES = 2500
_MAX_EXCEL_CELL_CHARS = 32000
_MAX_AUTO_IMPORTED_BANKS = 30
_CALENDAR_ROWS_CACHE: Dict[Tuple[int, int], List[list]] = {}


def _sanitize_hex_color(raw_color: Any, fallback_idx: int = 0) -> str:
    text = str(raw_color or "").strip()
    if _HEX_COLOR_RE.match(text):
        return text.upper()
    return FALLBACK_PALETTE[fallback_idx % len(FALLBACK_PALETTE)]


def _validate_xlsx_zip_safety(path: Path) -> None:
    """Valida integridade ZIP e bloqueia arquivos .xlsx com Zip Bomb, Path Traversal ou XML Bomb/XXE."""
    try:
        fsize = path.stat().st_size
    except OSError as exc:
        raise ValueError(f"Não foi possível acessar o arquivo Excel: {exc}") from exc
    if fsize <= 0:
        raise ValueError("O arquivo Excel selecionado está vazio.")
    if fsize > _MAX_XLSX_FILE_BYTES:
        raise ValueError("O arquivo Excel excede o limite de segurança de 50 MB.")

    try:
        with zipfile.ZipFile(path, "r") as zf:
            infos = zf.infolist()
            if len(infos) > _MAX_XLSX_ZIP_ENTRIES:
                raise ValueError("Estrutura interna do arquivo Excel excede o limite permitido.")
            total_uncompressed = 0
            for info in infos:
                fname = info.filename.replace("\\", "/")
                if ".." in fname.split("/") or fname.startswith("/"):
                    raise ValueError("Estrutura interna do arquivo Excel contém caminho inválido.")
                total_uncompressed += max(0, info.file_size)
                if total_uncompressed > _MAX_XLSX_UNCOMPRESSED_BYTES:
                    raise ValueError("O arquivo Excel descompactado excede o limite de segurança (possível arquivo malformado).")

                # Bloqueia ataques XML Billion Laughs / XXE inspecionando entradas XML em streaming
                low_name = fname.lower()
                if low_name.endswith(".xml") or low_name.endswith(".rels"):
                    tail = b""
                    with zf.open(info, "r") as entry_fp:
                        while True:
                            chunk = entry_fp.read(65536)
                            if not chunk:
                                break
                            window = (tail + chunk).lower()
                            if b"<!doctype" in window or b"<!entity" in window:
                                raise ValueError(
                                    "O arquivo Excel contém declarações XML externas/entidades proibidas por segurança."
                                )
                            tail = chunk[-32:]
    except zipfile.BadZipFile as exc:
        raise ValueError("O arquivo selecionado não é uma planilha Excel (.xlsx) válida.") from exc


def _assign_safe_text(cell, value: Any) -> None:
    """Grava texto limitando tamanho seguro de célula Excel e bloqueando Formula/DDE Injection."""
    text = "" if value is None else str(value)
    if len(text) > _MAX_EXCEL_CELL_CHARS:
        text = text[:_MAX_EXCEL_CELL_CHARS]
    cell.value = text
    cell.data_type = "s"
    if text.startswith(_FORMULA_PREFIXES) or text.lstrip().startswith(_FORMULA_PREFIXES):
        cell.quotePrefix = True


def _apply_fixed_widths(ws, widths: List[int]) -> None:
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


class ExcelDatabaseManager:
    """Gerencia planilhas isoladas por usuário com cache mtime, openpyxl puro e sync OneDrive assíncrono."""

    def __init__(self, config_manager: ConfigManager) -> None:
        self.config_manager = config_manager
        self._lock = threading.RLock()
        self._sync_executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="organizy-od-sync")
        self._pending_futures: List[Future] = []
        self._tx_cache: Dict[str, Tuple[int, int, List[Dict[str, Any]]]] = {}
        self._cat_cache: Dict[str, Tuple[int, int, List[Dict[str, Any]]]] = {}
        self._transfer_cache: Dict[str, Tuple[int, int, List[Dict[str, Any]]]] = {}
        self._recurring_cache: Dict[str, Tuple[int, int, List[Dict[str, Any]]]] = {}
        self._cleanup_orphan_temps()

    def invalidate_cache(self, path: Optional[Path] = None) -> None:
        with self._lock:
            if path is None:
                self._tx_cache.clear()
                self._cat_cache.clear()
                self._transfer_cache.clear()
                self._recurring_cache.clear()
            else:
                key = str(path.resolve())
                self._tx_cache.pop(key, None)
                self._cat_cache.pop(key, None)
                self._transfer_cache.pop(key, None)
                self._recurring_cache.pop(key, None)

    def wait_pending_writes(self) -> None:
        """Aguarda a conclusão segura de escritas locais e cópias pendentes para o OneDrive."""
        with self._lock:
            pending = list(self._pending_futures)
            self._pending_futures.clear()
        for fut in pending:
            try:
                fut.result(timeout=10.0)
            except Exception:
                pass

    def close(self) -> None:
        """Finaliza gravações pendentes e encerra o pool de sincronização OneDrive com segurança."""
        self.wait_pending_writes()
        try:
            self._sync_executor.shutdown(wait=True)
        except Exception:
            pass

    def _cleanup_orphan_temps(self) -> None:
        users_dir = self.config_manager.database_dir / "usuarios"
        if not users_dir.exists():
            return
        for orphan in users_dir.rglob(".*_tmp_*.xlsx"):
            try:
                orphan.unlink()
            except OSError:
                pass

    def _require_active_sheet(self) -> Dict[str, Any]:
        sheet = self.config_manager.get_active_sheet()
        if not sheet:
            raise LookupError("Nenhuma planilha selecionada. Crie ou selecione uma planilha primeiro.")
        return sheet

    @property
    def excel_path(self) -> Path:
        return self.config_manager.excel_path

    @property
    def backups_dir(self) -> Path:
        return self.config_manager.backups_dir

    # ------------------------------------------------------------------
    # Criação, Descoberta OneDrive e Sincronização de Planilhas do Usuário
    # ------------------------------------------------------------------
    def create_user_sheet(
        self,
        name: str,
        start_year: int,
        start_month: int,
    ) -> Dict[str, Any]:
        with self._lock:
            sheet = self.config_manager.register_sheet(
                name=name,
                start_year=start_year,
                start_month=start_month,
                years=[int(start_year)],
                activate=True,
            )
            cats = self._default_categories_records()
            onedrive_synced = self._write_complete_workbook(
                transactions=[],
                categories=cats,
                sheet=sheet,
                create_backup=False,
                sync_onedrive_immediately=True,
            )
            return {
                "sheet": sheet,
                "local_path": str(self.config_manager.get_sheet_local_path(sheet)),
                "onedrive_path": str(self.config_manager.get_sheet_onedrive_path(sheet) or ""),
                "onedrive_synced": onedrive_synced,
            }

    def discover_onedrive_sheets_for_active_user(self) -> List[Dict[str, Any]]:
        """
        Descobre planilhas .xlsx já salvas em <OneDrive>\\Organizy\\<usuario>\\
        (ideal ao reconectar conta ou abrir em outro computador) e restaura automaticamente.
        """
        with self._lock:
            od_dir = self.config_manager.get_user_onedrive_dir()
            if not od_dir or not od_dir.exists():
                return []

            prof = self.config_manager.load_user_profile()
            existing_filenames = {s["filename"].lower() for s in prof["sheets"]}
            imported: List[Dict[str, Any]] = []

            for od_file in sorted(od_dir.glob("*.xlsx")):
                if od_file.name.startswith(".") or od_file.name.lower() in existing_filenames:
                    continue
                try:
                    res = self.sync_external_workbook(
                        od_file,
                        activate=len(prof["sheets"]) == 0 and len(imported) == 0,
                        skip_owner_check=True,
                    )
                    imported.append(res["sheet"])
                    existing_filenames.add(res["sheet"]["filename"].lower())
                except Exception:
                    continue

            # Restaura também backups existentes na pasta backups do OneDrive, se houver
            od_backups = od_dir / "backups"
            if od_backups.exists():
                local_bdir = self.backups_dir
                local_bdir.mkdir(parents=True, exist_ok=True)
                for bfile in od_backups.glob("*.xlsx"):
                    dest = local_bdir / bfile.name
                    if not dest.exists():
                        try:
                            shutil.copy2(bfile, dest)
                        except OSError:
                            pass
            return imported

    def ensure_active_workbook_exists(self) -> Path:
        with self._lock:
            sheet = self._require_active_sheet()
            path = self.config_manager.get_sheet_local_path(sheet)
            path.parent.mkdir(parents=True, exist_ok=True)
            self.backups_dir.mkdir(parents=True, exist_ok=True)
            if not path.exists():
                od_path = self.config_manager.get_sheet_onedrive_path(sheet)
                if od_path and od_path.exists():
                    shutil.copy2(od_path, path)
                    self.invalidate_cache(path)
                else:
                    cats = self._default_categories_records()
                    self._write_complete_workbook([], cats, sheet=sheet, create_backup=False)
                    return path

            cats = self._read_categories_cached(path)
            updated_cats, changed = self._ensure_mesada_category(cats)
            if changed:
                try:
                    txs = self._read_transactions_cached(path)
                    self._write_complete_workbook(txs, updated_cats, sheet=sheet, create_backup=True)
                except ExcelLockedError:
                    pass
            return path

    def sync_external_workbook(
        self,
        file_path: str | Path,
        custom_name: Optional[str] = None,
        activate: bool = True,
        skip_owner_check: bool = False,
        detected_accounts: Optional[List[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        """
        Importa e sincroniza uma planilha .xlsx existente para a conta ativa.
        Bloqueia arquivos que pertençam ao OneDrive de outro usuário.
        """
        source = Path(str(file_path or "").strip()).expanduser()
        if not source.exists() or not source.is_file():
            raise ValueError("Arquivo Excel selecionado não encontrado.")
        if source.suffix.lower() != ".xlsx":
            raise ValueError("Selecione um arquivo Excel válido com extensão .xlsx.")

        if not skip_owner_check:
            self.config_manager.validate_file_belongs_to_active_user(
                source, detected_accounts=detected_accounts
            )

        with self._lock:
            self._check_not_locked(source)
            _validate_xlsx_zip_safety(source)
            try:
                wb_check = openpyxl.load_workbook(source, read_only=True, data_only=True)
                try:
                    sheet_names = list(wb_check.sheetnames)
                    if BASE_SHEET not in sheet_names:
                        raise ValueError(f"A planilha selecionada não possui a aba obrigatória '{BASE_SHEET}'.")
                    ws_base = wb_check[BASE_SHEET]
                    header_row = next(ws_base.iter_rows(min_row=1, max_row=1, values_only=True), ())
                    headers = {str(h).strip() for h in header_row if h is not None}
                finally:
                    wb_check.close()
            except ValueError:
                raise
            except Exception as exc:
                raise ValueError(f"Não foi possível abrir o arquivo Excel selecionado: {exc}") from exc

            required_cols = {"Data", "Tipo", "Categoria", "Descricao", "Valor"}
            missing = required_cols - headers
            if missing:
                raise ValueError(
                    "A aba 'Base_Dados' está incompleta. Colunas ausentes: "
                    + ", ".join(sorted(missing))
                )

            txs = self._read_transactions_from_path(source)
            cats = (
                self._read_categories_from_path(source)
                if CATEGORIES_SHEET in sheet_names
                else self._default_categories_records()
            )
            transfers = (
                self._read_transfers_from_path(source)
                if TRANSFERS_SHEET in sheet_names
                else []
            )
            recurring = (
                self._read_recurring_from_path(source)
                if RECURRING_SHEET in sheet_names
                else []
            )
            cats = self._sync_categories_with_transactions(cats, txs)

            prof = self.config_manager.load_user_profile()
            banks = list(prof["banks"])
            banks_lower = {b.lower() for b in banks}
            imported_banks: List[str] = []
            for tx in txs:
                if len(imported_banks) >= _MAX_AUTO_IMPORTED_BANKS:
                    break
                b_val = str(tx.get("Banco_Cartao") or "N/A").strip()
                if b_val in ("N/A", PHYSICAL_ACCOUNT_LABEL):
                    continue
                try:
                    clean_bank = self.config_manager._validate_bank_name(b_val)
                except ValueError:
                    continue
                if clean_bank.lower() not in banks_lower:
                    banks.append(clean_bank)
                    banks_lower.add(clean_bank.lower())
                    imported_banks.append(clean_bank)
            if imported_banks:
                self.config_manager.save_user_profile({"banks": banks})

            extra_years, summary_first_ym = (
                self._read_summary_period_from_path(source)
                if SUMMARY_SHEET in sheet_names
                else ([], None)
            )

            today = date.today()
            adjusted_earlier = False
            if txs:
                min_ym = min((int(t["Ano"]), int(t["Mes_Num"])) for t in txs)
                if summary_first_ym and summary_first_ym < min_ym:
                    min_ym = summary_first_ym
                start_year, start_month = min_ym
                years_found = sorted({int(t["Ano"]) for t in txs} | set(extra_years))
                if min_ym < (today.year, today.month):
                    adjusted_earlier = True
            elif extra_years:
                if summary_first_ym:
                    start_year, start_month = summary_first_ym
                else:
                    start_year, start_month = min(extra_years), 1
                years_found = sorted(set(extra_years))
            else:
                today = date.today()
                start_year, start_month = today.year, today.month
                years_found = [start_year]

            existing_names = [s["name"] for s in prof["sheets"]]
            sheet_name = (
                validate_sheet_name(custom_name)
                if custom_name
                else _sanitize_imported_sheet_name(source.stem, existing_names)
            )
            sheet = self.config_manager.register_sheet(
                name=sheet_name,
                start_year=start_year,
                start_month=start_month,
                years=years_found,
                activate=activate,
            )

            onedrive_synced = self._write_complete_workbook(
                transactions=txs,
                categories=cats,
                sheet=sheet,
                create_backup=False,
                sync_onedrive_immediately=True,
                transfers=transfers,
                recurring=recurring,
            )

            return {
                "sheet": sheet,
                "synced_path": str(self.config_manager.get_sheet_local_path(sheet)),
                "onedrive_path": str(self.config_manager.get_sheet_onedrive_path(sheet) or ""),
                "onedrive_synced": onedrive_synced,
                "transactions_count": len(txs),
                "start_year": start_year,
                "start_month": start_month,
                "start_label": f"{MONTH_ABBR_PT[start_month]}/{start_year}",
                "years": sheet["years"],
                "adjusted_earlier_period": adjusted_earlier,
                "imported_banks": imported_banks,
            }

    def delete_user_sheet(self, sheet_id: str) -> Dict[str, Any]:
        """Remove uma planilha secundária da conta ativa (criando backup final antes de apagar)."""
        with self._lock:
            prof = self.config_manager.load_user_profile()
            sheets = list(prof["sheets"])
            target = next((s for s in sheets if s["sheet_id"] == sheet_id), None)
            if not target:
                raise LookupError("Planilha não encontrada na sua conta.")
            if len(sheets) <= 1:
                raise ValueError("Sua conta precisa manter pelo menos 1 planilha ativa.")

            local_path = self.config_manager.get_sheet_local_path(target)
            od_path = self.config_manager.get_sheet_onedrive_path(target)
            self._check_not_locked(local_path)
            if od_path and od_path.exists():
                self._check_not_locked(od_path)

            if local_path.exists():
                self._create_rotating_backup(local_path)

            deleted_sheet, new_active = self.config_manager.unregister_sheet(sheet_id)
            self.invalidate_cache(local_path)

            for p in (local_path, od_path):
                if p and p.exists():
                    try:
                        p.unlink()
                    except OSError:
                        pass

            if new_active:
                self.ensure_active_workbook_exists()

            return {
                "deleted_sheet": deleted_sheet,
                "active_sheet": new_active,
            }

    # ------------------------------------------------------------------
    # Gestão de Anos da Planilha Ativa
    # ------------------------------------------------------------------
    def get_years_summary_from_txs(self, txs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        sheet = self._require_active_sheet()
        counts: Dict[int, int] = {}
        for tx in txs:
            y = int(tx["Ano"])
            counts[y] = counts.get(y, 0) + 1
        years = sorted(set(int(y) for y in sheet["years"]) | set(counts.keys()))
        return [
            {
                "year": y,
                "transactions_count": counts.get(y, 0),
                "is_start_year": y == int(sheet["start_year"]),
            }
            for y in years
        ]

    def get_years_summary(self) -> List[Dict[str, Any]]:
        with self._lock:
            txs = self.load_transactions()
            return self.get_years_summary_from_txs(txs)

    def add_next_year(self) -> Dict[str, Any]:
        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            all_years = set(int(y) for y in sheet["years"]) | {int(t["Ano"]) for t in txs}
            return self.add_specific_year(max(all_years) + 1)

    def add_specific_year(self, year: int) -> Dict[str, Any]:
        yr = int(year)
        if yr < 1990 or yr > 2150:
            raise ValueError("Informe um ano válido entre 1990 e 2150.")

        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()

            current_years = sorted(set(int(y) for y in sheet["years"]))
            if yr in current_years:
                return {
                    "added_year": yr,
                    "already_exists": True,
                    "years": current_years,
                    "start_year": int(sheet["start_year"]),
                    "start_month": int(sheet["start_month"]),
                }

            new_years = sorted(set(current_years) | {yr})
            new_start_year = int(sheet["start_year"])
            new_start_month = int(sheet["start_month"])
            if yr < new_start_year:
                new_start_year = yr
                new_start_month = 1

            updated_sheet = self.config_manager.update_active_sheet_meta(
                {
                    "years": new_years,
                    "start_year": new_start_year,
                    "start_month": new_start_month,
                }
            )
            # Materializa custos/receitas fixas ativas automaticamente para o ano recém-adicionado
            recurring = self.load_recurring_items()
            if recurring:
                txs, _ = self._materialize_recurring_into_transactions(txs, recurring, updated_sheet)
                cats = self._sync_categories_with_transactions(cats, txs)
            self._write_complete_workbook(
                txs, cats, sheet=updated_sheet, create_backup=True, recurring=recurring
            )
            return {
                "added_year": yr,
                "already_exists": False,
                "years": updated_sheet["years"],
                "start_year": updated_sheet["start_year"],
                "start_month": updated_sheet["start_month"],
            }

    def remove_year(self, year: int) -> Dict[str, Any]:
        yr = int(year)
        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()
            transfers = self.load_transfers()

            current_years = sorted(
                set(int(y) for y in sheet["years"]) | {int(t["Ano"]) for t in txs}
            )
            if yr not in current_years:
                raise LookupError(f"O ano {yr} não está configurado nesta planilha.")
            if len(current_years) <= 1:
                raise ValueError("A planilha precisa manter pelo menos 1 ano configurado.")

            remaining_years = [y for y in current_years if y != yr]
            remaining_txs = [t for t in txs if int(t["Ano"]) != yr]
            remaining_transfers = [tr for tr in transfers if parse_date(tr["Data"]).year != yr]
            removed_tx_count = len(txs) - len(remaining_txs)

            new_start_year = int(sheet["start_year"])
            new_start_month = int(sheet["start_month"])
            if yr == new_start_year:
                new_start_year = min(remaining_years)
                new_start_month = 1

            updated_sheet = self.config_manager.update_active_sheet_meta(
                {
                    "years": remaining_years,
                    "start_year": new_start_year,
                    "start_month": new_start_month,
                }
            )
            self._write_complete_workbook(
                remaining_txs,
                cats,
                sheet=updated_sheet,
                create_backup=True,
                transfers=remaining_transfers,
            )
            return {
                "removed_year": yr,
                "removed_transactions": removed_tx_count,
                "years": updated_sheet["years"],
                "start_year": updated_sheet["start_year"],
                "start_month": updated_sheet["start_month"],
            }

    # ------------------------------------------------------------------
    # Leitura Otimizada (openpyxl read_only + Cache mtime_ns)
    # ------------------------------------------------------------------
    def _default_categories_records(self) -> List[Dict[str, Any]]:
        return [
            {
                "ID_Categoria": idx + 1,
                "Categoria": item["Categoria"],
                "Tipo": item["Tipo"],
                "Cor_Hex": item["Cor_Hex"],
                "Ativo": "Sim",
            }
            for idx, item in enumerate(DEFAULT_CATEGORIES)
        ]

    def _ensure_mesada_category(
        self, categories: List[Dict[str, Any]]
    ) -> Tuple[List[Dict[str, Any]], bool]:
        has_mesada = any(
            c["Categoria"].strip().lower() == "mesada" and c["Tipo"].strip().lower() == "receita"
            for c in categories
        )
        if has_mesada:
            return categories, False

        next_id = max((int(c["ID_Categoria"]) for c in categories), default=0) + 1
        mesada_item = {
            "ID_Categoria": next_id,
            "Categoria": "Mesada",
            "Tipo": "Receita",
            "Cor_Hex": "#34D399",
            "Ativo": "Sim",
        }
        updated = list(categories)
        insert_idx = next(
            (
                i
                for i, c in enumerate(updated)
                if c["Categoria"].strip().lower() == "outras receitas"
                and c["Tipo"].strip().lower() == "receita"
            ),
            len(updated),
        )
        updated.insert(insert_idx, mesada_item)
        return updated, True

    def _read_summary_period_from_path(
        self, path: Path
    ) -> Tuple[List[int], Optional[Tuple[int, int]]]:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                if SUMMARY_SHEET not in wb.sheetnames:
                    return [], None
                ws = wb[SUMMARY_SHEET]
                rows = ws.iter_rows(values_only=True)
                headers = [str(h).strip() if h is not None else "" for h in next(rows, ())]
                if "Ano" not in headers:
                    return [], None
                idx_ano = headers.index("Ano")
                idx_mes = headers.index("Mes_Num") if "Mes_Num" in headers else None
                years = set()
                yms: List[Tuple[int, int]] = []
                for r in rows:
                    if idx_ano < len(r) and r[idx_ano] is not None:
                        try:
                            yr = int(r[idx_ano])
                            if 1990 <= yr <= 2150:
                                years.add(yr)
                                if idx_mes is not None and idx_mes < len(r) and r[idx_mes] is not None:
                                    m = int(r[idx_mes])
                                    if 1 <= m <= 12:
                                        yms.append((yr, m))
                        except (TypeError, ValueError):
                            pass
                return sorted(years), (min(yms) if yms else None)
            finally:
                wb.close()
        except Exception:
            return [], None

    def _read_categories_from_path(self, path: Path) -> List[Dict[str, Any]]:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                if CATEGORIES_SHEET not in wb.sheetnames:
                    return self._default_categories_records()
                ws = wb[CATEGORIES_SHEET]
                rows = ws.iter_rows(values_only=True)
                headers = [str(h).strip() if h is not None else "" for h in next(rows, ())]
                col_map = {h: i for i, h in enumerate(headers)}
                records: List[Dict[str, Any]] = []
                for idx, r in enumerate(rows):
                    def _get(col: str, default=None):
                        pos = col_map.get(col)
                        if pos is None or pos >= len(r):
                            return default
                        return r[pos]

                    cat = str(_get("Categoria", "") or "").strip()
                    if not cat or cat.lower() == "nan":
                        continue
                    tipo = str(_get("Tipo", "Despesa") or "Despesa").strip()
                    cor = _sanitize_hex_color(_get("Cor_Hex", ""), idx)
                    ativo = str(_get("Ativo", "Sim") or "Sim").strip()
                    raw_id = _get("ID_Categoria")
                    try:
                        cat_id = int(raw_id) if raw_id is not None else (idx + 1)
                    except (TypeError, ValueError):
                        cat_id = idx + 1
                    records.append(
                        {
                            "ID_Categoria": cat_id,
                            "Categoria": cat,
                            "Tipo": tipo,
                            "Cor_Hex": cor,
                            "Ativo": ativo,
                        }
                    )
                return records or self._default_categories_records()
            finally:
                wb.close()
        except Exception:
            return self._default_categories_records()

    def _read_transactions_from_path(self, path: Path) -> List[Dict[str, Any]]:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                if BASE_SHEET not in wb.sheetnames:
                    return []
                ws = wb[BASE_SHEET]
                rows = ws.iter_rows(values_only=True)
                headers = [str(h).strip() if h is not None else "" for h in next(rows, ())]
                col_map = {h: i for i, h in enumerate(headers)}

                records: List[Dict[str, Any]] = []
                seen_ids = set()
                auto_id = 1

                for r in rows:
                    def _get(col: str, default=None):
                        pos = col_map.get(col)
                        if pos is None or pos >= len(r):
                            return default
                        return r[pos]

                    raw_id = _get("ID")
                    raw_data = _get("Data")
                    if _is_empty_val(raw_id) and _is_empty_val(raw_data):
                        continue
                    try:
                        dt = parse_date(raw_data)
                    except ValueError:
                        continue

                    if not _is_empty_val(raw_id):
                        try:
                            tx_id = int(raw_id)
                        except (TypeError, ValueError):
                            tx_id = auto_id
                    else:
                        tx_id = auto_id
                    while tx_id in seen_ids:
                        tx_id += 1
                    seen_ids.add(tx_id)
                    auto_id = max(auto_id, tx_id + 1)

                    group_raw = _get("ID_Grupo_Parcela")
                    group_id = "" if _is_empty_val(group_raw) else str(group_raw).strip()

                    forma = str(_get("Forma_Pagamento", "Pix") or "Pix").strip()
                    if forma not in ("Pix", "Dinheiro", "Cartão"):
                        forma = "Pix"

                    raw_bank = _get("Banco_Cartao")
                    bank = "N/A" if _is_empty_val(raw_bank) else str(raw_bank).strip()
                    if not bank or bank.lower() == "nan":
                        bank = PHYSICAL_ACCOUNT_LABEL if forma == "Dinheiro" else "N/A"
                    elif bank.lower() in ("físico", "fisico"):
                        bank = PHYSICAL_ACCOUNT_LABEL

                    parcela_raw = _get("Parcela")
                    parcela = "1/1" if _is_empty_val(parcela_raw) else str(parcela_raw).strip()

                    status_raw = _get("Status")
                    status = "Pago/Recebido" if _is_empty_val(status_raw) else str(status_raw).strip()
                    if status not in ("Pago/Recebido", "Pendente"):
                        status = "Pago/Recebido"

                    valor_raw = _get("Valor")
                    try:
                        valor = round(abs(float(valor_raw)), 2) if not _is_empty_val(valor_raw) else 0.0
                    except (TypeError, ValueError):
                        valor = 0.0

                    tipo = str(_get("Tipo", "Despesa") or "Despesa").strip()
                    if tipo not in ("Despesa", "Receita"):
                        tipo = "Despesa"

                    records.append(
                        {
                            "ID": tx_id,
                            "ID_Grupo_Parcela": group_id,
                            "Data": dt,
                            "Ano": dt.year,
                            "Mes_Num": dt.month,
                            "Mes_Nome": MONTH_NAMES_PT[dt.month],
                            "Tipo": tipo,
                            "Categoria": str(_get("Categoria", "Outros Gastos") or "Outros Gastos").strip(),
                            "Descricao": str(_get("Descricao", "") or "").strip(),
                            "Forma_Pagamento": forma,
                            "Banco_Cartao": bank,
                            "Parcela": parcela,
                            "Status": status,
                            "Valor": valor,
                        }
                    )
                records.sort(key=lambda t: (t["Data"], t["ID"]))
                return records
            finally:
                wb.close()
        except Exception:
            return []

    def _read_transfers_from_path(self, path: Path) -> List[Dict[str, Any]]:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                if TRANSFERS_SHEET not in wb.sheetnames:
                    return []
                ws = wb[TRANSFERS_SHEET]
                rows = ws.iter_rows(values_only=True)
                headers = [str(h).strip() if h is not None else "" for h in next(rows, ())]
                col_map = {h: i for i, h in enumerate(headers)}

                records: List[Dict[str, Any]] = []
                seen_ids = set()
                auto_id = 1
                for r in rows:
                    def _get(col: str, default=None):
                        pos = col_map.get(col)
                        if pos is None or pos >= len(r):
                            return default
                        return r[pos]

                    raw_data = _get("Data")
                    if _is_empty_val(raw_data):
                        continue
                    try:
                        dt = parse_date(raw_data)
                    except ValueError:
                        continue

                    raw_id = _get("ID")
                    try:
                        tr_id = int(raw_id) if not _is_empty_val(raw_id) else auto_id
                    except (TypeError, ValueError):
                        tr_id = auto_id
                    while tr_id in seen_ids:
                        tr_id += 1
                    seen_ids.add(tr_id)
                    auto_id = max(auto_id, tr_id + 1)

                    origem = str(_get("Origem", "") or "").strip()
                    destino = str(_get("Destino", "") or "").strip()
                    if not origem or not destino:
                        continue
                    if origem.lower() in ("físico", "fisico"):
                        origem = PHYSICAL_ACCOUNT_LABEL
                    if destino.lower() in ("físico", "fisico"):
                        destino = PHYSICAL_ACCOUNT_LABEL

                    try:
                        valor = round(abs(float(_get("Valor", 0.0))), 2)
                    except (TypeError, ValueError):
                        valor = 0.0
                    if valor <= 0:
                        continue

                    records.append(
                        {
                            "ID": tr_id,
                            "Data": dt,
                            "Origem": origem,
                            "Destino": destino,
                            "Valor": valor,
                            "Descricao": str(_get("Descricao", "") or "").strip(),
                        }
                    )
                records.sort(key=lambda t: (t["Data"], t["ID"]))
                return records
            finally:
                wb.close()
        except Exception:
            return []

    def _read_recurring_from_path(self, path: Path) -> List[Dict[str, Any]]:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                if RECURRING_SHEET not in wb.sheetnames:
                    return []
                ws = wb[RECURRING_SHEET]
                rows = ws.iter_rows(values_only=True)
                headers = [str(h).strip() if h is not None else "" for h in next(rows, ())]
                col_map = {h: i for i, h in enumerate(headers)}

                records: List[Dict[str, Any]] = []
                seen_ids = set()
                auto_id = 1
                for r in rows:
                    def _get(col: str, default=None):
                        pos = col_map.get(col)
                        if pos is None or pos >= len(r):
                            return default
                        return r[pos]

                    titulo = str(_get("Titulo", "") or "").strip()
                    if not titulo:
                        continue

                    raw_id = _get("ID_Fixo")
                    try:
                        rec_id = int(raw_id) if not _is_empty_val(raw_id) else auto_id
                    except (TypeError, ValueError):
                        rec_id = auto_id
                    while rec_id in seen_ids:
                        rec_id += 1
                    seen_ids.add(rec_id)
                    auto_id = max(auto_id, rec_id + 1)

                    try:
                        dt_inicio = parse_date(_get("Data_Inicio"))
                    except ValueError:
                        dt_inicio = date.today()

                    tipo = str(_get("Tipo", "Despesa") or "Despesa").strip()
                    if tipo not in ("Despesa", "Receita"):
                        tipo = "Despesa"

                    forma = str(_get("Forma_Pagamento", "Pix") or "Pix").strip()
                    if forma not in ("Pix", "Dinheiro", "Cartão"):
                        forma = "Pix"

                    bank = str(_get("Banco_Cartao", "") or "").strip()
                    if not bank or bank.lower() == "nan":
                        bank = PHYSICAL_ACCOUNT_LABEL if forma == "Dinheiro" else "N/A"
                    elif bank.lower() in ("físico", "fisico"):
                        bank = PHYSICAL_ACCOUNT_LABEL

                    try:
                        dia = max(1, min(31, int(_get("Dia_Vencimento", dt_inicio.day))))
                    except (TypeError, ValueError):
                        dia = dt_inicio.day

                    try:
                        valor = round(abs(float(_get("Valor", 0.0))), 2)
                    except (TypeError, ValueError):
                        valor = 0.0

                    status_padrao = str(_get("Status_Padrao", "Pendente") or "Pendente").strip()
                    if status_padrao not in ("Pago/Recebido", "Pendente"):
                        status_padrao = "Pendente"

                    ativo = str(_get("Ativo", "Sim") or "Sim").strip()
                    ativo = "Não" if ativo.lower() in ("não", "nao", "false", "0") else "Sim"

                    records.append(
                        {
                            "ID_Fixo": rec_id,
                            "Tipo": tipo,
                            "Titulo": titulo,
                            "Descricao": str(_get("Descricao", "") or "").strip(),
                            "Categoria": str(_get("Categoria", "Outros Gastos") or "Outros Gastos").strip(),
                            "Valor": valor,
                            "Forma_Pagamento": forma,
                            "Banco_Cartao": bank,
                            "Data_Inicio": dt_inicio,
                            "Dia_Vencimento": dia,
                            "Status_Padrao": status_padrao,
                            "Ativo": ativo,
                        }
                    )
                records.sort(key=lambda item: item["ID_Fixo"])
                return records
            finally:
                wb.close()
        except Exception:
            return []

    def _read_categories_cached(self, path: Path) -> List[Dict[str, Any]]:
        key = str(path.resolve())
        st = path.stat()
        cached = self._cat_cache.get(key)
        if cached and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
            return [dict(c) for c in cached[2]]
        cats = self._read_categories_from_path(path)
        self._cat_cache[key] = (st.st_mtime_ns, st.st_size, [dict(c) for c in cats])
        return cats

    def _read_transactions_cached(self, path: Path) -> List[Dict[str, Any]]:
        key = str(path.resolve())
        st = path.stat()
        cached = self._tx_cache.get(key)
        if cached and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
            return [dict(t) for t in cached[2]]
        txs = self._read_transactions_from_path(path)
        self._tx_cache[key] = (st.st_mtime_ns, st.st_size, [dict(t) for t in txs])
        return txs

    def _read_transfers_cached(self, path: Path) -> List[Dict[str, Any]]:
        key = str(path.resolve())
        st = path.stat()
        cached = self._transfer_cache.get(key)
        if cached and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
            return [dict(t) for t in cached[2]]
        transfers = self._read_transfers_from_path(path)
        self._transfer_cache[key] = (st.st_mtime_ns, st.st_size, [dict(t) for t in transfers])
        return transfers

    def _read_recurring_cached(self, path: Path) -> List[Dict[str, Any]]:
        key = str(path.resolve())
        st = path.stat()
        cached = self._recurring_cache.get(key)
        if cached and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
            return [dict(r) for r in cached[2]]
        recurring = self._read_recurring_from_path(path)
        self._recurring_cache[key] = (st.st_mtime_ns, st.st_size, [dict(r) for r in recurring])
        return recurring

    def load_categories(self) -> List[Dict[str, Any]]:
        with self._lock:
            path = self.ensure_active_workbook_exists()
            cats = self._read_categories_cached(path)
            cats, _ = self._ensure_mesada_category(cats)
            return cats

    def load_transactions(self) -> List[Dict[str, Any]]:
        with self._lock:
            path = self.ensure_active_workbook_exists()
            return self._read_transactions_cached(path)

    def load_transfers(self) -> List[Dict[str, Any]]:
        with self._lock:
            path = self.ensure_active_workbook_exists()
            return self._read_transfers_cached(path)

    def load_recurring_items(self) -> List[Dict[str, Any]]:
        with self._lock:
            path = self.ensure_active_workbook_exists()
            return self._read_recurring_cached(path)

    # ------------------------------------------------------------------
    # CRUD Lançamentos & Categorias
    # ------------------------------------------------------------------
    def _sync_categories_with_transactions(
        self,
        categories: List[Dict[str, Any]],
        transactions: List[Dict[str, Any]],
    ) -> List[Dict[str, Any]]:
        updated, _ = self._ensure_mesada_category(list(categories))
        existing = {(c["Categoria"].lower(), c["Tipo"].lower()) for c in updated}
        next_id = max((int(c["ID_Categoria"]) for c in updated), default=0) + 1
        for tx in transactions:
            key = (str(tx["Categoria"]).strip().lower(), str(tx["Tipo"]).strip().lower())
            if key not in existing and tx["Categoria"]:
                updated.append(
                    {
                        "ID_Categoria": next_id,
                        "Categoria": str(tx["Categoria"]).strip(),
                        "Tipo": str(tx["Tipo"]).strip(),
                        "Cor_Hex": FALLBACK_PALETTE[(next_id - 1) % len(FALLBACK_PALETTE)],
                        "Ativo": "Sim",
                    }
                )
                existing.add(key)
                next_id += 1
        return updated

    def add_category(self, categoria: str, tipo: str, cor_hex: str = "") -> Dict[str, Any]:
        clean_cat = str(categoria or "").strip()
        clean_tipo = str(tipo or "").strip()
        if not clean_cat:
            raise ValueError("Informe o nome da categoria.")
        if len(clean_cat) > 60:
            raise ValueError("O nome da categoria deve ter no máximo 60 caracteres.")
        if clean_tipo not in ("Despesa", "Receita"):
            raise ValueError("Tipo de categoria deve ser 'Despesa' ou 'Receita'.")

        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()
            for c in cats:
                if c["Categoria"].lower() == clean_cat.lower() and c["Tipo"].lower() == clean_tipo.lower():
                    return c
            next_id = max((int(c["ID_Categoria"]) for c in cats), default=0) + 1
            color = _sanitize_hex_color(cor_hex, next_id - 1)
            new_cat = {
                "ID_Categoria": next_id,
                "Categoria": clean_cat,
                "Tipo": clean_tipo,
                "Cor_Hex": color,
                "Ativo": "Sim",
            }
            cats.append(new_cat)
            self._write_complete_workbook(txs, cats, sheet=sheet, create_backup=True)
            return new_cat

    def create_transaction(self, payload: Dict[str, Any]) -> List[Dict[str, Any]]:
        with self._lock:
            sheet = self._require_active_sheet()
            prof = self.config_manager.load_user_profile()
            txs = self.load_transactions()
            cats = self.load_categories()
            next_id = max((int(t["ID"]) for t in txs), default=0) + 1

            new_records = build_transactions_from_payload(
                payload,
                next_id=next_id,
                allowed_banks=prof["banks"],
                min_year=int(sheet["start_year"]),
                min_month=int(sheet["start_month"]),
            )
            needed_years = sorted(set(int(y) for y in sheet["years"]) | {int(r["Ano"]) for r in new_records})
            if needed_years != sheet["years"]:
                sheet = self.config_manager.update_active_sheet_meta({"years": needed_years})

            for rec in new_records:
                b_name = rec["Banco_Cartao"]
                if b_name not in ("N/A", PHYSICAL_ACCOUNT_LABEL):
                    if b_name.lower() not in {b.lower() for b in prof["banks"]}:
                        self.config_manager.add_bank(b_name)

            txs.extend(new_records)
            txs.sort(key=lambda t: (t["Data"], t["ID"]))
            cats = self._sync_categories_with_transactions(cats, txs)
            self._write_complete_workbook(txs, cats, sheet=sheet, create_backup=True)
            return new_records

    def update_transaction(
        self,
        tx_id: int,
        payload: Dict[str, Any],
        scope: str = "single",
    ) -> List[Dict[str, Any]]:
        if scope not in ("single", "future"):
            raise ValueError("Escopo de edição inválido. Use 'single' ou 'future'.")

        with self._lock:
            sheet = self._require_active_sheet()
            prof = self.config_manager.load_user_profile()
            txs = self.load_transactions()
            cats = self.load_categories()

            target = next((t for t in txs if int(t["ID"]) == int(tx_id)), None)
            if target is None:
                raise LookupError(f"Lançamento ID {tx_id} não encontrado.")

            normalized = normalize_transaction_payload(
                payload,
                allowed_banks=prof["banks"],
                min_year=int(sheet["start_year"]),
                min_month=int(sheet["start_month"]),
            )
            normalized.pop("_ValorDecimal", None)

            if normalized["Banco_Cartao"] not in ("N/A", PHYSICAL_ACCOUNT_LABEL):
                if normalized["Banco_Cartao"].lower() not in {b.lower() for b in prof["banks"]}:
                    self.config_manager.add_bank(normalized["Banco_Cartao"])

            group_id = str(target.get("ID_Grupo_Parcela") or "").strip()
            target_inst_num, _ = parse_installment_numbers(target.get("Parcela", "1/1"))
            target_ym = (int(target["Ano"]), int(target["Mes_Num"]))
            updated_items: List[Dict[str, Any]] = []

            if scope == "future" and group_id:
                new_base_date: date = normalized["Data"]
                if group_id.startswith("FIX-"):
                    for tx in txs:
                        if str(tx.get("ID_Grupo_Parcela") or "").strip() != group_id:
                            continue
                        cur_ym = (int(tx["Ano"]), int(tx["Mes_Num"]))
                        if cur_ym >= target_ym:
                            y_i, m_i = cur_ym
                            last_day = calendar.monthrange(y_i, m_i)[1]
                            dt_i = date(y_i, m_i, min(new_base_date.day, last_day))
                            tx["Data"] = dt_i
                            tx["Ano"] = dt_i.year
                            tx["Mes_Num"] = dt_i.month
                            tx["Mes_Nome"] = MONTH_NAMES_PT[dt_i.month]
                            tx["Tipo"] = normalized["Tipo"]
                            tx["Categoria"] = normalized["Categoria"]
                            tx["Descricao"] = normalized["Descricao"]
                            tx["Forma_Pagamento"] = normalized["Forma_Pagamento"]
                            tx["Banco_Cartao"] = normalized["Banco_Cartao"]
                            tx["Valor"] = normalized["Valor"]
                            tx["Status"] = normalized["Status"]
                            updated_items.append(tx)
                else:
                    for tx in txs:
                        if str(tx.get("ID_Grupo_Parcela") or "").strip() != group_id:
                            continue
                        inst_num, _ = parse_installment_numbers(tx.get("Parcela", "1/1"))
                        if inst_num >= target_inst_num:
                            month_offset = inst_num - target_inst_num
                            dt_i = add_months(new_base_date, month_offset)
                            tx["Data"] = dt_i
                            tx["Ano"] = dt_i.year
                            tx["Mes_Num"] = dt_i.month
                            tx["Mes_Nome"] = MONTH_NAMES_PT[dt_i.month]
                            tx["Tipo"] = normalized["Tipo"]
                            tx["Categoria"] = normalized["Categoria"]
                            tx["Descricao"] = normalized["Descricao"]
                            tx["Forma_Pagamento"] = normalized["Forma_Pagamento"]
                            tx["Banco_Cartao"] = normalized["Banco_Cartao"]
                            tx["Valor"] = normalized["Valor"]
                            if inst_num == target_inst_num:
                                tx["Status"] = normalized["Status"]
                            updated_items.append(tx)
            else:
                target.update(normalized)
                updated_items.append(target)

            needed_years = sorted(set(int(y) for y in sheet["years"]) | {int(t["Ano"]) for t in txs})
            if needed_years != sheet["years"]:
                sheet = self.config_manager.update_active_sheet_meta({"years": needed_years})

            txs.sort(key=lambda t: (t["Data"], t["ID"]))
            cats = self._sync_categories_with_transactions(cats, txs)
            self._write_complete_workbook(txs, cats, sheet=sheet, create_backup=True)
            return updated_items

    def toggle_transaction_status(self, tx_id: int) -> Dict[str, Any]:
        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()
            target = next((t for t in txs if int(t["ID"]) == int(tx_id)), None)
            if target is None:
                raise LookupError(f"Lançamento ID {tx_id} não encontrado.")
            target["Status"] = "Pendente" if target["Status"] == "Pago/Recebido" else "Pago/Recebido"
            self._write_complete_workbook(txs, cats, sheet=sheet, create_backup=True)
            return target

    def delete_transaction(self, tx_id: int, scope: str = "single") -> int:
        if scope not in ("single", "future"):
            raise ValueError("Escopo de exclusão inválido. Use 'single' ou 'future'.")

        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()
            target = next((t for t in txs if int(t["ID"]) == int(tx_id)), None)
            if target is None:
                raise LookupError(f"Lançamento ID {tx_id} não encontrado.")

            group_id = str(target.get("ID_Grupo_Parcela") or "").strip()
            target_inst_num, _ = parse_installment_numbers(target.get("Parcela", "1/1"))
            target_ym = (int(target["Ano"]), int(target["Mes_Num"]))

            if scope == "future" and group_id:
                remaining = []
                for tx in txs:
                    if str(tx.get("ID_Grupo_Parcela") or "").strip() == group_id:
                        if group_id.startswith("FIX-"):
                            if (int(tx["Ano"]), int(tx["Mes_Num"])) >= target_ym:
                                continue
                        else:
                            inst_num, _ = parse_installment_numbers(tx.get("Parcela", "1/1"))
                            if inst_num >= target_inst_num:
                                continue
                    remaining.append(tx)
            else:
                remaining = [tx for tx in txs if int(tx["ID"]) != int(tx_id)]

            removed_count = len(txs) - len(remaining)
            self._write_complete_workbook(remaining, cats, sheet=sheet, create_backup=True)
            return removed_count

    # ------------------------------------------------------------------
    # Movimentações / Transferências entre Bancos e Dinheiro Físico
    # ------------------------------------------------------------------
    def create_transfer(self, payload: Dict[str, Any]) -> Dict[str, Any]:
        with self._lock:
            sheet = self._require_active_sheet()
            prof = self.config_manager.load_user_profile()
            txs = self.load_transactions()
            cats = self.load_categories()
            transfers = self.load_transfers()

            norm = normalize_transfer_payload(
                payload,
                allowed_banks=prof["banks"],
                min_year=int(sheet["start_year"]),
                min_month=int(sheet["start_month"]),
            )
            next_id = max((int(t["ID"]) for t in transfers), default=0) + 1
            new_tr = {"ID": next_id, **norm}

            for acc_name in (new_tr["Origem"], new_tr["Destino"]):
                if acc_name not in ("N/A", PHYSICAL_ACCOUNT_LABEL):
                    if acc_name.lower() not in {b.lower() for b in prof["banks"]}:
                        self.config_manager.add_bank(acc_name)

            tr_year = new_tr["Data"].year
            needed_years = sorted(set(int(y) for y in sheet["years"]) | {tr_year})
            if needed_years != sheet["years"]:
                sheet = self.config_manager.update_active_sheet_meta({"years": needed_years})

            transfers.append(new_tr)
            transfers.sort(key=lambda t: (t["Data"], t["ID"]))
            self._write_complete_workbook(
                txs, cats, sheet=sheet, create_backup=True, transfers=transfers
            )
            return new_tr

    def delete_transfer(self, transfer_id: int) -> int:
        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()
            transfers = self.load_transfers()
            remaining = [tr for tr in transfers if int(tr["ID"]) != int(transfer_id)]
            if len(remaining) == len(transfers):
                raise LookupError(f"Movimentação ID {transfer_id} não encontrada.")
            self._write_complete_workbook(
                txs, cats, sheet=sheet, create_backup=True, transfers=remaining
            )
            return len(transfers) - len(remaining)

    # ------------------------------------------------------------------
    # Custos e Receitas Fixas Mensais (Regras Recorrentes + Materialização)
    # ------------------------------------------------------------------
    @staticmethod
    def _format_recurring_tx_description(rec: Dict[str, Any]) -> str:
        titulo = str(rec["Titulo"]).strip()
        desc = str(rec.get("Descricao") or "").strip()
        return f"{titulo} — {desc}" if desc else titulo

    def _materialize_recurring_into_transactions(
        self,
        transactions: List[Dict[str, Any]],
        recurring_items: List[Dict[str, Any]],
        sheet: Dict[str, Any],
        only_ids: Optional[set[int]] = None,
        min_ym_override: Optional[Tuple[int, int]] = None,
    ) -> Tuple[List[Dict[str, Any]], int]:
        """Gera ocorrências mensais na Base_Dados para cada item fixo ativo sem duplicar meses."""
        txs = list(transactions)
        next_id = max((int(t["ID"]) for t in txs), default=0) + 1
        sheet_start = (int(sheet["start_year"]), int(sheet["start_month"]))
        configured_years = sorted(set(int(y) for y in sheet["years"]))

        existing_keys = {
            (str(t.get("ID_Grupo_Parcela") or "").strip(), int(t["Ano"]), int(t["Mes_Num"]))
            for t in txs
            if str(t.get("ID_Grupo_Parcela") or "").strip().startswith("FIX-")
        }

        added = 0
        for rec in recurring_items:
            if rec.get("Ativo") != "Sim":
                continue
            rec_id = int(rec["ID_Fixo"])
            if only_ids is not None and rec_id not in only_ids:
                continue

            marker = f"FIX-{rec_id}"
            dt_start = parse_date(rec["Data_Inicio"])
            effective_start = max(sheet_start, (dt_start.year, dt_start.month))
            if min_ym_override is not None:
                effective_start = max(effective_start, min_ym_override)

            dia_venc = max(1, min(31, int(rec.get("Dia_Vencimento") or dt_start.day)))
            tx_desc = self._format_recurring_tx_description(rec)

            for yr in configured_years:
                for m in range(1, 13):
                    if (yr, m) < effective_start:
                        continue
                    if (marker, yr, m) in existing_keys:
                        continue
                    last_day = calendar.monthrange(yr, m)[1]
                    dt_occ = date(yr, m, min(dia_venc, last_day))
                    txs.append(
                        {
                            "ID": next_id,
                            "ID_Grupo_Parcela": marker,
                            "Data": dt_occ,
                            "Ano": yr,
                            "Mes_Num": m,
                            "Mes_Nome": MONTH_NAMES_PT[m],
                            "Tipo": rec["Tipo"],
                            "Categoria": rec["Categoria"],
                            "Descricao": tx_desc,
                            "Forma_Pagamento": rec["Forma_Pagamento"],
                            "Banco_Cartao": rec["Banco_Cartao"],
                            "Parcela": "Fixo",
                            "Status": rec["Status_Padrao"],
                            "Valor": round(float(rec["Valor"]), 2),
                        }
                    )
                    existing_keys.add((marker, yr, m))
                    next_id += 1
                    added += 1

        if added > 0:
            txs.sort(key=lambda t: (t["Data"], t["ID"]))
        return txs, added

    def create_recurring_item(self, payload: Dict[str, Any]) -> Dict[str, Any]:
        with self._lock:
            sheet = self._require_active_sheet()
            prof = self.config_manager.load_user_profile()
            txs = self.load_transactions()
            cats = self.load_categories()
            recurring = self.load_recurring_items()

            norm = normalize_recurring_payload(payload, allowed_banks=prof["banks"])
            next_id = max((int(r["ID_Fixo"]) for r in recurring), default=0) + 1
            new_rec = {"ID_Fixo": next_id, **norm}

            b_name = new_rec["Banco_Cartao"]
            if b_name not in ("N/A", PHYSICAL_ACCOUNT_LABEL):
                if b_name.lower() not in {b.lower() for b in prof["banks"]}:
                    self.config_manager.add_bank(b_name)

            # Ajusta anos/início da planilha se a data de início do fixo exigir
            dt_start = new_rec["Data_Inicio"]
            needed_years = sorted(set(int(y) for y in sheet["years"]) | {dt_start.year})
            new_start_y = int(sheet["start_year"])
            new_start_m = int(sheet["start_month"])
            if (dt_start.year, dt_start.month) < (new_start_y, new_start_m):
                new_start_y, new_start_m = dt_start.year, dt_start.month
            if (
                needed_years != sheet["years"]
                or new_start_y != int(sheet["start_year"])
                or new_start_m != int(sheet["start_month"])
            ):
                sheet = self.config_manager.update_active_sheet_meta(
                    {"years": needed_years, "start_year": new_start_y, "start_month": new_start_m}
                )

            recurring.append(new_rec)
            txs, generated_count = self._materialize_recurring_into_transactions(
                txs, recurring, sheet, only_ids={next_id}
            )
            cats = self._sync_categories_with_transactions(cats, txs)
            self._write_complete_workbook(
                txs, cats, sheet=sheet, create_backup=True, recurring=recurring
            )
            return {"item": new_rec, "generated_count": generated_count}

    def update_recurring_item(
        self,
        rec_id: int,
        payload: Dict[str, Any],
        apply_scope: str = "from_current",
        ref_year: Optional[int] = None,
        ref_month: Optional[int] = None,
    ) -> Dict[str, Any]:
        if apply_scope not in ("from_current", "all"):
            raise ValueError("Escopo inválido. Use 'from_current' ou 'all'.")

        with self._lock:
            sheet = self._require_active_sheet()
            prof = self.config_manager.load_user_profile()
            txs = self.load_transactions()
            cats = self.load_categories()
            recurring = self.load_recurring_items()

            target = next((r for r in recurring if int(r["ID_Fixo"]) == int(rec_id)), None)
            if target is None:
                raise LookupError(f"Item fixo ID {rec_id} não encontrado.")

            norm = normalize_recurring_payload(payload, allowed_banks=prof["banks"])
            target.update(norm)

            b_name = target["Banco_Cartao"]
            if b_name not in ("N/A", PHYSICAL_ACCOUNT_LABEL):
                if b_name.lower() not in {b.lower() for b in prof["banks"]}:
                    self.config_manager.add_bank(b_name)

            dt_start = target["Data_Inicio"]
            needed_years = sorted(set(int(y) for y in sheet["years"]) | {dt_start.year})
            new_start_y = int(sheet["start_year"])
            new_start_m = int(sheet["start_month"])
            if (dt_start.year, dt_start.month) < (new_start_y, new_start_m):
                new_start_y, new_start_m = dt_start.year, dt_start.month
            if (
                needed_years != sheet["years"]
                or new_start_y != int(sheet["start_year"])
                or new_start_m != int(sheet["start_month"])
            ):
                sheet = self.config_manager.update_active_sheet_meta(
                    {"years": needed_years, "start_year": new_start_y, "start_month": new_start_m}
                )

            today = date.today()
            ref_ym = (int(ref_year or today.year), int(ref_month or today.month))
            marker = f"FIX-{int(rec_id)}"
            tx_desc = self._format_recurring_tx_description(target)
            dia_venc = int(target["Dia_Vencimento"])
            start_ym = (dt_start.year, dt_start.month)

            updated_txs: List[Dict[str, Any]] = []
            affected_count = 0
            for tx in txs:
                if str(tx.get("ID_Grupo_Parcela") or "").strip() != marker:
                    updated_txs.append(tx)
                    continue

                cur_ym = (int(tx["Ano"]), int(tx["Mes_Num"]))
                in_scope = True if apply_scope == "all" else (cur_ym >= ref_ym)

                if in_scope:
                    if cur_ym < start_ym:
                        # Nova data de início é posterior a esta ocorrência
                        affected_count += 1
                        continue
                    if target["Ativo"] != "Sim" and cur_ym >= ref_ym and tx["Status"] == "Pendente":
                        # Item pausado: remove ocorrências futuras pendentes
                        affected_count += 1
                        continue
                    last_day = calendar.monthrange(cur_ym[0], cur_ym[1])[1]
                    dt_new = date(cur_ym[0], cur_ym[1], min(dia_venc, last_day))
                    tx["Data"] = dt_new
                    tx["Ano"] = dt_new.year
                    tx["Mes_Num"] = dt_new.month
                    tx["Mes_Nome"] = MONTH_NAMES_PT[dt_new.month]
                    tx["Tipo"] = target["Tipo"]
                    tx["Categoria"] = target["Categoria"]
                    tx["Descricao"] = tx_desc
                    tx["Forma_Pagamento"] = target["Forma_Pagamento"]
                    tx["Banco_Cartao"] = target["Banco_Cartao"]
                    tx["Valor"] = round(float(target["Valor"]), 2)
                    tx["Status"] = target["Status_Padrao"]
                    affected_count += 1
                updated_txs.append(tx)

            generated_count = 0
            if target["Ativo"] == "Sim":
                min_ov = None if apply_scope == "all" else ref_ym
                updated_txs, generated_count = self._materialize_recurring_into_transactions(
                    updated_txs, recurring, sheet, only_ids={int(rec_id)}, min_ym_override=min_ov
                )

            updated_txs.sort(key=lambda t: (t["Data"], t["ID"]))
            cats = self._sync_categories_with_transactions(cats, updated_txs)
            self._write_complete_workbook(
                updated_txs, cats, sheet=sheet, create_backup=True, recurring=recurring
            )
            return {
                "item": target,
                "affected_count": affected_count,
                "generated_count": generated_count,
            }

    def toggle_recurring_item(
        self,
        rec_id: int,
        ref_year: Optional[int] = None,
        ref_month: Optional[int] = None,
    ) -> Dict[str, Any]:
        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()
            recurring = self.load_recurring_items()
            target = next((r for r in recurring if int(r["ID_Fixo"]) == int(rec_id)), None)
            if target is None:
                raise LookupError(f"Item fixo ID {rec_id} não encontrado.")

            today = date.today()
            ref_ym = (int(ref_year or today.year), int(ref_month or today.month))
            marker = f"FIX-{int(rec_id)}"

            if target["Ativo"] == "Sim":
                target["Ativo"] = "Não"
                # Remove ocorrências futuras ainda pendentes mantendo o histórico pago intacto
                txs = [
                    t
                    for t in txs
                    if not (
                        str(t.get("ID_Grupo_Parcela") or "").strip() == marker
                        and (int(t["Ano"]), int(t["Mes_Num"])) >= ref_ym
                        and t["Status"] == "Pendente"
                    )
                ]
            else:
                target["Ativo"] = "Sim"
                txs, _ = self._materialize_recurring_into_transactions(
                    txs, recurring, sheet, only_ids={int(rec_id)}, min_ym_override=ref_ym
                )

            self._write_complete_workbook(
                txs, cats, sheet=sheet, create_backup=True, recurring=recurring
            )
            return target

    def delete_recurring_item(
        self,
        rec_id: int,
        tx_scope: str = "future",
        ref_year: Optional[int] = None,
        ref_month: Optional[int] = None,
    ) -> Dict[str, Any]:
        if tx_scope not in ("none", "future", "all"):
            raise ValueError("Escopo inválido. Use 'none', 'future' ou 'all'.")

        with self._lock:
            sheet = self._require_active_sheet()
            txs = self.load_transactions()
            cats = self.load_categories()
            recurring = self.load_recurring_items()

            remaining_rec = [r for r in recurring if int(r["ID_Fixo"]) != int(rec_id)]
            if len(remaining_rec) == len(recurring):
                raise LookupError(f"Item fixo ID {rec_id} não encontrado.")

            today = date.today()
            ref_ym = (int(ref_year or today.year), int(ref_month or today.month))
            marker = f"FIX-{int(rec_id)}"

            if tx_scope == "all":
                remaining_txs = [
                    t for t in txs if str(t.get("ID_Grupo_Parcela") or "").strip() != marker
                ]
            elif tx_scope == "future":
                remaining_txs = [
                    t
                    for t in txs
                    if not (
                        str(t.get("ID_Grupo_Parcela") or "").strip() == marker
                        and (int(t["Ano"]), int(t["Mes_Num"])) >= ref_ym
                    )
                ]
            else:
                remaining_txs = list(txs)

            removed_txs = len(txs) - len(remaining_txs)
            self._write_complete_workbook(
                remaining_txs, cats, sheet=sheet, create_backup=True, recurring=remaining_rec
            )
            return {"deleted_id": int(rec_id), "removed_transactions": removed_txs}

    # ------------------------------------------------------------------
    # Uso e Renomeação de Cartões/Bancos em Todas as Planilhas do Usuário
    # ------------------------------------------------------------------
    def count_bank_usage_across_user_sheets(self, bank_name: str) -> Dict[str, Any]:
        """Conta quantos registros (lançamentos, transferências e fixos) usam este cartão nas planilhas do usuário."""
        clean = str(bank_name or "").strip()
        target = clean.lower()
        total_tx = 0
        total_tr = 0
        total_rec = 0
        sheets_affected: List[str] = []

        if not target:
            return {
                "bank": clean,
                "transactions": 0,
                "transfers": 0,
                "recurring": 0,
                "total": 0,
                "sheets": [],
            }

        with self._lock:
            prof = self.config_manager.load_user_profile()
            for sheet in prof.get("sheets", []):
                path = self.config_manager.get_sheet_local_path(sheet)
                if not path.exists():
                    continue
                txs = self._read_transactions_cached(path)
                transfers = self._read_transfers_cached(path)
                recurring = self._read_recurring_cached(path)

                s_tx = sum(1 for t in txs if str(t.get("Banco_Cartao") or "").strip().lower() == target)
                s_tr = sum(
                    1
                    for tr in transfers
                    if str(tr.get("Origem") or "").strip().lower() == target
                    or str(tr.get("Destino") or "").strip().lower() == target
                )
                s_rec = sum(1 for r in recurring if str(r.get("Banco_Cartao") or "").strip().lower() == target)
                if s_tx + s_tr + s_rec > 0:
                    sheets_affected.append(str(sheet.get("name") or path.stem))
                    total_tx += s_tx
                    total_tr += s_tr
                    total_rec += s_rec

        return {
            "bank": clean,
            "transactions": total_tx,
            "transfers": total_tr,
            "recurring": total_rec,
            "total": total_tx + total_tr + total_rec,
            "sheets": sheets_affected,
        }

    def rename_bank_across_user_sheets(self, old_name: str, new_name: str) -> Dict[str, Any]:
        """Propaga a renomeação de um cartão/banco por todas as planilhas do usuário, com checagem prévia de lock."""
        old_clean = str(old_name or "").strip()
        new_clean = str(new_name or "").strip()
        old_low = old_clean.lower()
        if not old_low or not new_clean or old_clean == new_clean:
            return {
                "transactions_updated": 0,
                "transfers_updated": 0,
                "recurring_updated": 0,
                "total_updated": 0,
                "sheets_updated": [],
            }

        with self._lock:
            prof = self.config_manager.load_user_profile()
            pending_updates: List[Tuple[Dict[str, Any], Path, List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], int, int, int]] = []

            for sheet in prof.get("sheets", []):
                path = self.config_manager.get_sheet_local_path(sheet)
                if not path.exists():
                    continue
                txs = self._read_transactions_cached(path)
                cats = self._read_categories_cached(path)
                transfers = self._read_transfers_cached(path)
                recurring = self._read_recurring_cached(path)

                tx_changed = 0
                for tx in txs:
                    cur = str(tx.get("Banco_Cartao") or "").strip()
                    if cur.lower() == old_low and cur != new_clean:
                        tx["Banco_Cartao"] = new_clean
                        tx_changed += 1

                tr_changed = 0
                for tr in transfers:
                    changed_here = False
                    cur_o = str(tr.get("Origem") or "").strip()
                    cur_d = str(tr.get("Destino") or "").strip()
                    if cur_o.lower() == old_low and cur_o != new_clean:
                        tr["Origem"] = new_clean
                        changed_here = True
                    if cur_d.lower() == old_low and cur_d != new_clean:
                        tr["Destino"] = new_clean
                        changed_here = True
                    if changed_here:
                        tr_changed += 1

                rec_changed = 0
                for rec in recurring:
                    cur = str(rec.get("Banco_Cartao") or "").strip()
                    if cur.lower() == old_low and cur != new_clean:
                        rec["Banco_Cartao"] = new_clean
                        rec_changed += 1

                if tx_changed or tr_changed or rec_changed:
                    # Verifica lock de todas as planilhas afetadas antes de gravar qualquer arquivo
                    self._check_not_locked(path)
                    pending_updates.append(
                        (sheet, path, txs, cats, transfers, recurring, tx_changed, tr_changed, rec_changed)
                    )

            total_tx = 0
            total_tr = 0
            total_rec = 0
            sheets_updated: List[str] = []
            for sheet, path, txs, cats, transfers, recurring, tx_c, tr_c, rec_c in pending_updates:
                cats, _ = self._ensure_mesada_category(cats)
                self._write_complete_workbook(
                    txs,
                    cats,
                    sheet=sheet,
                    create_backup=True,
                    transfers=transfers,
                    recurring=recurring,
                )
                total_tx += tx_c
                total_tr += tr_c
                total_rec += rec_c
                sheets_updated.append(str(sheet.get("name") or path.stem))

            return {
                "transactions_updated": total_tx,
                "transfers_updated": total_tr,
                "recurring_updated": total_rec,
                "total_updated": total_tx + total_tr + total_rec,
                "sheets_updated": sheets_updated,
            }

    def list_backups(self) -> List[Dict[str, Any]]:
        try:
            sheet = self.config_manager.get_active_sheet()
            bdir = self.backups_dir
        except PermissionError:
            return []
        if not sheet or not bdir.exists():
            return []
        stem = Path(sheet["filename"]).stem
        files = sorted(bdir.glob(f"{stem}_backup_*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
        return [
            {
                "filename": f.name,
                "size_kb": round(f.stat().st_size / 1024.0, 1),
                "modified_at": datetime.fromtimestamp(f.stat().st_mtime).strftime("%d/%m/%Y %H:%M:%S"),
            }
            for f in files
        ]

    def restore_backup(self, backup_filename: str) -> Dict[str, Any]:
        """Restaura com segurança um backup rotativo para a planilha ativa (criando backup do estado atual antes)."""
        clean_name = str(backup_filename or "").strip()
        if (
            not clean_name
            or "/" in clean_name
            or "\\" in clean_name
            or ".." in clean_name
            or not clean_name.lower().endswith(".xlsx")
        ):
            raise ValueError("Nome de arquivo de backup inválido.")

        with self._lock:
            sheet = self._require_active_sheet()
            bdir = self.backups_dir.resolve()
            bfile = (bdir / clean_name).resolve()
            if bfile.parent != bdir or not bfile.exists() or not bfile.is_file():
                raise LookupError("Arquivo de backup não encontrado.")

            expected_prefix = f"{Path(sheet['filename']).stem}_backup_".lower()
            if not bfile.name.lower().startswith(expected_prefix):
                raise PermissionError("Este backup não pertence à planilha ativa selecionada.")

            _validate_xlsx_zip_safety(bfile)
            txs = self._read_transactions_from_path(bfile)
            cats = self._read_categories_from_path(bfile)
            transfers = self._read_transfers_from_path(bfile)
            recurring = self._read_recurring_from_path(bfile)
            cats = self._sync_categories_with_transactions(cats, txs)

            extra_years, summary_first_ym = self._read_summary_period_from_path(bfile)
            needed_years = sorted(
                set(int(y) for y in sheet["years"])
                | {int(t["Ano"]) for t in txs}
                | set(extra_years)
            )
            new_start_year = int(sheet["start_year"])
            new_start_month = int(sheet["start_month"])
            if txs:
                min_tx_ym = min((int(t["Ano"]), int(t["Mes_Num"])) for t in txs)
                if min_tx_ym < (new_start_year, new_start_month):
                    new_start_year, new_start_month = min_tx_ym
            if summary_first_ym and summary_first_ym < (new_start_year, new_start_month):
                new_start_year, new_start_month = summary_first_ym

            updated_sheet = self.config_manager.update_active_sheet_meta(
                {
                    "years": needed_years,
                    "start_year": new_start_year,
                    "start_month": new_start_month,
                }
            )
            self._write_complete_workbook(
                txs,
                cats,
                sheet=updated_sheet,
                create_backup=True,
                sync_onedrive_immediately=True,
                transfers=transfers,
                recurring=recurring,
            )
            return {
                "restored_backup": bfile.name,
                "transactions_count": len(txs),
                "sheet": updated_sheet,
            }

    # ------------------------------------------------------------------
    # Gravação Atômica + fsync + Backups + Espelhamento OneDrive (Planilha + Backups)
    # ------------------------------------------------------------------
    def _check_not_locked(self, target_path: Path) -> None:
        if not target_path.exists():
            return
        try:
            with target_path.open("r+b"):
                pass
        except PermissionError as exc:
            raise ExcelLockedError(
                f"O arquivo '{target_path.name}' está aberto no Excel ou bloqueado por outro programa. "
                "Feche a planilha no Excel e tente salvar novamente."
            ) from exc

    def _create_rotating_backup(self, target_path: Path) -> Optional[Path]:
        if not target_path.exists():
            return None
        bdir = self.backups_dir
        bdir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup_file = bdir / f"{target_path.stem}_backup_{stamp}.xlsx"
        shutil.copy2(target_path, backup_file)

        max_backups = self.config_manager.max_backups
        backups = sorted(
            bdir.glob(f"{target_path.stem}_backup_*.xlsx"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for old_file in backups[max_backups:]:
            try:
                old_file.unlink()
            except OSError:
                pass
        return backup_file

    def _sync_bytes_to_onedrive(
        self,
        workbook_bytes: bytes,
        od_target: Path,
        backup_bytes: Optional[bytes],
        backup_name: Optional[str],
        max_backups: int,
    ) -> bool:
        """Grava snapshot imutável (planilha + backup) atomicamente na pasta Organizy do OneDrive, sem deixar .tmp órfãos."""
        od_tmp: Optional[Path] = None
        od_btmp: Optional[Path] = None
        try:
            od_target.parent.mkdir(parents=True, exist_ok=True)
            od_tmp = od_target.with_name(f".{od_target.stem}_sync_{os.getpid()}_{threading.get_ident()}.xlsx")
            with od_tmp.open("wb") as fp:
                fp.write(workbook_bytes)
                fp.flush()
                os.fsync(fp.fileno())
            for attempt in range(3):
                try:
                    os.replace(od_tmp, od_target)
                    break
                except PermissionError:
                    if attempt == 2:
                        raise
                    time.sleep(0.06 * (attempt + 1))

            if backup_bytes and backup_name:
                od_bdir = od_target.parent / "backups"
                od_bdir.mkdir(parents=True, exist_ok=True)
                od_bfile = od_bdir / backup_name
                od_btmp = od_bdir / f".{backup_name}.{os.getpid()}.{threading.get_ident()}.tmp"
                with od_btmp.open("wb") as bfp:
                    bfp.write(backup_bytes)
                    bfp.flush()
                    os.fsync(bfp.fileno())
                for attempt in range(3):
                    try:
                        os.replace(od_btmp, od_bfile)
                        break
                    except PermissionError:
                        if attempt == 2:
                            raise
                        time.sleep(0.06 * (attempt + 1))

                od_backups = sorted(
                    od_bdir.glob(f"{od_target.stem}_backup_*.xlsx"),
                    key=lambda p: p.stat().st_mtime,
                    reverse=True,
                )
                for old_b in od_backups[max_backups:]:
                    try:
                        old_b.unlink()
                    except OSError:
                        pass
            return True
        except OSError:
            return False
        finally:
            for tmp_candidate in (od_tmp, od_btmp):
                if tmp_candidate and tmp_candidate.exists():
                    try:
                        tmp_candidate.unlink()
                    except OSError:
                        pass

    def _write_complete_workbook(
        self,
        transactions: List[Dict[str, Any]],
        categories: List[Dict[str, Any]],
        sheet: Dict[str, Any],
        create_backup: bool = True,
        sync_onedrive_immediately: bool = False,
        transfers: Optional[List[Dict[str, Any]]] = None,
        recurring: Optional[List[Dict[str, Any]]] = None,
    ) -> bool:
        target_path = self.config_manager.get_sheet_local_path(sheet)
        target_path.parent.mkdir(parents=True, exist_ok=True)
        self._check_not_locked(target_path)

        # Preserva Transferencias e Fixos_Mensais existentes caso o chamador não os tenha passado
        if transfers is None:
            transfers = self._read_transfers_cached(target_path) if target_path.exists() else []
        if recurring is None:
            recurring = self._read_recurring_cached(target_path) if target_path.exists() else []

        backup_created: Optional[Path] = None
        if create_backup and target_path.exists():
            backup_created = self._create_rotating_backup(target_path)

        start_year = int(sheet["start_year"])
        start_month = int(sheet["start_month"])
        configured_years = sorted(set(int(y) for y in sheet["years"]))
        until_year = max(configured_years)

        rollover_series = compute_rollover_series(
            transactions,
            start_year=start_year,
            start_month=start_month,
            until_year=until_year,
            until_month=12,
            allowed_years=configured_years,
        )

        wb = openpyxl.Workbook()
        ws_base = wb.active
        ws_base.title = BASE_SHEET
        self._populate_base_sheet(ws_base, transactions)

        ws_cat = wb.create_sheet(title=CATEGORIES_SHEET)
        self._populate_categories_sheet(ws_cat, categories)

        ws_cal = wb.create_sheet(title=CALENDAR_SHEET)
        self._populate_calendar_sheet(ws_cal, configured_years, start_year, start_month)

        ws_summary = wb.create_sheet(title=SUMMARY_SHEET)
        self._populate_summary_sheet(ws_summary, rollover_series)

        ws_transfers = wb.create_sheet(title=TRANSFERS_SHEET)
        self._populate_transfers_sheet(ws_transfers, transfers)

        ws_recurring = wb.create_sheet(title=RECURRING_SHEET)
        self._populate_recurring_sheet(ws_recurring, recurring)

        rollover_map = {(r["Ano"], r["Mes_Num"]): r for r in rollover_series}
        months_with_txs: Dict[Tuple[int, int], List[Dict[str, Any]]] = {}
        for tx in transactions:
            ym = (int(tx["Ano"]), int(tx["Mes_Num"]))
            months_with_txs.setdefault(ym, []).append(tx)

        for ym in sorted(months_with_txs.keys()):
            year, month = ym
            sheet_name = format_month_sheet_name(year, month)
            ws_month = wb.create_sheet(title=sheet_name)
            month_txs = sorted(months_with_txs[ym], key=lambda t: (t["Data"], int(t["ID"])))
            month_roll = rollover_map.get(
                ym,
                {
                    "Saldo_Anterior_Transportado": 0.0,
                    "Total_Receitas": 0.0,
                    "Total_Despesas": 0.0,
                    "Resultado_Do_Mes": 0.0,
                    "Saldo_Final_Acumulado": 0.0,
                    "Taxa_Poupanca": 0.0,
                },
            )
            self._populate_monthly_mirror_sheet(ws_month, year, month, month_roll, month_txs)

        # Serializa o Workbook uma única vez em memória e fecha handles imediatamente
        buf = io.BytesIO()
        try:
            wb.save(buf)
        finally:
            wb.close()
        wb_bytes = buf.getvalue()

        tmp_path = target_path.with_name(f".{target_path.stem}_tmp_{os.getpid()}_{threading.get_ident()}.xlsx")
        try:
            with tmp_path.open("wb") as fp:
                fp.write(wb_bytes)
                fp.flush()
                os.fsync(fp.fileno())
            os.replace(tmp_path, target_path)
        except PermissionError as exc:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
            raise ExcelLockedError(
                f"Não foi possível salvar '{target_path.name}' porque o arquivo está aberto no Excel. "
                "Feche a planilha e tente novamente."
            ) from exc
        except Exception:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
            raise

        # Atualiza imediatamente cache em memória com os dados já prontos!
        st = target_path.stat()
        key = str(target_path.resolve())
        self._tx_cache[key] = (st.st_mtime_ns, st.st_size, [dict(t) for t in transactions])
        self._cat_cache[key] = (st.st_mtime_ns, st.st_size, [dict(c) for c in categories])
        self._transfer_cache[key] = (st.st_mtime_ns, st.st_size, [dict(tr) for tr in transfers])
        self._recurring_cache[key] = (st.st_mtime_ns, st.st_size, [dict(r) for r in recurring])

        # Reaproveita o mesmo snapshot imutável em memória para sincronização com o OneDrive (zero releitura!)
        od_target = self.config_manager.get_sheet_onedrive_path(sheet)
        if not od_target:
            return False

        bkp_bytes = backup_created.read_bytes() if (backup_created and backup_created.exists()) else None
        bkp_name = backup_created.name if backup_created else None
        max_backups = self.config_manager.max_backups

        if sync_onedrive_immediately:
            return self._sync_bytes_to_onedrive(wb_bytes, od_target, bkp_bytes, bkp_name, max_backups)

        self._pending_futures = [f for f in self._pending_futures if not f.done()]
        fut = self._sync_executor.submit(
            self._sync_bytes_to_onedrive, wb_bytes, od_target, bkp_bytes, bkp_name, max_backups
        )
        self._pending_futures.append(fut)
        return True

    def _style_header_row(self, ws, columns: List[str], row_idx: int = 1) -> None:
        ws.row_dimensions[row_idx].height = 24
        for col_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=col_name)
            cell.fill = _HEADER_FILL
            cell.font = _HEADER_FONT
            cell.alignment = _ALIGN_CENTER
            cell.border = _CELL_BORDER

    def _attach_table(self, ws, table_name: str, num_cols: int, num_rows: int) -> None:
        if num_rows < 1:
            ws.auto_filter.ref = f"A1:{get_column_letter(num_cols)}1"
            return
        ref = f"A1:{get_column_letter(num_cols)}{num_rows + 1}"
        tab = Table(displayName=table_name, ref=ref)
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tab)

    def _populate_base_sheet(self, ws, transactions: List[Dict[str, Any]]) -> None:
        ws.views.sheetView[0].showGridLines = True
        self._style_header_row(ws, BASE_COLUMNS, row_idx=1)

        for r_idx, tx in enumerate(transactions, start=2):
            dt = parse_date(tx["Data"])
            values = [
                int(tx["ID"]),
                str(tx.get("ID_Grupo_Parcela") or ""),
                dt,
                dt.year,
                dt.month,
                MONTH_NAMES_PT[dt.month],
                tx["Tipo"],
                tx["Categoria"],
                tx["Descricao"],
                tx["Forma_Pagamento"],
                tx["Banco_Cartao"],
                tx["Parcela"],
                tx["Status"],
                round(float(tx["Valor"]), 2),
            ]
            for c_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if c_idx in (2, 6, 7, 8, 9, 10, 11, 12, 13):
                    _assign_safe_text(cell, val)
                else:
                    cell.value = val
                cell.font = _DATA_FONT
                cell.border = _CELL_BORDER
                if c_idx == 3:
                    cell.number_format = _DATE_FMT
                    cell.alignment = _ALIGN_CENTER
                elif c_idx in (1, 4, 5, 12):
                    cell.alignment = _ALIGN_CENTER
                elif c_idx == 14:
                    cell.number_format = _CURRENCY_FMT
                    cell.alignment = _ALIGN_RIGHT

        ws.freeze_panes = "A2"
        self._attach_table(ws, "tblBaseDados", len(BASE_COLUMNS), len(transactions))
        _apply_fixed_widths(ws, _BASE_COL_WIDTHS)

    def _populate_categories_sheet(self, ws, categories: List[Dict[str, Any]]) -> None:
        self._style_header_row(ws, CATEGORY_COLUMNS, row_idx=1)
        for r_idx, cat in enumerate(categories, start=2):
            values = [
                int(cat["ID_Categoria"]),
                cat["Categoria"],
                cat["Tipo"],
                cat["Cor_Hex"],
                cat.get("Ativo", "Sim"),
            ]
            for c_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if c_idx in (2, 3, 4, 5):
                    _assign_safe_text(cell, val)
                else:
                    cell.value = val
                cell.font = _DATA_FONT
                cell.border = _CELL_BORDER
                if c_idx in (1, 3, 4, 5):
                    cell.alignment = _ALIGN_CENTER
        ws.freeze_panes = "A2"
        self._attach_table(ws, "tblCategorias", len(CATEGORY_COLUMNS), len(categories))
        _apply_fixed_widths(ws, _CAT_COL_WIDTHS)

    def _populate_calendar_sheet(
        self, ws, configured_years: List[int], start_year: int, start_month: int
    ) -> None:
        self._style_header_row(ws, CALENDAR_COLUMNS, row_idx=1)
        row_idx = 2
        for yr in sorted(set(configured_years)):
            first_month = start_month if yr == start_year else 1
            cache_key = (yr, first_month)
            cached_rows = _CALENDAR_ROWS_CACHE.get(cache_key)
            if cached_rows is None:
                built: List[list] = []
                cur = date(yr, first_month, 1)
                end_dt = date(yr, 12, 31)
                while cur <= end_dt:
                    m = cur.month
                    quarter = f"T{((m - 1) // 3) + 1}"
                    is_weekend = "Sim" if cur.weekday() >= 5 else "Não"
                    built.append(
                        [
                            cur,
                            cur.year,
                            m,
                            MONTH_NAMES_PT[m],
                            MONTH_ABBR_PT[m],
                            f"{cur.year}-{m:02d}",
                            format_month_sheet_name(cur.year, m),
                            quarter,
                            cur.day,
                            WEEKDAY_NAMES_PT[cur.weekday()],
                            is_weekend,
                        ]
                    )
                    cur += timedelta(days=1)
                _CALENDAR_ROWS_CACHE[cache_key] = built
                cached_rows = built

            for cal_row in cached_rows:
                ws.append(cal_row)
                ws.cell(row=row_idx, column=1).number_format = _DATE_FMT
                row_idx += 1

        ws.freeze_panes = "A2"
        self._attach_table(ws, "tblCalendario", len(CALENDAR_COLUMNS), row_idx - 2)
        _apply_fixed_widths(ws, _CAL_COL_WIDTHS)

    def _populate_summary_sheet(self, ws, rollover_series: List[Dict[str, Any]]) -> None:
        self._style_header_row(ws, SUMMARY_COLUMNS, row_idx=1)
        for r_idx, row in enumerate(rollover_series, start=2):
            vals = [
                row["Ano"],
                row["Mes_Num"],
                row["Mes_Nome"],
                round(float(row["Saldo_Anterior_Transportado"]), 2),
                round(float(row["Total_Receitas"]), 2),
                round(float(row["Total_Despesas"]), 2),
                round(float(row["Resultado_Do_Mes"]), 2),
                round(float(row["Saldo_Final_Acumulado"]), 2),
                float(row["Taxa_Poupanca"]),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = _DATA_FONT
                cell.border = _CELL_BORDER
                if c_idx in (1, 2):
                    cell.alignment = _ALIGN_CENTER
                elif c_idx in (4, 5, 6, 7, 8):
                    cell.number_format = _CURRENCY_FMT
                    cell.alignment = _ALIGN_RIGHT
                elif c_idx == 9:
                    cell.number_format = _PERCENT_FMT
                    cell.alignment = _ALIGN_RIGHT

        ws.freeze_panes = "A2"
        self._attach_table(ws, "tblResumoAnual", len(SUMMARY_COLUMNS), len(rollover_series))
        _apply_fixed_widths(ws, _SUM_COL_WIDTHS)

    def _populate_monthly_mirror_sheet(
        self,
        ws,
        year: int,
        month: int,
        roll_row: Dict[str, Any],
        month_txs: List[Dict[str, Any]],
    ) -> None:
        ws.views.sheetView[0].showGridLines = True

        ws.merge_cells("A1:K1")
        title_cell = ws["A1"]
        title_cell.value = f"ORGANIZY — {MONTH_NAMES_PT[month].upper()} / {year}"
        title_cell.fill = _TITLE_FILL
        title_cell.font = _TITLE_FONT
        title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 30

        kpis = [
            ("Saldo Anterior Transportado", roll_row["Saldo_Anterior_Transportado"], _CURRENCY_FMT, True),
            ("Total de Receitas", roll_row["Total_Receitas"], _CURRENCY_FMT, False),
            ("Total de Despesas", roll_row["Total_Despesas"], _CURRENCY_FMT, False),
            ("Resultado do Mês", roll_row["Resultado_Do_Mes"], _CURRENCY_FMT, True),
            ("Saldo Final Transportado", roll_row["Saldo_Final_Acumulado"], _CURRENCY_FMT, True),
            ("Taxa de Poupança", roll_row["Taxa_Poupanca"], _PERCENT_FMT, False),
        ]
        ws.row_dimensions[3].height = 20
        ws.row_dimensions[4].height = 24
        for idx, (label, val, num_fmt, color_by_sign) in enumerate(kpis, start=1):
            lbl = ws.cell(row=3, column=idx, value=label)
            lbl.fill = _KPI_LABEL_FILL
            lbl.font = _KPI_LABEL_FONT
            lbl.alignment = _ALIGN_CENTER
            lbl.border = _CELL_BORDER

            vcell = ws.cell(row=4, column=idx, value=round(float(val), 4))
            vcell.number_format = num_fmt
            vcell.alignment = _ALIGN_RIGHT
            vcell.border = _CELL_BORDER
            if color_by_sign:
                vcell.font = _POSITIVE_FONT if float(val) >= 0 else _NEGATIVE_FONT
            else:
                vcell.font = _KPI_VALUE_FONT

        mirror_headers = [
            "Data", "Tipo", "Categoria", "Descrição", "Forma de Pagamento",
            "Banco / Cartão", "Parcela", "Status", "Valor", "ID", "Grupo Parcela",
        ]
        self._style_header_row(ws, mirror_headers, row_idx=6)

        row_idx = 7
        for tx in month_txs:
            dt = parse_date(tx["Data"])
            is_income = tx["Tipo"] == "Receita"
            vals = [
                dt, tx["Tipo"], tx["Categoria"], tx["Descricao"],
                tx["Forma_Pagamento"], tx["Banco_Cartao"], tx["Parcela"],
                tx["Status"], round(float(tx["Valor"]), 2),
                int(tx["ID"]), str(tx.get("ID_Grupo_Parcela") or ""),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row=row_idx, column=c_idx)
                if c_idx in (2, 3, 4, 5, 6, 7, 8, 11):
                    _assign_safe_text(cell, val)
                else:
                    cell.value = val
                cell.border = _CELL_BORDER
                cell.font = _DATA_FONT
                if c_idx == 1:
                    cell.number_format = _DATE_FMT
                    cell.alignment = _ALIGN_CENTER
                elif c_idx == 2:
                    cell.fill = _INCOME_FILL if is_income else _EXPENSE_FILL
                    cell.font = _INCOME_FONT if is_income else _EXPENSE_FONT
                    cell.alignment = _ALIGN_CENTER
                elif c_idx in (5, 6, 7, 8, 10, 11):
                    cell.alignment = _ALIGN_CENTER
                elif c_idx == 9:
                    cell.number_format = _CURRENCY_FMT
                    cell.alignment = _ALIGN_RIGHT
                    cell.font = _INCOME_FONT if is_income else _EXPENSE_FONT
            row_idx += 1

        ws.cell(row=row_idx, column=1, value="Resumo de Lançamentos").font = _TOTAL_FONT
        ws.cell(row=row_idx, column=2, value=f"{len(month_txs)} item(ns)").font = _TOTAL_FONT
        ws.cell(row=row_idx, column=8, value="Resultado do Mês:").font = _TOTAL_FONT
        ws.cell(row=row_idx, column=8).alignment = _ALIGN_RIGHT
        res_cell = ws.cell(row=row_idx, column=9, value=round(float(roll_row["Resultado_Do_Mes"]), 2))
        res_cell.number_format = _CURRENCY_FMT
        res_cell.font = _POSITIVE_FONT if float(roll_row["Resultado_Do_Mes"]) >= 0 else _NEGATIVE_FONT
        res_cell.alignment = _ALIGN_RIGHT
        for c_idx in range(1, len(mirror_headers) + 1):
            c = ws.cell(row=row_idx, column=c_idx)
            c.fill = _TOTAL_FILL
            c.border = _CELL_BORDER

        ws.freeze_panes = "A7"
        _apply_fixed_widths(ws, _MIRROR_COL_WIDTHS)

    def _populate_transfers_sheet(self, ws, transfers: List[Dict[str, Any]]) -> None:
        ws.views.sheetView[0].showGridLines = True
        self._style_header_row(ws, TRANSFER_COLUMNS, row_idx=1)
        for r_idx, tr in enumerate(transfers, start=2):
            dt = parse_date(tr["Data"])
            vals = [
                int(tr["ID"]),
                dt,
                str(tr["Origem"]),
                str(tr["Destino"]),
                round(float(tr["Valor"]), 2),
                str(tr.get("Descricao") or ""),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if c_idx in (3, 4, 6):
                    _assign_safe_text(cell, val)
                else:
                    cell.value = val
                cell.font = _DATA_FONT
                cell.border = _CELL_BORDER
                if c_idx == 1:
                    cell.alignment = _ALIGN_CENTER
                elif c_idx == 2:
                    cell.number_format = _DATE_FMT
                    cell.alignment = _ALIGN_CENTER
                elif c_idx in (3, 4):
                    cell.alignment = _ALIGN_CENTER
                elif c_idx == 5:
                    cell.number_format = _CURRENCY_FMT
                    cell.alignment = _ALIGN_RIGHT
        ws.freeze_panes = "A2"
        self._attach_table(ws, "tblTransferencias", len(TRANSFER_COLUMNS), len(transfers))
        _apply_fixed_widths(ws, _TRANSFER_COL_WIDTHS)

    def _populate_recurring_sheet(self, ws, recurring_items: List[Dict[str, Any]]) -> None:
        ws.views.sheetView[0].showGridLines = True
        self._style_header_row(ws, RECURRING_COLUMNS, row_idx=1)
        for r_idx, rec in enumerate(recurring_items, start=2):
            dt_ini = parse_date(rec["Data_Inicio"])
            vals = [
                int(rec["ID_Fixo"]),
                str(rec["Tipo"]),
                str(rec["Titulo"]),
                str(rec.get("Descricao") or ""),
                str(rec["Categoria"]),
                round(float(rec["Valor"]), 2),
                str(rec["Forma_Pagamento"]),
                str(rec["Banco_Cartao"]),
                dt_ini,
                int(rec.get("Dia_Vencimento") or dt_ini.day),
                str(rec.get("Status_Padrao") or "Pendente"),
                str(rec.get("Ativo") or "Sim"),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if c_idx in (2, 3, 4, 5, 7, 8, 11, 12):
                    _assign_safe_text(cell, val)
                else:
                    cell.value = val
                cell.font = _DATA_FONT
                cell.border = _CELL_BORDER
                if c_idx in (1, 2, 7, 8, 10, 11, 12):
                    cell.alignment = _ALIGN_CENTER
                elif c_idx == 6:
                    cell.number_format = _CURRENCY_FMT
                    cell.alignment = _ALIGN_RIGHT
                elif c_idx == 9:
                    cell.number_format = _DATE_FMT
                    cell.alignment = _ALIGN_CENTER
        ws.freeze_panes = "A2"
        self._attach_table(ws, "tblFixosMensais", len(RECURRING_COLUMNS), len(recurring_items))
        _apply_fixed_widths(ws, _RECURRING_COL_WIDTHS)
