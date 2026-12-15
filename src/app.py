"""Servidor Flask local do Organizy (Contas Microsoft do aparelho, sem PIN, OneDrive isolado)."""

from __future__ import annotations

import gc
import hmac
import logging
import os
import secrets
import threading
import time
from datetime import date
from functools import wraps
from pathlib import Path
from typing import Any, Dict, Optional
from urllib.parse import urlsplit

from flask import Flask, jsonify, make_response, redirect, render_template, request
from werkzeug.exceptions import HTTPException

from .config_manager import ConfigManager, FileLockedConflictError, get_resource_dir
from .constants import MONTH_NAMES_PT
from .excel_manager import ExcelDatabaseManager, ExcelLockedError
from .finance_engine import compute_annual_dashboard, compute_monthly_dashboard
from .microsoft_account import (
    close_excel_workbooks_or_process,
    detect_microsoft_accounts,
    is_excel_running,
    open_windows_microsoft_signin,
)


def _parse_int(value: Any, label: str, default: Optional[int] = None) -> Optional[int]:
    """Converte parâmetros inteiros com segurança (bloqueando booleanos, listas e tipos inválidos com 400)."""
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return default
    if isinstance(value, bool):
        raise ValueError(f"Valor inválido para '{label}'. Informe um número inteiro.")
    try:
        return int(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Valor inválido para '{label}'. Informe um número inteiro.") from exc


def create_app(
    project_root: Path | str | None = None,
    launch_nonce: Optional[str] = None,
) -> Flask:
    """Cria e configura a aplicação Flask do Organizy."""
    res_dir = get_resource_dir()
    app = Flask(
        __name__,
        template_folder=str(res_dir / "templates"),
        static_folder=str(res_dir / "static"),
    )
    app.config["JSON_AS_ASCII"] = False
    app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024  # 2 MB anti-DoS

    cfg_manager = ConfigManager(project_root=project_root)
    db_manager = ExcelDatabaseManager(cfg_manager)

    app.config["CONFIG_MANAGER"] = cfg_manager
    app.config["DB_MANAGER"] = db_manager
    app.config["API_TOKEN"] = secrets.token_urlsafe(32)
    app.config["REQUIRE_DESKTOP_SESSION"] = bool(launch_nonce)
    app.config["LAUNCH_NONCE"] = launch_nonce
    app.config["DESKTOP_SESSION_SECRET"] = secrets.token_urlsafe(32)

    _SESSION_COOKIE_NAME = "__organizy_session"
    _ALLOWED_LOCAL_HOSTS = ("127.0.0.1", "localhost", "::1")
    _handshake_lock = threading.Lock()
    _cooldown_lock = threading.Lock()
    _last_action_ts: Dict[str, float] = {}

    def rate_limit(action_key: str, min_interval_sec: float = 1.0):
        """Impede disparo abusivo de rotas sensíveis do sistema (subprocessos/janelas)."""
        def decorator(fn):
            @wraps(fn)
            def wrapper(*args, **kwargs):
                now = time.monotonic()
                with _cooldown_lock:
                    prev = _last_action_ts.get(action_key, 0.0)
                    if (now - prev) < min_interval_sec:
                        return (
                            jsonify(
                                {
                                    "error": "Aguarde um instante antes de repetir esta ação.",
                                    "code": "RATE_LIMITED",
                                }
                            ),
                            429,
                        )
                    _last_action_ts[action_key] = now
                return fn(*args, **kwargs)
            return wrapper
        return decorator

    @app.before_request
    def enforce_local_security():
        # 1. Bloqueia DNS Rebinding aceitando estritamente hosts locais (IPv4 e IPv6 [::1])
        raw_host = (request.host or "").strip()
        parsed_host = (urlsplit(f"//{raw_host}").hostname or "").lower()
        if parsed_host not in _ALLOWED_LOCAL_HOSTS:
            return jsonify({"error": "Origem de host não autorizada.", "code": "FORBIDDEN_HOST"}), 403

        # 2. Bloqueia qualquer requisição cross-site sinalizada por motores Chromium/WebView2
        sec_fetch_site = (request.headers.get("Sec-Fetch-Site") or "").strip().lower()
        if sec_fetch_site and sec_fetch_site not in ("same-origin", "none"):
            return jsonify({"error": "Requisição entre origens bloqueada.", "code": "FORBIDDEN_FETCH_SITE"}), 403

        # 3. Valida cabeçalhos Origin e Referer em requisições mutáveis
        if request.method in ("POST", "PUT", "PATCH", "DELETE"):
            for hdr_name in ("Origin", "Referer"):
                hdr_val = (request.headers.get(hdr_name) or "").strip()
                if hdr_val:
                    hdr_host = (urlsplit(hdr_val).hostname or "").lower()
                    if hdr_host not in _ALLOWED_LOCAL_HOSTS:
                        return jsonify({"error": f"Cabeçalho {hdr_name} não autorizado.", "code": "FORBIDDEN_ORIGIN"}), 403

        # 4. Handshake criptográfico exclusivo da janela PyWebView (impede que outros processos locais acessem GET / ou /api/*)
        if app.config.get("REQUIRE_DESKTOP_SESSION"):
            cookie_val = request.cookies.get(_SESSION_COOKIE_NAME, "")
            expected_cookie = app.config["DESKTOP_SESSION_SECRET"]
            has_valid_cookie = bool(cookie_val) and hmac.compare_digest(cookie_val, expected_cookie)

            if not has_valid_cookie:
                if request.method == "GET" and request.path == "/":
                    sent_launch = (request.args.get("launch") or "").strip()
                    with _handshake_lock:
                        active_nonce = app.config.get("LAUNCH_NONCE")
                        if active_nonce and sent_launch and hmac.compare_digest(sent_launch, active_nonce):
                            resp = make_response(redirect("/"))
                            resp.set_cookie(
                                _SESSION_COOKIE_NAME,
                                expected_cookie,
                                httponly=True,
                                samesite="Strict",
                                path="/",
                            )
                            resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
                            return resp
                return (
                    jsonify(
                        {
                            "error": "Acesso restrito exclusivamente à janela oficial do aplicativo Organizy.",
                            "code": "FORBIDDEN_CLIENT",
                        }
                    ),
                    403,
                )

            # Assim que a janela oficial confirma o recebimento do cookie HttpOnly, queima o nonce de inicialização permanentemente
            if app.config.get("LAUNCH_NONCE") is not None:
                with _handshake_lock:
                    app.config["LAUNCH_NONCE"] = None

        # 5. Exige token efêmero de sessão em todas as rotas da API (dupla barreira anti-CSRF)
        if request.path.startswith("/api/"):
            sent_token = request.headers.get("X-Organizy-Token", "")
            expected = app.config["API_TOKEN"]
            if not sent_token or not hmac.compare_digest(sent_token, expected):
                return jsonify({"error": "Token de sessão ausente ou inválido.", "code": "INVALID_TOKEN"}), 403

    @app.after_request
    def add_security_headers(response):
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["X-Frame-Options"] = "DENY"
        response.headers["Referrer-Policy"] = "no-referrer"
        response.headers["Cross-Origin-Opener-Policy"] = "same-origin"
        response.headers["Cross-Origin-Resource-Policy"] = "same-origin"
        response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=(), payment=(), usb=()"
        response.headers["Content-Security-Policy"] = (
            "default-src 'self'; "
            "img-src 'self' data: blob:; "
            "style-src 'self' 'unsafe-inline'; "
            "script-src 'self'; "
            "connect-src 'self'; "
            "object-src 'none'; "
            "base-uri 'self'; "
            "form-action 'self'; "
            "frame-ancestors 'none'"
        )
        if request.path == "/" or request.path.startswith("/api/"):
            response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        return response

    @app.errorhandler(ExcelLockedError)
    def handle_excel_locked(err: ExcelLockedError):
        return (
            jsonify(
                {
                    "error": str(err),
                    "code": "EXCEL_LOCKED",
                    "excel_running": is_excel_running(),
                }
            ),
            423,
        )

    @app.errorhandler(FileLockedConflictError)
    def handle_file_locked_conflict(err: FileLockedConflictError):
        return (
            jsonify(
                {
                    "error": str(err),
                    "code": "EXCEL_LOCKED",
                    "excel_running": is_excel_running(),
                }
            ),
            423,
        )

    @app.errorhandler(PermissionError)
    def handle_permission_error(err: PermissionError):
        return jsonify({"error": str(err), "code": "AUTH_DENIED"}), 403

    @app.errorhandler(ValueError)
    def handle_value_error(err: ValueError):
        return jsonify({"error": str(err), "code": "VALIDATION_ERROR"}), 400

    @app.errorhandler(LookupError)
    def handle_lookup_error(err: LookupError):
        return jsonify({"error": str(err), "code": "NOT_FOUND"}), 404

    @app.errorhandler(413)
    def handle_payload_too_large(_err):
        return jsonify({"error": "Dados enviados excedem o limite máximo de 2 MB.", "code": "PAYLOAD_TOO_LARGE"}), 413

    @app.errorhandler(Exception)
    def handle_unexpected_exception(err: Exception):
        if isinstance(err, HTTPException):
            return err
        logging.getLogger("organizy").exception("Erro interno inesperado no Organizy")
        return (
            jsonify(
                {
                    "error": "Ocorreu um erro interno inesperado ao processar sua solicitação.",
                    "code": "INTERNAL_ERROR",
                }
            ),
            500,
        )

    def require_account(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            if cfg_manager.get_active_account() is None:
                return (
                    jsonify(
                        {
                            "error": "Conecte-se a uma conta Microsoft do aparelho para acessar seus dados.",
                            "code": "AUTH_REQUIRED",
                        }
                    ),
                    401,
                )
            return fn(*args, **kwargs)

        return wrapper

    def _current_date_payload() -> Dict[str, Any]:
        today = date.today()
        return {
            "year": today.year,
            "month": today.month,
            "day": today.day,
            "month_name": MONTH_NAMES_PT[today.month],
            "label": f"{MONTH_NAMES_PT[today.month]} / {today.year}",
        }

    def _build_session_payload(force_detect: bool = False) -> Dict[str, Any]:
        active = cfg_manager.get_active_account()
        accounts = cfg_manager.list_accounts_public()
        ms_env = detect_microsoft_accounts(force_refresh=force_detect)

        linked_emails = {a["email"].lower() for a in accounts}
        available_to_add = [
            d
            for d in ms_env["detected_accounts"]
            if d["email"].lower() not in linked_emails
        ]

        sheets = []
        active_sheet = None
        if active:
            prof = cfg_manager.load_user_profile()
            sheets = prof["sheets"]
            active_sheet = cfg_manager.get_active_sheet()

        is_authenticated = active is not None
        needs_first_sheet = is_authenticated and len(sheets) == 0

        return {
            "app_name": "Organizy",
            "tagline": "Uma nova visão de planejamento financeiro pessoal",
            "logo_url": "/static/img/logo.png",
            "is_authenticated": is_authenticated,
            "skip_welcome": is_authenticated,
            "needs_first_sheet": needs_first_sheet,
            "active_account": (
                {
                    "user_id": active["user_id"],
                    "email": active["email"],
                    "display_name": active["display_name"],
                    "onedrive_root": active.get("onedrive_root"),
                    "onedrive_organizy_dir": active.get("onedrive_organizy_dir"),
                    "is_active": True,
                }
                if active
                else None
            ),
            "accounts": accounts,
            "available_device_accounts_to_add": available_to_add,
            "sheets": sheets,
            "active_sheet": active_sheet,
            "microsoft_env": ms_env,
            "current_date": _current_date_payload(),
        }

    @app.route("/")
    def index():
        return render_template("index.html", api_token=app.config["API_TOKEN"])

    # ------------------------------------------------------------------
    # Sessão, Tela de Entrada e Contas Microsoft do Aparelho (Sem PIN)
    # ------------------------------------------------------------------
    @app.route("/api/session", methods=["GET"])
    def api_session():
        force = request.args.get("refresh", "") in ("1", "true")
        return jsonify(_build_session_payload(force_detect=force))

    @app.route("/api/accounts/detect", methods=["GET"])
    def api_detect_accounts():
        return jsonify(detect_microsoft_accounts(force_refresh=True))

    @app.route("/api/accounts/open-microsoft-login", methods=["POST"])
    @rate_limit("open_ms_login", min_interval_sec=1.2)
    def api_open_microsoft_login():
        opened = open_windows_microsoft_signin()
        return jsonify({"opened": opened})

    @app.route("/api/accounts/connect", methods=["POST"])
    def api_connect_account():
        payload = request.get_json(silent=True) or {}
        email = str(payload.get("email") or "").strip()
        account = cfg_manager.connect_device_account(email=email)
        db_manager.invalidate_cache()
        pulled_sheets = db_manager.discover_onedrive_sheets_for_active_user()
        session_data = _build_session_payload()
        session_data["connected_account"] = account
        session_data["pulled_from_onedrive"] = len(pulled_sheets)
        return jsonify(session_data), 200

    @app.route("/api/accounts/switch", methods=["POST"])
    def api_switch_account():
        payload = request.get_json(silent=True) or {}
        user_id = str(payload.get("user_id") or "").strip()
        if not user_id:
            raise ValueError("Selecione a conta para alternar.")
        db_manager.wait_pending_writes()
        cfg_manager.switch_account(user_id=user_id)
        db_manager.invalidate_cache()
        pulled = db_manager.discover_onedrive_sheets_for_active_user()
        session_data = _build_session_payload()
        session_data["pulled_from_onedrive"] = len(pulled)
        return jsonify(session_data), 200

    @app.route("/api/accounts/<user_id>", methods=["DELETE"])
    def api_remove_account(user_id: str):
        payload = request.get_json(silent=True) or {}
        delete_data = bool(payload.get("delete_data", False))
        confirmation_text = str(payload.get("confirmation_text") or "")

        # Aguarda qualquer sincronização pendente antes de limpar diretórios
        db_manager.wait_pending_writes()
        db_manager.invalidate_cache()
        result = cfg_manager.remove_account(
            user_id=user_id,
            delete_data=delete_data,
            confirmation_text=confirmation_text,
        )
        pulled_sheets = []
        if result.get("switched_active") and result.get("active_user_id"):
            pulled_sheets = db_manager.discover_onedrive_sheets_for_active_user()
        return jsonify(
            {
                **result,
                "pulled_from_onedrive": len(pulled_sheets),
                "session": _build_session_payload(),
            }
        ), 200

    @app.route("/api/accounts/signout", methods=["POST"])
    def api_signout():
        db_manager.wait_pending_writes()
        cfg_manager.sign_out_active()
        db_manager.invalidate_cache()
        return jsonify(_build_session_payload()), 200

    # ------------------------------------------------------------------
    # Planilhas do Usuário Ativo
    # ------------------------------------------------------------------
    @app.route("/api/sheets", methods=["GET", "POST"])
    @require_account
    def api_sheets():
        if request.method == "GET":
            prof = cfg_manager.load_user_profile()
            return jsonify(
                {
                    "sheets": prof["sheets"],
                    "active_sheet": cfg_manager.get_active_sheet(),
                }
            )
        payload = request.get_json(silent=True) or {}
        today = date.today()
        created = db_manager.create_user_sheet(
            name=payload.get("name", ""),
            start_year=_parse_int(payload.get("start_year"), "Ano inicial", default=today.year) or today.year,
            start_month=_parse_int(payload.get("start_month"), "Mês inicial", default=today.month) or today.month,
        )
        return jsonify(created), 201

    @app.route("/api/sheets/<sheet_id>/select", methods=["POST"])
    @require_account
    def api_select_sheet(sheet_id: str):
        sheet = cfg_manager.select_sheet(sheet_id)
        db_manager.ensure_active_workbook_exists()
        return jsonify({"active_sheet": sheet}), 200

    @app.route("/api/sheets/<sheet_id>", methods=["DELETE"])
    @require_account
    def api_delete_sheet(sheet_id: str):
        db_manager.wait_pending_writes()
        res = db_manager.delete_user_sheet(sheet_id)
        return jsonify(res), 200

    # ------------------------------------------------------------------
    # Bootstrap & Dashboards
    # ------------------------------------------------------------------
    @app.route("/api/bootstrap", methods=["GET"])
    @require_account
    def api_bootstrap():
        global_cfg = cfg_manager.load_global_config()
        prof = cfg_manager.load_user_profile()
        session_info = _build_session_payload()
        active_acc = session_info["active_account"]
        active_sheet = session_info["active_sheet"]

        if not active_sheet:
            return jsonify(
                {
                    "app_name": "Organizy",
                    "needs_first_sheet": True,
                    "active_account": session_info["active_account"],
                    "accounts": session_info["accounts"],
                    "available_device_accounts_to_add": session_info["available_device_accounts_to_add"],
                    "sheets": [],
                    "active_sheet": None,
                    "config": {
                        "database_dir": global_cfg["database_dir"],
                        "max_backups": global_cfg["max_backups"],
                        "banks": prof["banks"],
                        "card_closing_days": prof["card_closing_days"],
                        "onedrive_root": active_acc.get("onedrive_root") if active_acc else None,
                        "onedrive_organizy_dir": active_acc.get("onedrive_organizy_dir") if active_acc else None,
                    },
                    "categories": [],
                    "years_summary": [],
                    "available_years": [],
                    "backups": [],
                    "backups_total": 0,
                    "current_date": session_info["current_date"],
                }
            )

        txs = db_manager.load_transactions()
        cats = db_manager.load_categories()
        years_summary = db_manager.get_years_summary_from_txs(txs)
        available_years = [item["year"] for item in years_summary]
        backups = db_manager.list_backups()

        return jsonify(
            {
                "app_name": "Organizy",
                "needs_first_sheet": False,
                "active_account": session_info["active_account"],
                "accounts": session_info["accounts"],
                "available_device_accounts_to_add": session_info["available_device_accounts_to_add"],
                "sheets": prof["sheets"],
                "active_sheet": active_sheet,
                "config": {
                    "database_dir": global_cfg["database_dir"],
                    "max_backups": global_cfg["max_backups"],
                    "banks": prof["banks"],
                    "card_closing_days": prof["card_closing_days"],
                    "excel_filename": active_sheet["filename"],
                    "excel_path": str(cfg_manager.get_sheet_local_path(active_sheet)),
                    "onedrive_root": active_acc.get("onedrive_root") if active_acc else None,
                    "onedrive_organizy_dir": active_acc.get("onedrive_organizy_dir") if active_acc else None,
                    "onedrive_excel_path": str(cfg_manager.get_sheet_onedrive_path(active_sheet) or ""),
                    "backups_dir": str(cfg_manager.backups_dir),
                },
                "categories": cats,
                "years_summary": years_summary,
                "available_years": available_years,
                "start_year": int(active_sheet["start_year"]),
                "start_month": int(active_sheet["start_month"]),
                "backups": backups[:10],
                "backups_total": len(backups),
                "transactions_count": len(txs),
                "current_date": session_info["current_date"],
            }
        )

    @app.route("/api/dashboard/monthly", methods=["GET"])
    @require_account
    def api_dashboard_monthly():
        sheet = cfg_manager.get_active_sheet()
        if not sheet:
            raise LookupError("Crie sua primeira planilha para visualizar o dashboard.")
        prof = cfg_manager.load_user_profile()
        start_year = int(sheet["start_year"])
        start_month = int(sheet["start_month"])
        years = sorted(int(y) for y in sheet["years"])

        year = request.args.get("year", default=start_year, type=int)
        month = request.args.get("month", default=start_month, type=int)
        card = request.args.get("card", default="Todos", type=str)
        if year not in years:
            year = years[0]
        if month < 1 or month > 12 or (year == start_year and month < start_month):
            month = start_month if year == start_year else 1

        txs = db_manager.load_transactions()
        transfers = db_manager.load_transfers()
        data = compute_monthly_dashboard(
            transactions=txs,
            year=year,
            month=month,
            banks=prof["banks"],
            card_filter=card,
            start_year=start_year,
            start_month=start_month,
            card_closing_days=prof.get("card_closing_days", {}),
            allowed_years=years,
            transfers=transfers,
        )
        return jsonify(data)

    @app.route("/api/dashboard/annual", methods=["GET"])
    @require_account
    def api_dashboard_annual():
        sheet = cfg_manager.get_active_sheet()
        if not sheet:
            raise LookupError("Crie sua primeira planilha para visualizar o dashboard.")
        prof = cfg_manager.load_user_profile()
        start_year = int(sheet["start_year"])
        start_month = int(sheet["start_month"])
        years = sorted(int(y) for y in sheet["years"])

        year = request.args.get("year", default=start_year, type=int)
        card = request.args.get("card", default="Todos", type=str)
        if year not in years:
            year = years[0]

        txs = db_manager.load_transactions()
        transfers = db_manager.load_transfers()
        data = compute_annual_dashboard(
            transactions=txs,
            year=year,
            banks=prof["banks"],
            card_filter=card,
            start_year=start_year,
            start_month=start_month,
            card_closing_days=prof.get("card_closing_days", {}),
            allowed_years=years,
            transfers=transfers,
        )
        return jsonify(data)

    # ------------------------------------------------------------------
    # Gestão de Anos
    # ------------------------------------------------------------------
    @app.route("/api/years", methods=["GET", "POST"])
    @require_account
    def api_years():
        if request.method == "GET":
            return jsonify({"years": db_manager.get_years_summary()})
        payload = request.get_json(silent=True) or {}
        if "year" not in payload or str(payload["year"]).strip() == "":
            raise ValueError("Informe o ano desejado.")
        yr = _parse_int(payload.get("year"), "Ano")
        if yr is None:
            raise ValueError("Informe o ano desejado.")
        result = db_manager.add_specific_year(yr)
        result["years_summary"] = db_manager.get_years_summary()
        return jsonify(result), 201

    @app.route("/api/years/add-next", methods=["POST"])
    @require_account
    def api_add_next_year():
        result = db_manager.add_next_year()
        result["years_summary"] = db_manager.get_years_summary()
        return jsonify(result), 201

    @app.route("/api/years/<int:year>", methods=["DELETE"])
    @require_account
    def api_remove_year(year: int):
        result = db_manager.remove_year(year)
        result["years_summary"] = db_manager.get_years_summary()
        return jsonify(result), 200

    # ------------------------------------------------------------------
    # Sincronização Externa, Lançamentos, Categorias, Cartões e Config
    # ------------------------------------------------------------------
    @app.route("/api/database/sync-excel", methods=["POST"])
    @require_account
    def api_sync_excel():
        payload = request.get_json(silent=True) or {}
        excel_file_path = str(payload.get("excel_file_path") or "").strip()
        custom_name = str(payload.get("custom_name") or "").strip() or None
        if not excel_file_path:
            raise ValueError("Selecione um arquivo Excel (.xlsx) para sincronizar.")
        result = db_manager.sync_external_workbook(excel_file_path, custom_name=custom_name)
        return jsonify(result), 200

    @app.route("/api/transactions", methods=["GET", "POST"])
    @require_account
    def api_transactions():
        if request.method == "GET":
            txs = db_manager.load_transactions()
            serialized = [
                {
                    **t,
                    "Data": t["Data"].strftime("%d/%m/%Y"),
                    "Data_ISO": t["Data"].strftime("%Y-%m-%d"),
                }
                for t in txs
            ]
            return jsonify({"transactions": serialized, "count": len(serialized)})

        payload = request.get_json(silent=True) or {}
        created = db_manager.create_transaction(payload)
        return (
            jsonify(
                {
                    "created_count": len(created),
                    "transactions": [
                        {
                            **t,
                            "Data": t["Data"].strftime("%d/%m/%Y"),
                            "Data_ISO": t["Data"].strftime("%Y-%m-%d"),
                        }
                        for t in created
                    ],
                }
            ),
            201,
        )

    @app.route("/api/transactions/<int:tx_id>", methods=["PUT", "DELETE"])
    @require_account
    def api_transaction_detail(tx_id: int):
        if request.method == "PUT":
            payload = request.get_json(silent=True) or {}
            scope = str(payload.get("scope") or "single").strip().lower()
            updated = db_manager.update_transaction(tx_id, payload, scope=scope)
            return jsonify(
                {
                    "updated_count": len(updated),
                    "transactions": [
                        {
                            **t,
                            "Data": t["Data"].strftime("%d/%m/%Y"),
                            "Data_ISO": t["Data"].strftime("%Y-%m-%d"),
                        }
                        for t in updated
                    ],
                }
            )
        scope = request.args.get("scope", default="single", type=str).strip().lower()
        removed = db_manager.delete_transaction(tx_id, scope=scope)
        return jsonify({"deleted_count": removed})

    @app.route("/api/transactions/<int:tx_id>/toggle-status", methods=["PATCH"])
    @require_account
    def api_toggle_status(tx_id: int):
        updated = db_manager.toggle_transaction_status(tx_id)
        return jsonify(
            {
                "transaction": {
                    **updated,
                    "Data": updated["Data"].strftime("%d/%m/%Y"),
                    "Data_ISO": updated["Data"].strftime("%Y-%m-%d"),
                }
            }
        )

    # ------------------------------------------------------------------
    # Movimentações / Transferências entre Bancos e Dinheiro Físico
    # ------------------------------------------------------------------
    def _serialize_transfer_item(tr: Dict[str, Any]) -> Dict[str, Any]:
        return {
            **tr,
            "Data": tr["Data"].strftime("%d/%m/%Y"),
            "Data_ISO": tr["Data"].strftime("%Y-%m-%d"),
        }

    @app.route("/api/transfers", methods=["GET", "POST"])
    @require_account
    def api_transfers():
        if request.method == "GET":
            items = [_serialize_transfer_item(t) for t in db_manager.load_transfers()]
            items.sort(key=lambda t: (t["Data_ISO"], t["ID"]), reverse=True)
            return jsonify({"transfers": items, "count": len(items)})

        payload = request.get_json(silent=True) or {}
        created = db_manager.create_transfer(payload)
        return jsonify({"transfer": _serialize_transfer_item(created)}), 201

    @app.route("/api/transfers/<int:transfer_id>", methods=["DELETE"])
    @require_account
    def api_delete_transfer(transfer_id: int):
        deleted = db_manager.delete_transfer(transfer_id)
        return jsonify({"deleted_count": deleted}), 200

    # ------------------------------------------------------------------
    # Custos e Receitas Fixas Mensais
    # ------------------------------------------------------------------
    def _serialize_recurring_item(rec: Dict[str, Any]) -> Dict[str, Any]:
        dt = rec["Data_Inicio"]
        return {
            **rec,
            "Data_Inicio": dt.strftime("%d/%m/%Y"),
            "Data_Inicio_ISO": dt.strftime("%Y-%m-%d"),
        }

    def _build_recurring_response() -> Dict[str, Any]:
        raw_items = db_manager.load_recurring_items()
        serialized = [_serialize_recurring_item(r) for r in raw_items]
        active_items = [r for r in raw_items if r.get("Ativo") == "Sim"]
        total_rec = round(sum(float(r["Valor"]) for r in active_items if r["Tipo"] == "Receita"), 2)
        total_desp = round(sum(float(r["Valor"]) for r in active_items if r["Tipo"] == "Despesa"), 2)
        return {
            "items": serialized,
            "summary": {
                "total_receitas_fixas": total_rec,
                "total_despesas_fixas": total_desp,
                "balanco_fixo": round(total_rec - total_desp, 2),
                "ativos_count": len(active_items),
                "total_count": len(raw_items),
            },
        }

    @app.route("/api/recurring", methods=["GET", "POST"])
    @require_account
    def api_recurring():
        if request.method == "GET":
            return jsonify(_build_recurring_response())

        payload = request.get_json(silent=True) or {}
        res = db_manager.create_recurring_item(payload)
        resp = _build_recurring_response()
        resp["item"] = _serialize_recurring_item(res["item"])
        resp["generated_count"] = res["generated_count"]
        return jsonify(resp), 201

    @app.route("/api/recurring/<int:rec_id>", methods=["PUT", "DELETE"])
    @require_account
    def api_recurring_detail(rec_id: int):
        if request.method == "PUT":
            payload = request.get_json(silent=True) or {}
            apply_scope = str(payload.get("apply_scope") or "from_current").strip().lower()
            ref_year = payload.get("ref_year")
            ref_month = payload.get("ref_month")
            res = db_manager.update_recurring_item(
                rec_id,
                payload,
                apply_scope=apply_scope,
                ref_year=_parse_int(ref_year, "Ano de referência"),
                ref_month=_parse_int(ref_month, "Mês de referência"),
            )
            resp = _build_recurring_response()
            resp["item"] = _serialize_recurring_item(res["item"])
            resp["affected_count"] = res["affected_count"]
            resp["generated_count"] = res["generated_count"]
            return jsonify(resp), 200

        tx_scope = request.args.get("tx_scope", default="future", type=str).strip().lower()
        ref_year = request.args.get("ref_year", type=int)
        ref_month = request.args.get("ref_month", type=int)
        res = db_manager.delete_recurring_item(
            rec_id,
            tx_scope=tx_scope,
            ref_year=ref_year,
            ref_month=ref_month,
        )
        resp = _build_recurring_response()
        resp.update(res)
        return jsonify(resp), 200

    @app.route("/api/recurring/<int:rec_id>/toggle", methods=["PATCH"])
    @require_account
    def api_toggle_recurring(rec_id: int):
        payload = request.get_json(silent=True) or {}
        ref_year = payload.get("ref_year")
        ref_month = payload.get("ref_month")
        updated = db_manager.toggle_recurring_item(
            rec_id,
            ref_year=_parse_int(ref_year, "Ano de referência"),
            ref_month=_parse_int(ref_month, "Mês de referência"),
        )
        resp = _build_recurring_response()
        resp["item"] = _serialize_recurring_item(updated)
        return jsonify(resp), 200

    @app.route("/api/categories", methods=["GET", "POST"])
    @require_account
    def api_categories():
        if request.method == "GET":
            return jsonify({"categories": db_manager.load_categories()})
        payload = request.get_json(silent=True) or {}
        cat = db_manager.add_category(
            categoria=payload.get("categoria", ""),
            tipo=payload.get("tipo", "Despesa"),
            cor_hex=payload.get("cor_hex", ""),
        )
        return jsonify({"category": cat, "categories": db_manager.load_categories()}), 201

    @app.route("/api/banks", methods=["GET", "POST"])
    @require_account
    def api_banks():
        if request.method == "GET":
            prof = cfg_manager.load_user_profile()
            return jsonify({"banks": prof["banks"], "card_closing_days": prof["card_closing_days"]})
        payload = request.get_json(silent=True) or {}
        res = cfg_manager.add_bank(
            bank_name=payload.get("name", ""),
            closing_day=payload.get("closing_day"),
        )
        return jsonify(res), 201

    @app.route("/api/banks/<path:bank_name>/closing-day", methods=["PUT"])
    @require_account
    def api_update_bank_closing_day(bank_name: str):
        payload = request.get_json(silent=True) or {}
        res = cfg_manager.set_card_closing_day(bank_name, payload.get("closing_day"))
        return jsonify(res), 200

    @app.route("/api/banks/<path:bank_name>/usage", methods=["GET"])
    @require_account
    def api_bank_usage(bank_name: str):
        prof = cfg_manager.load_user_profile()
        match = next((b for b in prof["banks"] if b.lower() == str(bank_name or "").strip().lower()), None)
        if not match:
            raise LookupError(f"Cartão '{bank_name}' não encontrado.")
        usage = db_manager.count_bank_usage_across_user_sheets(match)
        return jsonify(usage), 200

    @app.route("/api/banks/<path:bank_name>", methods=["PUT", "DELETE"])
    @require_account
    def api_bank_detail(bank_name: str):
        if request.method == "DELETE":
            res = cfg_manager.delete_bank(bank_name)
            return jsonify(res), 200

        payload = request.get_json(silent=True) or {}
        has_name = "name" in payload
        has_closing = "closing_day" in payload
        new_name = payload.get("name") if has_name else None
        closing_day = payload.get("closing_day") if has_closing else None

        preview = cfg_manager.preview_bank_update(
            old_name=bank_name,
            new_name=new_name,
            closing_day=closing_day,
            update_closing_day=has_closing,
        )

        propagation = {
            "transactions_updated": 0,
            "transfers_updated": 0,
            "recurring_updated": 0,
            "total_updated": 0,
            "sheets_updated": [],
        }
        if preview["renamed"]:
            propagation = db_manager.rename_bank_across_user_sheets(
                preview["old_name"], preview["new_name"]
            )

        res = cfg_manager.update_bank(
            old_name=preview["old_name"],
            new_name=preview["new_name"],
            closing_day=preview["closing_day"],
            update_closing_day=has_closing,
        )
        res["propagation"] = propagation
        return jsonify(res), 200

    @app.route("/api/config", methods=["GET", "PUT"])
    @require_account
    def api_config():
        if request.method == "GET":
            gcfg = cfg_manager.load_global_config()
            acc = cfg_manager.get_active_account()
            return jsonify(
                {
                    "database_dir": gcfg["database_dir"],
                    "max_backups": gcfg["max_backups"],
                    "onedrive_root": acc.get("onedrive_root") if acc else None,
                    "onedrive_organizy_dir": acc.get("onedrive_organizy_dir") if acc else None,
                }
            )
        payload = request.get_json(silent=True) or {}
        if payload.get("database_dir"):
            db_manager.wait_pending_writes()
            cfg_manager.change_database_dir(str(payload["database_dir"]).strip())
            db_manager.invalidate_cache()
        if cfg_manager.get_active_sheet():
            db_manager.ensure_active_workbook_exists()

        gcfg = cfg_manager.load_global_config()
        acc = cfg_manager.get_active_account()
        return jsonify(
            {
                "config": {
                    "database_dir": gcfg["database_dir"],
                    "max_backups": gcfg["max_backups"],
                    "onedrive_root": acc.get("onedrive_root") if acc else None,
                    "onedrive_organizy_dir": acc.get("onedrive_organizy_dir") if acc else None,
                }
            }
        )

    @app.route("/api/backups/restore", methods=["POST"])
    @require_account
    def api_restore_backup():
        payload = request.get_json(silent=True) or {}
        filename = str(payload.get("filename") or "").strip()
        if not filename:
            raise ValueError("Selecione um backup para restaurar.")
        db_manager.wait_pending_writes()
        res = db_manager.restore_backup(filename)
        return jsonify(res), 200

    @app.route("/api/system/resolve-excel-lock", methods=["POST"])
    @rate_limit("resolve_excel_lock", min_interval_sec=1.0)
    def api_resolve_excel_lock():
        """Fecha planilhas do Organizy abertas no Excel (ou finaliza EXCEL.EXE se preso) e limpa locks."""
        payload = request.get_json(silent=True) or {}
        force_kill = bool(payload.get("force_kill", True))

        db_manager.wait_pending_writes()
        db_manager.invalidate_cache()
        gc.collect()

        target_dirs = [cfg_manager.database_dir]
        for acc in cfg_manager.list_accounts_public():
            od_dir = acc.get("onedrive_organizy_dir")
            if od_dir:
                target_dirs.append(Path(od_dir))

        pending_dirs = [
            Path(p)
            for p in (cfg_manager.load_global_config().get("pending_cleanup_dirs") or [])
            if p
        ]

        result = close_excel_workbooks_or_process(
            target_dirs=target_dirs,
            force_kill=force_kill,
            pending_dirs=pending_dirs,
        )
        cleaned_pending = cfg_manager.cleanup_pending_dirs()

        if result["closed_workbooks"] > 0 and not result["killed_process"]:
            msg = f"{result['closed_workbooks']} planilha(s) do Organizy fechada(s) no Excel com segurança."
        elif result["killed_process"]:
            msg = "Tarefa do Excel finalizada com sucesso. Repetindo a operação..."
        else:
            msg = "Liberação de arquivos concluída. Repetindo a operação..."

        return jsonify(
            {
                **result,
                "cleaned_pending": cleaned_pending,
                "message": msg,
            }
        ), 200

    @app.route("/api/system/open-path", methods=["POST"])
    @require_account
    @rate_limit("open_system_path", min_interval_sec=0.8)
    def api_open_path():
        payload = request.get_json(silent=True) or {}
        kind = str(payload.get("kind") or "").strip().lower()
        target_map = {
            "database": cfg_manager.get_user_dir(),
            "planilhas": cfg_manager.get_user_dir() / "planilhas",
            "backups": cfg_manager.backups_dir,
            "onedrive": cfg_manager.get_user_onedrive_dir(),
        }
        if kind == "excel":
            sheet = cfg_manager.get_active_sheet()
            target = cfg_manager.get_sheet_local_path(sheet) if sheet else None
        else:
            target = target_map.get(kind)

        if not target or not Path(target).exists():
            raise LookupError("Caminho solicitado não encontrado.")
        try:
            os.startfile(str(target))  # type: ignore[attr-defined]
        except Exception:
            return jsonify({"error": "Não foi possível abrir o local solicitado no Windows.", "code": "OPEN_PATH_ERROR"}), 500
        return jsonify({"opened": True})

    return app
