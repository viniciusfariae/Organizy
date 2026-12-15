"""Suíte automatizada completa de validação, segurança e robustez do aplicativo Organizy."""

from __future__ import annotations

import json
import secrets
import zipfile
from datetime import date
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest

from src.app import create_app
from src.config_manager import FileLockedConflictError
from src.constants import BASE_SHEET, RECURRING_SHEET, SUMMARY_SHEET, TRANSFERS_SHEET
from src.excel_manager import ExcelLockedError
from src.finance_engine import compute_monthly_dashboard
from src.main import _ensure_desktop_shortcut
from src.microsoft_account import close_excel_workbooks_or_process, create_desktop_shortcut


def _make_device_env(od_alice: Path, od_bob: Path):
    return {
        "detected_accounts": [
            {
                "email": "alice@outlook.com",
                "display_name": "Alice Silva",
                "onedrive_root": str(od_alice),
                "source": "OneDrive Pessoal",
            },
            {
                "email": "bob@outlook.com",
                "display_name": "Bob Souza",
                "onedrive_root": str(od_bob),
                "source": "OneDrive (Business1)",
            },
        ],
        "primary_account": {
            "email": "alice@outlook.com",
            "display_name": "Alice Silva",
            "onedrive_root": str(od_alice),
            "source": "OneDrive Pessoal",
        },
        "excel_installed": True,
        "excel_path": "excel.exe",
        "default_onedrive_root": str(od_alice),
    }


class _TokenClient:
    """Wrapper do test_client que envia automaticamente o cabeçalho X-Organizy-Token."""

    def __init__(self, app):
        self._raw = app.test_client()
        self._headers = {"X-Organizy-Token": app.config["API_TOKEN"]}

    def _merge(self, kwargs):
        hdrs = dict(self._headers)
        hdrs.update(kwargs.pop("headers", {}) or {})
        kwargs["headers"] = hdrs
        return kwargs

    def get(self, *args, **kwargs):
        return self._raw.get(*args, **self._merge(kwargs))

    def post(self, *args, **kwargs):
        return self._raw.post(*args, **self._merge(kwargs))

    def put(self, *args, **kwargs):
        return self._raw.put(*args, **self._merge(kwargs))

    def patch(self, *args, **kwargs):
        return self._raw.patch(*args, **self._merge(kwargs))

    def delete(self, *args, **kwargs):
        return self._raw.delete(*args, **self._merge(kwargs))


@pytest.fixture()
def isolated_env(tmp_path: Path):
    """Cria instância isolada do Organizy simulando 2 contas Microsoft conectadas no aparelho."""
    project_root = tmp_path / "Organizy"
    od_alice = tmp_path / "OneDriveAlice"
    od_bob = tmp_path / "OneDriveBob"
    od_alice.mkdir(parents=True, exist_ok=True)
    od_bob.mkdir(parents=True, exist_ok=True)

    mock_env = _make_device_env(od_alice, od_bob)
    with (
        patch("src.app.detect_microsoft_accounts", return_value=mock_env),
        patch("src.config_manager.detect_microsoft_accounts", return_value=mock_env),
    ):
        app = create_app(project_root=project_root)
        app.config["TESTING"] = True
        client = _TokenClient(app)
        yield app, client, project_root, tmp_path, od_alice, od_bob
        app.config["DB_MANAGER"].close()


def _connect_alice_with_sheet(client):
    r_acc = client.post("/api/accounts/connect", json={"email": "alice@outlook.com"})
    assert r_acc.status_code == 200
    r_sheet = client.post(
        "/api/sheets",
        json={"name": "Financas Principais", "start_year": 2026, "start_month": 12},
    )
    assert r_sheet.status_code == 201
    return r_acc.get_json(), r_sheet.get_json()


def test_a_device_only_accounts_no_pin_isolation_and_two_mode_removal(isolated_env):
    """(a) Só permite contas do aparelho, sem PIN, bloqueia cruzamento de OneDrive e testa 2 modos de remoção."""
    app, client, _, _, od_alice, od_bob = isolated_env

    sess0 = client.get("/api/session").get_json()
    today = date.today()
    assert sess0["is_authenticated"] is False
    assert sess0["skip_welcome"] is False
    assert sess0["current_date"]["year"] == today.year
    assert sess0["current_date"]["month"] == today.month
    assert client.get("/api/bootstrap").status_code == 401

    assert client.post("/api/accounts/connect", json={"email": "desconhecido@outlook.com"}).status_code == 403

    r_alice = client.post("/api/accounts/connect", json={"email": "alice@outlook.com"})
    assert r_alice.status_code == 200
    alice_id = r_alice.get_json()["active_account"]["user_id"]

    assert client.post("/api/sheets", json={"name": "Gastos Alice", "start_year": 2026, "start_month": 12}).status_code == 201
    assert client.post(
        "/api/transactions",
        json={"tipo": "Receita", "data": "2026-12-05", "categoria": "Mesada", "descricao": "Mesada Alice", "forma_pagamento": "Pix", "valor": 1200.0},
    ).status_code == 201
    assert client.post(
        "/api/transactions",
        json={"tipo": "Despesa", "data": "2026-12-08", "categoria": "Lazer", "descricao": "Cinema", "forma_pagamento": "Pix", "valor": 80.0},
    ).status_code == 201
    app.config["DB_MANAGER"].wait_pending_writes()

    alice_local_dir = app.config["CONFIG_MANAGER"].database_dir / "usuarios" / alice_id
    alice_od_dir = od_alice / "Organizy" / "alice_outlook_com"
    alice_od_file = alice_od_dir / "Gastos Alice.xlsx"
    assert alice_local_dir.exists()
    assert alice_od_file.exists()
    assert len(list((alice_od_dir / "backups").glob("*.xlsx"))) >= 1

    r_bob = client.post("/api/accounts/connect", json={"email": "bob@outlook.com"})
    assert r_bob.status_code == 200
    bob_id = r_bob.get_json()["active_account"]["user_id"]
    assert client.post("/api/sheets", json={"name": "Contas Bob", "start_year": 2026, "start_month": 12}).status_code == 201
    app.config["DB_MANAGER"].wait_pending_writes()

    # Bob NÃO pode sincronizar planilha no OneDrive da Alice!
    assert client.post("/api/database/sync-excel", json={"excel_file_path": str(alice_od_file)}).status_code == 403

    # Alternância 1 clique (sem PIN) de Bob -> Alice
    assert client.post("/api/accounts/switch", json={"user_id": alice_id}).status_code == 200
    assert len(client.get("/api/transactions").get_json()["transactions"]) == 2

    # MODO 1: Somente remover conta ATIVA (apaga local, preserva OneDrive + backups e PROMOVE Bob automaticamente!)
    rem_only = client.delete(f"/api/accounts/{alice_id}", json={"delete_data": False})
    assert rem_only.status_code == 200
    rem_json = rem_only.get_json()
    assert rem_json["onedrive_preserved"] is True
    assert rem_json["switched_active"] is True
    assert rem_json["active_user_id"] == bob_id
    assert rem_json["new_active_account"]["email"] == "bob@outlook.com"
    assert rem_json["session"]["active_account"]["user_id"] == bob_id
    assert client.get("/api/sheets").get_json()["active_sheet"]["name"] == "Contas Bob"
    assert not alice_local_dir.exists()
    assert alice_od_file.exists()
    assert len(list((alice_od_dir / "backups").glob("*.xlsx"))) >= 1

    # Reconectar Alice recupera automaticamente planilha + lançamentos do OneDrive
    reconn = client.post("/api/accounts/connect", json={"email": "alice@outlook.com"})
    assert reconn.status_code == 200
    alice_new_id = reconn.get_json()["active_account"]["user_id"]
    assert reconn.get_json()["pulled_from_onedrive"] == 1
    assert len(client.get("/api/transactions").get_json()["transactions"]) == 2

    # MODO 2: Remover conta SECUNDÁRIA (Bob) e apagar dados vinculados (exige "confirmar" e mantém Alice ativa!)
    bob_local_dir = app.config["CONFIG_MANAGER"].database_dir / "usuarios" / bob_id
    bob_od_dir = od_bob / "Organizy" / "bob_outlook_com"
    assert client.delete(f"/api/accounts/{bob_id}", json={"delete_data": True, "confirmation_text": "sim"}).status_code == 400
    assert bob_od_dir.exists()

    ok_del = client.delete(f"/api/accounts/{bob_id}", json={"delete_data": True, "confirmation_text": "confirmar"})
    assert ok_del.status_code == 200
    ok_del_json = ok_del.get_json()
    assert ok_del_json["switched_active"] is False
    assert ok_del_json["active_user_id"] == alice_new_id
    assert not bob_local_dir.exists()
    assert not bob_od_dir.exists()

    # Ao remover a ÚLTIMA conta restante (Alice), active_user_id passa a ser None
    last_del = client.delete(f"/api/accounts/{alice_new_id}", json={"delete_data": False})
    assert last_del.status_code == 200
    assert last_del.get_json()["active_user_id"] is None
    assert last_del.get_json()["remaining_count"] == 0


def test_b_sheet_name_validation_and_multi_sheet_switching(isolated_env):
    """(b) Limite de 25 caracteres, bloqueio de especiais e troca entre planilhas."""
    _, client, _, _, _, _ = isolated_env
    _connect_alice_with_sheet(client)

    assert client.post("/api/sheets", json={"name": "Nome Muito Grande Que Passa de 25", "start_year": 2026, "start_month": 12}).status_code == 400
    for invalid in ("Gastos/2026", "Planilha*1", "Meu@Gasto", "Teste:1", "Contas?"):
        assert client.post("/api/sheets", json={"name": invalid, "start_year": 2026, "start_month": 12}).status_code == 400

    valid_25 = "Planejamento Casa 2027_OK"
    r_ok = client.post("/api/sheets", json={"name": valid_25, "start_year": 2027, "start_month": 1})
    assert r_ok.status_code == 201
    sheet2_id = r_ok.get_json()["sheet"]["sheet_id"]

    client.post(
        "/api/transactions",
        json={"tipo": "Despesa", "data": "2027-01-10", "categoria": "Viagens", "descricao": "Hotel", "forma_pagamento": "Pix", "valor": 500.0},
    )
    sheets = client.get("/api/sheets").get_json()["sheets"]
    sheet1_id = next(s["sheet_id"] for s in sheets if s["sheet_id"] != sheet2_id)

    client.post(f"/api/sheets/{sheet1_id}/select")
    assert len(client.get("/api/transactions").get_json()["transactions"]) == 0

    client.post(f"/api/sheets/{sheet2_id}/select")
    txs_s2 = client.get("/api/transactions").get_json()["transactions"]
    assert len(txs_s2) == 1

    # Testa restauração de backup (e bloqueio de path traversal)
    client.delete(f"/api/transactions/{txs_s2[0]['ID']}")
    assert len(client.get("/api/transactions").get_json()["transactions"]) == 0
    boot = client.get("/api/bootstrap").get_json()
    assert len(boot["backups"]) >= 1
    assert client.post("/api/backups/restore", json={"filename": "../invasao.xlsx"}).status_code == 400
    rest_res = client.post("/api/backups/restore", json={"filename": boot["backups"][0]["filename"]})
    assert rest_res.status_code == 200
    assert rest_res.get_json()["transactions_count"] == 1

    # Testa exclusão segura de planilha secundária (ativa a restante e impede apagar a última)
    del_s2 = client.delete(f"/api/sheets/{sheet2_id}")
    assert del_s2.status_code == 200
    assert del_s2.get_json()["active_sheet"]["sheet_id"] == sheet1_id
    assert client.delete(f"/api/sheets/{sheet1_id}").status_code == 400


def test_c_configure_years_add_specific_remove_and_rollover(isolated_env):
    """(c) Configurar Anos (próximo, específico sem limite 2032, anterior e remover recalculando rollover)."""
    app, client, _, _, _, _ = isolated_env
    _connect_alice_with_sheet(client)

    assert client.post("/api/years/add-next").get_json()["added_year"] == 2027
    assert client.post("/api/years", json={"year": 2035}).status_code == 201
    r_2025 = client.post("/api/years", json={"year": 2025})
    assert r_2025.status_code == 201 and r_2025.get_json()["start_year"] == 2025

    client.post("/api/transactions", json={"tipo": "Receita", "data": "2025-12-10", "categoria": "Salário", "descricao": "Rec 2025", "forma_pagamento": "Pix", "valor": 1000.0})
    client.post("/api/transactions", json={"tipo": "Despesa", "data": "2026-12-10", "categoria": "Moradia", "descricao": "Desp 2026", "forma_pagamento": "Pix", "valor": 1500.0})
    client.post("/api/transactions", json={"tipo": "Receita", "data": "2027-01-10", "categoria": "Salário", "descricao": "Rec 2027", "forma_pagamento": "Pix", "valor": 2000.0})

    assert client.get("/api/dashboard/monthly?year=2027&month=1").get_json()["flow"]["saldo_anterior"] == -500.0

    del_2026 = client.delete("/api/years/2026")
    assert del_2026.status_code == 200 and del_2026.get_json()["removed_transactions"] == 1
    assert client.get("/api/dashboard/monthly?year=2027&month=1").get_json()["flow"]["saldo_anterior"] == 1000.0

    excel_path = app.config["CONFIG_MANAGER"].excel_path
    wb_sum = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    try:
        ws_sum = wb_sum[SUMMARY_SHEET]
        sum_rows = list(ws_sum.iter_rows(values_only=True))
        ano_idx = [str(h).strip() for h in sum_rows[0]].index("Ano")
        sum_years = {int(r[ano_idx]) for r in sum_rows[1:] if r[ano_idx] is not None}
    finally:
        wb_sum.close()
    assert 2026 not in sum_years
    assert {2025, 2027, 2035}.issubset(sum_years)

    assert client.delete("/api/years/2035").status_code == 200
    assert client.delete("/api/years/2025").status_code == 200
    assert client.delete("/api/years/2027").status_code == 400


def test_d_installments_cards_closing_dates_mesada_and_cache(isolated_env):
    """(d) Parcelamento Bradesco/Nubank 2026->2027, fechamento 31->28/02, Mesada e cache mtime."""
    app, client, _, _, _, _ = isolated_env
    _connect_alice_with_sheet(client)

    cats = client.get("/api/categories").get_json()["categories"]
    inc_cats = [c["Categoria"] for c in cats if c["Tipo"] == "Receita"]
    assert inc_cats.index("Mesada") == inc_cats.index("Outras Receitas") - 1

    assert client.put("/api/banks/Bradesco/closing-day", json={"closing_day": 10}).status_code == 200
    assert client.post("/api/banks", json={"name": "Itaú", "closing_day": 31}).status_code == 201

    r_brad = client.post(
        "/api/transactions",
        json={
            "tipo": "Despesa",
            "data": "2026-12-15",
            "categoria": "Compras Pessoais",
            "descricao": "Notebook",
            "forma_pagamento": "Cartão",
            "banco_cartao": "Bradesco",
            "valor": 1000.0,
            "parcelado": True,
            "num_parcelas": 3,
            "modo_valor_parcela": "total",
        },
    )
    assert r_brad.status_code == 201
    items = r_brad.get_json()["transactions"]
    assert [(i["Ano"], i["Mes_Num"], i["Valor"]) for i in items] == [
        (2026, 12, 333.34),
        (2027, 1, 333.33),
        (2027, 2, 333.33),
    ]

    db = app.config["DB_MANAGER"]
    with patch.object(db, "_read_transactions_from_path", side_effect=AssertionError("Deveria usar cache!")):
        d_brad = client.get("/api/dashboard/monthly?year=2026&month=12&card=Cartão Bradesco").get_json()
        assert d_brad["card_summary"]["closing_date_br"] == "10/12/2026"
        assert d_brad["card_summary"]["selected_total"] == 333.34

        d_itau = client.get("/api/dashboard/monthly?year=2027&month=2&card=Cartão Itaú").get_json()
        assert d_itau["card_summary"]["closing_date_br"] == "28/02/2027"

    txs = db.load_transactions()
    proj = compute_monthly_dashboard(
        txs, 2026, 12, ["Bradesco", "Nubank", "Itaú"], reference_today=date(2026, 12, 8)
    )
    assert proj["averages"]["gasto_medio_diario"] == round(333.34 / 8, 2)


def test_e_ui_f11_esc_no_pin_lock_and_shortcut(isolated_env):
    """(e) Verifica UI sem PIN, F11 tela cheia, ESC modal, bloqueio HTTP 423 e atalho .lnk."""
    app, client, project_root, tmp_path, _, _ = isolated_env

    resp_html = client.get("/")
    html = resp_html.data.decode("utf-8")
    js = client.get("/static/js/app.js").data.decode("utf-8")
    assert resp_html.headers.get("X-Frame-Options") == "DENY"
    assert resp_html.headers.get("X-Content-Type-Options") == "nosniff"
    assert "Content-Security-Policy" in resp_html.headers
    assert 'name="organizy-token"' in html
    assert "detected-pin-input" not in html
    assert "Pasta Imagens" not in html
    assert 'id="new-sheet-date-hint"' in html
    assert 'value="2026"' not in html
    assert 'e.key === "F11"' in js
    assert 'e.key === "Escape"' in js

    _connect_alice_with_sheet(client)
    # Verifica que criar planilha sem informar mês/ano assume a data atual de abertura
    today = date.today()
    r_auto_dt = client.post("/api/sheets", json={"name": "Planilha Data Atual"})
    assert r_auto_dt.status_code == 201
    assert r_auto_dt.get_json()["sheet"]["start_year"] == today.year
    assert r_auto_dt.get_json()["sheet"]["start_month"] == today.month

    with patch.object(
        app.config["DB_MANAGER"],
        "_check_not_locked",
        side_effect=ExcelLockedError("Arquivo aberto no Excel."),
    ):
        locked = client.post(
            "/api/transactions",
            json={"tipo": "Despesa", "data": f"{today.year}-{today.month:02d}-15", "categoria": "Lazer", "descricao": "Lock", "forma_pagamento": "Pix", "valor": 20.0},
        )
        assert locked.status_code == 423

    # Verifica criação e recriação automática de atalho em pasta com acento ("Área de Trabalho")
    fake_exe = project_root / "Organizy_dummy.exe"
    fake_exe.write_bytes(b"MZ")
    accented_desk = tmp_path / "Área de Trabalho"
    cfg = app.config["CONFIG_MANAGER"]
    lnk = _ensure_desktop_shortcut(cfg, desktop_dir=accented_desk, exe_path=fake_exe)
    assert lnk is not None and lnk.exists()
    assert cfg.load_global_config()["desktop_shortcut_target"] == str(fake_exe.resolve())

    # Mesmo com desktop_shortcut_created=True, se o atalho for apagado, reabrir recria automaticamente
    lnk.unlink()
    assert not lnk.exists()
    lnk_recreated = _ensure_desktop_shortcut(cfg, desktop_dir=accented_desk, exe_path=fake_exe)
    assert lnk_recreated is not None and lnk_recreated.exists()


def test_f_security_csrf_formula_injection_db_migration_and_account_lock(isolated_env):
    """(f) Valida token anti-CSRF, DNS Rebinding, Excel Formula Injection, migração database_dir e lock na remoção."""
    app, client, _, tmp_path, _, _ = isolated_env
    raw_client = app.test_client()

    # 1. Bloqueia chamadas /api/* sem token ou com token inválido (anti-CSRF)
    assert raw_client.get("/api/session").status_code == 403
    assert raw_client.get("/api/session", headers={"X-Organizy-Token": "token_falso"}).status_code == 403

    # 2. Bloqueia Host externo (anti-DNS Rebinding), aceita IPv6 [::1] e bloqueia Origin externo
    assert raw_client.get(
        "/api/session",
        headers={"X-Organizy-Token": app.config["API_TOKEN"], "Host": "evil.example.com"},
    ).status_code == 403
    assert raw_client.get(
        "/api/session",
        headers={"X-Organizy-Token": app.config["API_TOKEN"], "Host": "[::1]:54321"},
    ).status_code == 200
    assert raw_client.post(
        "/api/accounts/signout",
        headers={
            "X-Organizy-Token": app.config["API_TOKEN"],
            "Origin": "http://evil.example.com",
        },
    ).status_code == 403

    # 3. Proteção contra Excel Formula Injection (=CMD, +SUM, -Texto)
    acc_res, _ = _connect_alice_with_sheet(client)
    alice_id = acc_res["active_account"]["user_id"]

    res_fi = client.post(
        "/api/transactions",
        json={
            "tipo": "Despesa",
            "data": "2026-12-12",
            "categoria": "Outros Gastos",
            "descricao": "=1+1",
            "forma_pagamento": "Pix",
            "valor": 42.0,
        },
    )
    assert res_fi.status_code == 201
    excel_path = app.config["CONFIG_MANAGER"].excel_path
    wb = openpyxl.load_workbook(excel_path)
    desc_cell = wb[BASE_SHEET]["I2"]
    assert desc_cell.value == "=1+1"
    assert desc_cell.data_type == "s"
    assert desc_cell.quotePrefix is True
    wb.close()

    # 4. Bloqueia pasta protegida do sistema e migra dados corretamente ao trocar database_dir
    assert client.put("/api/config", json={"database_dir": r"C:\Windows"}).status_code == 400

    new_db_dir = tmp_path / "NovoBancoMigrado"
    mig_res = client.put("/api/config", json={"database_dir": str(new_db_dir)})
    assert mig_res.status_code == 200
    assert Path(app.config["CONFIG_MANAGER"].database_dir).resolve() == new_db_dir.resolve()
    txs_after_migration = client.get("/api/transactions").get_json()["transactions"]
    assert len(txs_after_migration) == 1
    assert txs_after_migration[0]["Descricao"] == "=1+1"

    # 5. Bloqueio de remoção de conta se Excel estiver aberto (HTTP 423) preservando vínculo
    with patch(
        "src.config_manager._check_directory_xlsx_unlocked",
        side_effect=FileLockedConflictError("Planilha aberta no Excel."),
    ):
        lock_del = client.delete(f"/api/accounts/{alice_id}", json={"delete_data": False})
        assert lock_del.status_code == 423
        assert lock_del.get_json()["code"] == "EXCEL_LOCKED"
        assert "excel_running" in lock_del.get_json()
    assert app.config["CONFIG_MANAGER"].get_account(alice_id) is not None

    # 6. Rota de solução automática /api/system/resolve-excel-lock + limpeza diferida OneDrive
    html = client.get("/").data.decode("utf-8")
    assert "btn-resolve-excel-lock" in html

    with patch(
        "src.app.close_excel_workbooks_or_process",
        return_value={"closed_workbooks": 1, "killed_process": False, "excel_running": False},
    ):
        res_unlock = client.post("/api/system/resolve-excel-lock", json={"force_kill": True})
        assert res_unlock.status_code == 200
        assert res_unlock.get_json()["closed_workbooks"] == 1

    # Cenário exato do OneDrive travando pasta local momentaneamente (sem Excel aberto) -> não trava o usuário!
    with (
        patch("src.config_manager._rmtree_resilient", return_value=False),
        patch("src.config_manager.is_excel_running", return_value=False),
        patch.object(app.config["CONFIG_MANAGER"], "_schedule_background_cleanup") as mock_sched,
    ):
        rem_res = client.delete(f"/api/accounts/{alice_id}", json={"delete_data": False})
        assert rem_res.status_code == 200
        assert rem_res.get_json()["deferred_cleanup"] is True
        assert mock_sched.called

    # 7. Valida rejeição de .xlsx corrompido/falso e garante que Excel pessoal sem lock NÃO é morto via taskkill
    assert client.post("/api/accounts/connect", json={"email": "alice@outlook.com"}).status_code == 200
    bad_xlsx = tmp_path / "falso.xlsx"
    bad_xlsx.write_bytes(b"NAO_EH_UM_ZIP_VALIDO")
    assert client.post("/api/database/sync-excel", json={"excel_file_path": str(bad_xlsx)}).status_code == 400

    empty_dir = tmp_path / "SemPlanilhasPresas"
    empty_dir.mkdir(parents=True, exist_ok=True)
    with (
        patch("src.microsoft_account.is_excel_running", return_value=True),
        patch("src.microsoft_account.subprocess.run") as mock_subproc,
    ):
        mock_subproc.return_value.stdout = b"0\r\n"
        unlock_safe = close_excel_workbooks_or_process([empty_dir], force_kill=True)
        assert unlock_safe["killed_process"] is False
        called_cmds = [c.args[0] for c in mock_subproc.call_args_list if c.args]
        assert not any("taskkill" in cmd for cmd in called_cmds)


def test_g_bank_balances_physical_transfers_filters_and_recurring_fixed(isolated_env):
    """(g) Testa banco nas receitas, opção Físico, saldos por conta, movimentações, UI scrollbars/filtros e Fixos Mensais."""
    app, client, _, _, _, _ = isolated_env
    _connect_alice_with_sheet(client)

    # 1. Verifica CSS de scrollbars transparentes e novos elementos de UI
    html = client.get("/").data.decode("utf-8")
    css = client.get("/static/css/styles.css").data.decode("utf-8")
    assert "::-webkit-scrollbar-track" in css
    assert "background: transparent" in css
    assert "::-webkit-scrollbar-button" in css
    for elem_id in (
        'id="nav-recurring"',
        'id="bank-balances-grid"',
        'id="modal-transfer"',
        'id="modal-recurring"',
        'id="tx-sort"',
        'id="tx-filter-category"',
        'id="tx-filter-payment"',
        'id="tx-filter-bank"',
    ):
        assert elem_id in html

    # 2. Receitas em bancos específicos (Bradesco, Nubank) + dinheiro Físico + despesas
    assert client.post(
        "/api/transactions",
        json={"tipo": "Receita", "data": "2026-12-01", "categoria": "Salário", "descricao": "Salário Bradesco", "forma_pagamento": "Pix", "banco_cartao": "Bradesco", "valor": 1000.0},
    ).status_code == 201
    assert client.post(
        "/api/transactions",
        json={"tipo": "Receita", "data": "2026-12-02", "categoria": "Mesada", "descricao": "Mesada Nubank", "forma_pagamento": "Pix", "banco_cartao": "Nubank", "valor": 500.0},
    ).status_code == 201
    assert client.post(
        "/api/transactions",
        json={"tipo": "Receita", "data": "2026-12-03", "categoria": "Vendas", "descricao": "Venda em espécie", "forma_pagamento": "Dinheiro", "banco_cartao": "Físico", "valor": 200.0},
    ).status_code == 201
    assert client.post(
        "/api/transactions",
        json={"tipo": "Despesa", "data": "2026-12-04", "categoria": "Alimentação", "descricao": "Almoço Pix", "forma_pagamento": "Pix", "banco_cartao": "Bradesco", "valor": 150.0},
    ).status_code == 201
    assert client.post(
        "/api/transactions",
        json={"tipo": "Despesa", "data": "2026-12-05", "categoria": "Transporte", "descricao": "Ônibus dinheiro", "forma_pagamento": "Dinheiro", "valor": 50.0},
    ).status_code == 201

    dash1 = client.get("/api/dashboard/monthly?year=2026&month=12").get_json()
    bal1 = {a["name"]: a["balance"] for a in dash1["bank_balances"]["accounts"]}
    assert bal1["Bradesco"] == 850.0
    assert bal1["Nubank"] == 500.0
    assert bal1["Físico"] == 150.0
    assert dash1["bank_balances"]["total_balance"] == 1500.0
    assert dash1["flow"]["total_receitas"] == 1700.0
    assert dash1["flow"]["total_despesas"] == 200.0

    # 3. Movimentação entre bancos (Bradesco -> Nubank R$ 300 e Nubank -> Físico R$ 100)
    # Não pode alterar Total de Receitas, Total de Despesas nem o Saldo Total!
    tr1 = client.post(
        "/api/transfers",
        json={"origem": "Bradesco", "destino": "Nubank", "valor": 300.0, "data": "2026-12-06", "descricao": "Reserva"},
    )
    assert tr1.status_code == 201
    tr2 = client.post(
        "/api/transfers",
        json={"origem": "Nubank", "destino": "Físico", "valor": 100.0, "data": "2026-12-07", "descricao": "Saque"},
    )
    assert tr2.status_code == 201
    # Mesma origem e destino deve ser rejeitado
    assert client.post(
        "/api/transfers",
        json={"origem": "Nubank", "destino": "Nubank", "valor": 50.0, "data": "2026-12-07"},
    ).status_code == 400

    dash2 = client.get("/api/dashboard/monthly?year=2026&month=12").get_json()
    bal2 = {a["name"]: a["balance"] for a in dash2["bank_balances"]["accounts"]}
    assert bal2["Bradesco"] == 550.0
    assert bal2["Nubank"] == 700.0
    assert bal2["Físico"] == 250.0
    assert dash2["bank_balances"]["total_balance"] == 1500.0
    assert dash2["flow"]["total_receitas"] == 1700.0
    assert dash2["flow"]["total_despesas"] == 200.0
    assert len(dash2["bank_balances"]["period_transfers"]) == 2

    # Excluir uma transferência restaura saldos
    tr2_id = tr2.get_json()["transfer"]["ID"]
    assert client.delete(f"/api/transfers/{tr2_id}").status_code == 200
    dash3 = client.get("/api/dashboard/monthly?year=2026&month=12").get_json()
    bal3 = {a["name"]: a["balance"] for a in dash3["bank_balances"]["accounts"]}
    assert bal3["Nubank"] == 800.0
    assert bal3["Físico"] == 150.0

    # 4. Custos e Receitas Fixas Mensais (descrição opcional, geração automática ao adicionar ano e edição preservando passado)
    rec_cost = client.post(
        "/api/recurring",
        json={
            "tipo": "Despesa",
            "titulo": "Spotify",
            "descricao": "",  # Opcional!
            "categoria": "Assinaturas e Serviços",
            "valor": 21.90,
            "forma_pagamento": "Cartão",
            "banco_cartao": "Nubank",
            "data_inicio": "2026-12-10",
            "status_padrao": "Pendente",
        },
    )
    assert rec_cost.status_code == 201
    cost_id = rec_cost.get_json()["item"]["ID_Fixo"]
    assert rec_cost.get_json()["generated_count"] == 1

    rec_inc = client.post(
        "/api/recurring",
        json={
            "tipo": "Receita",
            "titulo": "Salário Fixo",
            "descricao": "Empresa XYZ",
            "categoria": "Salário",
            "valor": 3000.00,
            "forma_pagamento": "Pix",
            "banco_cartao": "Bradesco",
            "data_inicio": "2026-12-05",
            "status_padrao": "Pendente",
        },
    )
    assert rec_inc.status_code == 201
    assert rec_inc.get_json()["summary"]["total_receitas_fixas"] == 3000.0
    assert rec_inc.get_json()["summary"]["total_despesas_fixas"] == 21.90

    # Ao adicionar o ano 2027, gera automaticamente os 12 meses de 2027 para cada item fixo ativo!
    assert client.post("/api/years/add-next").status_code == 201
    all_txs = client.get("/api/transactions").get_json()["transactions"]
    spotify_txs = [t for t in all_txs if t["ID_Grupo_Parcela"] == f"FIX-{cost_id}"]
    assert len(spotify_txs) == 13  # Dez/2026 + 12 meses de 2027
    assert all(t["Parcela"] == "Fixo" for t in spotify_txs)

    # Editar Spotify a partir de Fev/2027 preserva Dez/2026 e Jan/2027 (R$ 21,90 / Pendente) e atualiza Fev..Dez/2027 (R$ 29,90 / Pago/Recebido)
    upd = client.put(
        f"/api/recurring/{cost_id}",
        json={
            "tipo": "Despesa",
            "titulo": "Spotify Duo",
            "descricao": "Plano atualizado",
            "categoria": "Assinaturas e Serviços",
            "valor": 29.90,
            "forma_pagamento": "Cartão",
            "banco_cartao": "Nubank",
            "data_inicio": "2026-12-10",
            "status_padrao": "Pago/Recebido",
            "apply_scope": "from_current",
            "ref_year": 2027,
            "ref_month": 2,
        },
    )
    assert upd.status_code == 200
    after_upd = [t for t in client.get("/api/transactions").get_json()["transactions"] if t["ID_Grupo_Parcela"] == f"FIX-{cost_id}"]
    jan_27 = next(t for t in after_upd if t["Ano"] == 2027 and t["Mes_Num"] == 1)
    feb_27 = next(t for t in after_upd if t["Ano"] == 2027 and t["Mes_Num"] == 2)
    dec_27 = next(t for t in after_upd if t["Ano"] == 2027 and t["Mes_Num"] == 12)
    assert jan_27["Valor"] == 21.90
    assert jan_27["Status"] == "Pendente"
    assert feb_27["Valor"] == 29.90
    assert feb_27["Status"] == "Pago/Recebido"
    assert dec_27["Status"] == "Pago/Recebido"
    assert "Spotify Duo" in feb_27["Descricao"]

    # Pausar e reativar
    tog1 = client.patch(f"/api/recurring/{cost_id}/toggle", json={"ref_year": 2027, "ref_month": 6})
    assert tog1.status_code == 200 and tog1.get_json()["item"]["Ativo"] == "Não"
    tog2 = client.patch(f"/api/recurring/{cost_id}/toggle", json={"ref_year": 2027, "ref_month": 6})
    assert tog2.status_code == 200 and tog2.get_json()["item"]["Ativo"] == "Sim"

    # Verifica que as novas abas estruturais foram persistidas no .xlsx
    excel_path = app.config["CONFIG_MANAGER"].excel_path
    wb = openpyxl.load_workbook(excel_path, read_only=True)
    assert TRANSFERS_SHEET in wb.sheetnames
    assert RECURRING_SHEET in wb.sheetnames
    wb.close()

    # Excluir regra removendo somente a partir de Jun/2027 (preserva histórico anterior)
    del_rec = client.delete(f"/api/recurring/{cost_id}?tx_scope=future&ref_year=2027&ref_month=6")
    assert del_rec.status_code == 200
    assert del_rec.get_json()["removed_transactions"] == 7  # Jun..Dez/2027
    rem_spotify = [t for t in client.get("/api/transactions").get_json()["transactions"] if t["ID_Grupo_Parcela"] == f"FIX-{cost_id}"]
    assert len(rem_spotify) == 6  # Dez/2026 + Jan..Mai/2027 preservados!


def test_h_bank_edit_propagation_and_delete_to_zero(isolated_env):
    """(h) Testa edição (nome + fechamento + propagação em planilhas), contagem de uso e exclusão até 0 cartões."""
    app, client, _, _, _, _ = isolated_env
    _connect_alice_with_sheet(client)

    # 1. Cadastra cartão customizado "Xp" (fechamento dia 1) e cria registros vinculados
    add_res = client.post("/api/banks", json={"name": "Xp", "closing_day": 1})
    assert add_res.status_code == 201
    assert "Xp" in add_res.get_json()["banks"]

    assert client.post(
        "/api/transactions",
        json={
            "tipo": "Despesa",
            "data": "2026-12-05",
            "categoria": "Supermercado",
            "descricao": "Compra XP",
            "forma_pagamento": "Cartão",
            "banco_cartao": "Xp",
            "valor": 120.0,
        },
    ).status_code == 201
    assert client.post(
        "/api/transfers",
        json={"origem": "Bradesco", "destino": "Xp", "valor": 200.0, "data": "2026-12-06", "descricao": "Aporte"},
    ).status_code == 201
    assert client.post(
        "/api/recurring",
        json={
            "tipo": "Despesa",
            "titulo": "iCloud",
            "categoria": "Assinaturas e Serviços",
            "valor": 19.90,
            "forma_pagamento": "Cartão",
            "banco_cartao": "Xp",
            "data_inicio": "2026-12-10",
            "status_padrao": "Pago/Recebido",
        },
    ).status_code == 201

    # 2. Validações de edição: rejeita duplicado e nome reservado "Físico"
    assert client.put("/api/banks/Xp", json={"name": "Nubank", "closing_day": 5}).status_code == 400
    assert client.put("/api/banks/Xp", json={"name": "Físico", "closing_day": 5}).status_code == 400

    # 3. Edita nome ("Xp" -> "XP Investimentos") e dia de fechamento (1 -> 15) e confirma propagação
    upd = client.put("/api/banks/Xp", json={"name": "XP Investimentos", "closing_day": 15})
    assert upd.status_code == 200
    upd_data = upd.get_json()
    assert upd_data["bank"] == "XP Investimentos"
    assert upd_data["closing_day"] == 15
    assert upd_data["renamed"] is True
    assert "XP Investimentos" in upd_data["banks"]
    assert "Xp" not in upd_data["banks"]
    # 2 lançamentos (compra + fixo gerado em Dez/2026) + 1 transferência + 1 item fixo = 4 registros propagados
    assert upd_data["propagation"]["transactions_updated"] == 2
    assert upd_data["propagation"]["transfers_updated"] == 1
    assert upd_data["propagation"]["recurring_updated"] == 1
    assert upd_data["propagation"]["total_updated"] == 4

    # 4. Verifica contagem de uso para confirmação antes de excluir
    usage = client.get("/api/banks/XP%20Investimentos/usage")
    assert usage.status_code == 200
    u_json = usage.get_json()
    assert u_json["transactions"] == 2
    assert u_json["transfers"] == 1
    assert u_json["recurring"] == 1
    assert u_json["total"] == 4

    # 5. Exclui todos os cartões (incluindo os padrões Bradesco e Nubank) até ficar com ZERO cartões
    for bank_name in ("XP Investimentos", "Bradesco", "Nubank"):
        del_res = client.delete(f"/api/banks/{bank_name}")
        assert del_res.status_code == 200

    # 6. Confirma que 0 cartões persiste após recarregar perfil/bootstrap (sem ressuscitar Bradesco/Nubank!)
    cfg_manager = app.config["CONFIG_MANAGER"]
    cfg_manager._profile_cache.clear()
    boot = client.get("/api/bootstrap").get_json()
    assert boot["config"]["banks"] == []
    assert boot["config"]["card_closing_days"] == {}

    # 7. Histórico salvo nas planilhas permanece 100% preservado e o dashboard continua funcionando
    txs = client.get("/api/transactions").get_json()["transactions"]
    assert any(t["Banco_Cartao"] == "XP Investimentos" and t["Descricao"] == "Compra XP" for t in txs)
    dash = client.get("/api/dashboard/monthly?year=2026&month=12")
    assert dash.status_code == 200
    assert dash.get_json()["flow"]["total_despesas"] == 139.90


def test_i_security_handshake_xxe_path_traversal_and_fresh_user(tmp_path: Path, isolated_env):
    """(i) Testa handshake de uso único (403 sem sessão), Sec-Fetch-Site, rate limit, XXE/XML Bomb, NaN/TypeError e Path Traversal."""
    # 1. Handshake criptográfico de sessão exclusiva do aplicativo Desktop + experiência limpa de novo usuário
    fresh_root = tmp_path / "fresh_organizy"
    nonce = secrets.token_urlsafe(32)
    sec_app = create_app(project_root=fresh_root, launch_nonce=nonce)
    sec_app.config["TESTING"] = True
    try:
        intruder = sec_app.test_client()
        # Processo externo tentando raspar GET / ou acessar API sem cookie HttpOnly -> bloqueado (403)
        assert intruder.get("/").status_code == 403
        assert intruder.get("/api/session", headers={"X-Organizy-Token": sec_app.config["API_TOKEN"]}).status_code == 403
        assert intruder.get("/?launch=token_invalido").status_code == 403

        # Janela oficial do PyWebView realiza handshake único
        official = sec_app.test_client()
        r_launch = official.get(f"/?launch={nonce}")
        assert r_launch.status_code == 302
        set_cookie = r_launch.headers.get("Set-Cookie", "")
        assert "__organizy_session=" in set_cookie
        assert "HttpOnly" in set_cookie
        assert "SameSite=Strict" in set_cookie

        # Redirect para / carrega HTML, queima o nonce permanentemente e aplica cabeçalhos modernos de isolamento
        r_home = official.get("/")
        assert r_home.status_code == 200
        assert sec_app.config["LAUNCH_NONCE"] is None
        assert "no-store" in r_home.headers.get("Cache-Control", "")
        assert r_home.headers.get("Cross-Origin-Opener-Policy") == "same-origin"
        assert r_home.headers.get("Cross-Origin-Resource-Policy") == "same-origin"
        assert "camera=()" in r_home.headers.get("Permissions-Policy", "")

        # Reaproveitar o mesmo launch_nonce após o consumo falha com 403!
        replay_client = sec_app.test_client()
        assert replay_client.get(f"/?launch={nonce}").status_code == 403

        # Novo usuário entra limpo na tela de boas-vindas (zero contas vinculadas)
        r_sess = official.get("/api/session", headers={"X-Organizy-Token": sec_app.config["API_TOKEN"]})
        assert r_sess.status_code == 200
        sess_json = r_sess.get_json()
        assert sess_json["is_authenticated"] is False
        assert sess_json["skip_welcome"] is False
        assert sess_json["accounts"] == []

        # Bloqueio de Sec-Fetch-Site: cross-site
        assert official.get(
            "/api/session",
            headers={
                "X-Organizy-Token": sec_app.config["API_TOKEN"],
                "Sec-Fetch-Site": "cross-site",
            },
        ).status_code == 403
    finally:
        sec_app.config["DB_MANAGER"].close()

    # 2. Rate limiting em rota sensível de sistema (429 Too Many Requests)
    app, client, _, _, _, _ = isolated_env
    _connect_alice_with_sheet(client)
    with patch("src.app.open_windows_microsoft_signin", return_value=True):
        assert client.post("/api/accounts/open-microsoft-login").status_code == 200
        r_rl = client.post("/api/accounts/open-microsoft-login")
        assert r_rl.status_code == 429
        assert r_rl.get_json()["code"] == "RATE_LIMITED"

    # 3. Bloqueio de XML Bomb / XXE (<!DOCTYPE / <!ENTITY) dentro de arquivo .xlsx importado
    xxe_xlsx = tmp_path / "malicioso_xxe.xlsx"
    with zipfile.ZipFile(xxe_xlsx, "w") as zf:
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe "explosao">]><workbook/>',
        )
    r_xxe = client.post("/api/database/sync-excel", json={"excel_file_path": str(xxe_xlsx)})
    assert r_xxe.status_code == 400
    assert "proibidas" in r_xxe.get_json()["error"].lower()

    # 4. Prevenção de crash 500 por NaN / Infinity / bool / valores gigantes e TypeError em payloads JSON
    for bad_val in ("NaN", "Infinity", True, 1e15):
        r_bad = client.post(
            "/api/transactions",
            json={
                "tipo": "Despesa",
                "data": "2026-12-10",
                "categoria": "Alimentação",
                "descricao": "Teste numérico",
                "forma_pagamento": "Pix",
                "valor": bad_val,
            },
        )
        assert r_bad.status_code == 400

    assert client.post("/api/years", json={"year": [2027]}).status_code == 400
    assert client.post("/api/years", json={"year": True}).status_code == 400

    # 5. Formula/DDE Injection com pipe '|' protegida com quotePrefix=True no Excel
    r_dde = client.post(
        "/api/transactions",
        json={
            "tipo": "Despesa",
            "data": "2026-12-11",
            "categoria": "Outros",
            "descricao": "|cmd /c calc",
            "forma_pagamento": "Pix",
            "valor": 10.0,
        },
    )
    assert r_dde.status_code == 201
    wb_dde = openpyxl.load_workbook(app.config["CONFIG_MANAGER"].excel_path)
    try:
        ws_b = wb_dde[BASE_SHEET]
        desc_cells = [ws_b.cell(row=r, column=9) for r in range(2, ws_b.max_row + 1)]
        target_cell = next(c for c in desc_cells if c.value == "|cmd /c calc")
        assert target_cell.quotePrefix is True
    finally:
        wb_dde.close()

    # 6. Confinamento contra Path Traversal se config.json ou profile.json forem adulterados em disco
    cfg_mgr = app.config["CONFIG_MANAGER"]
    raw_cfg = json.loads(cfg_mgr.config_path.read_text(encoding="utf-8"))
    raw_cfg["accounts"].append({"user_id": "../../evil", "email": "evil@x.com", "display_name": "Evil"})
    cfg_mgr.config_path.write_text(json.dumps(raw_cfg), encoding="utf-8")
    cfg_mgr._global_cache = None
    safe_accounts = cfg_mgr.load_global_config()["accounts"]
    assert all(a["user_id"] != "../../evil" for a in safe_accounts)

    prof = cfg_mgr.load_user_profile()
    tampered_sheet = {**prof["sheets"][0], "filename": "..\\..\\escape.xlsx"}
    resolved_local = cfg_mgr.get_sheet_local_path(tampered_sheet)
    assert resolved_local.parent == (cfg_mgr.get_user_dir() / "planilhas").resolve()


