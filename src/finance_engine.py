"""Motor financeiro do Organizy: parcelamento, rollover em cascata, fechamento de cartão e análises."""

from __future__ import annotations

import calendar
import uuid
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, Iterable, List, Optional, Tuple

from .constants import (
    MONTH_ABBR_PT,
    MONTH_NAMES_PT,
    PHYSICAL_ACCOUNT_LABEL,
    VALID_PAYMENT_METHODS,
    VALID_STATUSES,
    VALID_TYPES,
)


def parse_date(value: Any) -> date:
    """Converte string (DD/MM/AAAA ou AAAA-MM-DD) ou date/datetime em datetime.date."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or "").strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Data inválida: '{value}'. Use o formato DD/MM/AAAA ou AAAA-MM-DD.")


def format_date_br(dt: date) -> str:
    """Formata data no padrão brasileiro DD/MM/AAAA."""
    return dt.strftime("%d/%m/%Y")


def format_date_iso(dt: date) -> str:
    """Formata data no padrão ISO AAAA-MM-DD."""
    return dt.strftime("%Y-%m-%d")


def add_months(base_date: date, months: int) -> date:
    """Soma meses calendário preservando virada de ano e ajustando dias de fim de mês."""
    total_months = (base_date.year * 12 + (base_date.month - 1)) + months
    year, zero_month = divmod(total_months, 12)
    month = zero_month + 1
    last_day = calendar.monthrange(year, month)[1]
    return date(year, month, min(base_date.day, last_day))


def compute_card_closing_date(year: int, month: int, closing_day: Optional[int]) -> Optional[Dict[str, Any]]:
    """Calcula a data real de fechamento da fatura no mês/ano (ajustando meses curtos)."""
    if closing_day is None:
        return None
    last_day = calendar.monthrange(year, month)[1]
    effective_day = max(1, min(int(closing_day), last_day))
    dt = date(year, month, effective_day)
    return {
        "configured_day": int(closing_day),
        "effective_day": effective_day,
        "date_br": format_date_br(dt),
        "date_iso": format_date_iso(dt),
    }


_MAX_MONEY_VALUE = Decimal("999999999.99")
_MAX_CATEGORY_LEN = 60
_MAX_DESCRIPTION_LEN = 300
_MAX_BANK_LEN = 40


def to_money(value: Any) -> Decimal:
    """Converte entrada monetária para Decimal finito com 2 casas decimais e limite seguro."""
    if isinstance(value, bool):
        raise ValueError("Valor monetário inválido.")
    if isinstance(value, Decimal):
        dec = value
    elif isinstance(value, (int, float)):
        try:
            dec = Decimal(str(value))
        except Exception as exc:
            raise ValueError(f"Valor numérico inválido: '{value}'.") from exc
    else:
        raw = str(value or "").strip().replace("R$", "").replace(" ", "")
        if not raw:
            raise ValueError("Informe um valor numérico válido.")
        if "," in raw and "." in raw:
            if raw.rfind(",") > raw.rfind("."):
                raw = raw.replace(".", "").replace(",", ".")
            else:
                raw = raw.replace(",", "")
        elif "," in raw:
            raw = raw.replace(",", ".")
        try:
            dec = Decimal(raw)
        except Exception as exc:
            raise ValueError(f"Valor numérico inválido: '{value}'.") from exc

    if not dec.is_finite():
        raise ValueError("Valor numérico inválido (NaN/Infinito não permitido).")
    if abs(dec) > _MAX_MONEY_VALUE:
        raise ValueError("O valor informado excede o limite máximo permitido (R$ 999.999.999,99).")
    return dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def parse_installment_numbers(parcela_str: str) -> Tuple[int, int]:
    """Extrai (parcela_atual, total_parcelas) de '2/6'."""
    text = str(parcela_str or "1/1").strip()
    if "/" not in text:
        return (1, 1)
    left, right = text.split("/", 1)
    try:
        return (max(1, int(left.strip())), max(1, int(right.strip())))
    except ValueError:
        return (1, 1)


def generate_group_id() -> str:
    """Gera identificador único legível para um grupo de parcelas."""
    return f"GRP-{uuid.uuid4().hex[:8].upper()}"


def normalize_account_name(raw_name: Any, allowed_banks: Optional[Iterable[str]] = None) -> str:
    """Normaliza nome de banco ou dinheiro físico ('Físico')."""
    clean = str(raw_name or "").strip()
    if not clean or clean.lower() == "n/a":
        return "N/A"
    if clean.lower() in ("físico", "fisico", "dinheiro físico", "dinheiro fisico", "espécie", "especie"):
        return PHYSICAL_ACCOUNT_LABEL
    if allowed_banks:
        bank_map = {str(b).strip().lower(): str(b).strip() for b in allowed_banks if str(b).strip()}
        return bank_map.get(clean.lower(), clean)
    return clean


def normalize_transaction_payload(
    payload: Dict[str, Any],
    allowed_banks: Optional[Iterable[str]] = None,
    min_year: int = 2026,
    min_month: int = 12,
) -> Dict[str, Any]:
    """Valida e normaliza os campos de um lançamento único ou base de parcelamento."""
    dt = parse_date(payload.get("data") or payload.get("Data"))
    if (dt.year, dt.month) < (min_year, min_month):
        raise ValueError(
            f"O sistema aceita lançamentos a partir de {MONTH_NAMES_PT[min_month]} de {min_year} "
            f"(01/{min_month:02d}/{min_year})."
        )

    tipo = str(payload.get("tipo") or payload.get("Tipo") or "").strip()
    if tipo not in VALID_TYPES:
        raise ValueError(f"Tipo inválido: '{tipo}'. Use 'Despesa' ou 'Receita'.")

    categoria = str(payload.get("categoria") or payload.get("Categoria") or "").strip()
    if not categoria:
        raise ValueError("Informe a categoria do lançamento.")
    if len(categoria) > _MAX_CATEGORY_LEN:
        raise ValueError(f"A categoria deve ter no máximo {_MAX_CATEGORY_LEN} caracteres.")

    descricao = str(payload.get("descricao") or payload.get("Descricao") or "").strip()
    if not descricao:
        raise ValueError("Informe uma descrição para o lançamento.")
    if len(descricao) > _MAX_DESCRIPTION_LEN:
        raise ValueError(f"A descrição deve ter no máximo {_MAX_DESCRIPTION_LEN} caracteres.")

    forma_pagamento = str(
        payload.get("forma_pagamento") or payload.get("Forma_Pagamento") or "Pix"
    ).strip()
    if forma_pagamento not in VALID_PAYMENT_METHODS:
        raise ValueError(
            f"Forma de pagamento inválida: '{forma_pagamento}'. Use Pix, Dinheiro ou Cartão."
        )

    raw_bank = payload.get("banco_cartao") if "banco_cartao" in payload else payload.get("Banco_Cartao")
    norm_bank = normalize_account_name(raw_bank, allowed_banks=allowed_banks)
    if norm_bank not in ("N/A", PHYSICAL_ACCOUNT_LABEL) and len(norm_bank) > _MAX_BANK_LEN:
        raise ValueError(f"O nome do banco/cartão deve ter no máximo {_MAX_BANK_LEN} caracteres.")

    if forma_pagamento == "Cartão":
        if norm_bank in ("N/A", PHYSICAL_ACCOUNT_LABEL):
            raise ValueError(
                "Para pagamentos no Cartão, selecione obrigatoriamente o Banco/Cartão (ex.: Bradesco ou Nubank)."
            )
        banco_cartao = norm_bank
    elif forma_pagamento == "Dinheiro":
        banco_cartao = PHYSICAL_ACCOUNT_LABEL if norm_bank == "N/A" else norm_bank
    else:
        # Pix (Receita ou Despesa): aceita qualquer banco cadastrado, 'Físico' ou 'N/A' (retrocompatível)
        banco_cartao = norm_bank

    status = str(payload.get("status") or payload.get("Status") or "Pago/Recebido").strip()
    if status not in VALID_STATUSES:
        raise ValueError(f"Status inválido: '{status}'. Use 'Pago/Recebido' ou 'Pendente'.")

    valor = to_money(payload.get("valor") if "valor" in payload else payload.get("Valor"))
    if valor <= Decimal("0.00"):
        raise ValueError("O valor do lançamento deve ser maior que zero.")

    return {
        "Data": dt,
        "Ano": dt.year,
        "Mes_Num": dt.month,
        "Mes_Nome": MONTH_NAMES_PT[dt.month],
        "Tipo": tipo,
        "Categoria": categoria,
        "Descricao": descricao,
        "Forma_Pagamento": forma_pagamento,
        "Banco_Cartao": banco_cartao,
        "Status": status,
        "Valor": float(valor),
        "_ValorDecimal": valor,
    }


def build_transactions_from_payload(
    payload: Dict[str, Any],
    next_id: int,
    allowed_banks: Optional[Iterable[str]] = None,
    min_year: int = 2026,
    min_month: int = 12,
) -> List[Dict[str, Any]]:
    """Cria 1 lançamento à vista ou N lançamentos parcelados (2x a 48x) vinculados por ID_Grupo_Parcela."""
    base = normalize_transaction_payload(
        payload,
        allowed_banks=allowed_banks,
        min_year=min_year,
        min_month=min_month,
    )
    valor_dec: Decimal = base.pop("_ValorDecimal")

    parcelado = bool(payload.get("parcelado", False))
    num_parcelas = int(payload.get("num_parcelas") or 1)
    modo_valor = str(payload.get("modo_valor_parcela") or "total").strip().lower()

    if base["Forma_Pagamento"] != "Cartão" or not parcelado or num_parcelas <= 1:
        return [
            {
                "ID": next_id,
                "ID_Grupo_Parcela": "",
                **base,
                "Parcela": "1/1",
            }
        ]

    if num_parcelas < 2 or num_parcelas > 48:
        raise ValueError("O número de parcelas deve estar entre 2 e 48.")

    if modo_valor not in ("total", "parcela"):
        raise ValueError("Modo de valor da parcela inválido. Use 'total' ou 'parcela'.")

    if modo_valor == "total":
        total_cents = int((valor_dec * 100).to_integral_value(rounding=ROUND_HALF_UP))
        base_cents, remainder = divmod(total_cents, num_parcelas)
        installment_values = [
            Decimal(base_cents + (remainder if idx == 0 else 0)) / Decimal(100)
            for idx in range(num_parcelas)
        ]
    else:
        installment_values = [valor_dec for _ in range(num_parcelas)]

    group_id = generate_group_id()
    records: List[Dict[str, Any]] = []
    start_date: date = base["Data"]

    for i in range(num_parcelas):
        dt_i = add_months(start_date, i)
        status_i = base["Status"] if i == 0 else payload.get("status_futuras", "Pendente")
        if status_i not in VALID_STATUSES:
            status_i = "Pendente"
        records.append(
            {
                "ID": next_id + i,
                "ID_Grupo_Parcela": group_id,
                "Data": dt_i,
                "Ano": dt_i.year,
                "Mes_Num": dt_i.month,
                "Mes_Nome": MONTH_NAMES_PT[dt_i.month],
                "Tipo": base["Tipo"],
                "Categoria": base["Categoria"],
                "Descricao": base["Descricao"],
                "Forma_Pagamento": base["Forma_Pagamento"],
                "Banco_Cartao": base["Banco_Cartao"],
                "Parcela": f"{i + 1}/{num_parcelas}",
                "Status": status_i,
                "Valor": float(installment_values[i]),
            }
        )

    return records


def iter_year_months(start_ym: Tuple[int, int], end_ym: Tuple[int, int]) -> List[Tuple[int, int]]:
    """Retorna lista contínua de tuplas (ano, mes) de start_ym até end_ym inclusive."""
    sy, sm = start_ym
    ey, em = end_ym
    if (ey, em) < (sy, sm):
        return [(sy, sm)]
    result: List[Tuple[int, int]] = []
    y, m = sy, sm
    while (y, m) <= (ey, em):
        result.append((y, m))
        m += 1
        if m > 12:
            m = 1
            y += 1
    return result


def compute_rollover_series(
    transactions: List[Dict[str, Any]],
    start_year: int = 2026,
    start_month: int = 12,
    until_year: Optional[int] = None,
    until_month: Optional[int] = None,
    allowed_years: Optional[Iterable[int]] = None,
) -> List[Dict[str, Any]]:
    """Calcula a série cronológica contínua com transporte de saldo (positivo e negativo) em cascata."""
    start_ym = (int(start_year), int(start_month))
    allowed_set = {int(y) for y in allowed_years} if allowed_years is not None else None

    monthly_totals: Dict[Tuple[int, int], Dict[str, Decimal]] = {}
    max_ym = start_ym

    for tx in transactions:
        ym = (int(tx["Ano"]), int(tx["Mes_Num"]))
        if allowed_set is not None and ym[0] not in allowed_set:
            continue
        if ym < start_ym:
            start_ym = ym
        if ym > max_ym:
            max_ym = ym
        bucket = monthly_totals.setdefault(
            ym, {"receitas": Decimal("0.00"), "despesas": Decimal("0.00")}
        )
        val = to_money(tx["Valor"])
        if tx["Tipo"] == "Receita":
            bucket["receitas"] += val
        else:
            bucket["despesas"] += val

    if until_year is not None and until_month is not None:
        target_ym = (int(until_year), int(until_month))
        if target_ym > max_ym:
            max_ym = target_ym

    if allowed_set is not None:
        max_allowed = max(allowed_set)
        if (max_allowed, 12) > max_ym:
            max_ym = (max_allowed, 12)

    series: List[Dict[str, Any]] = []
    running_balance = Decimal("0.00")

    for y, m in iter_year_months(start_ym, max_ym):
        if allowed_set is not None and y not in allowed_set:
            continue
        bucket = monthly_totals.get((y, m), {"receitas": Decimal("0.00"), "despesas": Decimal("0.00")})
        receitas = bucket["receitas"]
        despesas = bucket["despesas"]
        saldo_anterior = running_balance
        resultado_mes = receitas - despesas
        saldo_final = saldo_anterior + resultado_mes

        if receitas > Decimal("0.00"):
            taxa_poupanca_ratio = float(
                (resultado_mes / receitas).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
            )
            taxa_poupanca_pct = round(taxa_poupanca_ratio * 100.0, 2)
        else:
            taxa_poupanca_ratio = 0.0
            taxa_poupanca_pct = 0.0

        series.append(
            {
                "Ano": y,
                "Mes_Num": m,
                "Mes_Nome": MONTH_NAMES_PT[m],
                "Mes_Abrev": MONTH_ABBR_PT[m],
                "Ano_Mes": f"{y}-{m:02d}",
                "Saldo_Anterior_Transportado": float(saldo_anterior),
                "Total_Receitas": float(receitas),
                "Total_Despesas": float(despesas),
                "Resultado_Do_Mes": float(resultado_mes),
                "Saldo_Final_Acumulado": float(saldo_final),
                "Taxa_Poupanca": taxa_poupanca_ratio,
                "Taxa_Poupanca_Pct": taxa_poupanca_pct,
            }
        )
        running_balance = saldo_final

    return series


def _pct_variation(current: float, previous: Optional[float]) -> Optional[float]:
    if previous is None or abs(previous) < 1e-9:
        return None
    return round(((current - previous) / abs(previous)) * 100.0, 2)


def _serialize_tx(tx: Dict[str, Any]) -> Dict[str, Any]:
    dt = parse_date(tx["Data"])
    return {
        "ID": int(tx["ID"]),
        "ID_Grupo_Parcela": str(tx.get("ID_Grupo_Parcela") or ""),
        "Data": format_date_br(dt),
        "Data_ISO": format_date_iso(dt),
        "Ano": int(tx["Ano"]),
        "Mes_Num": int(tx["Mes_Num"]),
        "Mes_Nome": MONTH_NAMES_PT[int(tx["Mes_Num"])],
        "Tipo": str(tx["Tipo"]),
        "Categoria": str(tx["Categoria"]),
        "Descricao": str(tx["Descricao"]),
        "Forma_Pagamento": str(tx["Forma_Pagamento"]),
        "Banco_Cartao": str(tx.get("Banco_Cartao") or "N/A"),
        "Parcela": str(tx.get("Parcela") or "1/1"),
        "Status": str(tx.get("Status") or "Pago/Recebido"),
        "Valor": round(float(tx["Valor"]), 2),
    }


def _compute_pareto(expenses: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Calcula a Análise de Pareto (Regra 80/20) por categoria de despesa."""
    by_cat: Dict[str, Decimal] = {}
    total = Decimal("0.00")
    for tx in expenses:
        val = to_money(tx["Valor"])
        cat = str(tx["Categoria"])
        by_cat[cat] = by_cat.get(cat, Decimal("0.00")) + val
        total += val

    if total <= Decimal("0.00"):
        return {"items": [], "top_80_categories": [], "total_expenses": 0.0}

    ordered = sorted(by_cat.items(), key=lambda kv: kv[1], reverse=True)
    items: List[Dict[str, Any]] = []
    top_80: List[str] = []
    acc_pct = 0.0
    reached_80 = False

    for cat, val in ordered:
        share_pct = round(float((val / total) * Decimal("100")), 2)
        acc_pct = round(min(100.0, acc_pct + share_pct), 2)
        is_vital = not reached_80
        if is_vital:
            top_80.append(cat)
        if acc_pct >= 80.0:
            reached_80 = True
        items.append(
            {
                "categoria": cat,
                "valor": float(val),
                "percentual": share_pct,
                "acumulado_pct": acc_pct,
                "vital_80": is_vital,
            }
        )

    return {
        "items": items,
        "top_80_categories": top_80,
        "total_expenses": float(total),
    }


def _compute_payment_comparison(
    expenses: List[Dict[str, Any]],
    banks: List[str],
) -> Dict[str, Any]:
    """Calcula comparativo de gastos por Banco/Cartão vs Pix vs Dinheiro."""
    totals: Dict[str, Decimal] = {}
    for bank in banks:
        totals[f"Cartão {bank}"] = Decimal("0.00")
    totals["Pix"] = Decimal("0.00")
    totals["Dinheiro"] = Decimal("0.00")

    card_invoices: Dict[str, Decimal] = {bank: Decimal("0.00") for bank in banks}

    for tx in expenses:
        val = to_money(tx["Valor"])
        method = str(tx["Forma_Pagamento"])
        bank = str(tx.get("Banco_Cartao") or "N/A")
        if method == "Cartão" and bank != "N/A":
            label = f"Cartão {bank}"
            totals[label] = totals.get(label, Decimal("0.00")) + val
            card_invoices[bank] = card_invoices.get(bank, Decimal("0.00")) + val
        elif method == "Pix":
            totals["Pix"] += val
        elif method == "Dinheiro":
            totals["Dinheiro"] += val
        else:
            totals[method] = totals.get(method, Decimal("0.00")) + val

    pix_dinheiro = totals["Pix"] + totals["Dinheiro"]
    return {
        "labels": list(totals.keys()),
        "values": [float(v) for v in totals.values()],
        "by_card": {k: float(v) for k, v in card_invoices.items()},
        "pix": float(totals["Pix"]),
        "dinheiro": float(totals["Dinheiro"]),
        "pix_e_dinheiro": float(pix_dinheiro),
        "total_cartoes": float(sum(card_invoices.values(), Decimal("0.00"))),
    }


def _compute_extremes(expenses: List[Dict[str, Any]]) -> Dict[str, Optional[Dict[str, Any]]]:
    if not expenses:
        return {"maior_despesa": None, "menor_despesa": None}
    maior = max(expenses, key=lambda t: (float(t["Valor"]), int(t["ID"])))
    menor = min(expenses, key=lambda t: (float(t["Valor"]), int(t["ID"])))
    return {
        "maior_despesa": _serialize_tx(maior),
        "menor_despesa": _serialize_tx(menor),
    }


def filter_transactions_by_card(
    transactions: List[Dict[str, Any]],
    card_filter: str = "Todos",
) -> List[Dict[str, Any]]:
    """Aplica o filtro dedicado de cartões (Todos, Bradesco, Nubank ou banco customizado)."""
    clean = (card_filter or "Todos").strip()
    if not clean or clean.lower() == "todos":
        return list(transactions)
    target = clean.lower()
    if target.startswith("cartão "):
        target = target[len("cartão "):].strip()
    return [
        tx
        for tx in transactions
        if str(tx.get("Forma_Pagamento")) == "Cartão"
        and str(tx.get("Banco_Cartao") or "").strip().lower() == target
    ]


def _resolve_selected_bank(card_filter: str, banks: List[str]) -> Optional[str]:
    clean = (card_filter or "Todos").strip()
    if not clean or clean.lower() == "todos":
        return None
    bank_key = clean[len("Cartão "):].strip() if clean.lower().startswith("cartão ") else clean
    for b in banks:
        if b.lower() == bank_key.lower():
            return b
    return bank_key


def normalize_transfer_payload(
    payload: Dict[str, Any],
    allowed_banks: Optional[Iterable[str]] = None,
    min_year: int = 2026,
    min_month: int = 12,
) -> Dict[str, Any]:
    """Valida e normaliza uma movimentação/transferência entre bancos ou dinheiro físico."""
    dt = parse_date(payload.get("data") or payload.get("Data"))
    if (dt.year, dt.month) < (min_year, min_month):
        raise ValueError(
            f"A data da movimentação deve ser a partir de {MONTH_NAMES_PT[min_month]} de {min_year}."
        )

    origem = normalize_account_name(
        payload.get("origem") if "origem" in payload else payload.get("Origem"),
        allowed_banks=allowed_banks,
    )
    destino = normalize_account_name(
        payload.get("destino") if "destino" in payload else payload.get("Destino"),
        allowed_banks=allowed_banks,
    )
    if origem == "N/A":
        raise ValueError("Selecione a conta de origem da movimentação.")
    if destino == "N/A":
        raise ValueError("Selecione a conta de destino da movimentação.")
    if origem.lower() == destino.lower():
        raise ValueError("A conta de origem e a conta de destino devem ser diferentes.")

    valor = to_money(payload.get("valor") if "valor" in payload else payload.get("Valor"))
    if valor <= Decimal("0.00"):
        raise ValueError("O valor da movimentação deve ser maior que zero.")

    descricao = str(payload.get("descricao") or payload.get("Descricao") or "").strip()[:140]
    if not descricao:
        descricao = f"Movimentação {origem} → {destino}"

    return {
        "Data": dt,
        "Origem": origem,
        "Destino": destino,
        "Valor": float(valor),
        "Descricao": descricao,
    }


def normalize_recurring_payload(
    payload: Dict[str, Any],
    allowed_banks: Optional[Iterable[str]] = None,
) -> Dict[str, Any]:
    """Valida e normaliza um custo ou receita fixa mensal (descrição opcional)."""
    tipo = str(payload.get("tipo") or payload.get("Tipo") or "").strip()
    if tipo not in VALID_TYPES:
        raise ValueError(f"Tipo inválido: '{tipo}'. Use 'Despesa' ou 'Receita'.")

    titulo = str(payload.get("titulo") or payload.get("Titulo") or "").strip()[:100]
    if not titulo:
        raise ValueError("Informe o nome do custo ou receita fixa (ex.: Spotify, Salário, Academia).")

    descricao = str(payload.get("descricao") or payload.get("Descricao") or "").strip()[:160]

    categoria = str(payload.get("categoria") or payload.get("Categoria") or "").strip()
    if not categoria:
        raise ValueError("Selecione a categoria do item fixo.")
    if len(categoria) > _MAX_CATEGORY_LEN:
        raise ValueError(f"A categoria deve ter no máximo {_MAX_CATEGORY_LEN} caracteres.")

    valor = to_money(payload.get("valor") if "valor" in payload else payload.get("Valor"))
    if valor <= Decimal("0.00"):
        raise ValueError("O valor mensal deve ser maior que zero.")

    forma_pagamento = str(
        payload.get("forma_pagamento") or payload.get("Forma_Pagamento") or "Pix"
    ).strip()
    if forma_pagamento not in VALID_PAYMENT_METHODS:
        raise ValueError("Forma de pagamento inválida. Use Pix, Dinheiro ou Cartão.")

    raw_bank = payload.get("banco_cartao") if "banco_cartao" in payload else payload.get("Banco_Cartao")
    norm_bank = normalize_account_name(raw_bank, allowed_banks=allowed_banks)
    if norm_bank not in ("N/A", PHYSICAL_ACCOUNT_LABEL) and len(norm_bank) > _MAX_BANK_LEN:
        raise ValueError(f"O nome do banco/cartão deve ter no máximo {_MAX_BANK_LEN} caracteres.")
    if forma_pagamento == "Cartão":
        if norm_bank in ("N/A", PHYSICAL_ACCOUNT_LABEL):
            raise ValueError("Selecione o banco/cartão para custos fixos no Cartão.")
        banco_cartao = norm_bank
    elif forma_pagamento == "Dinheiro":
        banco_cartao = PHYSICAL_ACCOUNT_LABEL if norm_bank == "N/A" else norm_bank
    else:
        if norm_bank == "N/A":
            raise ValueError("Selecione em qual banco (ou Físico) este item fixo constará.")
        banco_cartao = norm_bank

    dt_inicio = parse_date(payload.get("data_inicio") or payload.get("Data_Inicio"))
    if dt_inicio.year < 1990 or dt_inicio.year > 2150:
        raise ValueError("A data de início deve estar entre os anos 1990 e 2150.")

    dia_raw = payload.get("dia_vencimento") or payload.get("Dia_Vencimento")
    if dia_raw is not None and str(dia_raw).strip() != "":
        try:
            dia_venc = max(1, min(31, int(dia_raw)))
        except (TypeError, ValueError):
            dia_venc = dt_inicio.day
    else:
        dia_venc = dt_inicio.day

    status_padrao = str(
        payload.get("status_padrao") or payload.get("Status_Padrao") or "Pendente"
    ).strip()
    if status_padrao not in VALID_STATUSES:
        status_padrao = "Pendente"

    ativo_raw = payload.get("ativo") if "ativo" in payload else payload.get("Ativo", "Sim")
    if isinstance(ativo_raw, bool):
        ativo = "Sim" if ativo_raw else "Não"
    else:
        ativo = "Não" if str(ativo_raw).strip().lower() in ("não", "nao", "false", "0") else "Sim"

    return {
        "Tipo": tipo,
        "Titulo": titulo,
        "Descricao": descricao,
        "Categoria": categoria,
        "Valor": float(valor),
        "Forma_Pagamento": forma_pagamento,
        "Banco_Cartao": banco_cartao,
        "Data_Inicio": dt_inicio,
        "Dia_Vencimento": dia_venc,
        "Status_Padrao": status_padrao,
        "Ativo": ativo,
    }


def _serialize_transfer(tr: Dict[str, Any]) -> Dict[str, Any]:
    dt = parse_date(tr["Data"])
    return {
        "ID": int(tr["ID"]),
        "Data": format_date_br(dt),
        "Data_ISO": format_date_iso(dt),
        "Ano": dt.year,
        "Mes_Num": dt.month,
        "Origem": str(tr["Origem"]),
        "Destino": str(tr["Destino"]),
        "Valor": round(float(tr["Valor"]), 2),
        "Descricao": str(tr.get("Descricao") or ""),
    }


def compute_bank_balances(
    transactions: List[Dict[str, Any]],
    transfers: Optional[List[Dict[str, Any]]],
    banks: List[str],
    cutoff_ym: Tuple[int, int],
    period_year: int,
    period_month: Optional[int] = None,
    allowed_years: Optional[Iterable[int]] = None,
) -> Dict[str, Any]:
    """
    Calcula o saldo acumulado até cutoff_ym de cada banco cadastrado + Físico,
    considerando receitas/despesas realizadas (Pago/Recebido) e movimentações entre contas.
    """
    allowed_set = {int(y) for y in allowed_years} if allowed_years is not None else None
    ordered_names: List[str] = []
    seen_lower: Dict[str, str] = {}

    def _ensure_account(name: str) -> str:
        norm = normalize_account_name(name, allowed_banks=banks)
        if norm == "N/A":
            return "N/A"
        low = norm.lower()
        if low not in seen_lower:
            seen_lower[low] = norm
            ordered_names.append(norm)
        return seen_lower[low]

    for b in banks:
        _ensure_account(b)
    _ensure_account(PHYSICAL_ACCOUNT_LABEL)

    stats: Dict[str, Dict[str, Decimal]] = {
        name: {
            "saldo": Decimal("0.00"),
            "receitas": Decimal("0.00"),
            "despesas": Decimal("0.00"),
            "transf_in": Decimal("0.00"),
            "transf_out": Decimal("0.00"),
            "pendente_net": Decimal("0.00"),
        }
        for name in ordered_names
    }

    unassigned_balance = Decimal("0.00")
    unassigned_count = 0

    for tx in transactions:
        ym = (int(tx["Ano"]), int(tx["Mes_Num"]))
        if ym > cutoff_ym:
            continue
        if allowed_set is not None and ym[0] not in allowed_set:
            continue

        val = to_money(tx["Valor"])
        is_income = tx["Tipo"] == "Receita"
        is_paid = str(tx.get("Status") or "Pago/Recebido") == "Pago/Recebido"
        raw_acc = tx.get("Banco_Cartao") or "N/A"
        if str(raw_acc).strip().lower() == "n/a" and str(tx.get("Forma_Pagamento")) == "Dinheiro":
            raw_acc = PHYSICAL_ACCOUNT_LABEL
        acc_name = _ensure_account(raw_acc)

        if acc_name == "N/A":
            if is_paid:
                unassigned_balance += val if is_income else -val
                unassigned_count += 1
            continue

        bucket = stats.setdefault(
            acc_name,
            {
                "saldo": Decimal("0.00"),
                "receitas": Decimal("0.00"),
                "despesas": Decimal("0.00"),
                "transf_in": Decimal("0.00"),
                "transf_out": Decimal("0.00"),
                "pendente_net": Decimal("0.00"),
            },
        )
        if is_paid:
            if is_income:
                bucket["receitas"] += val
                bucket["saldo"] += val
            else:
                bucket["despesas"] += val
                bucket["saldo"] -= val
        else:
            bucket["pendente_net"] += val if is_income else -val

    period_transfers: List[Dict[str, Any]] = []
    all_transfers = list(transfers or [])
    for tr in all_transfers:
        dt = parse_date(tr["Data"])
        ym = (dt.year, dt.month)
        if allowed_set is not None and dt.year not in allowed_set:
            continue
        if ym <= cutoff_ym:
            val = to_money(tr["Valor"])
            orig = _ensure_account(tr["Origem"])
            dest = _ensure_account(tr["Destino"])
            for acc_key in (orig, dest):
                if acc_key != "N/A" and acc_key not in stats:
                    stats[acc_key] = {
                        "saldo": Decimal("0.00"),
                        "receitas": Decimal("0.00"),
                        "despesas": Decimal("0.00"),
                        "transf_in": Decimal("0.00"),
                        "transf_out": Decimal("0.00"),
                        "pendente_net": Decimal("0.00"),
                    }
            if orig != "N/A":
                stats[orig]["transf_out"] += val
                stats[orig]["saldo"] -= val
            if dest != "N/A":
                stats[dest]["transf_in"] += val
                stats[dest]["saldo"] += val

        if dt.year == period_year and (period_month is None or dt.month == period_month):
            period_transfers.append(_serialize_transfer(tr))

    period_transfers.sort(key=lambda t: (t["Data_ISO"], t["ID"]), reverse=True)

    # Garante 'Físico' sempre ao final da lista de bancos digitais para leitura intuitiva
    display_order = [n for n in ordered_names if n != PHYSICAL_ACCOUNT_LABEL]
    if PHYSICAL_ACCOUNT_LABEL in stats:
        display_order.append(PHYSICAL_ACCOUNT_LABEL)

    accounts_list: List[Dict[str, Any]] = []
    named_total = Decimal("0.00")
    for name in display_order:
        st = stats[name]
        named_total += st["saldo"]
        accounts_list.append(
            {
                "name": name,
                "is_physical": name == PHYSICAL_ACCOUNT_LABEL,
                "balance": float(st["saldo"]),
                "receitas": float(st["receitas"]),
                "despesas": float(st["despesas"]),
                "transf_in": float(st["transf_in"]),
                "transf_out": float(st["transf_out"]),
                "pendente_net": float(st["pendente_net"]),
            }
        )

    total_balance = named_total + unassigned_balance
    return {
        "accounts": accounts_list,
        "accounts_total": float(named_total),
        "unassigned_balance": float(unassigned_balance),
        "unassigned_count": unassigned_count,
        "total_balance": float(total_balance),
        "period_transfers": period_transfers,
        "transfers_count": len(all_transfers),
    }


def compute_monthly_dashboard(
    transactions: List[Dict[str, Any]],
    year: int,
    month: int,
    banks: List[str],
    card_filter: str = "Todos",
    reference_today: Optional[date] = None,
    start_year: int = 2026,
    start_month: int = 12,
    card_closing_days: Optional[Dict[str, Optional[int]]] = None,
    allowed_years: Optional[Iterable[int]] = None,
    transfers: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Calcula todas as métricas, gráficos, fechamento de cartão e listas para a visão mensal."""
    today = reference_today or date.today()
    closing_days = card_closing_days or {}

    rollover = compute_rollover_series(
        transactions,
        start_year=start_year,
        start_month=start_month,
        until_year=max(year, start_year),
        until_month=12,
        allowed_years=allowed_years,
    )
    rollover_map = {(r["Ano"], r["Mes_Num"]): r for r in rollover}
    current_roll = rollover_map.get(
        (year, month),
        {
            "Ano": year,
            "Mes_Num": month,
            "Mes_Nome": MONTH_NAMES_PT[month],
            "Saldo_Anterior_Transportado": 0.0,
            "Total_Receitas": 0.0,
            "Total_Despesas": 0.0,
            "Resultado_Do_Mes": 0.0,
            "Saldo_Final_Acumulado": 0.0,
            "Taxa_Poupanca": 0.0,
            "Taxa_Poupanca_Pct": 0.0,
        },
    )

    prev_y, prev_m = (year - 1, 12) if month == 1 else (year, month - 1)
    prev_roll = rollover_map.get((prev_y, prev_m))
    yoy_roll = rollover_map.get((year - 1, month))

    month_txs_all = [
        tx for tx in transactions if int(tx["Ano"]) == year and int(tx["Mes_Num"]) == month
    ]
    month_txs_all.sort(key=lambda t: (parse_date(t["Data"]), int(t["ID"])))

    filtered_txs = filter_transactions_by_card(month_txs_all, card_filter)
    expenses_all = [tx for tx in month_txs_all if tx["Tipo"] == "Despesa"]
    expenses_filtered = [tx for tx in filtered_txs if tx["Tipo"] == "Despesa"]
    incomes_filtered = [tx for tx in filtered_txs if tx["Tipo"] == "Receita"]

    payment_comp = _compute_payment_comparison(expenses_all, banks)
    card_clean = (card_filter or "Todos").strip()
    selected_bank = _resolve_selected_bank(card_clean, banks)

    closing_day_lookup = {str(k).lower(): v for k, v in closing_days.items()}
    if selected_bank is None:
        selected_card_label = "Todos os Cartões"
        selected_card_total = payment_comp["total_cartoes"]
        closing_info = None
    else:
        selected_card_label = f"Cartão {selected_bank}"
        selected_card_total = round(
            sum(
                float(tx["Valor"])
                for tx in expenses_all
                if tx["Forma_Pagamento"] == "Cartão"
                and str(tx.get("Banco_Cartao") or "").lower() == selected_bank.lower()
            ),
            2,
        )
        raw_day = closing_day_lookup.get(selected_bank.lower())
        closing_info = compute_card_closing_date(year, month, raw_day)

    extremes = _compute_extremes(expenses_filtered)
    pareto = _compute_pareto(expenses_filtered)

    total_exp_filtered = sum(float(tx["Valor"]) for tx in expenses_filtered)
    total_inc_filtered = sum(float(tx["Valor"]) for tx in incomes_filtered)
    avg_expense_per_tx = (
        round(total_exp_filtered / len(expenses_filtered), 2) if expenses_filtered else 0.0
    )
    avg_income_per_tx = (
        round(total_inc_filtered / len(incomes_filtered), 2) if incomes_filtered else 0.0
    )

    year_rows = [r for r in rollover if r["Ano"] == year]
    active_income_months = [r["Total_Receitas"] for r in year_rows if r["Total_Receitas"] > 0]
    active_expense_months = [r["Total_Despesas"] for r in year_rows if r["Total_Despesas"] > 0]
    avg_monthly_income_year = (
        round(sum(active_income_months) / len(active_income_months), 2)
        if active_income_months
        else 0.0
    )
    avg_monthly_expense_year = (
        round(sum(active_expense_months) / len(active_expense_months), 2)
        if active_expense_months
        else 0.0
    )

    days_in_month = calendar.monthrange(year, month)[1]
    if (year, month) == (today.year, today.month):
        elapsed_days = max(1, today.day)
        projection_mode = "em_andamento"
    else:
        elapsed_days = days_in_month
        projection_mode = "fechado" if (year, month) < (today.year, today.month) else "futuro"

    daily_avg_expense = round(total_exp_filtered / elapsed_days, 2) if elapsed_days > 0 else 0.0
    projected_month_expense = (
        round(daily_avg_expense * days_in_month, 2)
        if projection_mode == "em_andamento"
        else round(total_exp_filtered, 2)
    )

    monthly_chart = []
    for m_idx in range(1, 13):
        r = rollover_map.get((year, m_idx))
        monthly_chart.append(
            {
                "mes_num": m_idx,
                "mes_abrev": MONTH_ABBR_PT[m_idx],
                "mes_nome": MONTH_NAMES_PT[m_idx],
                "receitas": r["Total_Receitas"] if r else 0.0,
                "despesas": r["Total_Despesas"] if r else 0.0,
                "resultado": r["Resultado_Do_Mes"] if r else 0.0,
                "saldo_final": r["Saldo_Final_Acumulado"] if r else 0.0,
                "ativo": (year, m_idx) >= (start_year, start_month),
            }
        )

    pago_despesas = round(
        sum(float(t["Valor"]) for t in expenses_filtered if t["Status"] == "Pago/Recebido"), 2
    )
    pendente_despesas = round(
        sum(float(t["Valor"]) for t in expenses_filtered if t["Status"] == "Pendente"), 2
    )
    pago_despesas_all = round(
        sum(float(t["Valor"]) for t in expenses_all if t["Status"] == "Pago/Recebido"), 2
    )
    pendente_despesas_all = round(
        sum(float(t["Valor"]) for t in expenses_all if t["Status"] == "Pendente"), 2
    )

    bank_balances = compute_bank_balances(
        transactions=transactions,
        transfers=transfers,
        banks=banks,
        cutoff_ym=(year, month),
        period_year=year,
        period_month=month,
        allowed_years=allowed_years,
    )

    return {
        "mode": "monthly",
        "period": {
            "year": year,
            "month": month,
            "month_name": MONTH_NAMES_PT[month],
            "month_abbr": MONTH_ABBR_PT[month],
            "days_in_month": days_in_month,
            "elapsed_days": elapsed_days,
            "projection_mode": projection_mode,
            "start_year": start_year,
            "start_month": start_month,
        },
        "card_filter": card_clean,
        "flow": {
            "saldo_anterior": current_roll["Saldo_Anterior_Transportado"],
            "total_receitas": current_roll["Total_Receitas"],
            "total_despesas": current_roll["Total_Despesas"],
            "resultado_mes": current_roll["Resultado_Do_Mes"],
            "saldo_final": current_roll["Saldo_Final_Acumulado"],
            "taxa_poupanca_pct": current_roll["Taxa_Poupanca_Pct"],
            "filtered_despesas": round(total_exp_filtered, 2),
            "filtered_receitas": round(total_inc_filtered, 2),
            "pago_despesas": pago_despesas,
            "pendente_despesas": pendente_despesas,
            "pago_despesas_all": pago_despesas_all,
            "pendente_despesas_all": pendente_despesas_all,
        },
        "card_summary": {
            "selected_bank": selected_bank,
            "selected_label": selected_card_label,
            "selected_total": selected_card_total,
            "closing_day": closing_info["configured_day"] if closing_info else None,
            "closing_date_br": closing_info["date_br"] if closing_info else None,
            "by_card": payment_comp["by_card"],
            "total_all_cards": payment_comp["total_cartoes"],
            "all_closing_days": closing_days,
        },
        "extremes": extremes,
        "averages": {
            "media_gasto_por_lancamento": avg_expense_per_tx,
            "media_receita_por_lancamento": avg_income_per_tx,
            "media_mensal_gastos_ano": avg_monthly_expense_year,
            "media_mensal_recebimentos_ano": avg_monthly_income_year,
            "gasto_medio_diario": daily_avg_expense,
            "projecao_fechamento": projected_month_expense,
            "qtd_despesas": len(expenses_filtered),
            "qtd_receitas": len(incomes_filtered),
        },
        "variations": {
            "mom_despesas_pct": _pct_variation(
                current_roll["Total_Despesas"],
                prev_roll["Total_Despesas"] if prev_roll else None,
            ),
            "mom_receitas_pct": _pct_variation(
                current_roll["Total_Receitas"],
                prev_roll["Total_Receitas"] if prev_roll else None,
            ),
            "mom_resultado_pct": _pct_variation(
                current_roll["Resultado_Do_Mes"],
                prev_roll["Resultado_Do_Mes"] if prev_roll else None,
            ),
            "yoy_despesas_pct": _pct_variation(
                current_roll["Total_Despesas"],
                yoy_roll["Total_Despesas"] if yoy_roll else None,
            ),
            "yoy_receitas_pct": _pct_variation(
                current_roll["Total_Receitas"],
                yoy_roll["Total_Receitas"] if yoy_roll else None,
            ),
        },
        "pareto": pareto,
        "charts": {
            "monthly_income_vs_expense": monthly_chart,
            "by_category": pareto["items"],
            "payment_comparison": payment_comp,
        },
        "transactions": [_serialize_tx(t) for t in filtered_txs],
        "total_transactions_unfiltered": len(month_txs_all),
        "bank_balances": bank_balances,
    }


def compute_annual_dashboard(
    transactions: List[Dict[str, Any]],
    year: int,
    banks: List[str],
    card_filter: str = "Todos",
    reference_today: Optional[date] = None,
    start_year: int = 2026,
    start_month: int = 12,
    card_closing_days: Optional[Dict[str, Optional[int]]] = None,
    allowed_years: Optional[Iterable[int]] = None,
    transfers: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Calcula a Visão Anual Consolidada para o ano selecionado (com YoY e rollover dinâmico)."""
    today = reference_today or date.today()
    closing_days = card_closing_days or {}

    rollover = compute_rollover_series(
        transactions,
        start_year=start_year,
        start_month=start_month,
        until_year=max(year, start_year),
        until_month=12,
        allowed_years=allowed_years,
    )
    year_roll = [r for r in rollover if r["Ano"] == year]
    prev_year_roll = [r for r in rollover if r["Ano"] == year - 1]

    saldo_inicial_ano = year_roll[0]["Saldo_Anterior_Transportado"] if year_roll else 0.0
    total_receitas_ano = round(sum(r["Total_Receitas"] for r in year_roll), 2)
    total_despesas_ano = round(sum(r["Total_Despesas"] for r in year_roll), 2)
    resultado_ano = round(total_receitas_ano - total_despesas_ano, 2)
    saldo_final_ano = year_roll[-1]["Saldo_Final_Acumulado"] if year_roll else 0.0
    taxa_poupanca_ano = (
        round((resultado_ano / total_receitas_ano) * 100.0, 2)
        if total_receitas_ano > 0
        else 0.0
    )

    prev_receitas = round(sum(r["Total_Receitas"] for r in prev_year_roll), 2) if prev_year_roll else None
    prev_despesas = round(sum(r["Total_Despesas"] for r in prev_year_roll), 2) if prev_year_roll else None

    year_txs_all = [tx for tx in transactions if int(tx["Ano"]) == year]
    year_txs_all.sort(key=lambda t: (parse_date(t["Data"]), int(t["ID"])))
    filtered_txs = filter_transactions_by_card(year_txs_all, card_filter)

    expenses_all = [tx for tx in year_txs_all if tx["Tipo"] == "Despesa"]
    expenses_filtered = [tx for tx in filtered_txs if tx["Tipo"] == "Despesa"]
    incomes_filtered = [tx for tx in filtered_txs if tx["Tipo"] == "Receita"]

    payment_comp = _compute_payment_comparison(expenses_all, banks)
    card_clean = (card_filter or "Todos").strip()
    selected_bank = _resolve_selected_bank(card_clean, banks)
    closing_day_lookup = {str(k).lower(): v for k, v in closing_days.items()}

    if selected_bank is None:
        selected_card_label = "Todos os Cartões (Ano)"
        selected_card_total = payment_comp["total_cartoes"]
        selected_closing_day = None
    else:
        selected_card_label = f"Cartão {selected_bank} (Ano)"
        selected_card_total = round(
            sum(
                float(tx["Valor"])
                for tx in expenses_all
                if tx["Forma_Pagamento"] == "Cartão"
                and str(tx.get("Banco_Cartao") or "").lower() == selected_bank.lower()
            ),
            2,
        )
        selected_closing_day = closing_day_lookup.get(selected_bank.lower())

    extremes = _compute_extremes(expenses_filtered)
    pareto = _compute_pareto(expenses_filtered)

    total_exp_filtered = sum(float(tx["Valor"]) for tx in expenses_filtered)
    total_inc_filtered = sum(float(tx["Valor"]) for tx in incomes_filtered)
    months_in_year = len(year_roll) if year_roll else 1
    active_exp_months = len([r for r in year_roll if r["Total_Despesas"] > 0]) or 1
    active_inc_months = len([r for r in year_roll if r["Total_Receitas"] > 0]) or 1

    period_start = date(year, start_month, 1) if year == start_year else date(year, 1, 1)
    period_end = date(year, 12, 31)
    days_total = max(1, (period_end - period_start).days + 1)
    if period_start <= today <= period_end:
        elapsed_days = max(1, (today - period_start).days + 1)
    else:
        elapsed_days = days_total

    daily_avg = round(total_exp_filtered / elapsed_days, 2) if elapsed_days > 0 else 0.0
    projected_annual = (
        round(daily_avg * days_total, 2)
        if period_start <= today <= period_end
        else round(total_exp_filtered, 2)
    )

    years_present = sorted({r["Ano"] for r in rollover})
    yearly_comparison = []
    for yr in years_present:
        rows_yr = [r for r in rollover if r["Ano"] == yr]
        rec_yr = round(sum(r["Total_Receitas"] for r in rows_yr), 2)
        desp_yr = round(sum(r["Total_Despesas"] for r in rows_yr), 2)
        n_m = len(rows_yr) or 1
        yearly_comparison.append(
            {
                "ano": yr,
                "total_receitas": rec_yr,
                "total_despesas": desp_yr,
                "resultado": round(rec_yr - desp_yr, 2),
                "media_mensal_receitas": round(rec_yr / n_m, 2),
                "media_mensal_despesas": round(desp_yr / n_m, 2),
            }
        )

    rollover_map = {(r["Ano"], r["Mes_Num"]): r for r in year_roll}
    monthly_chart = []
    for m_idx in range(1, 13):
        r = rollover_map.get((year, m_idx))
        monthly_chart.append(
            {
                "mes_num": m_idx,
                "mes_abrev": MONTH_ABBR_PT[m_idx],
                "mes_nome": MONTH_NAMES_PT[m_idx],
                "saldo_anterior": r["Saldo_Anterior_Transportado"] if r else 0.0,
                "receitas": r["Total_Receitas"] if r else 0.0,
                "despesas": r["Total_Despesas"] if r else 0.0,
                "resultado": r["Resultado_Do_Mes"] if r else 0.0,
                "saldo_final": r["Saldo_Final_Acumulado"] if r else 0.0,
                "taxa_poupanca_pct": r["Taxa_Poupanca_Pct"] if r else 0.0,
                "ativo": (year, m_idx) >= (start_year, start_month),
            }
        )

    pago_despesas_ano = round(
        sum(float(t["Valor"]) for t in expenses_filtered if t["Status"] == "Pago/Recebido"), 2
    )
    pendente_despesas_ano = round(
        sum(float(t["Valor"]) for t in expenses_filtered if t["Status"] == "Pendente"), 2
    )
    pago_despesas_ano_all = round(
        sum(float(t["Valor"]) for t in expenses_all if t["Status"] == "Pago/Recebido"), 2
    )
    pendente_despesas_ano_all = round(
        sum(float(t["Valor"]) for t in expenses_all if t["Status"] == "Pendente"), 2
    )

    bank_balances = compute_bank_balances(
        transactions=transactions,
        transfers=transfers,
        banks=banks,
        cutoff_ym=(year, 12),
        period_year=year,
        period_month=None,
        allowed_years=allowed_years,
    )

    return {
        "mode": "annual",
        "period": {
            "year": year,
            "months_count": months_in_year,
            "days_in_period": days_total,
            "elapsed_days": elapsed_days,
            "start_year": start_year,
            "start_month": start_month,
        },
        "card_filter": card_clean,
        "flow": {
            "saldo_anterior": saldo_inicial_ano,
            "total_receitas": total_receitas_ano,
            "total_despesas": total_despesas_ano,
            "resultado_mes": resultado_ano,
            "saldo_final": saldo_final_ano,
            "taxa_poupanca_pct": taxa_poupanca_ano,
            "filtered_despesas": round(total_exp_filtered, 2),
            "filtered_receitas": round(total_inc_filtered, 2),
            "pago_despesas": pago_despesas_ano,
            "pendente_despesas": pendente_despesas_ano,
            "pago_despesas_all": pago_despesas_ano_all,
            "pendente_despesas_all": pendente_despesas_ano_all,
        },
        "card_summary": {
            "selected_bank": selected_bank,
            "selected_label": selected_card_label,
            "selected_total": selected_card_total,
            "closing_day": selected_closing_day,
            "closing_date_br": None,
            "by_card": payment_comp["by_card"],
            "total_all_cards": payment_comp["total_cartoes"],
            "all_closing_days": closing_days,
        },
        "extremes": extremes,
        "averages": {
            "media_gasto_por_lancamento": (
                round(total_exp_filtered / len(expenses_filtered), 2) if expenses_filtered else 0.0
            ),
            "media_receita_por_lancamento": (
                round(total_inc_filtered / len(incomes_filtered), 2) if incomes_filtered else 0.0
            ),
            "media_mensal_gastos_ano": round(total_exp_filtered / active_exp_months, 2),
            "media_mensal_recebimentos_ano": round(total_inc_filtered / active_inc_months, 2),
            "gasto_medio_diario": daily_avg,
            "projecao_fechamento": projected_annual,
            "qtd_despesas": len(expenses_filtered),
            "qtd_receitas": len(incomes_filtered),
        },
        "variations": {
            "mom_despesas_pct": None,
            "mom_receitas_pct": None,
            "mom_resultado_pct": None,
            "yoy_despesas_pct": _pct_variation(total_despesas_ano, prev_despesas),
            "yoy_receitas_pct": _pct_variation(total_receitas_ano, prev_receitas),
        },
        "pareto": pareto,
        "charts": {
            "monthly_income_vs_expense": monthly_chart,
            "by_category": pareto["items"],
            "payment_comparison": payment_comp,
            "yearly_comparison": yearly_comparison,
        },
        "monthly_breakdown": year_roll,
        "transactions": [_serialize_tx(t) for t in filtered_txs],
        "total_transactions_unfiltered": len(year_txs_all),
        "bank_balances": bank_balances,
    }
