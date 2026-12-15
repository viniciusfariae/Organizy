"""Constantes de domínio do aplicativo Organizy."""

from __future__ import annotations

BASE_SHEET = "Base_Dados"
CATEGORIES_SHEET = "dCategorias"
CALENDAR_SHEET = "dCalendario"
SUMMARY_SHEET = "Resumo_Anual"
TRANSFERS_SHEET = "Transferencias"
RECURRING_SHEET = "Fixos_Mensais"

PHYSICAL_ACCOUNT_LABEL = "Físico"

STRUCTURAL_SHEETS = {
    BASE_SHEET,
    CATEGORIES_SHEET,
    CALENDAR_SHEET,
    SUMMARY_SHEET,
    TRANSFERS_SHEET,
    RECURRING_SHEET,
}

BASE_COLUMNS = [
    "ID",
    "ID_Grupo_Parcela",
    "Data",
    "Ano",
    "Mes_Num",
    "Mes_Nome",
    "Tipo",
    "Categoria",
    "Descricao",
    "Forma_Pagamento",
    "Banco_Cartao",
    "Parcela",
    "Status",
    "Valor",
]

SUMMARY_COLUMNS = [
    "Ano",
    "Mes_Num",
    "Mes_Nome",
    "Saldo_Anterior_Transportado",
    "Total_Receitas",
    "Total_Despesas",
    "Resultado_Do_Mes",
    "Saldo_Final_Acumulado",
    "Taxa_Poupanca",
]

CATEGORY_COLUMNS = ["ID_Categoria", "Categoria", "Tipo", "Cor_Hex", "Ativo"]

CALENDAR_COLUMNS = [
    "Data",
    "Ano",
    "Mes_Num",
    "Mes_Nome",
    "Mes_Abrev",
    "Ano_Mes",
    "Mes_Ano_Label",
    "Trimestre",
    "Dia",
    "Dia_Semana",
    "Eh_Fim_Semana",
]

TRANSFER_COLUMNS = [
    "ID",
    "Data",
    "Origem",
    "Destino",
    "Valor",
    "Descricao",
]

RECURRING_COLUMNS = [
    "ID_Fixo",
    "Tipo",
    "Titulo",
    "Descricao",
    "Categoria",
    "Valor",
    "Forma_Pagamento",
    "Banco_Cartao",
    "Data_Inicio",
    "Dia_Vencimento",
    "Status_Padrao",
    "Ativo",
]

MONTH_NAMES_PT = {
    1: "Janeiro",
    2: "Fevereiro",
    3: "Março",
    4: "Abril",
    5: "Maio",
    6: "Junho",
    7: "Julho",
    8: "Agosto",
    9: "Setembro",
    10: "Outubro",
    11: "Novembro",
    12: "Dezembro",
}

MONTH_ABBR_PT = {
    1: "Jan",
    2: "Fev",
    3: "Mar",
    4: "Abr",
    5: "Mai",
    6: "Jun",
    7: "Jul",
    8: "Ago",
    9: "Set",
    10: "Out",
    11: "Nov",
    12: "Dez",
}

WEEKDAY_NAMES_PT = {
    0: "Segunda-feira",
    1: "Terça-feira",
    2: "Quarta-feira",
    3: "Quinta-feira",
    4: "Sexta-feira",
    5: "Sábado",
    6: "Domingo",
}

VALID_TYPES = ("Despesa", "Receita")
VALID_PAYMENT_METHODS = ("Pix", "Dinheiro", "Cartão")
VALID_STATUSES = ("Pago/Recebido", "Pendente")

DEFAULT_CATEGORIES = [
    # Despesas
    {"Categoria": "Alimentação", "Tipo": "Despesa", "Cor_Hex": "#F97316"},
    {"Categoria": "Supermercado", "Tipo": "Despesa", "Cor_Hex": "#FB923C"},
    {"Categoria": "Moradia", "Tipo": "Despesa", "Cor_Hex": "#EF4444"},
    {"Categoria": "Contas e Utilidades", "Tipo": "Despesa", "Cor_Hex": "#E11D48"},
    {"Categoria": "Transporte", "Tipo": "Despesa", "Cor_Hex": "#3B82F6"},
    {"Categoria": "Saúde", "Tipo": "Despesa", "Cor_Hex": "#10B981"},
    {"Categoria": "Educação", "Tipo": "Despesa", "Cor_Hex": "#6366F1"},
    {"Categoria": "Lazer", "Tipo": "Despesa", "Cor_Hex": "#A855F7"},
    {"Categoria": "Vestuário", "Tipo": "Despesa", "Cor_Hex": "#EC4899"},
    {"Categoria": "Assinaturas e Serviços", "Tipo": "Despesa", "Cor_Hex": "#06B6D4"},
    {"Categoria": "Compras Pessoais", "Tipo": "Despesa", "Cor_Hex": "#8B5CF6"},
    {"Categoria": "Impostos e Taxas", "Tipo": "Despesa", "Cor_Hex": "#64748B"},
    {"Categoria": "Viagens", "Tipo": "Despesa", "Cor_Hex": "#0EA5E9"},
    {"Categoria": "Pets", "Tipo": "Despesa", "Cor_Hex": "#D97706"},
    {"Categoria": "Outros Gastos", "Tipo": "Despesa", "Cor_Hex": "#94A3B8"},
    # Receitas
    {"Categoria": "Salário", "Tipo": "Receita", "Cor_Hex": "#16A34A"},
    {"Categoria": "Freelance / Extra", "Tipo": "Receita", "Cor_Hex": "#22C55E"},
    {"Categoria": "Investimentos", "Tipo": "Receita", "Cor_Hex": "#14B8A6"},
    {"Categoria": "Reembolso", "Tipo": "Receita", "Cor_Hex": "#0D9488"},
    {"Categoria": "Vendas", "Tipo": "Receita", "Cor_Hex": "#84CC16"},
    {"Categoria": "Mesada", "Tipo": "Receita", "Cor_Hex": "#34D399"},
    {"Categoria": "Outras Receitas", "Tipo": "Receita", "Cor_Hex": "#4ADE80"},
]

FALLBACK_PALETTE = [
    "#2563EB",
    "#7C3AED",
    "#DB2777",
    "#DC2626",
    "#EA580C",
    "#CA8A04",
    "#16A34A",
    "#0D9488",
    "#0284C7",
    "#4F46E5",
]


def format_month_sheet_name(year: int, month: int) -> str:
    """Retorna o nome da aba espelho mensal, ex.: 'Dez-2026'."""
    return f"{MONTH_ABBR_PT[month]}-{year}"
