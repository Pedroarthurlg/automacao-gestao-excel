"""Configurações centrais da automação."""

from __future__ import annotations

ABAS_OBRIGATORIAS: dict[str, list[str]] = {
    "Produtos": [
        "ID",
        "Produto",
        "Categoria",
        "Preço de Custo",
        "Preço de Venda",
        "Estoque Inicial",
        "Estoque Mínimo",
    ],
    "Vendas": [
        "Data",
        "ID da Venda",
        "ID do Produto",
        "Quantidade",
        "Forma de Pagamento",
        "Status",
        "Cliente",
    ],
}

STATUS_PERMITIDOS = {"confirmada", "pendente", "cancelada"}
LINHA_CABECALHO_EXCEL = 3
PRIMEIRA_LINHA_DADOS_EXCEL = 4
