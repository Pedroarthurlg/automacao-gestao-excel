"""Cálculos de vendas, estoque e indicadores gerenciais."""

from __future__ import annotations

from dataclasses import dataclass

import pandas as pd


@dataclass(frozen=True, slots=True)
class Indicadores:
    produtos_cadastrados: int
    vendas_confirmadas: int
    itens_vendidos: float
    faturamento: float
    custo_produtos_vendidos: float
    lucro_bruto_estimado: float
    ticket_medio: float
    valor_estoque: float
    produtos_estoque_baixo: int


def _normalizar_status(serie: pd.Series) -> pd.Series:
    return serie.astype("string").str.strip().str.lower()


def preparar_vendas(
    produtos: pd.DataFrame, vendas: pd.DataFrame
) -> pd.DataFrame:
    """Relaciona as vendas aos produtos e recalcula preços e totais."""
    cadastro = produtos[[
        "ID", "Produto", "Categoria", "Preço de Custo", "Preço de Venda"
    ]].rename(columns={"ID": "ID do Produto"})

    resultado = vendas[[
        "Data", "ID da Venda", "ID do Produto", "Quantidade",
        "Forma de Pagamento", "Status", "Cliente"
    ]].copy()

    resultado = resultado.merge(cadastro, on="ID do Produto", how="left")
    resultado["Preço Unitário"] = resultado["Preço de Venda"]
    resultado["Total"] = resultado["Quantidade"] * resultado["Preço Unitário"]
    resultado["Custo Total"] = resultado["Quantidade"] * resultado["Preço de Custo"]
    resultado["Lucro Bruto"] = resultado["Total"] - resultado["Custo Total"]

    colunas = [
        "Data", "ID da Venda", "ID do Produto", "Produto", "Categoria",
        "Quantidade", "Preço Unitário", "Total", "Custo Total", "Lucro Bruto",
        "Forma de Pagamento", "Status", "Cliente",
    ]
    return resultado[colunas]


def calcular_estoque(
    produtos: pd.DataFrame, vendas_processadas: pd.DataFrame
) -> pd.DataFrame:
    confirmadas = vendas_processadas[
        _normalizar_status(vendas_processadas["Status"]) == "confirmada"
    ]
    quantidades = (
        confirmadas.groupby("ID do Produto", dropna=True)["Quantidade"]
        .sum()
        .rename("Quantidade Vendida")
    )

    estoque = produtos[[
        "ID", "Produto", "Categoria", "Preço de Custo", "Preço de Venda",
        "Estoque Inicial", "Estoque Mínimo"
    ]].copy()
    estoque = estoque.merge(quantidades, left_on="ID", right_index=True, how="left")
    estoque["Quantidade Vendida"] = estoque["Quantidade Vendida"].fillna(0)
    estoque["Estoque Atual"] = (
        estoque["Estoque Inicial"] - estoque["Quantidade Vendida"]
    ).clip(lower=0)
    estoque["Valor em Estoque"] = estoque["Estoque Atual"] * estoque["Preço de Custo"]

    def situacao(row: pd.Series) -> str:
        atual = float(row["Estoque Atual"])
        minimo = float(row["Estoque Mínimo"])
        if atual <= 0:
            return "SEM ESTOQUE"
        if atual <= minimo:
            return "BAIXO"
        return "NORMAL"

    estoque["Situação"] = estoque.apply(situacao, axis=1)
    return estoque


def calcular_indicadores(
    produtos: pd.DataFrame,
    vendas_processadas: pd.DataFrame,
    estoque: pd.DataFrame,
) -> Indicadores:
    confirmadas = vendas_processadas[
        _normalizar_status(vendas_processadas["Status"]) == "confirmada"
    ]

    faturamento = float(confirmadas["Total"].sum())
    custo = float(confirmadas["Custo Total"].sum())
    quantidade_vendas = int(confirmadas["ID da Venda"].nunique())

    return Indicadores(
        produtos_cadastrados=int(produtos["ID"].nunique()),
        vendas_confirmadas=quantidade_vendas,
        itens_vendidos=float(confirmadas["Quantidade"].sum()),
        faturamento=faturamento,
        custo_produtos_vendidos=custo,
        lucro_bruto_estimado=faturamento - custo,
        ticket_medio=faturamento / quantidade_vendas if quantidade_vendas else 0.0,
        valor_estoque=float(estoque["Valor em Estoque"].sum()),
        produtos_estoque_baixo=int((estoque["Situação"] != "NORMAL").sum()),
    )
