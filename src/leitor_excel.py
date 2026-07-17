"""Leitura e preparação dos dados da planilha Excel."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import warnings

import pandas as pd

from .config import ABAS_OBRIGATORIAS


class ErroPlanilha(Exception):
    """Erro de estrutura, leitura ou localização da planilha."""


@dataclass(slots=True)
class DadosPlanilha:
    produtos: pd.DataFrame
    vendas: pd.DataFrame


def _limpar_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    resultado = df.copy()
    resultado.columns = [str(coluna).strip() for coluna in resultado.columns]
    resultado = resultado.dropna(how="all").reset_index(drop=True)
    return resultado


def _validar_colunas(nome_aba: str, df: pd.DataFrame) -> None:
    obrigatorias = ABAS_OBRIGATORIAS[nome_aba]
    ausentes = [coluna for coluna in obrigatorias if coluna not in df.columns]
    if ausentes:
        lista = ", ".join(ausentes)
        raise ErroPlanilha(
            f"A aba '{nome_aba}' não possui as colunas obrigatórias: {lista}."
        )


def carregar_planilha(caminho: str | Path) -> DadosPlanilha:
    """Carrega as abas Produtos e Vendas e normaliza seus tipos principais."""
    arquivo = Path(caminho)
    if not arquivo.exists():
        raise ErroPlanilha(f"Planilha não encontrada: {arquivo}")
    if arquivo.suffix.lower() != ".xlsx":
        raise ErroPlanilha("O arquivo informado deve possuir a extensão .xlsx.")

    # A planilha usa recursos visuais que versões do openpyxl podem ignorar na
    # leitura. Isso não interfere nos valores utilizados pela automação.
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Unknown extension is not supported")
        warnings.filterwarnings(
            "ignore", message="Conditional Formatting extension is not supported"
        )
        try:
            excel = pd.ExcelFile(arquivo, engine="openpyxl")
        except Exception as exc:
            raise ErroPlanilha(f"Não foi possível abrir a planilha: {exc}") from exc

        abas_ausentes = [
            nome for nome in ABAS_OBRIGATORIAS if nome not in excel.sheet_names
        ]
        if abas_ausentes:
            raise ErroPlanilha(
                "Abas obrigatórias ausentes: " + ", ".join(abas_ausentes)
            )

        try:
            produtos = pd.read_excel(
                excel, sheet_name="Produtos", header=2, engine="openpyxl"
            )
            vendas = pd.read_excel(
                excel, sheet_name="Vendas", header=2, engine="openpyxl"
            )
        except Exception as exc:
            raise ErroPlanilha(f"Erro ao ler as abas da planilha: {exc}") from exc

    produtos = _limpar_dataframe(produtos)
    vendas = _limpar_dataframe(vendas)
    _validar_colunas("Produtos", produtos)
    _validar_colunas("Vendas", vendas)

    # IDs e quantidades ficam numéricos, mas continuam aceitando valores vazios
    # para que a etapa de validação possa gerar uma mensagem clara.
    for coluna in ["ID", "Preço de Custo", "Preço de Venda", "Estoque Inicial", "Estoque Mínimo"]:
        produtos[coluna] = pd.to_numeric(produtos[coluna], errors="coerce")

    for coluna in ["ID do Produto", "Quantidade"]:
        vendas[coluna] = pd.to_numeric(vendas[coluna], errors="coerce")

    vendas["Data"] = pd.to_datetime(vendas["Data"], errors="coerce")

    for coluna in ["Produto", "Categoria"]:
        produtos[coluna] = produtos[coluna].astype("string").str.strip()

    for coluna in ["ID da Venda", "Forma de Pagamento", "Status", "Cliente"]:
        vendas[coluna] = vendas[coluna].astype("string").str.strip()

    return DadosPlanilha(produtos=produtos, vendas=vendas)
