"""Regras de validação dos produtos e das vendas."""

from __future__ import annotations

from dataclasses import dataclass

import pandas as pd

from .config import PRIMEIRA_LINHA_DADOS_EXCEL, STATUS_PERMITIDOS


@dataclass(frozen=True, slots=True)
class OcorrenciaValidacao:
    nivel: str
    aba: str
    linha: int
    campo: str
    mensagem: str


def _linha_excel(indice: int) -> int:
    return PRIMEIRA_LINHA_DADOS_EXCEL + indice


def _vazio(valor: object) -> bool:
    return pd.isna(valor) or (isinstance(valor, str) and not valor.strip())


def _status_normalizado(valor: object) -> str:
    if _vazio(valor):
        return ""
    return str(valor).strip().lower()


def validar_dados(
    produtos: pd.DataFrame, vendas: pd.DataFrame
) -> list[OcorrenciaValidacao]:
    ocorrencias: list[OcorrenciaValidacao] = []

    # Produtos
    ids_validos: set[int] = set()
    ids_repetidos = produtos["ID"].dropna().duplicated(keep=False)

    for indice, produto in produtos.iterrows():
        linha = _linha_excel(indice)
        produto_id = produto["ID"]

        if pd.isna(produto_id):
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Produtos", linha, "ID", "O ID do produto é obrigatório."
            ))
        else:
            produto_id_int = int(produto_id)
            ids_validos.add(produto_id_int)
            if bool(ids_repetidos.loc[indice]):
                ocorrencias.append(OcorrenciaValidacao(
                    "ERRO", "Produtos", linha, "ID", f"ID de produto duplicado: {produto_id_int}."
                ))

        if _vazio(produto["Produto"]):
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Produtos", linha, "Produto", "O nome do produto é obrigatório."
            ))

        for campo in ["Preço de Custo", "Preço de Venda"]:
            valor = produto[campo]
            if pd.isna(valor) or float(valor) <= 0:
                ocorrencias.append(OcorrenciaValidacao(
                    "ERRO", "Produtos", linha, campo, f"{campo} deve ser maior que zero."
                ))

        for campo in ["Estoque Inicial", "Estoque Mínimo"]:
            valor = produto[campo]
            if pd.isna(valor) or float(valor) < 0:
                ocorrencias.append(OcorrenciaValidacao(
                    "ERRO", "Produtos", linha, campo, f"{campo} não pode ser negativo."
                ))

        custo = produto["Preço de Custo"]
        venda = produto["Preço de Venda"]
        if pd.notna(custo) and pd.notna(venda) and float(venda) < float(custo):
            ocorrencias.append(OcorrenciaValidacao(
                "AVISO", "Produtos", linha, "Preço de Venda",
                "O preço de venda é menor que o preço de custo."
            ))

    # Vendas
    ids_venda_repetidos = vendas["ID da Venda"].dropna().duplicated(keep=False)

    for indice, venda in vendas.iterrows():
        linha = _linha_excel(indice)

        if _vazio(venda["ID da Venda"]):
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "ID da Venda", "O ID da venda é obrigatório."
            ))
        elif bool(ids_venda_repetidos.loc[indice]):
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "ID da Venda",
                f"ID de venda duplicado: {venda['ID da Venda']}."
            ))

        if pd.isna(venda["Data"]):
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "Data", "A data da venda é inválida ou está vazia."
            ))

        produto_id = venda["ID do Produto"]
        if pd.isna(produto_id):
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "ID do Produto", "O ID do produto é obrigatório."
            ))
        elif int(produto_id) not in ids_validos:
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "ID do Produto",
                f"O produto de ID {int(produto_id)} não está cadastrado."
            ))

        quantidade = venda["Quantidade"]
        if pd.isna(quantidade) or float(quantidade) <= 0:
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "Quantidade",
                "A quantidade deve ser maior que zero."
            ))

        status = _status_normalizado(venda["Status"])
        if not status:
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "Status", "O status é obrigatório."
            ))
        elif status not in STATUS_PERMITIDOS:
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", linha, "Status",
                "Status inválido. Use Confirmada, Pendente ou Cancelada."
            ))

        if _vazio(venda["Forma de Pagamento"]):
            ocorrencias.append(OcorrenciaValidacao(
                "AVISO", "Vendas", linha, "Forma de Pagamento",
                "A forma de pagamento não foi informada."
            ))

        if _vazio(venda["Cliente"]):
            ocorrencias.append(OcorrenciaValidacao(
                "AVISO", "Vendas", linha, "Cliente", "O cliente não foi informado."
            ))

    # Verificação cumulativa de estoque para vendas confirmadas
    estoque_disponivel = {
        int(row["ID"]): float(row["Estoque Inicial"])
        for _, row in produtos.dropna(subset=["ID", "Estoque Inicial"]).iterrows()
    }
    vendas_ordenadas = vendas.copy()
    vendas_ordenadas["_indice_original"] = vendas_ordenadas.index
    vendas_ordenadas = vendas_ordenadas.sort_values(
        by=["Data", "_indice_original"], na_position="last"
    )

    for _, venda in vendas_ordenadas.iterrows():
        if _status_normalizado(venda["Status"]) != "confirmada":
            continue
        produto_id = venda["ID do Produto"]
        quantidade = venda["Quantidade"]
        if pd.isna(produto_id) or pd.isna(quantidade) or float(quantidade) <= 0:
            continue
        produto_id_int = int(produto_id)
        if produto_id_int not in estoque_disponivel:
            continue

        indice_original = int(venda["_indice_original"])
        if float(quantidade) > estoque_disponivel[produto_id_int]:
            ocorrencias.append(OcorrenciaValidacao(
                "ERRO", "Vendas", _linha_excel(indice_original), "Quantidade",
                f"Estoque insuficiente para confirmar a venda do produto {produto_id_int}. "
                f"Disponível: {estoque_disponivel[produto_id_int]:g}."
            ))
        else:
            estoque_disponivel[produto_id_int] -= float(quantidade)

    return ocorrencias


def possui_erros(ocorrencias: list[OcorrenciaValidacao]) -> bool:
    return any(item.nivel == "ERRO" for item in ocorrencias)
