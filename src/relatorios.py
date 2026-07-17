"""Criação de backup e do relatório gerencial em Excel."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import shutil
from typing import Iterable

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .estoque import Indicadores
from .validacoes import OcorrenciaValidacao

GRAFITE = "17202A"
CIANO = "007C91"
AZUL = "1F4E78"
BRANCO = "FFFFFF"
CINZA = "F3F6F8"
VERDE = "E2F0D9"
AMARELO = "FFF2CC"
VERMELHO = "FCE4D6"
BORDA = Side(style="thin", color="D9E2F3")


def _moeda_br(valor: float) -> str:
    texto = f"{valor:,.2f}"
    return "R$ " + texto.replace(",", "X").replace(".", ",").replace("X", ".")


def criar_backup(caminho_planilha: Path, pasta_backup: Path) -> Path:
    pasta_backup.mkdir(parents=True, exist_ok=True)
    instante = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = pasta_backup / f"backup_{instante}_{caminho_planilha.name}"
    shutil.copy2(caminho_planilha, destino)
    return destino


def _titulo(ws, texto: str, ultima_coluna: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ultima_coluna)
    celula = ws.cell(1, 1, texto)
    celula.fill = PatternFill("solid", fgColor=GRAFITE)
    celula.font = Font(color=BRANCO, bold=True, size=18)
    celula.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32


def _cabecalho(celula) -> None:
    celula.fill = PatternFill("solid", fgColor=CIANO)
    celula.font = Font(color=BRANCO, bold=True)
    celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    celula.border = Border(bottom=BORDA)


def _ajustar_colunas(ws, limite: int = 34) -> None:
    for coluna in ws.columns:
        letra = get_column_letter(coluna[0].column)
        maior = 0
        for celula in coluna:
            if celula.value is not None:
                maior = max(maior, len(str(celula.value)))
        ws.column_dimensions[letra].width = min(max(maior + 2, 11), limite)


def _adicionar_tabela(ws, referencia: str, nome: str) -> None:
    tabela = Table(displayName=nome, ref=referencia)
    estilo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    tabela.tableStyleInfo = estilo
    ws.add_table(tabela)


def _escrever_dataframe(ws, df: pd.DataFrame, linha_inicial: int = 3) -> None:
    for coluna, nome in enumerate(df.columns, start=1):
        celula = ws.cell(linha_inicial, coluna, nome)
        _cabecalho(celula)

    for indice_linha, valores in enumerate(df.itertuples(index=False, name=None), start=linha_inicial + 1):
        for indice_coluna, valor in enumerate(valores, start=1):
            if pd.isna(valor):
                valor = None
            elif isinstance(valor, pd.Timestamp):
                valor = valor.to_pydatetime()
            celula = ws.cell(indice_linha, indice_coluna, valor)
            celula.border = Border(bottom=Side(style="hair", color="D9E2F3"))
            celula.alignment = Alignment(vertical="center")


def _criar_resumo(
    wb: Workbook,
    indicadores: Indicadores,
    vendas: pd.DataFrame,
) -> None:
    ws = wb.active
    ws.title = "Resumo"
    _titulo(ws, "Relatório Gerencial — Loja de Tecnologia", 8)
    ws.sheet_view.showGridLines = False

    cartoes = [
        ("A3:B3", "A4:B6", "Faturamento", indicadores.faturamento, True),
        ("D3:E3", "D4:E6", "Lucro Bruto Estimado", indicadores.lucro_bruto_estimado, True),
        ("G3:H3", "G4:H6", "Ticket Médio", indicadores.ticket_medio, True),
        ("A8:B8", "A9:B11", "Vendas Confirmadas", indicadores.vendas_confirmadas, False),
        ("D8:E8", "D9:E11", "Itens Vendidos", indicadores.itens_vendidos, False),
        ("G8:H8", "G9:H11", "Estoque Baixo", indicadores.produtos_estoque_baixo, False),
    ]

    for cabecalho, corpo, texto, valor, monetario in cartoes:
        ws.merge_cells(cabecalho)
        ws.merge_cells(corpo)
        c_titulo = ws[cabecalho.split(":")[0]]
        c_valor = ws[corpo.split(":")[0]]
        c_titulo.value = texto
        c_titulo.fill = PatternFill("solid", fgColor=CIANO)
        c_titulo.font = Font(color=BRANCO, bold=True)
        c_titulo.alignment = Alignment(horizontal="center", vertical="center")
        c_valor.value = _moeda_br(float(valor)) if monetario else valor
        if not monetario:
            c_valor.number_format = "0"
        c_valor.fill = PatternFill("solid", fgColor=CINZA)
        c_valor.font = Font(color=GRAFITE, bold=True, size=18)
        c_valor.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A13:B13")
    ws["A13"] = "Valor atual do estoque"
    ws["C13"] = _moeda_br(indicadores.valor_estoque)
    ws.merge_cells("D13:F13")
    ws["D13"] = "Custo dos produtos vendidos"
    ws.merge_cells("G13:H13")
    ws["G13"] = _moeda_br(indicadores.custo_produtos_vendidos)
    for referencia in ["A13", "D13"]:
        ws[referencia].font = Font(bold=True, color=AZUL)
    for referencia in ["C13", "G13"]:
        ws[referencia].font = Font(bold=True, color=GRAFITE)
        ws[referencia].alignment = Alignment(horizontal="center")

    confirmadas = vendas[
        vendas["Status"].astype("string").str.strip().str.lower() == "confirmada"
    ].copy()
    if not confirmadas.empty:
        confirmadas["Mês"] = confirmadas["Data"].dt.to_period("M").astype(str)
        mensal = confirmadas.groupby("Mês", as_index=False).agg(
            Faturamento=("Total", "sum"),
            Itens=("Quantidade", "sum"),
            Vendas=("ID da Venda", "nunique"),
        )
    else:
        mensal = pd.DataFrame(columns=["Mês", "Faturamento", "Itens", "Vendas"])

    inicio = 16
    for coluna, nome in enumerate(mensal.columns, start=1):
        _cabecalho(ws.cell(inicio, coluna, nome))
    for linha, valores in enumerate(mensal.itertuples(index=False, name=None), start=inicio + 1):
        for coluna, valor in enumerate(valores, start=1):
            ws.cell(linha, coluna, valor)
        ws.cell(linha, 2).number_format = "R$ #,##0.00"

    if not mensal.empty:
        fim = inicio + len(mensal)
        grafico = BarChart()
        grafico.type = "col"
        grafico.style = 10
        grafico.title = "Faturamento por mês"
        grafico.y_axis.title = "Faturamento (R$)"
        grafico.x_axis.title = "Mês"
        dados = Reference(ws, min_col=2, min_row=inicio, max_row=fim)
        categorias = Reference(ws, min_col=1, min_row=inicio + 1, max_row=fim)
        grafico.add_data(dados, titles_from_data=True)
        grafico.set_categories(categorias)
        grafico.legend = None
        grafico.height = 7
        grafico.width = 13
        ws.add_chart(grafico, "F16")

    for coluna in [1, 2, 4, 5, 7, 8]:
        ws.column_dimensions[get_column_letter(coluna)].width = 18
    for coluna in [3, 6]:
        ws.column_dimensions[get_column_letter(coluna)].width = 12
    ws.freeze_panes = "A2"


def _criar_estoque(wb: Workbook, estoque: pd.DataFrame) -> None:
    ws = wb.create_sheet("Estoque")
    _titulo(ws, "Posição Atual do Estoque", len(estoque.columns))
    _escrever_dataframe(ws, estoque)
    fim = 3 + len(estoque)
    if len(estoque):
        _adicionar_tabela(ws, f"A3:{get_column_letter(len(estoque.columns))}{fim}", "TabelaEstoqueRelatorio")

    colunas_moeda = ["Preço de Custo", "Preço de Venda", "Valor em Estoque"]
    for nome in colunas_moeda:
        indice = estoque.columns.get_loc(nome) + 1
        for linha in range(4, fim + 1):
            ws.cell(linha, indice).number_format = "R$ #,##0.00"

    situacao_coluna = estoque.columns.get_loc("Situação") + 1
    letra = get_column_letter(situacao_coluna)
    if len(estoque):
        ws.conditional_formatting.add(
            f"{letra}4:{letra}{fim}",
            FormulaRule(formula=[f'${letra}4="BAIXO"'], fill=PatternFill("solid", fgColor=AMARELO)),
        )
        ws.conditional_formatting.add(
            f"{letra}4:{letra}{fim}",
            FormulaRule(formula=[f'${letra}4="SEM ESTOQUE"'], fill=PatternFill("solid", fgColor=VERMELHO)),
        )
    ws.freeze_panes = "A4"
    _ajustar_colunas(ws)


def _criar_vendas(wb: Workbook, vendas: pd.DataFrame) -> None:
    ws = wb.create_sheet("Vendas Processadas")
    _titulo(ws, "Vendas Processadas", len(vendas.columns))
    _escrever_dataframe(ws, vendas)
    fim = 3 + len(vendas)
    if len(vendas):
        _adicionar_tabela(ws, f"A3:{get_column_letter(len(vendas.columns))}{fim}", "TabelaVendasProcessadas")

    for nome in ["Preço Unitário", "Total", "Custo Total", "Lucro Bruto"]:
        indice = vendas.columns.get_loc(nome) + 1
        for linha in range(4, fim + 1):
            ws.cell(linha, indice).number_format = "R$ #,##0.00"
    data_coluna = vendas.columns.get_loc("Data") + 1
    for linha in range(4, fim + 1):
        ws.cell(linha, data_coluna).number_format = "dd/mm/yyyy"
    ws.freeze_panes = "A4"
    _ajustar_colunas(ws)


def _criar_validacoes(
    wb: Workbook, ocorrencias: Iterable[OcorrenciaValidacao]
) -> None:
    ws = wb.create_sheet("Validações")
    _titulo(ws, "Resultado das Validações", 5)
    cabecalhos = ["Nível", "Aba", "Linha", "Campo", "Mensagem"]
    for coluna, nome in enumerate(cabecalhos, start=1):
        _cabecalho(ws.cell(3, coluna, nome))

    lista = list(ocorrencias)
    if not lista:
        ws.cell(4, 1, "OK")
        ws.cell(4, 2, "Nenhum erro ou aviso encontrado.")
        ws.merge_cells("B4:E4")
        ws["A4"].fill = PatternFill("solid", fgColor=VERDE)
        ws["B4"].fill = PatternFill("solid", fgColor=VERDE)
    else:
        for linha, item in enumerate(lista, start=4):
            valores = [item.nivel, item.aba, item.linha, item.campo, item.mensagem]
            for coluna, valor in enumerate(valores, start=1):
                ws.cell(linha, coluna, valor)
            cor = VERMELHO if item.nivel == "ERRO" else AMARELO
            ws.cell(linha, 1).fill = PatternFill("solid", fgColor=cor)
            ws.cell(linha, 1).font = Font(bold=True)
        _adicionar_tabela(ws, f"A3:E{3 + len(lista)}", "TabelaValidacoes")

    ws.freeze_panes = "A4"
    _ajustar_colunas(ws, limite=60)


def gerar_relatorio(
    caminho_saida: Path,
    produtos: pd.DataFrame,
    vendas_processadas: pd.DataFrame,
    estoque: pd.DataFrame,
    ocorrencias: list[OcorrenciaValidacao],
    indicadores: Indicadores,
) -> Path:
    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    _criar_resumo(wb, indicadores, vendas_processadas)
    _criar_estoque(wb, estoque)
    _criar_vendas(wb, vendas_processadas)
    _criar_validacoes(wb, ocorrencias)
    wb.save(caminho_saida)
    return caminho_saida
