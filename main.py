"""Ponto de entrada da automação de vendas e estoque."""

from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from src.estoque import calcular_estoque, calcular_indicadores, preparar_vendas
from src.leitor_excel import ErroPlanilha, carregar_planilha
from src.relatorios import criar_backup, gerar_relatorio
from src.validacoes import possui_erros, validar_dados

RAIZ = Path(__file__).resolve().parent
PLANILHA_PADRAO = RAIZ / "dados" / "planilha_base_loja_tecnologia.xlsx"


def criar_argumentos() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Valida a planilha da loja e gera um relatório gerencial."
    )
    parser.add_argument(
        "--arquivo",
        type=Path,
        default=PLANILHA_PADRAO,
        help="Caminho da planilha de entrada (.xlsx).",
    )
    parser.add_argument(
        "--sem-backup",
        action="store_true",
        help="Não cria uma cópia da planilha antes do processamento.",
    )
    return parser


def moeda(valor: float) -> str:
    texto = f"{valor:,.2f}"
    return "R$ " + texto.replace(",", "X").replace(".", ",").replace("X", ".")


def executar(arquivo: Path, criar_copia: bool = True) -> int:
    try:
        dados = carregar_planilha(arquivo)
    except ErroPlanilha as exc:
        print(f"ERRO: {exc}")
        return 2

    ocorrencias = validar_dados(dados.produtos, dados.vendas)
    vendas_processadas = preparar_vendas(dados.produtos, dados.vendas)
    estoque = calcular_estoque(dados.produtos, vendas_processadas)
    indicadores = calcular_indicadores(dados.produtos, vendas_processadas, estoque)

    backup = None
    if criar_copia:
        backup = criar_backup(arquivo, RAIZ / "backups")

    instante = datetime.now().strftime("%Y%m%d_%H%M%S")
    caminho_relatorio = RAIZ / "relatorios" / f"relatorio_gerencial_{instante}.xlsx"
    gerar_relatorio(
        caminho_relatorio,
        dados.produtos,
        vendas_processadas,
        estoque,
        ocorrencias,
        indicadores,
    )

    erros = sum(item.nivel == "ERRO" for item in ocorrencias)
    avisos = sum(item.nivel == "AVISO" for item in ocorrencias)

    print("\nProcessamento concluído.")
    print(f"Produtos cadastrados: {indicadores.produtos_cadastrados}")
    print(f"Vendas confirmadas: {indicadores.vendas_confirmadas}")
    print(f"Itens vendidos: {indicadores.itens_vendidos:g}")
    print(f"Faturamento confirmado: {moeda(indicadores.faturamento)}")
    print(f"Lucro bruto estimado: {moeda(indicadores.lucro_bruto_estimado)}")
    print(f"Produtos com estoque baixo: {indicadores.produtos_estoque_baixo}")
    print(f"Validações: {erros} erro(s) e {avisos} aviso(s)")
    if backup:
        print(f"Backup criado em: {backup}")
    print(f"Relatório gerado em: {caminho_relatorio}")

    if possui_erros(ocorrencias):
        print("\nExistem erros nos dados. Consulte a aba 'Validações' do relatório.")
        return 1
    return 0


def main() -> int:
    argumentos = criar_argumentos().parse_args()
    return executar(argumentos.arquivo.resolve(), not argumentos.sem_backup)


if __name__ == "__main__":
    raise SystemExit(main())
