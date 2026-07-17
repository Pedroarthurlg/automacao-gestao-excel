import pandas as pd

from src.estoque import calcular_estoque, calcular_indicadores, preparar_vendas


def test_calcula_estoque_e_faturamento():
    produtos = pd.DataFrame([
        {
            "ID": 1,
            "Produto": "Mouse",
            "Categoria": "Periféricos",
            "Preço de Custo": 50.0,
            "Preço de Venda": 100.0,
            "Estoque Inicial": 10,
            "Estoque Mínimo": 3,
        }
    ])
    vendas = pd.DataFrame([
        {
            "Data": pd.Timestamp("2026-07-01"),
            "ID da Venda": "V1",
            "ID do Produto": 1,
            "Quantidade": 2,
            "Forma de Pagamento": "Pix",
            "Status": "Confirmada",
            "Cliente": "Cliente",
        }
    ])

    processadas = preparar_vendas(produtos, vendas)
    estoque = calcular_estoque(produtos, processadas)
    indicadores = calcular_indicadores(produtos, processadas, estoque)

    assert estoque.loc[0, "Estoque Atual"] == 8
    assert indicadores.faturamento == 200.0
    assert indicadores.lucro_bruto_estimado == 100.0
