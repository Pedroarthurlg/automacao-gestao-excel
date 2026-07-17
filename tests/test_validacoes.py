import pandas as pd

from src.validacoes import possui_erros, validar_dados


def test_detecta_produto_inexistente():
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
            "ID do Produto": 99,
            "Quantidade": 1,
            "Forma de Pagamento": "Pix",
            "Status": "Confirmada",
            "Cliente": "Cliente",
        }
    ])

    ocorrencias = validar_dados(produtos, vendas)

    assert possui_erros(ocorrencias)
    assert any("não está cadastrado" in item.mensagem for item in ocorrencias)
