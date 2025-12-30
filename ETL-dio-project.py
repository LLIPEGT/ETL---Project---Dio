import pandas as pd

# ========================
# 1️ - DADOS DE EXEMPLO - Feito por IA
# ========================

# Clientes exemplos
clientes = pd.DataFrame({
    "cliente_id": [1,2,3,4],
    "nome": ["João Silva","Maria Souza","PEDRO ALMEIDA","Ana Costa"],
    "email": ["joao@email.com","maria.souza@email.com","pedro@email","ana.costa@email.com"],
    "telefone": ["11987654321","21999887766","11911112222", None],
    "cidade": ["São Paulo","Rio de Janeiro","sao paulo","Belo Horizonte"],
    "estado": ["SP","RJ","sp","MG"],
    "data_cadastro": ["2023-01-10","2023-02-15","2023-03-20","2023-03-25"]
})

# Produtos de exemplo
produtos = pd.DataFrame({
    "produto_id": [101,102,103,104],
    "nome_produto": ["Notebook Dell","Mouse Logitech","Teclado Mecânico","Monitor LG"],
    "categoria": ["Eletrônicos","Eletrônicos","Eletrônicos","Eletrônicos"],
    "preco_unitario": [4500,150,350,1200]
})

# Vendas de exemplo
vendas = pd.DataFrame({
    "venda_id": [1001,1002,1003,1004],
    "cliente_id": [1,2,3,4],
    "produto_id": [101,102,103,104],
    "quantidade": [1,2,1,3],
    "data_venda": ["2023-04-01","2023-04-02","2023-04-03","2023-04-04"]
})

# ========================
# 2 - Prática - Feito pelo Autor
# ========================

clientes['nome'] = clientes['nome'].str.title()
clientes['cidade'] = clientes['cidade'].str.title()
clientes['estado'] = clientes['estado'].str.upper()

clientes['email'] = clientes['email'].where(clientes['email'].str.contains('@'), None)

clientes['telefone'] = clientes['telefone'].fillna("Não informado")


def faixa_preco(valor):
    if valor < 500:
        return "Baixo"
    elif valor <= 2000:
        return "Médio"
    else:
        return "Alto"

produtos["faixa_preco"] = produtos["preco_unitario"].apply(faixa_preco)


vendas = vendas.merge(produtos[["produto_id","preco_unitario"]], on="produto_id", how="left")
vendas["valor_total"] = vendas["quantidade"] * vendas["preco_unitario"]


vendas["data_venda"] = pd.to_datetime(vendas["data_venda"])
vendas["ano"] = vendas["data_venda"].dt.year
vendas["mes"] = vendas["data_venda"].dt.month


fato_vendas = vendas.merge(clientes, on="cliente_id", how="left") \
                    .merge(produtos, on="produto_id", how="left")


with pd.ExcelWriter("dados_tratados.xlsx", engine="xlsxwriter") as writer:
    clientes.to_excel(writer, sheet_name="clientes_tratados", index=False)
    produtos.to_excel(writer, sheet_name="produtos_tratados", index=False)
    fato_vendas.to_excel(writer, sheet_name="fato_vendas", index=False)

print("ETL concluído com sucesso!")
print("Clientes:")
print(clientes)
print("Produtos:")
print(produtos)
print("Fato Vendas:")
print(fato_vendas)
