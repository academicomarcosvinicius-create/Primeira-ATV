import pandas as pd


# 1. CARREGAR ARQUIVO

arquivo = r"C:\Users\Usuário\Desktop\Estudos ANALISE DE DADOS\Estudos e Atividades\vendas_ficticias_corrigidas.xlsx"

df_raw = pd.read_excel(arquivo)

print("Prévia original:")
print(df_raw.head())


# 2. REMOVER LINHAS INVÁLIDAS

df_raw = df_raw.dropna()
df_raw = df_raw[df_raw["Unnamed: 0"] != "Rótulos de Linha"]


# 3. QUEBRAR A COLUNA ÚNICA

df = df_raw["Unnamed: 0"].str.split(",", expand=True)

df.columns = [
    "data",
    "cliente_id",
    "produto",
    "categoria",
    "quantidade",
    "preco_unitario",
    "forma_pagamento",
    "estado",
    "faturamento"
]


# 4. LIMPAR E CONVERTER TIPOS

df["data"] = pd.to_datetime(df["data"], errors="coerce")

df["quantidade"] = pd.to_numeric(df["quantidade"], errors="coerce")
df["preco_unitario"] = pd.to_numeric(df["preco_unitario"], errors="coerce")
df["faturamento"] = pd.to_numeric(df["faturamento"], errors="coerce")

# Remove linhas onde dados essenciais falharam
df = df.dropna(subset=["data", "quantidade", "faturamento"])


# 5. CRIAR COLUNAS DE DATA

df["Ano"] = df["data"].dt.year
df["Mes"] = df["data"].dt.month
df["Dia"] = df["data"].dt.day


# 6. BASE PRINCIPAL ORGANIZADA

df_base = df[
    [
        "data",
        "Ano",
        "Mes",
        "Dia",
        "cliente_id",
        "produto",
        "categoria",
        "quantidade",
        "preco_unitario",
        "faturamento",
        "forma_pagamento",
        "estado"
    ]
]


# 7. TABELA FINANCEIRA

df_financeiro = df_base.rename(
    columns={
        "data": "Data",
        "quantidade": "Quantidade",
        "preco_unitario": "Preco_Unitario",
        "faturamento": "Valor"
    }
)[["Data", "Quantidade", "Preco_Unitario", "Valor", "forma_pagamento"]]


# 8. TABELA DE PRODUTOS

df_produto = df_base[
    ["produto", "categoria"]
].drop_duplicates().rename(
    columns={
        "produto": "Produto",
        "categoria": "Categoria"
    }
)


# 9. EXPORTAR PARA EXCEL

saida = r"C:\Users\Usuário\Desktop\Estudos ANALISE DE DADOS\Estudos e Atividades\vendas_ficticias_tratadas.xlsx"

with pd.ExcelWriter(saida, engine="openpyxl") as writer:
    df_base.to_excel(writer, sheet_name="Base_Completa", index=False)
    df_financeiro.to_excel(writer, sheet_name="Financeiro", index=False)
    df_produto.to_excel(writer, sheet_name="Produtos", index=False)

print("\n Dados tratados e exportados com sucesso!")
