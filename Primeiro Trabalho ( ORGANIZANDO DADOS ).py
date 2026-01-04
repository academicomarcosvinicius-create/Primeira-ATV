import pandas as pd


# 1. CARREGAR BASE TRATADA

arquivo = r"C:\Users\Usuário\Desktop\Estudos ANALISE DE DADOS\Estudos e Atividades\vendas_ficticias_tratadas.xlsx"
df = pd.read_excel(arquivo)

# Garantir tipo correto
df["data"] = pd.to_datetime(df["data"])
df["quantidade"] = pd.to_numeric(df["quantidade"], errors="coerce")
df["faturamento"] = pd.to_numeric(df["faturamento"], errors="coerce")


# 2. RANKING POR FATURAMENTO

ranking_faturamento = (
    df.groupby("produto", as_index=False)
      .agg(
          faturamento_total=("faturamento", "sum"),
          quantidade_total=("quantidade", "sum")
      )
      .sort_values("faturamento_total", ascending=False)
)

# 🔹 Coluna formatada (visual – padrão BR)
ranking_faturamento["faturamento_formatado"] = (
    ranking_faturamento["faturamento_total"]
        .apply(lambda x: f"{x:,.2f}")
        .str.replace(",", "X")
        .str.replace(".", ",")
        .str.replace("X", ".")
)


# 3. RANKING POR QUANTIDADE

ranking_quantidade = (
    df.groupby("produto", as_index=False)
      .agg(
          quantidade_total=("quantidade", "sum"),
          faturamento_total=("faturamento", "sum")
      )
      .sort_values("quantidade_total", ascending=False)
)

# 🔹 Formatar faturamento também aqui
ranking_quantidade["faturamento_formatado"] = (
    ranking_quantidade["faturamento_total"]
        .apply(lambda x: f"{x:,.2f}")
        .str.replace(",", "X")
        .str.replace(".", ",")
        .str.replace("X", ".")
)

# 4. TEMPO MÉDIO ENTRE VENDAS

df_ordenado = df.sort_values(["produto", "data"])

df_ordenado["dias_entre_vendas"] = (
    df_ordenado
        .groupby("produto")["data"]
        .diff()
        .dt.days
)

tempo_medio_venda = (
    df_ordenado
        .groupby("produto", as_index=False)
        .agg(
            tempo_medio_dias=("dias_entre_vendas", "mean"),
            total_vendas=("produto", "count")
        )
        .sort_values("tempo_medio_dias")
)

# 🔹 Arredondar para dias inteiros
tempo_medio_venda["tempo_medio_dias"] = (
    tempo_medio_venda["tempo_medio_dias"]
        .round(0)
        .astype("Int64")
)


# 5. EXPORTAR PARA EXCEL

saida = r"C:\Users\Usuário\Desktop\Estudos ANALISE DE DADOS\Estudos e Atividades\analise_organizacao_vendas.xlsx"

with pd.ExcelWriter(saida, engine="openpyxl") as writer:
    ranking_faturamento.to_excel(writer, sheet_name="Ranking_Faturamento", index=False)
    ranking_quantidade.to_excel(writer, sheet_name="Ranking_Quantidade", index=False)
    tempo_medio_venda.to_excel(writer, sheet_name="Tempo_Medio_Venda", index=False)

print("Análises organizadas e exportadas com sucesso!")
