import pandas as pd


arquivo_entrada = "controle_financeiro.xlsx"
receitas = pd.read_excel(arquivo_entrada, sheet_name="Receitas")
despesas = pd.read_excel(arquivo_entrada, sheet_name="Despesas")

receitas["Data"] = pd.to_datetime(receitas["Data"])
despesas["Data"] = pd.to_datetime(despesas["Data"])


resumo_categoria = pd.concat([receitas, despesas])
resumo_categoria = resumo_categoria.groupby(["Categoria", "Tipo de Transação"])["Valor"].sum().unstack(fill_value=0)
resumo_categoria["Saldo"] = resumo_categoria.get("Receita", 0) + resumo_categoria.get("Despesa", 0)

resumo_centro = pd.concat([receitas, despesas])
resumo_centro = resumo_centro.groupby(["Região", "Tipo de Transação"])["Valor"].sum().unstack(fill_value=0)
resumo_centro["Saldo"] = resumo_centro.get("Receita", 0) + resumo_centro.get("Despesa", 0)

resumo_responsavel = pd.concat([receitas, despesas])
resumo_responsavel = resumo_responsavel.groupby(["Responsável", "Tipo de Transação"])["Valor"].sum().unstack(fill_value=0)
resumo_responsavel["Saldo"] = resumo_responsavel.get("Receita", 0) + resumo_responsavel.get("Despesa", 0)

fluxo = pd.concat([receitas, despesas])
fluxo["AnoMes"] = fluxo["Data"].dt.to_period("M")
fluxo_mensal = fluxo.groupby(["AnoMes", "Tipo de Transação"])["Valor"].sum().unstack(fill_value=0)
fluxo_mensal["Saldo"] = fluxo_mensal.get("Receita", 0) + fluxo_mensal.get("Despesa", 0)
fluxo_mensal = fluxo_mensal.sort_index()

top_clientes = receitas.groupby("Fornecedor/Cliente")["Valor"].sum().sort_values(ascending=False).head(10)

top_fornecedores = -despesas.groupby("Fornecedor/Cliente")["Valor"].sum().sort_values(ascending=False).head(10)

fluxo_acumulado = pd.concat([receitas, despesas])
fluxo_acumulado = fluxo_acumulado.sort_values("Data")
fluxo_acumulado["Saldo"] = fluxo_acumulado["Valor"].cumsum()

arquivo_saida = "analises_financeiras.xlsx"
with pd.ExcelWriter(arquivo_saida) as writer:
    resumo_categoria.to_excel(writer, sheet_name="Resumo_Categoria")
    resumo_centro.to_excel(writer, sheet_name="Resumo_Centro_Custo")
    resumo_responsavel.to_excel(writer, sheet_name="Resumo_Responsavel")
    fluxo_mensal.to_excel(writer, sheet_name="Fluxo_Caixa_Mensal")
    top_clientes.to_excel(writer, sheet_name="Top_10_Clientes")
    top_fornecedores.to_excel(writer, sheet_name="Top_10_Fornecedores")
    fluxo_acumulado.to_excel(writer, sheet_name="Receitas_x_Despesas")

print(f"Análises geradas com sucesso: {arquivo_saida}")
