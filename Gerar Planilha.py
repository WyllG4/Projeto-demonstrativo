import pandas as pd
import numpy as np
import random
from faker import Faker

fake = Faker("pt_BR")
np.random.seed(42)
random.seed(42)


n = 2000 #usei "n" para representar o número de linhas que vão ser criadas


tipos_transacao = ["Receita", "Despesa"]
categorias = ["Vendas", "Marketing", "Infraestrutura", "TI", "RH", "Logística", "Financeiro", "Jurídico"]
formas_pagamento = ["PIX", "Boleto", "Cartão", "Transferência", "Dinheiro"]
status_pagamento = ["Pago", "Pendente", "Atrasado", "Cancelado"]
moedas = ["BRL", "USD", "EUR"]
regiao = ["Norte", "Sul", "Leste", "Oeste"]
responsaveis = [fake.name() for _ in range(10)]

def gerar_valor(tipo):
    if tipo == "Receita":
        return round(np.random.uniform(5000, 500000), 2)
    else:  # Despesa
        return round(-np.random.uniform(1000, 100000), 2)

dados = []
for _ in range(n):
    tipo = random.choice(tipos_transacao)
    valor = gerar_valor(tipo)
    moeda = random.choices(moedas, weights=[0.8, 0.15, 0.05])[0]
    
    dados.append({
        "Data": fake.date_between(start_date="-2y", end_date="today"),
        "Tipo de Transação": tipo,
        "Categoria": random.choice(categorias),
        "Descrição": fake.sentence(nb_words=5),
        "Região": random.choice(regiao),
        "Conta Contábil": f"{random.randint(1,5)}.{random.randint(1,9)}.{random.randint(1,9)}.{random.randint(10,99)}",
        "Valor": valor if moeda == "BRL" else round(valor * random.uniform(4.5, 6.0), 2),
        "Forma de Pagamento": random.choice(formas_pagamento),
        "Fornecedor/Cliente": fake.company(),
        "Status": random.choice(status_pagamento),
        "Moeda": moeda,
        "Responsável": random.choice(responsaveis)
    })

df = pd.DataFrame(dados)

df_receitas = df[df["Tipo de Transação"] == "Receita"].reset_index(drop=True)
df_despesas = df[df["Tipo de Transação"] == "Despesa"].reset_index(drop=True)

arquivo = "controle_financeiro.xlsx"
with pd.ExcelWriter(arquivo) as writer:
    df_receitas.to_excel(writer, sheet_name="Receitas", index=False)
    df_despesas.to_excel(writer, sheet_name="Despesas", index=False)

print(f"Planilha gerada com sucesso: {arquivo}")
