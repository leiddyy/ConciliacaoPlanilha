"""Conciliação de pedidos x notas fiscais | PyDataFlow

Compara a planilha de pedidos (sistema) com a de notas fiscais (financeiro) e
mostra o que não bate: pedidos sem nota, notas sem pedido, valores diferentes
e notas duplicadas.

Como usar:
    pip install -r requirements.txt
    python conciliar.py
"""
import os

import pandas as pd

TOLERANCIA = 0.01  # diferença aceita por arredondamento, em reais

# 1) Ler as duas planilhas
pedidos = pd.read_excel("data/pedidos_sistema.xlsx")
notas = pd.read_excel("data/notas_financeiro.xlsx")

# 2) Notas duplicadas: mais de uma nota para o mesmo pedido
duplicadas = notas[notas.duplicated("ID_Pedido", keep=False)].sort_values(["ID_Pedido", "Numero_Nota"])
notas_unicas = notas.drop_duplicates("ID_Pedido", keep="first")

# 3) Cruzar as duas planilhas pela chave ID_Pedido
comp = pedidos.merge(
    notas_unicas, on="ID_Pedido", how="outer",
    suffixes=("_pedido", "_nota"), indicator=True,
)

# 4) Separar cada tipo de problema
sem_nota = comp[comp["_merge"] == "left_only"][
    ["ID_Pedido", "Data", "Cliente_pedido", "Valor_Pedido"]]
nota_sem_pedido = comp[comp["_merge"] == "right_only"][
    ["Numero_Nota", "ID_Pedido", "Data_Emissao", "Cliente_nota", "Valor_Nota"]]
ambos = comp[comp["_merge"] == "both"].copy()
ambos["Diferenca"] = (ambos["Valor_Nota"] - ambos["Valor_Pedido"]).round(2)
divergentes = ambos[ambos["Diferenca"].abs() > TOLERANCIA][
    ["ID_Pedido", "Numero_Nota", "Cliente_pedido", "Valor_Pedido", "Valor_Nota", "Diferenca"]]

# 5) Resumo
extra_dup = duplicadas["Valor_Nota"].sum() - duplicadas.drop_duplicates("ID_Pedido")["Valor_Nota"].sum()
resumo = pd.DataFrame([
    ("Pedidos no sistema", len(pedidos), pedidos["Valor_Pedido"].sum()),
    ("Notas no financeiro", len(notas), notas["Valor_Nota"].sum()),
    ("Conciliados sem diferença", len(ambos) - len(divergentes), None),
    ("Pedidos sem nota", len(sem_nota), sem_nota["Valor_Pedido"].sum()),
    ("Valores divergentes", len(divergentes), divergentes["Diferenca"].abs().sum()),
    ("Notas sem pedido", len(nota_sem_pedido), nota_sem_pedido["Valor_Nota"].sum()),
    ("Pedidos com nota duplicada", duplicadas["ID_Pedido"].nunique(), extra_dup),
], columns=["Item", "Quantidade", "Valor (R$)"])
print(resumo.round(2).to_string(index=False))

# 6) Exportar o relatório
os.makedirs("resultados", exist_ok=True)
with pd.ExcelWriter("resultados/conciliacao.xlsx") as w:
    resumo.round(2).to_excel(w, sheet_name="Resumo", index=False)
    sem_nota.to_excel(w, sheet_name="Pedidos sem nota", index=False)
    divergentes.to_excel(w, sheet_name="Valores divergentes", index=False)
    nota_sem_pedido.to_excel(w, sheet_name="Notas sem pedido", index=False)
    duplicadas.to_excel(w, sheet_name="Notas duplicadas", index=False)
print("Relatório gerado em resultados/conciliacao.xlsx")
