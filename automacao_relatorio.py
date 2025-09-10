import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image

# 1. Ler a planilha
df = pd.read_excel("dados_vendas.xlsx")

# 2. Calcular valor total da venda
df["Total"] = df["Quantidade"] * df["Preço Unitário"]

# 3. Resumo por produto
resumo_produto = df.groupby("Produto")["Total"].sum().reset_index()

# 4. Resumo por mês
df["Mês"] = pd.to_datetime(df["Data"]).dt.to_period("M")
resumo_mes = df.groupby("Mês")["Total"].sum().reset_index()

# 5. Gerar gráfico de vendas por produto
plt.figure(figsize=(6,4))
plt.bar(resumo_produto["Produto"], resumo_produto["Total"], color="skyblue")
plt.title("Vendas por Produto")
plt.xlabel("Produto")
plt.ylabel("Total (R$)")
plt.tight_layout()
plt.savefig("grafico_produto.png")
plt.close()

# 6. Gerar gráfico de vendas por mês
plt.figure(figsize=(6,4))
plt.plot(resumo_mes["Mês"].astype(str), resumo_mes["Total"], marker="o")
plt.title("Vendas por Mês")
plt.xlabel("Mês")
plt.ylabel("Total (R$)")
plt.grid(True)
plt.tight_layout()
plt.savefig("grafico_mes.png")
plt.close()

# 7. Exportar resumo para nova planilha
with pd.ExcelWriter("relatorio_vendas.xlsx", engine="openpyxl") as writer:
    resumo_produto.to_excel(writer, sheet_name="Resumo_Produto", index=False)
    resumo_mes.to_excel(writer, sheet_name="Resumo_Mes", index=False)

# 8. Inserir gráficos na planilha
wb = load_workbook("relatorio_vendas.xlsx")
ws1 = wb["Resumo_Produto"]
ws2 = wb["Resumo_Mes"]

img1 = Image("grafico_produto.png")
img2 = Image("grafico_mes.png")

ws1.add_image(img1, "E2")
ws2.add_image(img2, "E2")

wb.save("relatorio_vendas.xlsx")

print("✅ Relatório gerado com sucesso: relatorio_vendas.xlsx")