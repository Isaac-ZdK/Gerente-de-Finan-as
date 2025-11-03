import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# === Dados de exemplo ===
print("Bem-vindo ao gerador de tabela de gastos")
print("Utilize esse aplicativo para gerar uma planilha de controle dos seus gastos atuais.\n")

# Entrada dos ganhos
while True:
    try:
        ganhos_totais = float(input("Insira o valor dos seus ganhos atuais: R$ "))
        break
    except ValueError:
        print("Por favor, insira um número válido.")

# Entrada dos gastos
print("\nAdicione todos os seus gastos no formato nome=valor (exemplo: aluguel=1200)")
print("Digite 'fim' para encerrar a inserção.\n")

gastos = []
while True:
    entrada = input("Gasto: ")
    if entrada.lower() == "fim":
        break
    if "=" in entrada:
        nome, valor = entrada.split("=")
        try:
            valor = float(valor)
            gastos.append((nome.strip().capitalize(), valor))
        except ValueError:
            print("Valor inválido. Use números no valor do gasto.")
    else:
        print("Formato inválido. Use nome=valor.")

# Cálculo dos gastos
total_gastos = sum(valor for _, valor in gastos)
saldo = ganhos_totais - total_gastos

# Criar DataFrame e adicionar Total e Saldo
df = pd.DataFrame(gastos, columns=["Categoria", "Valor"])
df.loc[len(df)] = ["Total", total_gastos]
df.loc[len(df)] = ["Saldo", saldo]

# Exportar para Excel
arquivo = "planilha de controle gastos.xlsx"
df.to_excel(arquivo, index=False)

# === Formatação com openpyxl ===
wb = load_workbook(arquivo)
ws = wb.active

# Formatar cabeçalho
for cell in ws[1]:
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")

# Alinhar valores à direita
for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
    for cell in row:
        cell.alignment = Alignment(horizontal="right")

# Destacar Total e Saldo
ultima_linha = ws.max_row
for linha in [ultima_linha - 1, ultima_linha]:
    for cell in ws[linha]:
        cell.font = Font(bold=True, color="000000")
        cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        cell.alignment = Alignment(horizontal="right")

# Adicionar título
ws.insert_rows(1)
ws["A1"] = "Planilha de Controle de Gastos"
ws.merge_cells("A1:B1")
ws["A1"].font = Font(bold=True, size=14)
ws["A1"].alignment = Alignment(horizontal="center")
ws["A1"].fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")

# Adicionar bordas
borda_fina = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=2):
    for cell in row:
        cell.border = borda_fina

# Ajustar largura das colunas
ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 15

# Salvar arquivo formatado
wb.save(arquivo)

print("✅ Planilha criada e formatada com Total, Saldo, título e bordas!")
