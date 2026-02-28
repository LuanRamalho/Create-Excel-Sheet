from openpyxl import Workbook

# Cria um novo arquivo (workbook)
wb = Workbook()
ws = wb.active

# Define o título da planilha e o cabeçalho
ws.title = "Sales"
ws.append(["Date", "Region", "Sales", "Target"])

# Dados para inserir
data = [
    ["2024-01-01", "North", 12000, 10000],
    ["2024-01-02", "South", 8000, 9000],
]

# Adiciona as linhas de dados à planilha
for row in data:
    ws.append(row)

# Salva o arquivo
wb.save("sales_auto.xlsx")
print("Excel file created successfully")