import pandas as pd
import openpyxl

# Criando a tabela de dados dos contratantes
tabela1 = {
    "Nome": ["Alice", "Rodrigo", "Ricardo", "Davi", "Eva"],
    "Cpf": [12345678901, 23456789012, 34567890123, 45678901234, 56789012345],
    "Assinatura": ["Alice", "Rodrigo", "Ricardo", "Davi", "Eva"]
}

df1 = pd.DataFrame(tabela1)

# Criando a tabela de dados do contratante
tabela2 = {
    "Nome": "Thec company",
    "Cnpj": 67890123456,
    "Assinatura": "Thec company"
}

df2 = pd.DataFrame([tabela2])

# Criando o arquivo Excel
wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "contratados"
ws2 = wb.create_sheet(title="contratante")

# Função para converter colunas de documento para string e substituir vírgulas por pontos

def documento_para_str(documento, colunas):
    for coluna in colunas:
        if coluna in documento.columns:
            documento[coluna] = documento[coluna].astype(str).str.replace(",", ".", regex=False)
    
# Função para escrever o DataFrame em uma planilha do Excel
def write_df_to_sheet(ws, dataframe):
    for i, col in enumerate(dataframe.columns, start=1):
        ws.cell(row=1, column=i).value = col
    for i, row in enumerate(dataframe.itertuples(index=False), start=2):
        for j, value in enumerate(row, start=1):
            ws.cell(row=i, column=j).value = value

documento_para_str(df1, ["Cpf"])
documento_para_str(df2, ["Cnpj"])
write_df_to_sheet(ws1, df1)
write_df_to_sheet(ws2, df2)

wb.save("Informações.xlsx")