from docx import Document
import pandas as pd
from datetime import datetime

# Obter a data atual
Dia = str(datetime.now().day)
Mês = str(datetime.now().month)
Ano = str(datetime.now().year)

# Carregar as tabelas de dados do arquivo Excel
try:
    contratados = pd.read_excel("Informações.xlsx", sheet_name="contratados", dtype={"Cpf": str})
    contratante = pd.read_excel("Informações.xlsx", sheet_name="contratante", dtype={"Cnpj": str})
except FileNotFoundError:
    raise FileNotFoundError("O arquivo 'Informações.xlsx' não foi encontrado.")
except Exception as e:
    raise Exception(f"Erro ao carregar os dados: {e}")

if contratante.empty:
    raise ValueError("A planilha 'contratante' está vazia. Insira pelo menos um contratante.")

contratante = contratante.iloc[0]
assinatura_contratante = contratante["Assinatura"]

# Extrai strings do contratado e do contratante para uso no contrato
def build_references(contratado_row, contratante_row) -> dict[str, str]:
    return {
        "TTTT": str(contratado_row["Nome"]),
        "UUUU": str(contratado_row["Cpf"]),
        "VVVV": str(contratado_row["Assinatura"]),
        "XXXX": str(contratante_row["Nome"]),
        "YYYY": str(contratante_row["Cnpj"]),
        "ZZZZ": str(contratante_row["Assinatura"]),
    }

# Gerar contratos para cada contratado da planilha ws1
for _, contratado in contratados.iterrows():
    documento = Document("Contrato.docx")
    referencias = build_references(contratado, contratante)
    referencias.update({
        "DD": Dia,
        "MM": Mês,
        "AAAA": Ano
    })

    # Substituir os códigos no contrato pelos valores correspondentes
    for paragrafo in documento.paragraphs:
        for codigo, valor in referencias.items():
            paragrafo.text = paragrafo.text.replace(codigo, valor)
            
    # Salvar o contrato com o nome do cliente
    documento.save(f"Contrato - {contratado['Nome']}.docx")