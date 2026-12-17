# 📄 Geração Automatizada de Contratos

![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-527866?style=for-the-badge)
![Excel](https://img.shields.io/badge/Excel-217346?style=for-the-badge)
![python-docx](https://img.shields.io/badge/python--docx-21518C?style=for-the-badge)

## 📋 Sobre o projeto

A **Geração Automatizada de Contratos** transforma dados de uma planilha em documentos Word individuais. Ela reduz a digitação repetida quando vários contratos seguem o mesmo modelo.

### Como funciona na prática

1. Preencha as abas de contratante e contratados ou gere a planilha de exemplo incluída no repositório.
2. O script abre o modelo `Contrato.docx`, substitui os marcadores pelos dados correspondentes e salva um arquivo para cada contratado.

### Como o projeto é construído

O pandas e o openpyxl trabalham com a planilha Excel. O `python-docx` edita o modelo e grava os documentos personalizados.

## 🎯 Objetivo do projeto

Este projeto foi criado como exemplo de automação de documentos com Python. A ideia é combinar uma planilha Excel, um modelo do Word e um script em Python para gerar contratos personalizados de forma rápida.

O fluxo do projeto permite:

- ler dados de uma planilha Excel;
- usar um modelo Word como base;
- substituir campos específicos no documento;
- gerar arquivos `.docx` personalizados para cada contrato.

## ✨ Funcionalidades

O processo é simples:

1. O script [tabela.py](tabela.py) cria uma planilha de exemplo com os dados de contratados e contratante.
2. O arquivo [Contrato.docx](Contrato.docx) funciona como modelo do contrato.
3. O script [contrato_automatico.py](contrato_automatico.py) lê os dados do Excel, preenche os campos do modelo e gera um novo contrato para cada registro.

## 🗂️ Estrutura do projeto

- [contrato_automatico.py](contrato_automatico.py): gera os contratos automaticamente a partir do modelo Word e dos dados do Excel.
- [tabela.py](tabela.py): cria a planilha de exemplo e salva o arquivo [Informações.xlsx](Informações.xlsx).
- [Contrato.docx](Contrato.docx): modelo base do contrato.
- [Informações.xlsx](Informações.xlsx): arquivo com os dados usados para a geração dos contratos.
- [requirements.txt](requirements.txt): lista das dependências do projeto.

## 📦 Requisitos

Antes de executar o projeto, certifique-se de ter instalado:

- Python 3.9 ou superior
- pip

## ⚙️ Instalação

No diretório do projeto, execute:

```bash
pip install -r requirements.txt
```

## 🚀 Como executar

### 1. Gerar a tabela de exemplo

```bash
python tabela.py
```

Esse comando cria o arquivo [Informações.xlsx](Informações.xlsx) com as abas `contratados` e `contratante`.

### 2. Gerar os contratos

```bash
python contrato_automatico.py
```

Esse comando lê os dados do Excel e gera arquivos `.docx` personalizados com o nome de cada contratado.

## Campos substituídos no modelo

O script procura por códigos no documento Word e os substitui pelos valores correspondentes, por exemplo:

- `TTTT`: nome do contratado
- `UUUU`: documento do contratado
- `VVVV`: assinatura do contratado
- `XXXX`: nome do contratante
- `YYYY`: documento do contratante
- `ZZZZ`: assinatura do contratante
- `DD`, `MM` e `AAAA`: data atual

## Dependências principais

As bibliotecas utilizadas são:

- `pandas` para leitura e manipulação dos dados do Excel;
- `openpyxl` para criação e leitura de arquivos `.xlsx`;
- `python-docx` para edição de documentos Word.

## 📌 Observações

- O projeto foi desenvolvido como exemplo didático e pode ser expandido para cenários reais.
- Os nomes, documentos e demais dados dos contratados e do contratante utilizados neste exemplo são fictícios.
- Os arquivos [Contrato.docx](Contrato.docx) e [Informações.xlsx](Informações.xlsx) devem estar na mesma pasta do script para que a execução funcione corretamente.
- O nome das abas da planilha e os códigos usados no modelo Word devem seguir o padrão esperado pelo script.

## 🔮 Próximos passos possíveis

- adicionar uma interface gráfica;
- permitir o uso de outros modelos Word;
- incluir validações de dados mais robustas;
- criar uma versão com banco de dados em vez de Excel.

## 👨‍💻 Desenvolvedor

**Cleverson dos Passos**

[![GitHub](https://img.shields.io/badge/GitHub-Cleverson10C-24292F?style=for-the-badge&logo=github&logoColor=white)](https://github.com/Cleverson10C)
[![Portfólio](https://img.shields.io/badge/Portf%C3%B3lio-www.cleversondev.com.br-0F766E?style=for-the-badge)](https://www.cleversondev.com.br/)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-Cleverson%20dos%20Passos-0A66C2?style=for-the-badge)](https://www.linkedin.com/in/cleverson-dos-passos/)
