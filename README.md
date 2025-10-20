# Desafio Programador - Transcrição de Holerites e Cartão Ponto

Este projeto realiza a transcrição automatizada de holerites e cartões de ponto em formato PDF para planilhas Excel (.xlsx).

## Requisitos

- Python 3.7+
- pdfplumber
- openpyxl
- pandas

## Instalação

1. Clone o repositório
2. Instale as dependências:
```bash
pip install -r requirements.txt
```

## Estrutura do Projeto

```
.
├── data/           # Pasta para arquivos de entrada e saída
├── src/            # Código fonte
└── requirements.txt
```

## Uso

1. Coloque os arquivos PDF na pasta `data/input`
2. Para gerar planilhas de holerite, execute:
	```powershell
	C:/Users/jgran/OneDrive/Documentos/Desafio/.venv/Scripts/python.exe src/main.py
	```
	Os arquivos Excel de holerite serão gerados em `data/output`.

3. Para gerar planilhas de cartão ponto, execute:
	```powershell
	C:/Users/jgran/OneDrive/Documentos/Desafio/.venv/Scripts/python.exe src/processa_cartao_ponto.py
	```
	Os arquivos Excel de cartão ponto serão gerados em `data/output`.

4. Os arquivos Excel serão gerados na pasta `data/output` conforme o tipo de PDF.

OPS: Separei o código para que os holerites não sejam gerados junto ao cartão ponto, permitindo assim gerar apenas um tipo de arquivo específico de cada vez.

O PDF "Exemplo-Holerite-02.pdf" não possui texto extraível por métodos tradicionais (pdfplumber). Isso confirma que o arquivo está em formato imagem, impossibilitando a extração sem OCR (Apesar de ler nas instruções que poderia ser usado o OCR, tenho pouco estudo sobre a ferramenta e não teria conhecimento para usa-la nesse momento.)

