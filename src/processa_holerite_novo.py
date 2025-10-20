import pdfplumber
import pandas as pd
import os
from typing import Dict
import re

def limpar_valor(valor: str) -> str:
    """
    Limpa e formata um valor numérico
    """
    if not valor:
        return ''
    # Remove caracteres não numéricos exceto vírgula e ponto
    valor = ''.join(c for c in valor if c.isdigit() or c in ',-.')
    return valor.strip()

def validar_dados_holerite(dados: Dict) -> bool:
    """
    Valida os dados extraídos do holerite
    """
    if not dados or not all(dados.values()):
        print("Erro: Nenhum dado encontrado no holerite")
        return False
    
    # Verifica se todas as listas têm o mesmo tamanho
    tamanhos = [len(v) for v in dados.values()]
    if len(set(tamanhos)) > 1:
        print("Erro: Inconsistência no número de registros")
        return False
    
    # Verifica se há códigos e descrições válidos
    if not all(dados['Cod']) or not all(dados['Descrição']):
        print("Erro: Códigos ou descrições ausentes")
        return False
    
    return True

def processar_linha_holerite(linha: str, secao_descontos: bool = False) -> tuple:
    """
    Processa uma linha de texto do holerite e extrai os valores
    """
    # Remove espaços extras e caracteres especiais
    linha = ' '.join(linha.split())
    linha = linha.replace('/', '')  # Remove barras que podem aparecer nos códigos
    
    # Tenta diferentes padrões de extração
    # Padrão 1: Código de 4 dígitos seguido por descrição e valores
    match1 = re.match(r'(\d{4})\s+([^0-9]+?)(?:\s+(\d+(?:[.,]\d+)?))?\s+(\d+(?:[.,]\d+))?', linha)
    
    # Padrão 2: Três ou quatro dígitos seguidos por descrição e valor
    match2 = re.match(r'(\d{3,4})\s+([^0-9]+?)(?:\s+(\d+(?:[.,]\d+)?))?', linha)
    
    # Padrão 3: Código pode ter letra no início (ex: /314)
    match3 = re.match(r'[/]?(\d{3,4})\s+([^0-9]+?)(?:\s+(\d+(?:[.,]\d+)?))?', linha)
    
    if match1:
        codigo = match1.group(1)
        descricao = match1.group(2).strip()
        valor1 = match1.group(3) or ''
        valor2 = match1.group(4) or ''
        
        # Determina se os valores são vencimentos ou descontos
        vencimentos = valor1 if valor2 == '' else ''
        descontos = valor2 if valor2 != '' else ''
        
        return codigo, descricao, vencimentos, descontos
    
    elif match2:
        codigo = match2.group(1).zfill(4)  # Preenche com zeros à esquerda se necessário
        descricao = match2.group(2).strip()
        valor = match2.group(3) or ''
        
        # Para esse padrão, usa a informação da seção
        if secao_descontos:
            vencimentos = ''
            descontos = valor
        else:
            vencimentos = valor
            descontos = ''
        
        return codigo, descricao, vencimentos, descontos
    
    elif match3:
        codigo = match3.group(1).zfill(4)
        descricao = match3.group(2).strip()
        valor = match3.group(3) or ''
        
        # Assume que é um desconto se o código começa com 5 ou se está na seção de descontos
        if codigo.startswith('5') or secao_descontos:
            vencimentos = ''
            descontos = valor
        else:
            vencimentos = valor
            descontos = ''
        
        return codigo, descricao, vencimentos, descontos
    
    return None

def extrair_dados_holerite(caminho_pdf: str) -> Dict:
    """
    Extrai dados de um holerite em PDF
    """
    dados = {
        'Cod': [],
        'Descrição': [],
        'Referência': [],
        'Vencimentos': [],
        'Descontos': []
    }
    
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            pagina = pdf.pages[0]
            texto = pagina.extract_text()
            print(f"\nTexto extraído do PDF {caminho_pdf}:\n{texto[:500]}...")
            
            # Processa linha por linha do texto
            linhas = texto.split('\n')
            na_secao_eventos = False
            secao_descontos = False
            
            for linha in linhas:
                linha = linha.strip()
                if not linha:
                    continue
                
                # Procura pelo início da seção de eventos
                if ('PROVENTOS' in linha.upper() and 'DESCONTOS' in linha.upper()) or 'CÓDIGO' in linha.upper():
                    na_secao_eventos = True
                    continue
                elif 'DESCONTOS' in linha.upper():
                    secao_descontos = True
                    continue
                
                if not na_secao_eventos:
                    continue
                
                # Processa a linha
                resultado = processar_linha_holerite(linha, secao_descontos)
                if resultado:
                    codigo, descricao, vencimentos, descontos = resultado
                    
                    dados['Cod'].append(codigo)
                    dados['Descrição'].append(descricao)
                    dados['Referência'].append('')  # Não temos essa informação no texto
                    dados['Vencimentos'].append(vencimentos)
                    dados['Descontos'].append(descontos)
    except Exception as e:
        print(f"Erro ao processar arquivo: {str(e)}")
    
    return dados

def salvar_excel(dados: Dict, caminho_saida: str) -> bool:
    """
    Salva os dados extraídos em um arquivo Excel com formatação
    """
    try:
        # Cria DataFrame
        df = pd.DataFrame(dados)
        
        # Valida os dados antes de salvar
        if not validar_dados_holerite(dados):
            return False
        
        # Salva com formatação
        with pd.ExcelWriter(caminho_saida, engine='xlsxwriter') as writer:
            # Escreve os dados
            df.to_excel(writer, sheet_name='Holerite', index=False)
            
            # Obtém o objeto da planilha para formatação
            workbook = writer.book
            worksheet = writer.sheets['Holerite']
            
            # Define formatos
            formato_moeda = workbook.add_format({'num_format': 'R$ #,##0.00'})
            formato_header = workbook.add_format({
                'bold': True,
                'bg_color': '#D9D9D9',
                'border': 1
            })
            formato_dados = workbook.add_format({'border': 1})
            
            # Aplica formatos
            for idx, col in enumerate(df.columns):
                # Formato do cabeçalho
                worksheet.write(0, idx, col, formato_header)
                
                # Ajusta largura da coluna
                max_length = max(df[col].astype(str).apply(len).max(), len(col))
                worksheet.set_column(idx, idx, max_length + 2)
                
                # Aplica formato de moeda para colunas numéricas
                if col in ['Vencimentos', 'Descontos']:
                    worksheet.set_column(idx, idx, 12, formato_moeda)
                    
                    # Converte valores para números
                    for row in range(len(df)):
                        valor = df.iloc[row][col]
                        if valor:
                            try:
                                valor = float(str(valor).replace(',', '.'))
                                worksheet.write(row + 1, idx, valor, formato_moeda)
                            except:
                                worksheet.write(row + 1, idx, valor, formato_dados)
                else:
                    # Aplica formato padrão para outras colunas
                    for row in range(len(df)):
                        worksheet.write(row + 1, idx, df.iloc[row][col], formato_dados)
        
        return True
    except Exception as e:
        print(f"Erro ao salvar arquivo: {str(e)}")
        return False

def main():
    pasta_entrada = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'input')
    pasta_saida = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'output')
    
    # Verifica se as pastas existem
    if not os.path.exists(pasta_entrada):
        print(f"Pasta de entrada não encontrada: {pasta_entrada}")
        return
        
    if not os.path.exists(pasta_saida):
        os.makedirs(pasta_saida)
    
    # Processa todos os arquivos PDF na pasta de entrada que contenham "holerite" no nome
    for arquivo in os.listdir(pasta_entrada):
        if arquivo.lower().endswith('.pdf') and 'holerite' in arquivo.lower():
            caminho_entrada = os.path.join(pasta_entrada, arquivo)
            nome_saida = os.path.splitext(arquivo)[0] + '.xlsx'
            caminho_saida = os.path.join(pasta_saida, nome_saida)
            
            print(f"Processando arquivo: {arquivo}")
            dados = extrair_dados_holerite(caminho_entrada)
            if salvar_excel(dados, caminho_saida):
                print(f"Arquivo processado com sucesso: {nome_saida}")
            else:
                print(f"Erro ao processar arquivo: {arquivo}")

if __name__ == '__main__':
    main()