import os
import re
import pdfplumber
import pandas as pd
from typing import Dict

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

    # Regex para holerite com colunas: código descrição qtde valor [qtde valor]
    # Exemplo: 0020 Horas Normais 167,00 587,84
    padrao = re.compile(r'^(\d{3,5})\s+([\w\s\-\.\/%]+?)(?:\s+(\d+[.,]\d+))?(?:\s+(\d+[.,]\d+))?(?:\s+(\d+[.,]\d+))?(?:\s+(\d+[.,]\d+))?$')
    match = padrao.match(linha)
    if match:
        codigo = match.group(1)
        descricao = match.group(2).strip()
        qtde1 = match.group(3) or ''
        valor1 = match.group(4) or ''
        qtde2 = match.group(5) or ''
        valor2 = match.group(6) or ''

        # Lógica para separar vencimentos e descontos
        # Se houver dois valores, o primeiro é vencimento, o segundo é desconto
        if valor1 and valor2:
            vencimentos = valor1
            descontos = valor2
        elif valor1:
            # Se só tem um valor, decide pela seção
            if secao_descontos:
                vencimentos = ''
                descontos = valor1 if valor1 else qtde1
            else:
                vencimentos = valor1
                descontos = ''
        elif qtde1:
            # Se só tem qtde1 e está na seção de descontos, assume como desconto
            if secao_descontos:
                vencimentos = ''
                descontos = qtde1
            else:
                vencimentos = qtde1
                descontos = ''
        else:
            vencimentos = ''
            descontos = ''

        return codigo, descricao, qtde1, vencimentos, descontos

    # Regex para linhas de desconto sem quantidade
    padrao_desc = re.compile(r'^(\d{3,5})\s+([\w\s\-\.\/%]+?)\s+(\d+[.,]\d+)$')
    match_desc = padrao_desc.match(linha)
    if match_desc:
        codigo = match_desc.group(1)
        descricao = match_desc.group(2).strip()
        valor = match_desc.group(3)
        vencimentos = ''
        descontos = valor
        return codigo, descricao, '', vencimentos, descontos

    return None

def extrair_dados_holerite(caminho_pdf: str) -> Dict:
    """
    Extrai dados de um holerite em PDF
    """
    dados = {
        'Cod': [],
        'Descrição': [],
        'Qtde': [],
        'Vencimentos': [],
        'Descontos': []
    }
    
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            texto_completo = ''
            for pagina in pdf.pages:
                texto_completo += pagina.extract_text() + '\n'
            
            print(f"\nTexto extraído do PDF {caminho_pdf}:\n{texto_completo[:500]}...")
            
            # Processa linha por linha do texto
            linhas = texto_completo.split('\n')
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
                
                # Termina o processamento se encontrar o total e já tiver dados
                if 'TOTAL' in linha.upper() and len(dados['Cod']) > 0:
                    break
                
                # Pula cabeçalhos e linhas sem códigos
                if any(header in linha.upper() for header in ['CÓDIGO', 'DESCRIÇÃO', 'QTDE', 'VALOR']):
                    continue
                
                if not na_secao_eventos:
                    continue
                
                # Processa a linha
                resultado = processar_linha_holerite(linha, secao_descontos)
                if resultado:
                    codigo, descricao, qtde, vencimentos, descontos = resultado
                    # Adiciona apenas se o código não for vazio e tiver algum valor
                    if codigo and (vencimentos or descontos):
                        dados['Cod'].append(codigo)
                        dados['Descrição'].append(descricao)
                        dados['Qtde'].append(qtde)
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

def processar_holerite(caminho_pdf: str, caminho_saida: str = None) -> bool:
    """
    Processa um arquivo PDF de holerite e gera o Excel correspondente
    """
    # Se o caminho de saída não foi fornecido, usa o mesmo nome do arquivo de entrada
    if not caminho_saida:
        nome_base = os.path.splitext(os.path.basename(caminho_pdf))[0]
        pasta_saida = os.path.join(os.path.dirname(caminho_pdf), '..', 'output')
        if not os.path.exists(pasta_saida):
            os.makedirs(pasta_saida)
        caminho_saida = os.path.join(pasta_saida, f"{nome_base}.xlsx")
    
    # Verifica se é um holerite
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            texto = pdf.pages[0].extract_text()
            texto_upper = texto.upper() if texto else ''
            # Aceita cabeçalhos com letras separadas (ex: 'P R O V E N T O S')
            def contem_palavra_espacada(texto, palavra):
                return palavra in texto or ' '.join(list(palavra)) in texto
            if not (
                'PROVENTOS' in texto_upper
                or 'HOLERITE' in texto_upper
                or contem_palavra_espacada(texto_upper, 'PROVENTOS')
                or contem_palavra_espacada(texto_upper, 'HOLERITE')
            ):
                print(f"O arquivo {caminho_pdf} não parece ser um holerite")
                return False
    except Exception as e:
        print(f"Erro ao verificar arquivo {caminho_pdf}: {str(e)}")
        return False
    
    # Processa o holerite
    print(f"Processando holerite: {os.path.basename(caminho_pdf)}")
    dados = extrair_dados_holerite(caminho_pdf)
    if salvar_excel(dados, caminho_saida):
        print(f"Arquivo processado com sucesso: {os.path.basename(caminho_saida)}")
        return True
    
    print(f"Erro ao processar arquivo: {os.path.basename(caminho_pdf)}")
    return False

def main():
    # Define os caminhos das pastas
    pasta_entrada = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'input')
    pasta_saida = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'output')
    
    # Verifica se a pasta de entrada existe
    if not os.path.exists(pasta_entrada):
        print(f"Pasta de entrada não encontrada: {pasta_entrada}")
        return
    
    # Cria a pasta de saída se não existir
    if not os.path.exists(pasta_saida):
        os.makedirs(pasta_saida)
    
    # Processa todos os arquivos PDF na pasta de entrada
    arquivos_processados = 0
    for arquivo in os.listdir(pasta_entrada):
        if not arquivo.lower().endswith('.pdf'):
            continue
        
        caminho_entrada = os.path.join(pasta_entrada, arquivo)
        caminho_saida = os.path.join(pasta_saida, os.path.splitext(arquivo)[0] + '.xlsx')
        
        if processar_holerite(caminho_entrada, caminho_saida):
            arquivos_processados += 1
    
    print(f"\nProcessamento concluído. {arquivos_processados} arquivo(s) processado(s).")

def main():
    # Define os caminhos das pastas
    pasta_entrada = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'input')
    pasta_saida = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'output')
    
    # Verifica se a pasta de entrada existe
    if not os.path.exists(pasta_entrada):
        print(f"Pasta de entrada não encontrada: {pasta_entrada}")
        return
    
    # Cria a pasta de saída se não existir
    if not os.path.exists(pasta_saida):
        os.makedirs(pasta_saida)
    
    # Processa todos os arquivos PDF na pasta de entrada
    arquivos_processados = 0
    for arquivo in os.listdir(pasta_entrada):
        if not arquivo.lower().endswith('.pdf'):
            continue
        
        caminho_entrada = os.path.join(pasta_entrada, arquivo)
        caminho_saida = os.path.join(pasta_saida, os.path.splitext(arquivo)[0] + '.xlsx')
        
        if processar_holerite(caminho_entrada, caminho_saida):
            arquivos_processados += 1
    
    print(f"\nProcessamento concluído. {arquivos_processados} arquivo(s) processado(s).")

if __name__ == '__main__':
    main()