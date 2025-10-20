import pdfplumber
import pandas as pd
import os
from typing import Dict
from datetime import datetime

def validar_formato_data(data: str) -> bool:
    """
    Valida se a string está no formato de data DD/MM/YYYY
    """
    try:
        datetime.strptime(data.strip(), '%d/%m/%Y')
        return True
    except:
        return False

def validar_formato_hora(hora: str) -> bool:
    """
    Valida se a string está no formato de hora HH:MM
    """
    if not hora:
        return True
    try:
        hora = hora.strip()
        if ':' not in hora:
            return False
        horas, minutos = map(int, hora.split(':'))
        return 0 <= horas <= 23 and 0 <= minutos <= 59
    except:
        return False

def validar_dados_cartao_ponto(dados: Dict) -> bool:
    """
    Valida os dados extraídos do cartão de ponto
    """
    if not dados or not all(dados.values()):
        print("Erro: Nenhum dado encontrado no cartão de ponto")
        return False
    
    # Verifica se todas as listas têm o mesmo tamanho
    tamanhos = [len(v) for v in dados.values()]
    if len(set(tamanhos)) > 1:
        print("Erro: Inconsistência no número de registros")
        return False
    
    # Valida datas e horários
    for i in range(len(dados['Data'])):
        if not validar_formato_data(dados['Data'][i]):
            print(f"Erro: Data inválida: {dados['Data'][i]}")
            return False
        
        for campo in ['1ª Entrada', '1ª Saída', '2ª Entrada', '2ª Saída']:
            if dados[campo][i] and not validar_formato_hora(dados[campo][i]):
                print(f"Erro: Horário inválido em {campo}: {dados[campo][i]}")
                return False
    
    return True

def formatar_excel_cartao_ponto(df: pd.DataFrame, writer: pd.ExcelWriter):
    """
    Aplica formatação ao arquivo Excel do cartão de ponto
    """
    # Converte datas e horários
    try:
        df['Data'] = pd.to_datetime(df['Data'], format='%d/%m/%Y')
        for col in ['1ª Entrada', '1ª Saída', '2ª Entrada', '2ª Saída']:
            df[col] = pd.to_datetime(df[col], format='%H:%M', errors='coerce').dt.time
    except Exception as e:
        print(f"Erro ao converter datas/horários: {str(e)}")
    
    # Escreve no Excel
    df.to_excel(writer, sheet_name='Cartão Ponto', index=False)
    
    # Obtém objetos para formatação
    workbook = writer.book
    worksheet = writer.sheets['Cartão Ponto']
    
    # Define formatos
    formato_data = workbook.add_format({
        'num_format': 'dd/mm/yyyy',
        'border': 1,
        'align': 'center'
    })
    formato_hora = workbook.add_format({
        'num_format': 'hh:mm',
        'border': 1,
        'align': 'center'
    })
    formato_header = workbook.add_format({
        'bold': True,
        'bg_color': '#D9D9D9',
        'border': 1,
        'align': 'center'
    })
    formato_dados = workbook.add_format({
        'border': 1,
        'align': 'center'
    })
    
    # Aplica formatos
    for idx, col in enumerate(df.columns):
        # Formato do cabeçalho
        worksheet.write(0, idx, col, formato_header)
        
        # Ajusta largura da coluna
        max_length = max(df[col].astype(str).apply(len).max(), len(col))
        worksheet.set_column(idx, idx, max_length + 2)
        
        # Aplica formatos específicos
        if col == 'Data':
            worksheet.set_column(idx, idx, 12, formato_data)
        elif any(x in col for x in ['Entrada', 'Saída']):
            worksheet.set_column(idx, idx, 10, formato_hora)
    
    # Aplica bordas
    for row in range(1, len(df) + 1):
        for col in range(len(df.columns)):
            valor = df.iloc[row-1, col]
            if pd.isna(valor):
                valor = ''
            worksheet.write(row, col, valor, formato_dados)

def processar_linha_cartao_ponto(linha: str) -> tuple:
    """
    Processa uma linha de texto do cartão de ponto e extrai os valores
    """
    import re
    
    # Remove espaços extras
    linha = ' '.join(linha.split())
    
    # Tenta encontrar o padrão: dia da semana e horários
    # Exemplo: "03 SEG 09:50 - 16:06 13:45 - 14:00"
    match = re.match(r'(\d{2})\s+([A-Z]{3})\s+(?:(\d{2}:\d{2})\s*-\s*(\d{2}:\d{2}))?\s*(?:(\d{2}:\d{2})\s*-\s*(\d{2}:\d{2}))?', linha)
    
    if match:
        dia = match.group(1)
        dia_semana = match.group(2)
        entrada1 = match.group(3) or ''
        saida1 = match.group(4) or ''
        entrada2 = match.group(5) or ''
        saida2 = match.group(6) or ''
        
        # Se for fim de semana ou feriado, pode ter "Descanso Semanal"
        if "Descanso Semanal" in linha:
            return dia, '', '', '', '', "Descanso Semanal"
        
        return dia, entrada1, saida1, entrada2, saida2, ''
    
    return None

def extrair_dados_cartao_ponto(caminho_pdf: str) -> Dict:
    """
    Extrai dados de um cartão de ponto em PDF
    """
    dados = {
        'Data': [],
        '1ª Entrada': [],
        '1ª Saída': [],
        '2ª Entrada': [],
        '2ª Saída': [],
        'Horas Trabalhadas': []
    }
    
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            pagina = pdf.pages[0]
            texto = pagina.extract_text()
            print(f"\nTexto extraído do PDF {caminho_pdf}:\n{texto[:500]}...")
            
            # Encontra o mês/ano
            import re
            match_mes = re.search(r'Mês/Ano:\s*(\d{2})/(\d{4})', texto)
            if match_mes:
                mes = int(match_mes.group(1))
                ano = int(match_mes.group(2))
            else:
                print("Erro: Não foi possível encontrar o mês/ano")
                return dados
            
            # Processa linha por linha
            linhas = texto.split('\n')
            encontrou_registros = False
            
            for linha in linhas:
                # Procura pelo início dos registros
                if 'DIA' in linha.upper() or 'ENTRADA' in linha.upper():
                    encontrou_registros = True
                    continue
                
                if not encontrou_registros:
                    continue
                
                # Processa a linha
                resultado = processar_linha_cartao_ponto(linha)
                if resultado:
                    dia, entrada1, saida1, entrada2, saida2, obs = resultado
                    
                    # Monta a data completa
                    try:
                        from datetime import date
                        data = date(ano, mes, int(dia))
                        data_str = data.strftime('%d/%m/%Y')
                        
                        dados['Data'].append(data_str)
                        dados['1ª Entrada'].append(entrada1)
                        dados['1ª Saída'].append(saida1)
                        dados['2ª Entrada'].append(entrada2)
                        dados['2ª Saída'].append(saida2)
                        dados['Horas Trabalhadas'].append(obs)
                    except ValueError as e:
                        print(f"Erro ao processar data: {e}")
            

            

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
        if not validar_dados_cartao_ponto(dados):
            return False
            
        # Salva com formatação
        with pd.ExcelWriter(caminho_saida, engine='xlsxwriter') as writer:
            # Escreve os dados
            df.to_excel(writer, sheet_name='Cartão Ponto', index=False)
            
            # Obtém o objeto da planilha para formatação
            workbook = writer.book
            worksheet = writer.sheets['Cartão Ponto']
            
            # Define formatos
            formato_header = workbook.add_format({
                'bold': True,
                'bg_color': '#D9D9D9',
                'border': 1
            })
            formato_dados = workbook.add_format({'border': 1})
            formato_hora = workbook.add_format({
                'border': 1,
                'num_format': 'hh:mm'
            })
            
            # Aplica formatos
            for idx, col in enumerate(df.columns):
                # Formato do cabeçalho
                worksheet.write(0, idx, col, formato_header)
                
                # Ajusta largura da coluna
                max_length = max(df[col].astype(str).apply(len).max(), len(col))
                worksheet.set_column(idx, idx, max_length + 2)
                
                # Aplica formato de hora para colunas de horário
                if any(palavra in col.lower() for palavra in ['entrada', 'saída', 'hora']):
                    for row in range(len(df)):
                        valor = df.iloc[row][col]
                        if valor:
                            worksheet.write(row + 1, idx, valor, formato_hora)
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
    
    # Processa todos os PDFs na pasta de entrada
    for arquivo in os.listdir(pasta_entrada):
        if arquivo.lower().endswith('.pdf') and 'cartao' in arquivo.lower():
            nome_base = os.path.splitext(arquivo)[0]
            caminho_entrada = os.path.join(pasta_entrada, arquivo)
            caminho_saida = os.path.join(pasta_saida, f"{nome_base}.xlsx")
            
            print(f"Processando {arquivo}...")
            dados = extrair_dados_cartao_ponto(caminho_entrada)
            if salvar_excel(dados, caminho_saida):
                print(f"Arquivo salvo em {caminho_saida}")
            else:
                print(f"Erro ao processar {arquivo}")

if __name__ == '__main__':
    main()