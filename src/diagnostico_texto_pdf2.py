import pdfplumber
import os

caminho = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'input', 'Exemplo-Holerite-02.pdf')
try:
    with pdfplumber.open(caminho) as pdf:
        texto = ''
        for pagina in pdf.pages:
            texto += pagina.extract_text() + '\n'
        print(texto[:2000])
except Exception as e:
    print(f"Erro ao abrir {caminho}: {str(e)}")
