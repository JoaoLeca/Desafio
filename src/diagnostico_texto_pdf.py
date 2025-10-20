import pdfplumber
import os

def extrair_texto_pdf(caminho_pdf, max_chars=2000):
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            texto = ''
            for pagina in pdf.pages:
                texto += pagina.extract_text() + '\n'
                if len(texto) > max_chars:
                    break
            return texto[:max_chars]
    except Exception as e:
        return f"Erro ao abrir {caminho_pdf}: {str(e)}"

if __name__ == "__main__":
    pasta = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'input')
    for arquivo in os.listdir(pasta):
        if arquivo.lower().endswith('.pdf'):
            caminho = os.path.join(pasta, arquivo)
            print(f"\n--- {arquivo} ---\n")
            print(extrair_texto_pdf(caminho))
            print("\n-------------------\n")
