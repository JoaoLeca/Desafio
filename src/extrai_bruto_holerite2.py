import pdfplumber
import os

caminho = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'input', 'Exemplo-Holerite-02.pdf')
try:
    with pdfplumber.open(caminho) as pdf:
        for i, pagina in enumerate(pdf.pages):
            print(f"\n--- Página {i+1} ---")
            texto = pagina.extract_text()
            if texto:
                print(texto)
            else:
                print("(Nenhum texto extraído)")
except Exception as e:
    print(f"Erro ao abrir {caminho}: {str(e)}")
