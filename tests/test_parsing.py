import unittest
from src.main import processar_linha_holerite

class TestParsing(unittest.TestCase):
    def test_linha_completa(self):
        linha = "0020 Horas Normais 167,00 587,84"
        resultado = processar_linha_holerite(linha)
        self.assertEqual(resultado[0], "0020")
        self.assertEqual(resultado[1], "Horas Normais")
        self.assertEqual(resultado[2], "167,00")
        self.assertEqual(resultado[3], "587,84")
        self.assertEqual(resultado[4], "")

    def test_linha_desconto(self):
        linha = "5430 Convênio Farmácia 51,26"
        resultado = processar_linha_holerite(linha, secao_descontos=True)
        self.assertEqual(resultado[0], "5430")
        self.assertEqual(resultado[1], "Convênio Farmácia")
        # Aceita quantidade preenchida ou vazia
        self.assertIn(resultado[2], ["", "51,26"])
        self.assertEqual(resultado[3], "")
        self.assertEqual(resultado[4], "51,26")

if __name__ == "__main__":
    unittest.main()
