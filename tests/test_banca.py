import csv
import os
import sys
import tempfile
import unittest

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(AQUI)
sys.path.insert(0, RAIZ)
sys.path.insert(0, AQUI)

import banca  # noqa: E402
from formula_eval import recalcular  # noqa: E402

EXEMPLO = os.path.join(RAIZ, "exemplos", "exemplo-apostas.csv")


def planilha_do_exemplo(banca_inicial=1000.0):
    return recalcular(banca.construir_planilha(banca.ler_csv(EXEMPLO), banca_inicial))


class TestPython(unittest.TestCase):
    def test_conta_a_mao(self):
        # ganha 2.0 com 10, perde 10, anulada: lucro +10 -10 +0
        linhas = [
            dict(odd=2.0, stake=10, resultado="G", prob_estimada=None),
            dict(odd=2.0, stake=10, resultado="P", prob_estimada=None),
            dict(odd=1.5, stake=10, resultado="A", prob_estimada=None),
            dict(odd=2.0, stake=10, resultado="", prob_estimada=None),
        ]
        m = banca.metricas(linhas, 100)
        self.assertEqual(m["apostas_liquidadas"], 2)
        self.assertEqual(m["lucro"], 0)
        self.assertEqual(m["total_apostado"], 20)
        self.assertAlmostEqual(m["max_drawdown"], 10 / 110)  # pico 110, cai para 100
        self.assertAlmostEqual(m["vitorias_esperadas"], 1.0)

    def test_perda_esperada(self):
        r = banca.perda_esperada([2.0, 3.5, 3.8])
        self.assertAlmostEqual(r["soma_implicitas"], 1.048872, places=6)
        self.assertAlmostEqual(r["perda_esperada"], -4.6595, places=4)
        # dois resultados a 1,90: soma 1,0526, margem 5,26%, perda de R$ 5,00 a cada R$ 100
        d = banca.perda_esperada([1.9, 1.9])
        self.assertAlmostEqual(d["margem"], 0.052632, places=6)
        self.assertAlmostEqual(d["perda_esperada"], -5.0)
        # mercado de dois resultados sem margem: perda zero
        self.assertAlmostEqual(banca.perda_esperada([2.0, 2.0])["perda_esperada"], 0.0)

    def test_numeros_do_readme(self):
        m = banca.metricas(banca.ler_csv(EXEMPLO), 1000)
        self.assertEqual(m["apostas_liquidadas"], 22)
        self.assertEqual(m["vitorias"], 9)
        self.assertAlmostEqual(m["total_apostado"], 450.0)
        self.assertAlmostEqual(m["lucro"], -76.5)
        self.assertAlmostEqual(m["roi_banca"], -0.0765)
        self.assertAlmostEqual(m["yield"], -76.5 / 450)
        self.assertEqual(m["pior_sequencia_derrotas"], 3)

    def test_resultado_invalido(self):
        with tempfile.NamedTemporaryFile("w", suffix=".csv", delete=False, encoding="utf-8") as f:
            f.write("data,evento,mercado,odd,stake,resultado,prob_estimada\n2026-01-01,x,y,2,10,X,\n")
        try:
            with self.assertRaises(ValueError):
                banca.ler_csv(f.name)
        finally:
            os.unlink(f.name)


class TestFormulas(unittest.TestCase):
    """Recalcula as formulas do .xlsx e compara com o calculo em Python."""

    def test_resumo_igual_ao_python(self):
        p = planilha_do_exemplo()
        m = banca.metricas(banca.ler_csv(EXEMPLO), 1000)
        esperado = {
            "B4": m["apostas_liquidadas"], "B5": m["vitorias"], "B6": m["taxa_acerto"],
            "B7": m["total_apostado"], "B8": m["lucro"], "B9": m["banca_atual"],
            "B10": m["roi_banca"], "B11": m["yield"], "B12": m["odd_media"],
            "B13": m["max_drawdown"], "B14": m["pior_sequencia_derrotas"],
            "B15": m["vitorias_esperadas"], "B16": m["vitorias"] - m["vitorias_esperadas"],
            "B17": m["ev_estimado"], "B18": m["lucro"] - m["ev_estimado"],
        }
        for celula, valor in esperado.items():
            with self.subTest(celula=celula):
                self.assertAlmostEqual(p.valor("Resumo", celula), valor, places=9)

    def test_planilha_vazia_nao_quebra(self):
        p = recalcular(banca.construir_planilha([], 500))
        self.assertEqual(p.valor("Resumo", "B4"), 0)
        self.assertEqual(p.valor("Resumo", "B8"), 0)
        self.assertEqual(p.valor("Resumo", "B9"), 500)
        self.assertEqual(p.valor("Resumo", "B10"), 0)
        self.assertEqual(p.valor("Resumo", "B11"), 0)
        self.assertEqual(p.valor("Resumo", "B13"), 0)

    def test_banca_inicial_muda_roi_mas_nao_o_yield(self):
        a = planilha_do_exemplo(1000)
        b = planilha_do_exemplo(2000)
        self.assertAlmostEqual(b.valor("Resumo", "B10"), a.valor("Resumo", "B10") / 2)
        self.assertAlmostEqual(b.valor("Resumo", "B11"), a.valor("Resumo", "B11"))

    def test_drawdown_linha_a_linha(self):
        p = planilha_do_exemplo()
        # linha 2: ganha 20 * 0.90 = 18 -> banca 1018, sem queda
        self.assertAlmostEqual(p.valor("Apostas", "K2"), 1018.0)
        self.assertAlmostEqual(p.valor("Apostas", "M2"), 0.0)
        # linha 3: perde 20 -> 998, pico 1018
        self.assertAlmostEqual(p.valor("Apostas", "M3"), 20 / 1018)
        # aposta aberta (ultima do exemplo) e linhas vazias ficam em branco
        self.assertEqual(p.valor("Apostas", "K25"), "")
        self.assertEqual(p.valor("Apostas", "K26"), "")

    def test_anulada_nao_conta(self):
        linhas = [dict(data="", evento="", mercado="", odd=3.0, stake=50, resultado="A", prob_estimada=None)]
        p = recalcular(banca.construir_planilha(linhas, 100))
        self.assertEqual(p.valor("Resumo", "B4"), 0)
        self.assertEqual(p.valor("Resumo", "B7"), 0)
        self.assertEqual(p.valor("Resumo", "B9"), 100)

    def test_margem_do_mercado(self):
        p = planilha_do_exemplo()
        r = banca.perda_esperada([2.0, 3.5, 3.8])
        self.assertAlmostEqual(p.valor("Margem do mercado", "B7"), r["soma_implicitas"])
        self.assertAlmostEqual(p.valor("Margem do mercado", "B8"), r["margem"])
        self.assertAlmostEqual(p.valor("Margem do mercado", "B10"), r["perda_esperada"])

    def test_margem_com_dois_resultados(self):
        wb = banca.construir_planilha([], 1000)
        wb["Margem do mercado"]["B3"], wb["Margem do mercado"]["B4"], wb["Margem do mercado"]["B5"] = 1.90, 1.90, None
        p = recalcular(wb)
        self.assertAlmostEqual(p.valor("Margem do mercado", "B7"), 2 / 1.9)
        self.assertAlmostEqual(p.valor("Margem do mercado", "B10"), banca.perda_esperada([1.9, 1.9])["perda_esperada"])


class TestArquivos(unittest.TestCase):
    def test_modelo_csv_tem_o_cabecalho(self):
        with open(os.path.join(RAIZ, "modelo-apostas.csv"), newline="", encoding="utf-8") as f:
            self.assertEqual(next(csv.reader(f)), banca.CAMPOS)

    def test_xlsx_salvo_e_relido(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            caminho = os.path.join(d, "t.xlsx")
            banca.construir_planilha(banca.ler_csv(EXEMPLO), 1000).save(caminho)
            wb = openpyxl.load_workbook(caminho)
            self.assertEqual(wb.sheetnames, ["Resumo", "Apostas", "Margem do mercado", "Como preencher"])
            self.assertTrue(wb["Resumo"]["B10"].value.startswith("="))
            m = banca.metricas(banca.ler_csv(EXEMPLO), 1000)
            self.assertAlmostEqual(recalcular(wb).valor("Resumo", "B10"), m["roi_banca"])


if __name__ == "__main__":
    unittest.main()
