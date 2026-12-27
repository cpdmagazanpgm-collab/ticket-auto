"""Testes do Relatorio de Vendas GZ.

Rodar na pasta do app:  python -m unittest testes_relatorio_gz -v

Os valores de referencia vem da propria planilha RELATORIO DE VENDAS GZ.xlsx (aba VENDA GZ 22),
que foi calculada a partir de BASE VENDAS DEPARTAMENTO 2024 - GZ.xls (loja 36, 27/12/2026)."""

import copy
import os
import shutil
import tempfile
import unittest
from datetime import date

from openpyxl import load_workbook

import relatorio_gz as rg

PASTA = os.path.dirname(os.path.abspath(__file__))
XLS = os.path.join(PASTA, "BASE VENDAS DEPARTAMENTO 2024 - GZ.xls")
XLSX = os.path.join(PASTA, "RELATORIO DE VENDAS GZ.xlsx")


def ler(caminho):
    with open(caminho, "rb") as arq:
        return arq.read()


class NumerosEDatas(unittest.TestCase):
    def test_formatos_numericos(self):
        casos = {"1.234,56": 1234.56, "1234,56": 1234.56, "1234.56": 1234.56, "R$ 1.234,56": 1234.56,
                 "(12,00)": -12.0, "10.000": 10000.0, "": None, "-": None, 1234: 1234.0}
        for entrada, esperado in casos.items():
            with self.subTest(entrada=entrada):
                self.assertEqual(rg.numero(entrada), esperado)

    def test_datas(self):
        self.assertEqual(rg._data_texto("27/12/2026"), date(2026, 12, 27))
        self.assertIsNone(rg._data_texto("31/02/2026"))

    def test_intervalos_de_comparacao(self):
        self.assertEqual(rg.intervalo("semana", date(2026, 12, 27)), (date(2026, 12, 21), date(2026, 12, 27)))
        self.assertEqual(rg.intervalo("mes", date(2026, 12, 5)), (date(2026, 12, 1), date(2026, 12, 31)))
        self.assertEqual(rg.intervalo("ano", date(2026, 6, 1)), (date(2026, 1, 1), date(2026, 12, 31)))


class RelatorioDeReferencia(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pasta = tempfile.mkdtemp(prefix="gz_teste_")
        cls.arm = rg.Armazem(cls.pasta)
        cls.res = rg.importar(cls.arm, ler(XLS), os.path.basename(XLS))
        cls.visao = rg.montar_visao(cls.arm.ativos(), cls.arm.config())
        ws = load_workbook(XLSX, data_only=True)["VENDA GZ 22"]
        cls.ref = ws  # valores em cache da planilha de referencia

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.pasta, ignore_errors=True)

    def grupo(self, nome):
        return next(g for g in self.visao["grupos"] if g["nome"] == nome)

    def test_importa_o_relatorio_de_referencia(self):
        self.assertEqual(self.res["estado"], "ok")
        self.assertEqual(self.res["loja"], "36")
        self.assertEqual(self.res["data"], "2026-12-27")

    def test_totais_batem_com_o_relatorio(self):
        self.assertAlmostEqual(self.visao["total"]["venda"], self.ref["C14"].value, 2)
        self.assertEqual(self.visao["total"]["clientes"], self.ref["E14"].value)
        self.assertEqual(self.visao["total"]["departamentos"], 29)

    def test_grupos_batem_com_a_planilha_de_referencia(self):
        pares = {"Supermercado": ("C12", "E12"), "Magazan": ("C13", "E13"), "Home Center": ("C10", "E10"),
                 "Farmácia": ("C11", "E11"), "Pet Shop": ("C8", "E8")}
        for nome, (celula_valor, celula_clientes) in pares.items():
            with self.subTest(grupo=nome):
                g = self.grupo(nome)
                self.assertAlmostEqual(g["faturamento"], self.ref[celula_valor].value, 2)
                self.assertEqual(g["clientes"], self.ref[celula_clientes].value)

    def test_indicador_sem_farm_hc_pet_buff(self):
        ex = {e["nome"]: e["faturamento"] for e in self.visao["exclusoes"]}
        self.assertAlmostEqual(ex["Sem Farm, HC, Pet e Buff"], self.ref["C17"].value, 2)

    def test_nao_ha_dupla_contagem_entre_grupos(self):
        soma_grupos = sum(g["faturamento"] for g in self.visao["grupos"])
        self.assertAlmostEqual(soma_grupos, self.visao["total"]["faturamento"], 2)

    def test_confere_sem_divergencias(self):
        self.assertTrue(all(v["nivel"] == "ok" for v in self.res["validacoes"]), self.res["validacoes"])

    def test_mesmo_arquivo_nao_e_duplicado(self):
        r = rg.importar(self.arm, ler(XLS), "copia.xls")
        self.assertEqual(r["estado"], "ja_importado")
        self.assertEqual(len(self.arm.ativos()), 1)

    def test_ticket_sem_clientes_nao_divide_por_zero(self):
        rel = copy.deepcopy(self.arm.ativos()[0])
        for d in rel["departamentos"]:
            d["clientes"] = 0
        visao = rg.montar_visao([rel], rg.CONFIG_PADRAO)
        self.assertIsNone(visao["total"]["ticket"])

    def test_xlsx_de_referencia_nao_e_relatorio_de_vendas(self):
        with self.assertRaises(rg.EstruturaDesconhecida):
            rg.ler_relatorio(ler(XLSX), "RELATORIO DE VENDAS GZ.xlsx")


class TextoEMapeamento(unittest.TestCase):
    TXT = ("Loja: 36\nPeríodo: 26/12/2026 - 26/12/2026\nData: 26/12/2026\n"
           "Depto;Cli. at.;Venda;Quantidade;Vd. líquida;% Rateio\n"
           "000100 - LIDER;600;40.000,00;4.000;40.000,00;\n"
           "000110 - HC;100;7.000,00;300;7.000,00;\n"
           "000000 - ;15;3.000,00;50;3.000,00;\n"
           "Total:;715;50.000,00;4.350;50.000,00;\n").encode("utf-8")

    def setUp(self):
        self.arm = rg.Armazem(tempfile.mkdtemp(prefix="gz_teste_"))

    def tearDown(self):
        shutil.rmtree(self.arm.pasta, ignore_errors=True)

    def test_txt_com_muitas_linhas_de_texto_e_separador_ponto_e_virgula(self):
        r = rg.importar(self.arm, self.TXT, "dia.txt")
        self.assertEqual(r["estado"], "ok")
        rel = self.arm.ativos()[0]
        self.assertEqual((rel["periodo_inicio"], rel["periodo_fim"]), ("2026-12-26", "2026-12-26"))
        self.assertEqual(rel["departamentos"][0]["clientes"], 600)
        self.assertEqual(rel["departamentos"][0]["faturamento"], 40000.0)
        self.assertEqual(rel["valor_base"], "bruto")  # sem indicacao de liquido: usa o valor de venda

    def test_estrutura_desconhecida_pede_mapeamento_e_o_layout_fica_salvo(self):
        alterado = self.TXT.replace(b"Depto", b"Setor").replace(b"Venda;", b"Vendas;")
        with self.assertRaises(rg.EstruturaDesconhecida) as caso:
            rg.importar(self.arm, alterado, "setor.txt")
        self.assertIn("departamento", caso.exception.ausentes)
        cabecalho = next(i for i, l in enumerate(self.TXT.decode().splitlines(), 1) if l.startswith("Depto"))
        manual = {"linha": cabecalho, "campos": {"departamento": 0, "clientes": 1, "venda": 2, "quantidade": 3,
                                                 "venda_liquida": 4, "rateio": 5}}
        self.assertEqual(rg.importar(self.arm, alterado, "setor.txt", manual=manual)["estado"], "ok")
        # outro arquivo com o mesmo layout e reconhecido sem nova associacao
        outro = alterado.replace("26/12/2026".encode(), "28/12/2026".encode())
        self.assertEqual(rg.importar(self.arm, outro, "setor2.txt")["estado"], "ok")

    def test_conflito_so_substitui_com_confirmacao_e_nao_apaga(self):
        rg.importar(self.arm, ler(XLS), "base.xls")
        ajustado = self.TXT.replace("26/12/2026".encode(), "27/12/2026".encode())
        r = rg.importar(self.arm, ajustado, "dia27.txt", manual={
            "linha": 4, "campos": {"departamento": 0, "clientes": 1, "venda": 2, "quantidade": 3,
                                   "venda_liquida": 4, "rateio": 5}})
        self.assertEqual(r["estado"], "conflito")
        self.assertEqual(len(self.arm.ativos()), 1)
        r = rg.importar(self.arm, ajustado, "dia27.txt", substituir=True, manual={
            "linha": 4, "campos": {"departamento": 0, "clientes": 1, "venda": 2, "quantidade": 3,
                                   "venda_liquida": 4, "rateio": 5}})
        self.assertEqual(r["estado"], "ok")
        self.assertEqual(len(self.arm.todos()), 2)          # o antigo continua no historico
        self.assertEqual(len(self.arm.ativos()), 1)
        self.assertEqual(self.arm.ativos()[0]["id"], r["id"])

    def test_comparacao_exige_dados_nos_dois_periodos(self):
        rg.importar(self.arm, ler(XLS), "base.xls")
        with self.assertRaises(rg.ErroRelatorio):
            rg.comparar(self.arm.ativos(), rg.CONFIG_PADRAO, "dia", date(2026, 12, 26), date(2026, 12, 27))

    def test_comparacao_calcula_variacao_e_ticket(self):
        rg.importar(self.arm, ler(XLS), "base.xls")
        rg.importar(self.arm, self.TXT, "dia26.txt", manual={
            "linha": 4, "campos": {"departamento": 0, "clientes": 1, "venda": 2, "quantidade": 3,
                                   "venda_liquida": 4, "rateio": 5}})
        c = rg.comparar(self.arm.ativos(), rg.CONFIG_PADRAO, "dia", date(2026, 12, 26), date(2026, 12, 27))
        self.assertAlmostEqual(c["anterior"]["faturamento"], 50000.0, 2)
        self.assertAlmostEqual(c["atual"]["faturamento"], 160103.43, 2)
        self.assertAlmostEqual(c["variacao"], (160103.43 - 50000) / 50000, 6)
        self.assertIn("000100", [d["codigo"] for d in c["cresceram"]])


class ConfiguracaoEExportacao(unittest.TestCase):
    def test_codigo_em_dois_grupos_e_recusado(self):
        cfg = {"grupos": [{"nome": "A", "codigos": "000100"}, {"nome": "B", "codigos": "000100"}], "exclusoes": []}
        with self.assertRaises(rg.ErroRelatorio):
            rg.validar_config(cfg)

    def test_base_de_indicador_inexistente_e_recusada(self):
        cfg = {"grupos": [], "exclusoes": [{"nome": "Sem X", "base": "Nao existe", "codigos": "000100"}]}
        with self.assertRaises(rg.ErroRelatorio):
            rg.validar_config(cfg)

    def test_exportacoes_geram_arquivos_validos(self):
        arm = rg.Armazem(tempfile.mkdtemp(prefix="gz_teste_"))
        try:
            rg.importar(arm, ler(XLS), "base.xls")
            visao = rg.montar_visao(arm.ativos(), arm.config())
            csv_bytes = rg.exportar_csv(visao)
            self.assertTrue(csv_bytes.startswith("\ufeff".encode("utf-8")))
            self.assertTrue(rg.exportar_xlsx(visao).startswith(b"PK"))
            self.assertTrue(rg.exportar_pdf(visao).startswith(b"%PDF"))
            planilha = load_workbook(__import__("io").BytesIO(rg.exportar_xlsx(visao)))
            self.assertEqual(planilha.sheetnames, ["Resumo geral", "Departamentos", "Agrupamentos", "Clientes",
                                                   "Ticket médio"])
        finally:
            shutil.rmtree(arm.pasta, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
