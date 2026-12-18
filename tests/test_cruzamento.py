"""Testes do cruzamento CNAE x XML x tabela oficial REF.T.

Rodar na pasta do projeto:  python -m unittest discover -s tests -v
"""
import unittest

from comum import TABELA, a, auditar, cnpj, guia, nota, precisa_planilha


@precisa_planilha
class MapaCnae(unittest.TestCase):
    def test_toda_linha_do_mapa_existe_na_tabela_oficial(self):
        mapa = a.load_cnae_map()
        self.assertGreaterEqual(len(mapa), 50)
        for cnae, opcoes in mapa.items():
            for op in opcoes:
                linhas = [r for r in TABELA.find_by_pair(op.item, op.nbs) if r.cclasstrib == op.cclasstrib]
                self.assertTrue(linhas, f"{cnae}: {op.item}/{op.nbs}/{op.cclasstrib} fora da tabela")

    def test_nenhum_padrao_usa_classificacao_condicional(self):
        for cnae, opcoes in a.load_cnae_map().items():
            self.assertNotIn(opcoes[0].cclasstrib, a.CCLASSTRIB_CONDICIONAIS, cnae)


@precisa_planilha
class ErrosDosGuiasAtuais(unittest.TestCase):
    """Cada caso abaixo saiu errado nos PDFs do lote de 16/12/2026."""

    def nbs(self, res):
        return guia(res)["Item da NBS correspondente"]

    def test_locacao_de_roupas(self):
        res = auditar(nota("990101", "111026000", trib_issqn="4"), cnpj("7723300", "4781400"))
        self.assertIn("1.1102.60.00", self.nbs(res))
        self.assertTrue(guia(res)["Código de Tributação Nacional"].startswith("99.04.01"))

    def test_apoio_administrativo_nao_vira_traducao(self):
        res = auditar(nota("170201"), cnpj("8299799"))
        self.assertNotIn("tradução", self.nbs(res))

    def test_consultoria_nao_vira_gestao_condominial(self):
        res = auditar(nota("170101"), cnpj("7020400"))
        self.assertIn("1.1401.19.00", self.nbs(res))

    def test_engenharia_nao_vira_arquitetura(self):
        res = auditar(nota("070101"), cnpj("7112000"))
        self.assertIn("1.1403", self.nbs(res))

    def test_eletronicos_nao_vira_limpeza(self):
        res = auditar(nota("140101"), cnpj("4757100", "9521500", "9511800"))
        self.assertIn("1.2001.81.00", self.nbs(res))

    def test_construcao_usa_200046_e_nao_reabilitacao_urbana(self):
        res = auditar(nota("070201"), cnpj("4120400"))
        self.assertTrue(guia(res)["Código de Classificação Tributária (cClassTrib)"].startswith("200046"))

    def test_xml_com_200045_e_apontado(self):
        n = nota("070201", "101011100", has_ibscbs=True, cst_ibscbs="200", cclasstrib="200045", cindop="020201")
        res = auditar(n, cnpj("4120400"))
        self.assertTrue(any(c.campo.startswith("CST") and c.status == "AJUSTE" for c in res.checks))


@precisa_planilha
class EscolhaDoCnae(unittest.TestCase):
    def primario(self, res):
        return res.servicos_cnae[0].cnae.codigo

    def test_principal_de_servico_e_o_padrao(self):
        res = auditar(nota("170601"), cnpj("8211300", "1813001"))
        self.assertEqual(self.primario(res), "8211300")

    def test_principal_de_comercio_usa_o_secundario_da_nota(self):
        res = auditar(nota("140101"), cnpj("4744099", "4321500", "9521500"))
        self.assertEqual(self.primario(res), "9521500")

    def test_secundario_usado_na_nota_vira_padrao(self):
        res = auditar(nota("160201"), cnpj("0161003", "4930202"))
        self.assertEqual(self.primario(res), "4930202")

    def test_item_mais_usado_nas_notas_decide(self):
        # Nota com serviço fora dos CNAEs: vale a atividade mais usada pela empresa.
        res = auditar(nota("170201"), cnpj("4744099", "9521500", "4321500"), itens_usados=["7.02", "7.02", "14.01"])
        self.assertEqual(self.primario(res), "4321500")

    def test_demais_atividades_aparecem_no_pdf(self):
        info = cnpj("8211300", "1813001", "4619200", "5811500")
        res = auditar(nota("170201"), info)
        html = a.render_html(res, TABELA)
        for item in ("13.05", "10.09"):
            self.assertIn(f"LC 116 <strong>{item}</strong>", html)

    def test_so_comercio_nao_inventa_codigo(self):
        res = auditar(nota("140101"), cnpj("4744099"))
        self.assertEqual(res.servicos_cnae, [])
        self.assertIsNone(res.ideal_rule)
        self.assertIn("Selecionar", guia(res)["Item da NBS correspondente"])

    def test_cnae_sem_mapeamento_e_sinalizado(self):
        res = auditar(nota("070201"), cnpj("4213800"))
        self.assertTrue(any(c.status == "ALERTA" and "4213-8/00" in c.atual + c.detalhe for c in res.checks))


@precisa_planilha
class CruzamentoXml(unittest.TestCase):
    def test_nota_correta_fica_ideal(self):
        n = nota("171901", "113022100", has_ibscbs=True, cst_ibscbs="200", cclasstrib="200052", cindop="100301")
        res = auditar(n, cnpj("6920601"))
        self.assertEqual(res.overall_status, "IDEAL", [c for c in res.checks if c.status != "OK"])

    def test_servico_fora_dos_cnaes_pede_ajuste(self):
        res = auditar(nota("170601", "114061900"), cnpj("8211300"))
        self.assertTrue(any(c.campo == a.CAMPO_CNAE and c.status == "AJUSTE" for c in res.checks))

    def test_sem_consulta_cnae_nao_escolhe_nbs_entre_varios(self):
        res = auditar(nota("170101"))
        self.assertIn("Selecionar", guia(res)["Item da NBS correspondente"])

    def test_sem_consulta_cnae_usa_nbs_valido_da_nota(self):
        res = auditar(nota("170101", "113031000"))
        self.assertIn("1.1303.10.00", guia(res)["Item da NBS correspondente"])


if __name__ == "__main__":
    unittest.main()


@precisa_planilha
class AuditoriaDezembro(unittest.TestCase):
    """Achados da auditoria sobre os 1.232 XMLs reais (18/12/2026)."""

    def test_nbs_valido_do_mesmo_servico_e_aceito(self):
        res = auditar(nota("070201", "101054000"), cnpj("4120400"))
        self.assertEqual(res.ideal_rule.nbs, "101054000")
        self.assertEqual(res.ideal_rule.cclasstrib, "200046")
        self.assertEqual(res.checks[0].status, "OK")

    def test_nbs_com_tributacao_diferente_nao_e_aceito(self):
        res = auditar(nota("070101", "114023100"), cnpj("7112000"))
        self.assertEqual(res.ideal_rule.nbs, "114039000")

    def test_nota_de_atividade_secundaria_e_conferida_contra_ela(self):
        res = auditar(nota("130501", "121012100"), cnpj("8211300", "1813001"),
                      itens_usados=["17.02", "17.02", "13.05"])
        self.assertEqual(res.ideal_rule.item_lc116, "13.05")
        self.assertEqual(res.checks[0].status, "OK")

    def test_guia_usa_a_nota_mais_recente_do_servico_principal(self):
        info = cnpj("8211300", "1813001")
        usados = ["17.02", "17.02", "13.05"]
        def r(ctrib, data):
            return auditar(nota(ctrib, data_emissao=data), info, itens_usados=usados)
        antiga, recente, outra = r("170201", "2026-11-01"), r("170201", "2026-12-10"), r("130501", "2026-12-15")
        self.assertIs(a.escolher_nota_do_guia([antiga, outra, recente], usados), recente)
        self.assertIs(a.escolher_nota_do_guia([antiga], usados), antiga)


@precisa_planilha
class CalculoIbsCbs(unittest.TestCase):
    def calc(self, bc, p_uf, p_cbs, v_uf, v_cbs):
        n = nota("171901", "113022100", has_ibscbs=True, cst_ibscbs="200", cclasstrib="200052", cindop="100301",
                 v_bc=bc, p_ibs_uf=p_uf, p_ibs_mun=0.0, p_cbs=p_cbs, v_ibs_uf=v_uf, v_ibs_mun=0.0, v_cbs=v_cbs)
        return next(c for c in auditar(n, cnpj("6920601")).checks if c.campo == "Cálculo IBS / CBS")

    def test_arredondamento_comercial(self):
        self.assertEqual(self.calc(250.0, 0.07, 0.63, 0.18, 1.58).status, "OK")
        self.assertEqual(self.calc(975.0, 0.10, 0.90, 0.98, 8.78).status, "OK")

    def test_diferenca_real_ainda_e_apontada(self):
        self.assertEqual(self.calc(250.0, 0.07, 0.63, 0.18, 1.70).status, "AJUSTE")
