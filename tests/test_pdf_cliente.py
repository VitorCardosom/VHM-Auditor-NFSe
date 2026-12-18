"""PDF do cliente: linguagem simples, sem jargão de auditoria e com avisos quando há dúvida."""
import re
import unittest

from comum import TABELA, a, auditar, cnpj, nota, precisa_planilha


def texto(res):
    html = a.render_html(res, TABELA, include_audit_table=False)
    corpo = html.split("<body>")[1]
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", corpo))


@precisa_planilha
class PdfCliente(unittest.TestCase):
    def test_traz_passo_a_passo_com_os_codigos(self):
        t = texto(auditar(nota("171901", "113022100", cindop="100301"), cnpj("6920601")))
        for trecho in ("Passo a passo", "17.19.01", "1.1302.21.00", "200052", "100301"):
            self.assertIn(trecho, t)

    def test_nao_leva_jargao_de_auditoria(self):
        t = texto(auditar(nota("170601", "114061900"), cnpj("8211300", "1813001")))
        for jargao in ("XML", "BrasilAPI", "DIAGNÓSTICO", "Padrão Ideal"):
            self.assertNotIn(jargao, t)

    def test_explica_o_que_mudar(self):
        t = texto(auditar(nota("170601", "114061900"), cnpj("8211300")))
        self.assertIn("O que muda em relação à sua última nota", t)
        self.assertIn("17.06", t)

    def test_avisa_quando_a_nota_usa_servico_fora_do_cadastro(self):
        res = auditar(nota("170401"), cnpj("8299799"))
        self.assertTrue(a.pendencias(res))
        self.assertIn("Antes de emitir, fale com o escritório", texto(res))

    def test_empresa_sem_duvida_nao_recebe_aviso(self):
        res = auditar(nota("140101", "120013110"), cnpj("4520001"))
        self.assertEqual(a.pendencias(res), [])
        self.assertNotIn("Antes de emitir, fale com o escritório", texto(res))

    def test_reducao_de_30_por_cento_explica_a_condicao(self):
        self.assertIn("sócios", texto(auditar(nota("070101"), cnpj("7112000"))))

    def test_local_do_imposto_em_palavras_simples(self):
        t = texto(auditar(nota("140101"), cnpj("4520001")))
        self.assertIn("050101", t)
        self.assertIn("no seu estabelecimento", t)


if __name__ == "__main__":
    unittest.main()
