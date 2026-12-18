"""Marca d'água e assinatura do escritório nos PDFs."""
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from comum import TABELA, a, auditar, cnpj, nota, precisa_planilha

import marca as m

ESCRITORIO = m.Escritorio(
    cnpj="11222333000181",
    razao_social="ESCRITORIO EXEMPLO CONTABIL LTDA",
    nome_fantasia="Exemplo Contábil",
    endereco="Rua A, 10 - Centro - Araçatuba/SP",
    telefone="(18) 3000-0000",
    email="contato@exemplo.test",
    responsavel="Maria <Teste>",
    marca_ativa=True,
)

BRASILAPI = {
    "razao_social": "ESCRITORIO EXEMPLO CONTABIL LTDA",
    "nome_fantasia": "EXEMPLO",
    "descricao_tipo_de_logradouro": "RUA",
    "logradouro": "DAS FLORES",
    "numero": "10",
    "complemento": "SALA 2",
    "bairro": "CENTRO",
    "municipio": "ARACATUBA",
    "uf": "SP",
    "cep": "16010000",
    "ddd_telefone_1": "1830000000",
    "email": "CONTATO@EXEMPLO.TEST",
}


class Configuracao(unittest.TestCase):
    def test_salva_e_le(self):
        with tempfile.TemporaryDirectory() as d:
            alvo = Path(d) / "sub" / "escritorio.json"
            m.salvar(ESCRITORIO, alvo)
            self.assertEqual(m.carregar(alvo), ESCRITORIO)

    def test_sem_arquivo_ou_corrompido_vem_vazio(self):
        with tempfile.TemporaryDirectory() as d:
            alvo = Path(d) / "escritorio.json"
            self.assertEqual(m.carregar(alvo), m.Escritorio())
            alvo.write_text("{quebrado", encoding="utf-8")
            self.assertEqual(m.carregar(alvo), m.Escritorio())

    def test_busca_por_cnpj_monta_os_dados(self):
        with mock.patch.object(a, "_fetch_json", return_value=BRASILAPI):
            e = m.buscar_escritorio("11.222.333/0001-81")
        self.assertEqual(e.razao_social, "ESCRITORIO EXEMPLO CONTABIL LTDA")
        for trecho in ("RUA DAS FLORES", "10", "SALA 2", "ARACATUBA/SP", "16010-000"):
            self.assertIn(trecho, e.endereco)
        self.assertEqual(e.telefone, "(18) 3000-0000")
        self.assertEqual(e.email, "contato@exemplo.test")

    def test_cnpj_invalido_avisa(self):
        with self.assertRaises(ValueError):
            m.buscar_escritorio("123")


class QuebraDeLinha(unittest.TestCase):
    def test_nome_curto_fica_em_uma_linha(self):
        self.assertEqual(m.quebrar_nome("Exemplo Contábil"), ["Exemplo Contábil"])

    def test_linhas_equilibradas_sem_perder_palavras(self):
        nome = "ESCRITORIO COMERCIAL DE CONTABILIDADE LTDA"
        linhas = m.quebrar_nome(nome)
        self.assertEqual(" ".join(linhas), nome)
        tamanhos = [len(x) for x in linhas]
        self.assertLessEqual(max(tamanhos), 24)
        self.assertLessEqual(max(tamanhos) - min(tamanhos), 8, linhas)

    def test_linha_nao_termina_em_conectivo(self):
        for linha in m.quebrar_nome("ASSOCIACAO COMERCIAL E INDUSTRIAL DE EXEMPLO")[:-1]:
            self.assertNotIn(linha.split()[-1], ("E", "DE", "&"))

    def test_marca_reta_e_centralizada(self):
        h = m.aplicar_no_html("<body></body>", ESCRITORIO)
        central = h.split(".marca-dagua{")[1].split("</style>")[0]
        self.assertNotIn("rotate", central)
        self.assertIn("justify-content:center", central)


@precisa_planilha
class NoPdf(unittest.TestCase):
    def html(self, escritorio, tecnico=False):
        res = auditar(nota("140101"), cnpj("4520001"))
        return a.render_html(res, TABELA, include_audit_table=tecnico, escritorio=escritorio)

    def test_cliente_e_tecnico_levam_marca_e_assinatura(self):
        for tecnico in (False, True):
            h = self.html(ESCRITORIO, tecnico)
            self.assertIn('class="marca-dagua"', h)
            self.assertIn("Exemplo Contábil", h)
            self.assertIn("11.222.333/0001-81", h)
            self.assertIn("Documento gerado e análise técnica realizada por:", h)
            self.assertIn("Maria &lt;Teste&gt;", h)

    def test_assinatura_fica_na_lateral_esquerda_em_times(self):
        h = self.html(ESCRITORIO)
        self.assertEqual(h.count("realizada por:"), 1)
        css = h.split(".assinatura-lateral{")[1].split("</style>")[0]
        for regra in ("position:fixed", "left:0", "Times New Roman", "vertical-rl"):
            self.assertIn(regra, css)
        self.assertIn("padding-left", h)

    def test_marca_desligada_mantem_so_a_assinatura(self):
        e = m.Escritorio(**{**ESCRITORIO.__dict__, "marca_ativa": False})
        h = self.html(e)
        self.assertNotIn('class="marca-dagua"', h)
        self.assertIn("realizada por:", h)

    def test_sem_configuracao_nada_muda(self):
        h = self.html(m.Escritorio())
        self.assertNotIn("marca-dagua", h)
        self.assertNotIn("realizada por", h)

    def test_gerador_reserva_tambem_funciona_com_marca(self):
        res = auditar(nota("140101"), cnpj("4520001"))
        with tempfile.TemporaryDirectory() as d, mock.patch.object(m, "carregar", return_value=ESCRITORIO):
            saida = Path(d) / "r.pdf"
            a._export_pdf_reportlab(saida, res=res, tabela=TABELA)
            self.assertGreater(saida.stat().st_size, 1000)


if __name__ == "__main__":
    unittest.main()
