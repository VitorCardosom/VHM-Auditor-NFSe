"""Planilha de referência: formato exigido, mensagens claras e mapa de CNAE editável pelo usuário.

Não depende da planilha oficial: monta planilhas mínimas em pasta temporária.
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl  # noqa: E402

import auditor_nfse as a  # noqa: E402

CABECALHOS = {
    "CST IBS-CBS": ["CST", "Descrição", "Vale a partir de", "Qtd. de cClassTrib"],
    "cClassTrib IBS-CBS": [
        "CST", "Situação", "cClassTrib", "Descrição", "Tipo de alíquota", "% redução CBS", "% redução IBS",
        "Comprador toma crédito?", "Crédito presumido p/ comprador?", "Classifica por", "Anexo LC 214",
        "Notas fiscais em que se usa", "Base legal", "Texto da lei", "Vale a partir de", "Vale até",
        "Atualizada em", "Simples: tipo de receita (tpRBSN, a partir de 2027)",
    ],
    "Serviços (LC 116)": [
        "Item LC 116", "Serviço (LC 116)", "NBS", "Descrição NBS", "cIndOp", "Local de incidência", "CST",
        "cClassTrib", "Descrição cClassTrib", "Prestação onerosa?", "Comprador no exterior?", "Vale a partir de",
        "Confira",
    ],
}
LINHAS = {
    "CST IBS-CBS": ["000", "Tributação integral", "01/01/2026", 1],
    "cClassTrib IBS-CBS": ["000", "Tributação integral", "000001", "Regra geral", "Padrão", 0, 0, "Sim", "Não",
                           "NBS", None, "NFS-e", "LC 214/2025", "Regra Geral", "01/01/2026", None, None, "1 – Receita bruta"],
    "Serviços (LC 116)": ["17.02", "Apoio administrativo", "118064000", "Serviços combinados", "100301",
                          "Endereço do Tomador", "000", "000001", "Tributação integral", "Sim", "Não", "07/12/2026", None],
}


def criar(pasta: str, nome: str = "tabela.xlsx", omitir: str = "") -> Path:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for aba, cab in CABECALHOS.items():
        if aba == omitir:
            continue
        ws = wb.create_sheet(aba)
        cab = list(cab)
        ws.append(cab)
        ws.append(LINHAS[aba])
    caminho = Path(pasta) / nome
    wb.save(caminho)
    return caminho


class Validacao(unittest.TestCase):
    def test_planilha_no_formato_carrega(self):
        with tempfile.TemporaryDirectory() as d:
            t = a.ReformaTabela(criar(d))
        self.assertEqual(len(t.servicos), 1)
        self.assertEqual(t.servicos[0].nbs, "118064000")
        self.assertIn("000001", t.cclasstrib_map)

    def test_aba_ausente_diz_qual(self):
        with tempfile.TemporaryDirectory() as d:
            with self.assertRaises(a.PlanilhaInvalida) as e:
                a.validar_planilha(criar(d, omitir="Serviços (LC 116)"))
        self.assertIn("Serviços (LC 116)", str(e.exception))
        self.assertIn("aba", str(e.exception))

    def test_cabecalho_trocado_diz_coluna_e_nome(self):
        with tempfile.TemporaryDirectory() as d:
            caminho = criar(d)
            wb = openpyxl.load_workbook(caminho)
            wb["Serviços (LC 116)"]["C1"] = "Codigo qualquer"
            wb.save(caminho)
            with self.assertRaises(a.PlanilhaInvalida) as e:
                a.validar_planilha(caminho)
        msg = str(e.exception)
        self.assertIn("coluna C", msg)
        self.assertIn("NBS", msg)
        self.assertIn("Codigo qualquer", msg)

    def test_aba_sem_dados_e_recusada(self):
        with tempfile.TemporaryDirectory() as d:
            caminho = criar(d)
            wb = openpyxl.load_workbook(caminho)
            wb["Serviços (LC 116)"].delete_rows(2)
            wb.save(caminho)
            with self.assertRaises(a.PlanilhaInvalida) as e:
                a.validar_planilha(caminho)
        self.assertIn("sem dados", str(e.exception))

    def test_arquivo_que_nao_e_excel(self):
        with tempfile.TemporaryDirectory() as d:
            ruim = Path(d) / "x.xlsx"
            ruim.write_text("não sou excel", encoding="utf-8")
            with self.assertRaises(a.PlanilhaInvalida) as e:
                a.validar_planilha(ruim)
        self.assertIn("não parece uma planilha", str(e.exception))

    def test_arquivo_inexistente(self):
        with self.assertRaises(FileNotFoundError):
            a.validar_planilha(Path("nao_existe.xlsx"))

    def test_variavel_de_ambiente_indica_a_planilha(self):
        with tempfile.TemporaryDirectory() as d:
            caminho = criar(d)
            with mock.patch.dict(os.environ, {"AUDITOR_PLANILHA": str(caminho)}):
                self.assertEqual(a.resolve_default_excel(), caminho)


class MapaDoUsuario(unittest.TestCase):
    def test_arquivo_do_usuario_vale_mais_que_o_embutido(self):
        with tempfile.TemporaryDirectory() as d, mock.patch.dict(os.environ, {"LOCALAPPDATA": d}):
            usuario = a.caminho_mapa_usuario()
            usuario.parent.mkdir(parents=True)
            usuario.write_text(
                "cnae;atividade;item_lc116;nbs;cclasstrib;revisar;observacao\n"
                "1234567;Teste;17.02;118064000;000001;;\n", encoding="utf-8")
            self.assertEqual(a.resolve_cnae_map_path(), usuario)
            self.assertEqual(list(a.load_cnae_map()), ["1234567"])

    def test_editar_o_arquivo_vale_sem_reiniciar(self):
        with tempfile.TemporaryDirectory() as d, mock.patch.dict(os.environ, {"LOCALAPPDATA": d}):
            usuario = a.preparar_mapa_do_usuario()
            antes = len(a.load_cnae_map())
            with open(usuario, "a", encoding="utf-8") as f:
                f.write("7654321;Novo;17.02;118064000;000001;;\n")
            os.utime(usuario, (usuario.stat().st_atime, usuario.stat().st_mtime + 5))
            self.assertEqual(len(a.load_cnae_map()), antes + 1)
        a.load_cnae_map()  # volta ao mapa padrão para os demais testes


if __name__ == "__main__":
    unittest.main()
