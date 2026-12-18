"""Tabela gerada dos dados da Receita: a que vem no programa e o gerador (sem internet)."""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl  # noqa: E402

import auditor_nfse as a  # noqa: E402
import tabela_receita as tr  # noqa: E402

EMBUTIDA = Path(__file__).resolve().parents[1] / "REF.T" / a.PLANILHA_RECEITA

# Base mínima com as mesmas tabelas e colunas que o gerador lê, no layout Flyway da Receita.
B0001 = """
PRAGMA foreign_keys = OFF;
CREATE TABLE TRIBUTO (TBTO_ID INTEGER PRIMARY KEY);
CREATE TABLE SITUACAO_TRIBUTARIA (SITR_ID INTEGER PRIMARY KEY, SITR_CD, SITR_DESCRICAO, SITR_INICIO_VIGENCIA, SITR_FIM_VIGENCIA);
CREATE TABLE TRIBUTO_SITUACAO_TRIBUTARIA (TRST_ID INTEGER PRIMARY KEY, TRST_SITR_ID, TRST_TBTO_ID, TRST_FIM_VIGENCIA);
CREATE TABLE CLASSIFICACAO_TRIBUTARIA (CLTR_ID INTEGER PRIMARY KEY, CLTR_CD, CLTR_DESCRICAO,
  CLTR_SITR_ID REFERENCES SITUACAO_TRIBUTARIA(SITR_ID), CLTR_TIPO_ALIQUOTA,
  CLTR_IN_APROPRIACAO_CREDITOS_ADQUIRENTES_CBS, CLTR_IN_CREDITO_PRESUMIDO_ADQUIRENTE, CLTR_NOMENCLATURA, CLTR_ANEXO,
  CLTR_INICIO_VIGENCIA, CLTR_FIM_VIGENCIA, CLTR_DATA_ATUALIZACAO, CLTR_TPRBSN);
CREATE TABLE PERCENTUAL_REDUCAO (PERE_ID INTEGER PRIMARY KEY, PERE_CLTR_ID, PERE_TBTO_ID, PERE_VALOR, PERE_INICIO_VIGENCIA, PERE_FIM_VIGENCIA);
CREATE TABLE TIPO_DFE (TPDF_ID INTEGER PRIMARY KEY, TPDF_SIGLA);
CREATE TABLE TIPO_DFE_CLASSIFICACAO (TDCL_ID INTEGER PRIMARY KEY, TDCL_CLTR_ID, TDCL_TPDF_ID, TDCL_INICIO_VIGENCIA, TDCL_FIM_VIGENCIA);
CREATE TABLE FUNDAMENTACAO_LEGAL (FDLG_ID INTEGER PRIMARY KEY, FDLG_TEXTO, FDLG_TEXTO_CURTO);
CREATE TABLE FUNDAMENTACAO_CLASSIFICACAO (FDCL_ID INTEGER PRIMARY KEY, FDCL_CLTR_ID, FDCL_FDLG_ID, FDCL_INICIO_VIGENCIA, FDCL_FIM_VIGENCIA);
CREATE TABLE TIPO_RECEITA_BRUTA_SIMPLES_NACIONAL (TRBS_ID INTEGER PRIMARY KEY, TRBS_CD, TRBS_DESCRICAO, TRBS_INICIO_VIGENCIA);
CREATE TABLE LISTA_SERVICOS_LC_116 (LSLC_CD PRIMARY KEY, LSLC_DESCRICAO);
CREATE TABLE NBS (NBS_CD PRIMARY KEY, NBS_DESCRICAO);
CREATE TABLE INDICADOR_OPERACAO_IBS_CBS (IOIC_ID INTEGER PRIMARY KEY, IOIC_CD, IOIC_LOCAL_INCIDENCIA);
CREATE TABLE CLASSIF_NBS_INDOP_LC (CNIL_ID INTEGER PRIMARY KEY, CNIL_LSLC_CD, CNIL_NBS_CD, CNIL_IOIC_ID,
  CNIL_CLTR_ID REFERENCES CLASSIFICACAO_TRIBUTARIA(CLTR_ID), CNIL_INICIO_VIGENCIA, CNIL_FIM_VIGENCIA,
  CNIL_IN_PS_ONEROSA, CNIL_IN_ADQ_EXTERIOR);
INSERT INTO TRIBUTO VALUES (1),(2),(3),(4);
INSERT INTO SITUACAO_TRIBUTARIA VALUES (1,'000','Tributação integral','2026-01-01',NULL),(2,'200','Alíquota reduzida','2026-01-01',NULL);
INSERT INTO TRIBUTO_SITUACAO_TRIBUTARIA VALUES (1,1,2,NULL),(2,1,3,NULL),(3,2,2,NULL),(4,2,3,NULL);
INSERT INTO TIPO_DFE VALUES (1,'NFS-e');
INSERT INTO FUNDAMENTACAO_LEGAL VALUES (1,'Art. 1.\\nTexto','LC 214/2025');
INSERT INTO TIPO_RECEITA_BRUTA_SIMPLES_NACIONAL VALUES (1,'1','Receita bruta - interna','2027-01-01');
INSERT INTO LISTA_SERVICOS_LC_116 VALUES ('17.02','Apoio administrativo');
INSERT INTO NBS VALUES ('118064000','Serviços combinados de escritório');
INSERT INTO INDICADOR_OPERACAO_IBS_CBS VALUES (1,'100301','Endereço do Tomador/Adquirente');
PRAGMA foreign_keys = ON;
"""
# Como na Receita: a linha de serviço é inserida antes da classificação que ela referencia,
# por isso a migração adia a checagem de chave estrangeira (só funciona dentro de uma transação).
V0002 = """
PRAGMA defer_foreign_keys = ON;
INSERT INTO CLASSIF_NBS_INDOP_LC VALUES (1,'17.02','118064000',1,1,'2026-01-01','2026-06-30',1,0);
INSERT INTO CLASSIF_NBS_INDOP_LC VALUES (2,'17.02','118064000',1,2,'2026-07-01',NULL,1,0);
INSERT INTO CLASSIFICACAO_TRIBUTARIA VALUES (1,'000001','Integral',1,'Padrão',1,0,'NBS',NULL,'2026-01-01',NULL,'2026-10-01','1');
INSERT INTO CLASSIFICACAO_TRIBUTARIA VALUES (2,'200052','Profissões',2,'Uniforme setorial',1,0,'NBS',NULL,'2026-01-01',NULL,'2026-10-01','1');
INSERT INTO CLASSIFICACAO_TRIBUTARIA VALUES (3,'220001','Vencida',2,'Fixa',0,0,'NBS',NULL,'2026-01-01','2026-01-01',NULL,'1');
INSERT INTO PERCENTUAL_REDUCAO VALUES (1,2,2,30.0,'2026-01-01',NULL),(2,2,3,30.0,'2026-01-01',NULL);
INSERT INTO TIPO_DFE_CLASSIFICACAO VALUES (1,1,1,'2026-01-01',NULL),(2,2,1,'2026-01-01',NULL);
INSERT INTO FUNDAMENTACAO_CLASSIFICACAO VALUES (1,1,1,'2026-01-01',NULL),(2,2,1,'2026-01-01',NULL);
"""


def base_falsa(pasta: Path) -> Path:
    sql = pasta / "flyway" / "sql"
    (sql / "criacao").mkdir(parents=True)
    (sql / "manutencao").mkdir()
    (sql / "criacao" / "beforeMigrate.sql").write_text("PRAGMA foreign_keys = ON;", encoding="utf-8")
    (sql / "criacao" / "B0001__base.sql").write_text(B0001, encoding="utf-8")
    (sql / "criacao" / "afterMigrate.sql").write_text("PRAGMA optimize;", encoding="utf-8")
    (sql / "manutencao" / "V0002__carga.sql").write_text(V0002, encoding="utf-8")
    return pasta


class TabelaEmbutida(unittest.TestCase):
    def test_e_a_planilha_padrao(self):
        with mock.patch.dict(os.environ, {"AUDITOR_PLANILHA": ""}):
            self.assertEqual(a.resolve_default_excel(), EMBUTIDA)

    def test_esta_no_formato_e_tem_os_numeros_da_receita(self):
        a.validar_planilha(EMBUTIDA)
        t = a.ReformaTabela(EMBUTIDA)
        self.assertGreaterEqual(len(t.servicos), 1500)
        self.assertGreaterEqual(len(t.cclasstrib_map), 150)
        self.assertAlmostEqual(t.cclasstrib_map["200052"].red_cbs, 0.3)

    def test_traz_procedencia_e_licenca_mit(self):
        wb = openpyxl.load_workbook(EMBUTIDA, read_only=True)
        texto = " ".join(str(r[0]) for r in wb["Leia-me"].iter_rows(values_only=True) if r and r[0])
        wb.close()
        for trecho in ("ReceitaFederal/calculadora-rtc-regime-regular", "Commit:", "MIT License", "Receita Federal do Brasil"):
            self.assertIn(trecho, texto)
        self.assertIn("Dados da Receita Federal", tr.origem(EMBUTIDA))


class Gerador(unittest.TestCase):
    def test_monta_e_grava_so_o_vigente(self):
        with tempfile.TemporaryDirectory() as d:
            saida = Path(d) / "t.xlsx"
            r = tr.gerar(saida, commit="teste", data_ref="2026-12-18", sql_local=base_falsa(Path(d)))
            self.assertEqual((r["servicos"], r["classificacoes"], r["cst"]), (1, 2, 2))
            t = a.ReformaTabela(saida)
            self.assertEqual([(s.item_lc116, s.nbs, s.cst, s.cclasstrib, s.cindop) for s in t.servicos],
                             [("17.02", "118064000", "200", "200052", "100301")])
            self.assertNotIn("220001", t.cclasstrib_map)          # vencida
            self.assertAlmostEqual(t.cclasstrib_map["200052"].red_ibs, 0.3)
            self.assertEqual(t.cclasstrib_map["000001"].tp_rbsn, "1 – Receita bruta - interna")

    def test_vigencia_anterior_e_respeitada(self):
        with tempfile.TemporaryDirectory() as d:
            saida = Path(d) / "t.xlsx"
            tr.gerar(saida, data_ref="2026-03-01", sql_local=base_falsa(Path(d)))
            self.assertEqual(a.ReformaTabela(saida).servicos[0].cclasstrib, "000001")

    def test_quebra_de_linha_da_lei_e_restaurada(self):
        with tempfile.TemporaryDirectory() as d:
            saida = Path(d) / "t.xlsx"
            tr.gerar(saida, data_ref="2026-12-18", sql_local=base_falsa(Path(d)))
            wb = openpyxl.load_workbook(saida, read_only=True)
            texto = list(wb["cClassTrib IBS-CBS"].iter_rows(values_only=True))[1][13]
            wb.close()
        self.assertEqual(texto, "Art. 1.\nTexto")


if __name__ == "__main__":
    unittest.main()
