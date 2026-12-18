"""Ajudantes compartilhados pelos testes.

A planilha oficial não vem no repositório. Sem ela, os testes que dependem dela são pulados
(informe o caminho em AUDITOR_PLANILHA ou coloque o arquivo em REF.T/).
"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import auditor_nfse as a  # noqa: E402

try:
    TABELA = a.ReformaTabela()
except (FileNotFoundError, a.PlanilhaInvalida):
    TABELA = None

precisa_planilha = unittest.skipIf(TABELA is None, "planilha de referência ausente (veja docs/06-para-desenvolvedores.md)")


def cnpj(principal, *secundarios):
    return a.CnpjInfo(
        cnpj="00000000000000",
        cnae_principal=a.CnaeInfo(principal, f"CNAE {principal}", True),
        cnaes_secundarios=[a.CnaeInfo(c, f"CNAE {c}") for c in secundarios],
        fonte="teste",
    )


def nota(ctrib="", nbs="", **kw):
    return a.NFSeData(origem="XML", ctrib_nac=ctrib, cnbs=nbs, v_serv=100.0, **kw)


def auditar(n, info=None, **kw):
    return a.audit_nfse(n, TABELA, cnpj_info=info, **kw)


def guia(res):
    return {q: r for _t, _h, pares in a.build_guide_sections(res, TABELA) for q, r in pares}
