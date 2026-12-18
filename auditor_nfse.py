"""
Auditor de NFS-e (Padrão Nacional) contra as tabelas da Reforma Tributária (REF.T).

Funcionalidades:
1. Lê um XML de NFS-e (ou pasta de XMLs) e cruza cTribNac, cNBS, CST, cClassTrib,
   cIndOp e valores de IBS/CBS com a planilha oficial em REF.T.
2. Informa de forma clara se o XML já está no padrão IDEAL ou exatamente quais
   campos precisam de ajuste e quais são as opções recomendadas.
3. Gera um PDF profissional pronto para envio ao cliente no formato de
   "Guia de Preenchimento Obrigatório a partir de 01/01/2027 - Simples Nacional",
   contendo também o diagnóstico comparativo quando auditado a partir de um XML.

Uso:
    python auditor_nfse.py exemplos/nota_exemplo.xml
    python auditor_nfse.py exemplos/nota_exemplo.xml --saida-pdf meu_guia.pdf
    python auditor_nfse.py pasta_xmls/
    python auditor_nfse.py --lc116 17.19.01 --nbs 113022100 --empresa "Minha Empresa LTDA" --municipio "Cidade Exemplo" --aliquota-sn 6.00
"""

from __future__ import annotations

import argparse
import csv
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unicodedata
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from collections import Counter
from decimal import ROUND_HALF_UP, Decimal
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import openpyxl

import marca

BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", BASE_DIR))


def resolve_default_excel() -> Path:
    """Planilha padrão: variável AUDITOR_PLANILHA, pasta REF.T ao lado do programa ou a embutida no executável."""
    indicada = os.environ.get("AUDITOR_PLANILHA", "").strip()
    if indicada:
        return Path(indicada)
    bundled_excel = RESOURCE_DIR / "REF.T" / "Tabela-cClassTrib-CST-IBS-CBS-Servicos.xlsx"
    local_excel = BASE_DIR / "REF.T" / "Tabela-cClassTrib-CST-IBS-CBS-Servicos.xlsx"
    if getattr(sys, "frozen", False):
        if bundled_excel.exists():
            return bundled_excel
        if local_excel.exists():
            return local_excel
        return bundled_excel
    if local_excel.exists():
        return local_excel
    if bundled_excel.exists():
        return bundled_excel
    return local_excel


def resolve_output_dir() -> Path:
    """Retorna a pasta de saída padrão dos PDFs, garantindo permissão de escrita."""
    preferred = BASE_DIR / "Relatorios_PDF"
    try:
        preferred.mkdir(parents=True, exist_ok=True)
        probe = preferred / ".write_test.tmp"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return preferred
    except OSError:
        fallback = Path.home() / "Documents" / "Auditor_NFSe_Relatorios"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


DEFAULT_EXCEL = resolve_default_excel()
DEFAULT_OUTPUT_DIR = resolve_output_dir()

EDGE_PATHS = [
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe"),
]

TRIB_ISSQN_MAP = {
    "1": "Operação Tributável",
    "2": "Imunidade",
    "3": "Exportação de serviço",
    "4": "Não Incidência",
}

TP_RET_ISSQN_MAP = {
    "1": "Não Retido",
    "2": "Retido pelo Tomador",
    "3": "Retido pelo Intermediário",
}

OP_SIMP_NAC_MAP = {
    "1": "Não Optante",
    "2": "Optante - Microempreendedor Individual (MEI)",
    "3": "Optante - Microempresa ou Empresa de Pequeno Porte (ME/EPP)",
    "4": "Optante - Regime Normal com opção pendente",
}

REG_AP_TRIB_SN_MAP = {
    "1": "Regime de apuração dos tributos federais e municipal pelo Simples Nacional",
    "2": "Regime de apuração dos tributos federais pelo SN e ISSQN pela NFS-e",
    "3": "Regime de apuração dos tributos federais e municipal pela NFS-e",
}

REG_ESP_TRIB_MAP = {
    "0": "Nenhum",
    "1": "Ato Cooperado (Cooperativa)",
    "2": "Estimativa",
    "3": "Microempresa Municipal",
    "4": "Notário ou Registrador",
    "5": "Profissional Autônomo",
    "6": "Sociedade de Profissionais",
}

PIS_COFINS_CST_MAP = {
    "00": "Nenhum",
    "01": "Operação Tributável com Alíquota Básica",
    "07": "Operação Isenta da Contribuição",
    "08": "Operação sem Incidência da Contribuição",
    "09": "Operação com Suspensão da Contribuição",
}


def only_digits(val: str | None) -> str:
    return re.sub(r"\D", "", val or "")


def format_nbs(nbs: str | None) -> str:
    d = only_digits(nbs)
    if len(d) == 9:
        return f"{d[0]}.{d[1:5]}.{d[5:7]}.{d[7:9]}"
    return (nbs or "").strip()


def format_ctribnac_display(code: str | None) -> str:
    d = only_digits(code)
    if len(d) == 6:
        return f"{d[0:2]}.{d[2:4]}.{d[4:6]}"
    if len(d) == 4:
        return f"{d[0:2]}.{d[2:4]}"
    return (code or "").strip()


def ctribnac_to_lc116_key(code: str | None) -> str:
    """Converte 170601 -> 17.06, 070202 -> 7.02 e 990401 -> 99.04.01 conforme tabela Serviços (LC 116)."""
    raw = (code or "").strip()
    if not raw:
        return ""
    if "." in raw:
        parts = [only_digits(p) for p in raw.split(".") if only_digits(p)]
        if len(parts) >= 2:
            head = str(int(parts[0]))
            sub = parts[1].zfill(2)
            if head == "99" and len(parts) >= 3:
                return f"99.{sub}.{parts[2].zfill(2)}"
            return f"{head}.{sub}"
    d = only_digits(raw)
    if not d:
        return ""
    if len(d) == 3:
        return f"{d[0]}.{d[1:3]}"
    if d.startswith("99") and len(d) == 6:
        return f"99.{d[2:4]}.{d[4:6]}"
    if len(d) >= 4:
        return f"{int(d[0:2])}.{d[2:4]}"
    return raw


def format_cnpj_cpf(doc: str | None) -> str:
    d = only_digits(doc)
    if len(d) == 14:
        return f"{d[0:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:14]}"
    if len(d) == 11:
        return f"{d[0:3]}.{d[3:6]}.{d[6:9]}-{d[9:11]}"
    return (doc or "-").strip()


def format_brl(value: float | None) -> str:
    if value is None:
        return "-"
    s = f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


@dataclass
class ServicoRule:
    item_lc116: str
    desc_lc116: str
    nbs: str
    desc_nbs: str
    cindop: str
    local_incidencia: str
    cst: str
    cclasstrib: str
    desc_cclasstrib: str
    onerosa: str
    exterior: str
    vigencia: str
    confira: str | None


@dataclass
class CClassRule:
    cst: str
    situacao: str
    cclasstrib: str
    descricao: str
    tipo_aliquota: str
    red_cbs: float
    red_ibs: float
    toma_credito: str
    base_legal: str
    tp_rbsn: str


class PlanilhaInvalida(Exception):
    """A planilha existe, mas não tem o formato que o programa espera (a mensagem diz o que corrigir)."""


# aba -> {número da coluna: início do cabeçalho esperado}. É exatamente o que o programa lê.
ESTRUTURA_PLANILHA: dict[str, dict[int, str]] = {
    "CST IBS-CBS": {1: "CST", 2: "Descrição"},
    "cClassTrib IBS-CBS": {
        1: "CST", 2: "Situação", 3: "cClassTrib", 4: "Descrição", 5: "Tipo de alíquota", 6: "% redução CBS",
        7: "% redução IBS", 8: "Comprador toma crédito", 13: "Base legal", 18: "Simples",
    },
    "Serviços (LC 116)": {
        1: "Item LC 116", 2: "Serviço", 3: "NBS", 4: "Descrição NBS", 5: "cIndOp", 6: "Local de incidência",
        7: "CST", 8: "cClassTrib", 9: "Descrição cClassTrib", 10: "Prestação onerosa", 11: "Comprador no exterior",
        12: "Vale a partir de", 13: "Confira",
    },
}


def _coluna_letra(n: int) -> str:
    letras = ""
    while n:
        n, resto = divmod(n - 1, 26)
        letras = chr(65 + resto) + letras
    return letras


def _sem_acento(texto: object) -> str:
    base = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", base).strip().lower()


def validar_planilha(excel_path: Path) -> None:
    """Confere abas, cabeçalhos e se há dados. Levanta PlanilhaInvalida com a correção em português."""
    excel_path = Path(excel_path)
    if not excel_path.exists():
        raise FileNotFoundError(f"Planilha de referência não encontrada: {excel_path}")
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    except Exception as exc:  # noqa: BLE001
        raise PlanilhaInvalida(
            f"O arquivo '{excel_path.name}' não parece uma planilha do Excel (.xlsx) válida. "
            "Se estiver aberto no Excel, feche-o e tente de novo."
        ) from exc
    try:
        problemas: list[str] = []
        for aba, colunas in ESTRUTURA_PLANILHA.items():
            if aba not in wb.sheetnames:
                problemas.append(f"Falta a aba '{aba}'. Abas encontradas: {', '.join(wb.sheetnames)}.")
                continue
            linhas = list(wb[aba].iter_rows(values_only=True, max_row=2))
            cabecalho = linhas[0] if linhas else ()
            for numero, esperado in colunas.items():
                achado = cabecalho[numero - 1] if len(cabecalho) >= numero else None
                if not _sem_acento(achado).startswith(_sem_acento(esperado)):
                    problemas.append(
                        f"Na aba '{aba}', a coluna {_coluna_letra(numero)} deveria se chamar '{esperado}' "
                        f"(está '{achado if achado else 'vazia'}')."
                    )
            if len(linhas) < 2 or not linhas[1] or not linhas[1][0]:
                problemas.append(f"A aba '{aba}' está sem dados abaixo do cabeçalho.")
        if problemas:
            raise PlanilhaInvalida(
                "A planilha não está no formato esperado:\n- " + "\n- ".join(problemas[:8])
                + "\nVeja docs/03-trocar-planilha.md para conferir o formato."
            )
    finally:
        wb.close()


class ReformaTabela:
    """Carrega as tabelas oficiais da planilha REF.T em memória."""

    def __init__(self, excel_path: Path = DEFAULT_EXCEL) -> None:
        validar_planilha(excel_path)
        self.excel_path = excel_path
        self.cst_desc: dict[str, str] = {}
        self.cclasstrib_map: dict[str, CClassRule] = {}
        self.servicos: list[ServicoRule] = []
        self._load()

    def _load(self) -> None:
        wb = openpyxl.load_workbook(self.excel_path, data_only=True, read_only=True)

        ws_cst = wb["CST IBS-CBS"]
        for i, row in enumerate(ws_cst.iter_rows(values_only=True), 1):
            if i == 1 or not row or not row[0]:
                continue
            self.cst_desc[str(row[0]).strip().zfill(3)] = str(row[1] or "").strip()

        ws_cc = wb["cClassTrib IBS-CBS"]
        for i, row in enumerate(ws_cc.iter_rows(values_only=True), 1):
            if i == 1 or not row or not row[2]:
                continue
            cst = str(row[0] or "").strip().zfill(3)
            cc = str(row[2] or "").strip().zfill(6)
            self.cclasstrib_map[cc] = CClassRule(
                cst=cst,
                situacao=str(row[1] or "").strip(),
                cclasstrib=cc,
                descricao=str(row[3] or "").strip(),
                tipo_aliquota=str(row[4] or "").strip(),
                red_cbs=float(row[5] or 0.0),
                red_ibs=float(row[6] or 0.0),
                toma_credito=str(row[7] or "").strip(),
                base_legal=str(row[12] or "").strip(),
                tp_rbsn=str(row[17] or "").strip(),
            )

        ws_srv = wb["Serviços (LC 116)"]
        seen: set[tuple[str, str, str, str, str]] = set()
        for i, row in enumerate(ws_srv.iter_rows(values_only=True), 1):
            if i == 1 or not row or not row[0]:
                continue
            item = str(row[0]).strip()
            nbs = only_digits(str(row[2] or ""))
            cindop = str(row[4] or "").strip().zfill(6) if row[4] is not None else ""
            cst = str(row[6] or "").strip().zfill(3) if row[6] is not None else ""
            cc = str(row[7] or "").strip().zfill(6) if row[7] is not None else ""
            key = (item, nbs, cindop, cst, cc)
            if key in seen:
                continue
            seen.add(key)
            self.servicos.append(
                ServicoRule(
                    item_lc116=item,
                    desc_lc116=str(row[1] or "").strip(),
                    nbs=nbs,
                    desc_nbs=str(row[3] or "").strip(),
                    cindop=cindop,
                    local_incidencia=str(row[5] or "").strip(),
                    cst=cst,
                    cclasstrib=cc,
                    desc_cclasstrib=str(row[8] or "").strip(),
                    onerosa=str(row[9] or "").strip(),
                    exterior=str(row[10] or "").strip(),
                    vigencia=str(row[11] or "").strip(),
                    confira=str(row[12]).strip() if row[12] else None,
                )
            )
        wb.close()

    def find_by_item(self, lc116_key: str) -> list[ServicoRule]:
        return [s for s in self.servicos if s.item_lc116 == lc116_key]

    def find_by_nbs(self, nbs_digits: str) -> list[ServicoRule]:
        return [s for s in self.servicos if s.nbs == nbs_digits]

    def find_by_pair(self, lc116_key: str, nbs_digits: str) -> list[ServicoRule]:
        return [s for s in self.servicos if s.item_lc116 == lc116_key and s.nbs == nbs_digits]

    def search_servicos(self, query: str, limit: int = 80) -> list[ServicoRule]:
        """Busca por item LC 116, NBS ou palavras na descrição."""
        q = (query or "").strip().lower()
        q_digits = only_digits(q)
        if not q:
            return self.servicos[:limit]
        results: list[ServicoRule] = []
        for s in self.servicos:
            if (
                q in s.item_lc116.lower()
                or q in s.desc_lc116.lower()
                or q in s.desc_nbs.lower()
                or (q_digits and (q_digits in s.nbs or q_digits in only_digits(s.item_lc116)))
            ):
                results.append(s)
                if len(results) >= limit:
                    break
        return results


@dataclass
class NFSeData:
    origem: str  # "XML" ou "MANUAL"
    arquivo: str = ""
    numero_nfse: str = "-"
    data_emissao: str = "-"
    competencia: str = "-"
    emit_nome: str = "-"
    emit_cnpj: str = "-"
    emit_mun: str = "-"
    emit_uf: str = "-"
    op_simp_nac: str = "3"
    reg_ap_trib_sn: str = "1"
    reg_esp_trib: str = "0"
    toma_nome: str = "-"
    toma_doc: str = "-"
    toma_mun: str = "-"
    loc_prestacao_cod: str = "-"
    loc_prestacao_nome: str = "-"
    ctrib_nac: str = ""
    desc_trib_nac: str = ""
    cnbs: str = ""
    desc_nbs: str = ""
    desc_serv: str = ""
    v_serv: float = 0.0
    trib_issqn: str = "1"
    tp_ret_issqn: str = "1"
    pis_cofins_cst: str = "00"
    p_tot_trib_sn: str = ""
    has_ibscbs: bool = False
    fin_nfse: str = "0"
    ind_final: str = "0"
    ind_dest: str = "0"
    cindop: str = ""
    cst_ibscbs: str = ""
    cclasstrib: str = ""
    c_localidade_incid: str = ""
    x_localidade_incid: str = ""
    v_bc: float | None = None
    p_ibs_uf: float | None = None
    p_ibs_mun: float | None = None
    p_cbs: float | None = None
    v_ibs_uf: float | None = None
    v_ibs_mun: float | None = None
    v_cbs: float | None = None
    ch_nfse: str = ""
    c_stat: str = ""
    ch_substda: str = ""
    invalid_reason: str = ""


VALID_NFSE_CSTATS = {"100", "101", "102"}
CANCELLATION_EVENT_TAGS = {"e101101", "e105102", "e105104", "e105105"}
CANCELLATION_EVENT_CODES = {"101101", "105102", "105104", "105105"}
INVALID_XML_STATUS_TEXTS = {"cancelada", "cancelado", "substituida", "substituído", "substituída", "inutilizada"}


def _local_tag(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1].lower()
    return tag.lower()


def _normalize_nfse_key(val: str | None) -> str:
    txt = (val or "").strip()
    if txt.upper().startswith("NFS"):
        txt = txt[3:]
    elif txt.upper().startswith("DPS"):
        txt = txt[3:]
    return txt.strip()


def _find_first_text_ci(root: ET.Element, target_local_tag: str) -> str:
    target = target_local_tag.lower()
    for elem in root.iter():
        if _local_tag(elem.tag) == target and elem.text and elem.text.strip():
            return elem.text.strip()
    return ""


@dataclass
class XmlClassification:
    kind: str  # "NFSE", "EVENT", "NON_NFSE"
    nfse: NFSeData | None = None
    cancelled_key: str = ""
    reason: str = ""


def _xt(node: ET.Element | None, path: str, ns: dict[str, str]) -> str:
    if node is None:
        return ""
    found = node.find(path, ns)
    if found is not None and found.text:
        return found.text.strip()
    return ""


def _xf(node: ET.Element | None, path: str, ns: dict[str, str]) -> float | None:
    txt = _xt(node, path, ns)
    if not txt:
        return None
    try:
        return float(txt)
    except ValueError:
        return None


def _parse_nfse_from_root(root: ET.Element, filename: str) -> NFSeData:
    ns_uri = ""
    if root.tag.startswith("{"):
        ns_uri = root.tag.split("}")[0][1:]
    ns = {"n": ns_uri} if ns_uri else {}
    p = "n:" if ns_uri else ""

    inf = root.find(f"{p}infNFSe", ns)
    if inf is None:
        inf = root
    dps = inf.find(f"{p}DPS/{p}infDPS", ns)
    if dps is None:
        dps = root.find(f".//{p}infDPS", ns)

    emit = inf.find(f"{p}emit", ns)
    prest = dps.find(f"{p}prest", ns) if dps is not None else None
    toma = dps.find(f"{p}toma", ns) if dps is not None else None
    cserv = dps.find(f"{p}serv/{p}cServ", ns) if dps is not None else None
    loc_prest = dps.find(f"{p}serv/{p}locPrest", ns) if dps is not None else None
    valores_dps = dps.find(f"{p}valores", ns) if dps is not None else None
    ibscbs_dps = dps.find(f"{p}IBSCBS", ns) if dps is not None else None
    ibscbs_inf = inf.find(f"{p}IBSCBS", ns)

    toma_doc = _xt(toma, f"{p}CNPJ", ns) or _xt(toma, f"{p}CPF", ns) or _xt(toma, f"{p}NIF", ns)
    cst_ibs = _xt(ibscbs_dps, f"{p}valores/{p}trib/{p}gIBSCBS/{p}CST", ns)
    cc_ibs = _xt(ibscbs_dps, f"{p}valores/{p}trib/{p}gIBSCBS/{p}cClassTrib", ns)
    cindop = _xt(ibscbs_dps, f"{p}cIndOp", ns)

    ch_nfse = _normalize_nfse_key(inf.attrib.get("Id", "")) or _normalize_nfse_key(_find_first_text_ci(root, "chnfse"))
    c_stat = _xt(inf, f"{p}cStat", ns) or _find_first_text_ci(root, "cstat")
    ch_substda = _normalize_nfse_key(
        _xt(dps, f"{p}subst/{p}chSubstda", ns) or _find_first_text_ci(root, "chsubstda")
    )

    invalid_reason = ""
    local_tags = {_local_tag(el.tag) for el in root.iter()}
    if c_stat and c_stat not in VALID_NFSE_CSTATS:
        invalid_reason = f"NFS-e não autorizada ou inválida (cStat={c_stat})"
    elif local_tags & {"nfsecancelamento", "cancelamento", "confirmacaocancelamento", "datahoracancelamento"}:
        invalid_reason = "NFS-e cancelada"
    elif local_tags & CANCELLATION_EVENT_TAGS:
        invalid_reason = "NFS-e com evento de cancelamento/substituição"
    else:
        for status_tag in ("situacao", "xstatus", "statusnfse"):
            st_val = _find_first_text_ci(root, status_tag).lower()
            if st_val in INVALID_XML_STATUS_TEXTS:
                invalid_reason = f"NFS-e marcada como {st_val}"
                break

    return NFSeData(
        origem="XML",
        arquivo=filename,
        numero_nfse=_xt(inf, f"{p}nNFSe", ns) or _xt(dps, f"{p}nDPS", ns) or "-",
        data_emissao=_xt(inf, f"{p}dhProc", ns)[:10] or _xt(dps, f"{p}dhEmi", ns)[:10] or "-",
        competencia=_xt(dps, f"{p}dCompet", ns) or "-",
        emit_nome=_xt(emit, f"{p}xNome", ns) or _xt(prest, f"{p}xNome", ns) or _xt(emit, f"{p}xFant", ns) or "-",
        emit_cnpj=_xt(emit, f"{p}CNPJ", ns) or _xt(emit, f"{p}CPF", ns) or _xt(prest, f"{p}CNPJ", ns) or _xt(prest, f"{p}CPF", ns) or "-",
        emit_mun=_xt(inf, f"{p}xLocEmi", ns) or "-",
        emit_uf=_xt(emit, f"{p}enderNac/{p}UF", ns) or "-",
        op_simp_nac=_xt(prest, f"{p}regTrib/{p}opSimpNac", ns) or "3",
        reg_ap_trib_sn=_xt(prest, f"{p}regTrib/{p}regApTribSN", ns) or "1",
        reg_esp_trib=_xt(prest, f"{p}regTrib/{p}regEspTrib", ns) or "0",
        toma_nome=_xt(toma, f"{p}xNome", ns) or "-",
        toma_doc=toma_doc or "-",
        toma_mun=_xt(toma, f"{p}end/{p}endNac/{p}cMun", ns) or "-",
        loc_prestacao_cod=_xt(loc_prest, f"{p}cLocPrestacao", ns) or "-",
        loc_prestacao_nome=_xt(inf, f"{p}xLocPrestacao", ns) or _xt(inf, f"{p}xLocEmi", ns) or "-",
        ctrib_nac=only_digits(_xt(cserv, f"{p}cTribNac", ns)),
        desc_trib_nac=_xt(inf, f"{p}xTribNac", ns),
        cnbs=only_digits(_xt(cserv, f"{p}cNBS", ns)),
        desc_nbs=_xt(inf, f"{p}xNBS", ns),
        desc_serv=_xt(cserv, f"{p}xDescServ", ns),
        v_serv=_xf(valores_dps, f"{p}vServPrest/{p}vServ", ns) or 0.0,
        trib_issqn=_xt(valores_dps, f"{p}trib/{p}tribMun/{p}tribISSQN", ns) or "1",
        tp_ret_issqn=_xt(valores_dps, f"{p}trib/{p}tribMun/{p}tpRetISSQN", ns) or "1",
        pis_cofins_cst=_xt(valores_dps, f"{p}trib/{p}tribFed/{p}piscofins/{p}CST", ns) or "00",
        p_tot_trib_sn=_xt(valores_dps, f"{p}trib/{p}totTrib/{p}pTotTribSN", ns),
        has_ibscbs=bool(ibscbs_dps is not None or ibscbs_inf is not None),
        fin_nfse=_xt(ibscbs_dps, f"{p}finNFSe", ns) or "0",
        ind_final=_xt(ibscbs_dps, f"{p}indFinal", ns) or "0",
        ind_dest=_xt(ibscbs_dps, f"{p}indDest", ns) or "0",
        cindop=cindop.zfill(6) if cindop else "",
        cst_ibscbs=cst_ibs.zfill(3) if cst_ibs else "",
        cclasstrib=cc_ibs.zfill(6) if cc_ibs else "",
        c_localidade_incid=_xt(ibscbs_inf, f"{p}cLocalidadeIncid", ns) or _xt(inf, f"{p}cLocIncid", ns),
        x_localidade_incid=_xt(ibscbs_inf, f"{p}xLocalidadeIncid", ns) or _xt(inf, f"{p}xLocIncid", ns),
        v_bc=_xf(ibscbs_inf, f"{p}valores/{p}vBC", ns),
        p_ibs_uf=_xf(ibscbs_inf, f"{p}valores/{p}uf/{p}pAliqEfetUF", ns) or _xf(ibscbs_inf, f"{p}valores/{p}uf/{p}pIBSUF", ns),
        p_ibs_mun=_xf(ibscbs_inf, f"{p}valores/{p}mun/{p}pAliqEfetMun", ns) or _xf(ibscbs_inf, f"{p}valores/{p}mun/{p}pIBSMun", ns),
        p_cbs=_xf(ibscbs_inf, f"{p}valores/{p}fed/{p}pAliqEfetCBS", ns) or _xf(ibscbs_inf, f"{p}valores/{p}fed/{p}pCBS", ns),
        v_ibs_uf=_xf(ibscbs_inf, f"{p}totCIBS/{p}gIBS/{p}gIBSUFTot/{p}vIBSUF", ns),
        v_ibs_mun=_xf(ibscbs_inf, f"{p}totCIBS/{p}gIBS/{p}gIBSMunTot/{p}vIBSMun", ns),
        v_cbs=_xf(ibscbs_inf, f"{p}totCIBS/{p}gCBS/{p}vCBS", ns),
        ch_nfse=ch_nfse,
        c_stat=c_stat,
        ch_substda=ch_substda,
        invalid_reason=invalid_reason,
    )


def parse_nfse_xml(xml_path: Path) -> NFSeData:
    tree = ET.parse(xml_path)
    return _parse_nfse_from_root(tree.getroot(), xml_path.name)


def classify_nfse_xml(xml_path: Path) -> XmlClassification:
    """Identifica se o XML é uma NFS-e válida, um XML de evento (cancelamento/substituição) ou outro documento."""
    tree = ET.parse(xml_path)
    root = tree.getroot()
    root_local = _local_tag(root.tag)
    tags = {_local_tag(el.tag) for el in root.iter()}

    is_event = root_local in {"evento", "proceventonfse", "pedregevento", "retpedregevento"} or (
        bool(tags & {"infevento", "pedregevento", "infpedreg"}) and not (tags & {"infnfse", "infdps"})
    )
    if is_event:
        ch_ref = _normalize_nfse_key(_find_first_text_ci(root, "chnfse"))
        tp_evento = only_digits(_find_first_text_ci(root, "tpevento"))
        desc_ev = (_find_first_text_ci(root, "xdesc") or _find_first_text_ci(root, "descevento")).lower()
        is_cancel = bool(tags & CANCELLATION_EVENT_TAGS) or tp_evento in CANCELLATION_EVENT_CODES or (
            "cancel" in desc_ev or "substitui" in desc_ev
        )
        reason = "Evento de cancelamento/substituição de NFS-e" if is_cancel else "XML de evento (não é nota emitida)"
        return XmlClassification(
            kind="EVENT",
            cancelled_key=ch_ref if is_cancel else "",
            reason=reason,
        )

    if not (tags & {"infnfse", "infdps"}):
        return XmlClassification(
            kind="NON_NFSE",
            reason=f"XML não é uma NFS-e ({root_local})",
        )

    nfse = _parse_nfse_from_root(root, xml_path.name)
    return XmlClassification(kind="NFSE", nfse=nfse)


@dataclass
class CnaeInfo:
    codigo: str  # 7 dígitos (ex: 8211300)
    descricao: str
    principal: bool = False


@dataclass
class CnpjInfo:
    cnpj: str
    razao_social: str = ""
    nome_fantasia: str = ""
    situacao_cadastral: str = ""
    cnae_principal: CnaeInfo | None = None
    cnaes_secundarios: list[CnaeInfo] = field(default_factory=list)
    simples_optante: bool | None = None
    mei_optante: bool | None = None
    fonte: str = ""
    erro: str = ""

    @property
    def all_cnaes(self) -> list[CnaeInfo]:
        out: list[CnaeInfo] = []
        if self.cnae_principal:
            out.append(self.cnae_principal)
        out.extend(self.cnaes_secundarios)
        return out


def format_cnae(codigo: str | None) -> str:
    d = only_digits(codigo)
    if len(d) == 7:
        return f"{d[:4]}-{d[4]}/{d[5:7]}"
    return (codigo or "").strip()


_CNPJ_MEM_CACHE: dict[str, CnpjInfo] = {}
_CNPJ_CACHE_TTL_SEC = 7 * 24 * 3600


def _get_cnpj_cache_file() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA", str(Path.home())))
    return base / "Auditor_NFSe" / "cnpj_cache.json"


def _cnpj_info_to_dict(info: CnpjInfo) -> dict[str, Any]:
    return {
        "ts": time.time(),
        "cnpj": info.cnpj,
        "razao_social": info.razao_social,
        "nome_fantasia": info.nome_fantasia,
        "situacao_cadastral": info.situacao_cadastral,
        "cnae_principal": (
            {"codigo": info.cnae_principal.codigo, "descricao": info.cnae_principal.descricao}
            if info.cnae_principal
            else None
        ),
        "cnaes_secundarios": [{"codigo": c.codigo, "descricao": c.descricao} for c in info.cnaes_secundarios],
        "simples_optante": info.simples_optante,
        "mei_optante": info.mei_optante,
        "fonte": info.fonte,
    }


def _cnpj_info_from_dict(data: dict[str, Any]) -> CnpjInfo:
    cp = data.get("cnae_principal")
    main_cnae = CnaeInfo(codigo=str(cp["codigo"]), descricao=str(cp["descricao"]), principal=True) if cp else None
    secs = [
        CnaeInfo(codigo=str(item["codigo"]), descricao=str(item["descricao"]), principal=False)
        for item in (data.get("cnaes_secundarios") or [])
        if item.get("codigo")
    ]
    return CnpjInfo(
        cnpj=str(data.get("cnpj", "")),
        razao_social=str(data.get("razao_social", "")),
        nome_fantasia=str(data.get("nome_fantasia", "")),
        situacao_cadastral=str(data.get("situacao_cadastral", "")),
        cnae_principal=main_cnae,
        cnaes_secundarios=secs,
        simples_optante=data.get("simples_optante"),
        mei_optante=data.get("mei_optante"),
        fonte=str(data.get("fonte", "Cache")),
    )


def _fetch_json(url: str, timeout: float = 8.0) -> dict[str, Any]:
    req = urllib.request.Request(url, headers={"User-Agent": "AuditorNFSe/2.0", "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
    parsed = json.loads(raw)
    if not isinstance(parsed, dict):
        raise ValueError("Resposta JSON inesperada.")
    return parsed


def _parse_brasilapi(cnpj: str, data: dict[str, Any]) -> CnpjInfo:
    c_main = only_digits(str(data.get("cnae_fiscal") or "")).zfill(7) if data.get("cnae_fiscal") else ""
    main_cnae = (
        CnaeInfo(codigo=c_main, descricao=str(data.get("cnae_fiscal_descricao") or "").strip(), principal=True)
        if c_main
        else None
    )
    secs: list[CnaeInfo] = []
    for item in data.get("cnaes_secundarios") or []:
        code = only_digits(str(item.get("codigo") or ""))
        if code and code != "0000000":
            secs.append(CnaeInfo(codigo=code.zfill(7), descricao=str(item.get("descricao") or "").strip(), principal=False))
    return CnpjInfo(
        cnpj=cnpj,
        razao_social=str(data.get("razao_social") or "").strip(),
        nome_fantasia=str(data.get("nome_fantasia") or "").strip(),
        situacao_cadastral=str(data.get("descricao_situacao_cadastral") or "").strip(),
        cnae_principal=main_cnae,
        cnaes_secundarios=secs,
        simples_optante=data.get("opcao_pelo_simples"),
        mei_optante=data.get("opcao_pelo_mei"),
        fonte="BrasilAPI",
    )


def _parse_cnpjws(cnpj: str, data: dict[str, Any]) -> CnpjInfo:
    est = data.get("estabelecimento") or {}
    ap = est.get("atividade_principal") or {}
    c_main = only_digits(str(ap.get("id") or ap.get("codigo") or ""))
    main_cnae = (
        CnaeInfo(codigo=c_main.zfill(7), descricao=str(ap.get("descricao") or "").strip(), principal=True)
        if c_main
        else None
    )
    secs: list[CnaeInfo] = []
    for item in est.get("atividades_secundarias") or []:
        code = only_digits(str(item.get("id") or item.get("codigo") or ""))
        if code and code != "0000000":
            secs.append(CnaeInfo(codigo=code.zfill(7), descricao=str(item.get("descricao") or "").strip(), principal=False))
    simples = data.get("simples") or {}
    return CnpjInfo(
        cnpj=cnpj,
        razao_social=str(data.get("razao_social") or "").strip(),
        nome_fantasia=str(est.get("nome_fantasia") or "").strip(),
        situacao_cadastral=str(est.get("situacao_cadastral") or "").strip(),
        cnae_principal=main_cnae,
        cnaes_secundarios=secs,
        simples_optante=(str(simples.get("simples") or "").lower() == "sim") if simples else None,
        mei_optante=(str(simples.get("mei") or "").lower() == "sim") if simples else None,
        fonte="CNPJ.ws",
    )


def _parse_receitaws(cnpj: str, data: dict[str, Any]) -> CnpjInfo:
    if str(data.get("status") or "").upper() == "ERROR":
        raise ValueError(str(data.get("message") or "Erro ReceitaWS"))
    ap_list = data.get("atividade_principal") or []
    main_cnae = None
    if ap_list:
        ap = ap_list[0]
        c_main = only_digits(str(ap.get("code") or ""))
        if c_main and c_main != "0000000":
            main_cnae = CnaeInfo(codigo=c_main.zfill(7), descricao=str(ap.get("text") or "").strip(), principal=True)
    secs: list[CnaeInfo] = []
    for item in data.get("atividades_secundarias") or []:
        code = only_digits(str(item.get("code") or ""))
        if code and code != "0000000":
            secs.append(CnaeInfo(codigo=code.zfill(7), descricao=str(item.get("text") or "").strip(), principal=False))
    simples = data.get("simples") or {}
    simei = data.get("simei") or {}
    return CnpjInfo(
        cnpj=cnpj,
        razao_social=str(data.get("nome") or "").strip(),
        nome_fantasia=str(data.get("fantasia") or "").strip(),
        situacao_cadastral=str(data.get("situacao") or "").strip(),
        cnae_principal=main_cnae,
        cnaes_secundarios=secs,
        simples_optante=simples.get("optante") if isinstance(simples, dict) else None,
        mei_optante=simei.get("optante") if isinstance(simei, dict) else None,
        fonte="ReceitaWS",
    )


def fetch_cnpj_info(cnpj: str, use_cache: bool = True, timeout: float = 8.0) -> CnpjInfo:
    """Consulta os dados e CNAEs de um CNPJ em APIs públicas brasileiras com cache em memória e disco."""
    digits = only_digits(cnpj)
    if len(digits) != 14:
        return CnpjInfo(cnpj=digits, erro="CNPJ inválido ou não informado para consulta.")

    if use_cache and digits in _CNPJ_MEM_CACHE:
        return _CNPJ_MEM_CACHE[digits]

    cache_file = _get_cnpj_cache_file()
    disk_cache: dict[str, Any] = {}
    if use_cache and cache_file.exists():
        try:
            disk_cache = json.loads(cache_file.read_text(encoding="utf-8"))
            cached_entry = disk_cache.get(digits)
            if isinstance(cached_entry, dict):
                ts = float(cached_entry.get("ts") or 0.0)
                if (time.time() - ts) <= _CNPJ_CACHE_TTL_SEC:
                    info = _cnpj_info_from_dict(cached_entry)
                    _CNPJ_MEM_CACHE[digits] = info
                    return info
        except Exception:  # noqa: BLE001
            disk_cache = {}

    providers = (
        (f"https://brasilapi.com.br/api/cnpj/v1/{digits}", _parse_brasilapi),
        (f"https://publica.cnpj.ws/cnpj/{digits}", _parse_cnpjws),
        (f"https://receitaws.com.br/v1/cnpj/{digits}", _parse_receitaws),
    )
    last_err = "Falha ao consultar CNPJ."
    for url, parser in providers:
        try:
            raw = _fetch_json(url, timeout=timeout)
            info = parser(digits, raw)
            if info.cnae_principal or info.cnaes_secundarios:
                _CNPJ_MEM_CACHE[digits] = info
                try:
                    cache_file.parent.mkdir(parents=True, exist_ok=True)
                    disk_cache[digits] = _cnpj_info_to_dict(info)
                    cache_file.write_text(json.dumps(disk_cache, ensure_ascii=False, indent=2), encoding="utf-8")
                except OSError:
                    pass
                return info
        except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError, ValueError, OSError) as exc:
            last_err = str(exc)
            continue

    return CnpjInfo(cnpj=digits, erro=f"Não foi possível consultar o CNPJ online: {last_err}")


# Classificações que dependem de condição específica: nunca são escolhidas automaticamente.
CCLASSTRIB_CONDICIONAIS = {"200025", "200038", "200043", "200044", "200045", "410004", "410008", "410010", "515001"}
CAMPO_CNAE = "Compatibilidade CNAE (CNPJ) x Serviço"
NOME_MAPA_CNAE = "mapa_cnae_servico.csv"


@dataclass
class CnaeOpcao:
    item: str
    nbs: str
    cclasstrib: str
    revisar: bool = False
    observacao: str = ""


@dataclass
class ServicoCnae:
    """Combinação oficial (LC 116 + NBS + CST + cClassTrib + cIndOp) de um CNAE de serviço."""

    cnae: CnaeInfo
    regra: ServicoRule
    cindops: list[str]
    itens: list[str]
    revisar: bool = False
    observacao: str = ""


_MAPA_CACHE: tuple[Path, float, dict[str, list[CnaeOpcao]]] | None = None


def caminho_mapa_usuario() -> Path:
    return Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "Auditor_NFSe" / NOME_MAPA_CNAE


def resolve_cnae_map_path() -> Path:
    """Vale primeiro o mapa editado pelo usuário, depois o da pasta REF.T e por fim o embutido no programa."""
    for candidato in (caminho_mapa_usuario(), BASE_DIR / "REF.T" / NOME_MAPA_CNAE):
        if candidato.exists():
            return candidato
    return RESOURCE_DIR / "REF.T" / NOME_MAPA_CNAE


def preparar_mapa_do_usuario() -> Path:
    """Cria a cópia editável do mapa (se ainda não existir) e devolve o caminho dela."""
    destino = caminho_mapa_usuario()
    if not destino.exists():
        destino.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(resolve_cnae_map_path(), destino)
    return destino


def load_cnae_map(path: Path | None = None) -> dict[str, list[CnaeOpcao]]:
    """CNAE (7 dígitos) -> opções aceitas; a primeira linha de cada CNAE é o padrão."""
    global _MAPA_CACHE
    alvo = path or resolve_cnae_map_path()
    data = alvo.stat().st_mtime
    if path is None and _MAPA_CACHE and _MAPA_CACHE[0] == alvo and _MAPA_CACHE[1] == data:
        return _MAPA_CACHE[2]
    mapa: dict[str, list[CnaeOpcao]] = {}
    with open(alvo, encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh, delimiter=";"):
            cnae = only_digits(row.get("cnae"))
            if not cnae:
                continue
            # O Excel remove zeros à esquerda ao salvar o CSV; os zfill os recompõem.
            mapa.setdefault(cnae.zfill(7), []).append(
                CnaeOpcao(
                    item=(row.get("item_lc116") or "").strip(),
                    nbs=only_digits(row.get("nbs")),
                    cclasstrib=only_digits(row.get("cclasstrib")).zfill(6),
                    revisar=(row.get("revisar") or "").strip().lower() == "sim",
                    observacao=(row.get("observacao") or "").strip(),
                )
            )
    if path is None:
        _MAPA_CACHE = (alvo, data, mapa)
    return mapa


def _is_non_service_cnae(cnae_code: str) -> bool:
    d = only_digits(cnae_code)
    if len(d) < 2:
        return False
    div = int(d[:2])
    if div == 47:
        return True
    if div == 46 and not d.startswith("461"):
        return True
    if d.startswith("453"):  # comércio de peças e pneus
        return True
    return div <= 39 and not d.startswith(("181", "182", "183"))


def _servico_do_cnae(
    cnae: CnaeInfo,
    opcoes: list[CnaeOpcao],
    tabela: ReformaTabela,
    item_xml: str,
    nbs_xml: str,
) -> ServicoCnae | None:
    validas = []
    for op in opcoes:
        linhas = [r for r in tabela.find_by_pair(op.item, op.nbs) if r.cclasstrib == op.cclasstrib]
        if linhas:
            validas.append((op, linhas))
    if not validas:
        return None
    op, linhas = next(
        (v for v in validas if v[0].item == item_xml and v[0].nbs == nbs_xml),
        next((v for v in validas if v[0].item == item_xml), validas[0]),
    )
    if op.item == item_xml and nbs_xml and nbs_xml != op.nbs:
        # NBS da nota válido para o mesmo serviço e com a mesma tributação: é detalhe do serviço, não erro.
        da_nota = [r for r in tabela.find_by_pair(item_xml, nbs_xml) if r.cclasstrib == op.cclasstrib]
        if da_nota:
            linhas = da_nota
    return ServicoCnae(
        cnae=cnae,
        regra=linhas[0],
        cindops=sorted({r.cindop for r in linhas if r.cindop}),
        itens=list(dict.fromkeys(v[0].item for v in validas)),
        revisar=op.revisar,
        observacao=op.observacao,
    )


def resolve_servicos_cnae(
    info: CnpjInfo,
    tabela: ReformaTabela,
    item_xml: str = "",
    nbs_xml: str = "",
    itens_usados: list[str] | None = None,
) -> tuple[list[ServicoCnae], list[CnaeInfo]]:
    """
    Retorna (serviços do CNPJ, CNAEs de serviço sem mapeamento). O primeiro serviço é o padrão:
    o CNAE que corresponde ao item mais usado nas notas (o principal ganha o empate); sem
    correspondência, o principal se for serviço, senão o primeiro secundário de serviço.
    """
    mapa = load_cnae_map()
    usos = Counter(itens_usados or ([item_xml] if item_xml else []))
    servicos: list[ServicoCnae] = []
    sem_mapa: list[CnaeInfo] = []
    for cnae in info.all_cnaes:
        codigo = only_digits(cnae.codigo).zfill(7)
        if codigo in mapa:
            srv = _servico_do_cnae(cnae, mapa[codigo], tabela, item_xml, nbs_xml)
            if srv:
                servicos.append(srv)
                continue
        if not _is_non_service_cnae(codigo):
            sem_mapa.append(cnae)
    # sorted é estável: empate mantém a ordem principal -> secundários.
    # A atividade da própria nota vem primeiro; depois, a mais usada pela empresa.
    servicos.sort(key=lambda s: (item_xml not in s.itens, -max((usos[i] for i in s.itens), default=0)))
    return servicos, sem_mapa


@dataclass
class FieldCheck:
    campo: str
    atual: str
    ideal: str
    status: str  # "OK", "AJUSTE", "ALERTA"
    detalhe: str


@dataclass
class AuditResult:
    nfse: NFSeData
    overall_status: str  # "IDEAL", "AJUSTAR", "INCOMPLETO"
    checks: list[FieldCheck] = field(default_factory=list)
    ideal_rule: ServicoRule | None = None
    candidate_rules: list[ServicoRule] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    calc_summary: dict[str, Any] = field(default_factory=dict)
    cnpj_info: CnpjInfo | None = None
    servicos_cnae: list[ServicoCnae] = field(default_factory=list)


def choose_best_rule(candidates: list[ServicoRule], nfse: NFSeData) -> ServicoRule | None:
    """Regra da tabela para o par informado, sem adotar classificações condicionais por conta própria."""
    if not candidates:
        return None
    gerais = [r for r in candidates if r.cclasstrib not in CCLASSTRIB_CONDICIONAIS] or candidates
    for r in gerais:
        if r.cst == nfse.cst_ibscbs and r.cclasstrib == nfse.cclasstrib:
            return r
    for r in gerais:
        if r.cst in ("000", "200"):
            return r
    return gerais[0]


def escolher_nota_do_guia(resultados: list[AuditResult], itens_usados: list[str] | None = None) -> AuditResult:
    """Nota que representa a empresa no guia: a mais recente do serviço que ela mais usa."""
    usos = Counter(itens_usados or [])

    def chave(r: AuditResult) -> tuple:
        item = ctribnac_to_lc116_key(r.nfse.ctrib_nac)
        do_cnae = any(item in s.itens for s in r.servicos_cnae)
        return (usos[item] if do_cnae else 0, r.nfse.data_emissao, only_digits(r.nfse.numero_nfse).zfill(15))

    return max(resultados, key=chave)


def infer_cativ_sn(lc116_key: str) -> str:
    key = ctribnac_to_lc116_key(lc116_key) if "." not in lc116_key or len(only_digits(lc116_key)) == 6 else lc116_key
    if key.startswith("99.04"):
        return "11 – Locação de bens móveis e operações sem incidência de ISS (Anexo III)"
    if key in ("7.02", "7.05"):
        return "12 ou 13 – Construção civil subitens 7.02 e 7.05 (Anexo III ou IV)"
    if key == "16.01":
        return "10 – Transporte municipal de passageiros subitem 16.01 (Anexo III)"
    if key == "17.19":
        return "08 ou 07 – Serviços contábeis (ISS fixo = 08; geral = 07, Anexo III)"
    return "07 – Prestação de serviços com incidência de ISS (Anexo III) [ou 09 se sujeito ao Fator R]"


def audit_nfse(
    nfse: NFSeData,
    tabela: ReformaTabela,
    cnpj_info: CnpjInfo | None = None,
    check_cnpj: bool = False,
    itens_usados: list[str] | None = None,
) -> AuditResult:
    checks: list[FieldCheck] = []
    notes: list[str] = []
    lc_key = ctribnac_to_lc116_key(nfse.ctrib_nac)
    nbs_digits = only_digits(nfse.cnbs)

    pair_rules = tabela.find_by_pair(lc_key, nbs_digits) if (lc_key and nbs_digits) else []
    item_rules = tabela.find_by_item(lc_key) if lc_key else []
    nbs_rules = tabela.find_by_nbs(nbs_digits) if nbs_digits else []

    resolved_cnpj_info = cnpj_info
    if resolved_cnpj_info is None and check_cnpj and nfse.origem == "XML" and len(only_digits(nfse.emit_cnpj)) == 14:
        resolved_cnpj_info = fetch_cnpj_info(nfse.emit_cnpj)

    servicos: list[ServicoCnae] = []
    sem_mapa: list[CnaeInfo] = []
    if resolved_cnpj_info is not None and not resolved_cnpj_info.erro:
        servicos, sem_mapa = resolve_servicos_cnae(
            resolved_cnpj_info, tabela, lc_key, nbs_digits, itens_usados
        )

    padrao = servicos[0] if servicos else None
    if padrao:
        # O CNAE define o padrão; a nota é conferida contra ele.
        ideal = padrao.regra
        candidates = [
            r for r in tabela.find_by_pair(ideal.item_lc116, ideal.nbs) if r.cclasstrib == ideal.cclasstrib
        ]
    elif pair_rules:
        ideal = choose_best_rule(pair_rules, nfse)
        candidates = [r for r in pair_rules if r.cclasstrib == ideal.cclasstrib]
    elif len({r.nbs for r in item_rules}) == 1:
        ideal = choose_best_rule(item_rules, nfse)
        candidates = [r for r in item_rules if r.cclasstrib == ideal.cclasstrib]
    else:
        # Vários NBS possíveis e nenhum CNAE para decidir: não adivinhar.
        ideal = None
        candidates = item_rules or nbs_rules

    # 1. Código LC 116 + NBS
    atual_par = f"{format_ctribnac_display(nfse.ctrib_nac) or '-'} + {format_nbs(nbs_digits) or '(NBS em branco)'}"
    if ideal:
        ideal_par = f"{ideal.item_lc116} + {format_nbs(ideal.nbs)} ({ideal.desc_nbs})"
        confere = lc_key == ideal.item_lc116 and nbs_digits == ideal.nbs
        if confere:
            detalhe = "Correlação LC 116 x NBS válida na tabela oficial e igual ao padrão da empresa."
        elif not nbs_digits:
            detalhe = "NBS ausente. Passa a ser indispensável com o grupo IBS/CBS."
        elif not pair_rules:
            detalhe = "A combinação LC 116 + NBS informada NÃO existe na tabela oficial da Receita Federal."
        else:
            detalhe = "Combinação existente na tabela, mas diferente do padrão definido pelo CNAE da empresa."
        checks.append(
            FieldCheck(
                campo="Código Tributação (LC 116) + NBS",
                atual=atual_par,
                ideal=ideal_par,
                status="OK" if confere else "AJUSTE",
                detalhe=detalhe,
            )
        )
    else:
        opcoes_nbs = "; ".join(dict.fromkeys(f"{format_nbs(r.nbs)} ({r.desc_nbs})" for r in item_rules[:8]))
        checks.append(
            FieldCheck(
                campo="Código Tributação (LC 116) + NBS",
                atual=atual_par,
                ideal=f"Selecionar o NBS do serviço: {opcoes_nbs}" if opcoes_nbs else "Informar código LC 116 e NBS válidos",
                status="AJUSTE",
                detalhe="Sem CNAE que permita definir um único NBS; o escritório precisa escolher.",
            )
        )

    # 2. CST e cClassTrib
    valid_cst_cc = {(r.cst, r.cclasstrib) for r in candidates if r.cclasstrib not in CCLASSTRIB_CONDICIONAIS}
    valid_cst_cc = valid_cst_cc or {(r.cst, r.cclasstrib) for r in candidates}
    if nfse.origem == "MANUAL":
        if ideal:
            checks.append(
                FieldCheck(
                    campo="CST / cClassTrib Recomendado",
                    atual="(modo guia manual)",
                    ideal=f"{ideal.cst} / {ideal.cclasstrib} ({ideal.desc_cclasstrib})",
                    status="OK",
                    detalhe="Classificação tributária oficial para o código informado.",
                )
            )
    elif not nfse.has_ibscbs:
        ideal_cst = ideal.cst if ideal else "000"
        ideal_cc = ideal.cclasstrib if ideal else "000001"
        ideal_desc = ideal.desc_cclasstrib if ideal else "Situações tributadas integralmente pelo IBS e CBS."
        checks.append(
            FieldCheck(
                campo="Grupo IBS/CBS (CST / cClassTrib)",
                atual="(não preenchido no XML)",
                ideal=f"CST {ideal_cst} / cClassTrib {ideal_cc} ({ideal_desc})",
                status="AJUSTE",
                detalhe="Grupo IBS/CBS ausente. Obrigatório para empresas do Simples Nacional a partir de 01/01/2027.",
            )
        )
    elif ideal:
        atual_pair = (nfse.cst_ibscbs, nfse.cclasstrib)
        if atual_pair in valid_cst_cc:
            checks.append(
                FieldCheck(
                    campo="CST / cClassTrib",
                    atual=f"{nfse.cst_ibscbs} / {nfse.cclasstrib}",
                    ideal=f"{ideal.cst} / {ideal.cclasstrib} ({ideal.desc_cclasstrib})",
                    status="OK",
                    detalhe="Classificação tributária IBS/CBS compatível com a tabela.",
                )
            )
        else:
            opcoes = ", ".join(f"{cst}/{cc}" for cst, cc in sorted(valid_cst_cc))
            checks.append(
                FieldCheck(
                    campo="CST / cClassTrib",
                    atual=f"{nfse.cst_ibscbs or '-'} / {nfse.cclasstrib or '-'}",
                    ideal=f"{opcoes} ({ideal.desc_cclasstrib})",
                    status="AJUSTE",
                    detalhe="CST/cClassTrib diverge da regra oficial para este serviço.",
                )
            )

    # 3. cIndOp
    valid_cindops = sorted({r.cindop for r in candidates if r.cindop})
    if valid_cindops:
        cindop_labels = {r.cindop: r.local_incidencia for r in candidates}
        opcoes = " ou ".join(f"{c} ({cindop_labels.get(c, '')})" for c in valid_cindops)
        if nfse.origem == "MANUAL":
            checks.append(
                FieldCheck(
                    campo="Indicador da Operação (cIndOp) Recomendado",
                    atual="(modo guia manual)",
                    ideal=opcoes,
                    status="OK",
                    detalhe="Indicador oficial de local de incidência do IBS na tabela.",
                )
            )
        elif nfse.cindop in valid_cindops:
            checks.append(
                FieldCheck(
                    campo="Indicador da Operação (cIndOp)",
                    atual=f"{nfse.cindop} ({cindop_labels.get(nfse.cindop, '')})",
                    ideal=f"{nfse.cindop} ({cindop_labels.get(nfse.cindop, '')})",
                    status="OK",
                    detalhe="Indicador do local de incidência do IBS conforme tabela oficial.",
                )
            )
        else:
            checks.append(
                FieldCheck(
                    campo="Indicador da Operação (cIndOp)",
                    atual=nfse.cindop or "(não informado)",
                    ideal=opcoes,
                    status="AJUSTE",
                    detalhe="cIndOp incompatível com a tabela para este serviço; pode direcionar o IBS para o município errado.",
                )
            )

    # 4. Conflito ISSQN x cClassTrib
    if nfse.trib_issqn == "1" and nfse.cclasstrib in ("410010", "410008", "410004"):
        checks.append(
            FieldCheck(
                campo="Coerência ISSQN x cClassTrib",
                atual=f"ISSQN={TRIB_ISSQN_MAP.get(nfse.trib_issqn)} com cClassTrib {nfse.cclasstrib}",
                ideal="Alinhar imunidade/não incidência do ISSQN ou usar CST 000 / cClassTrib 000001",
                status="ALERTA",
                detalhe="Nota marcada como Operação Tributável de ISSQN enquanto declara imunidade de IBS/CBS.",
            )
        )
    elif lc_key.startswith("99.04") and nfse.trib_issqn != "4":
        checks.append(
            FieldCheck(
                campo="ISSQN em Locação de Bens Móveis",
                atual=TRIB_ISSQN_MAP.get(nfse.trib_issqn, nfse.trib_issqn),
                ideal="4 - Não Incidência (ISSQN não incide, mas IBS/CBS incidem em 000/000001)",
                status="ALERTA",
                detalhe="Locação de bens móveis tem não incidência de ISSQN, porém é tributada pelo IBS/CBS.",
            )
        )

    # 5. Cálculo IBS/CBS
    cc_rule = tabela.cclasstrib_map.get(nfse.cclasstrib or (ideal.cclasstrib if ideal else "000001"))
    red_cbs = cc_rule.red_cbs if cc_rule else 0.0
    red_ibs = cc_rule.red_ibs if cc_rule else 0.0
    bc = nfse.v_bc if nfse.v_bc is not None else nfse.v_serv

    if nfse.has_ibscbs and nfse.v_bc is not None:
        p_ibs_uf = nfse.p_ibs_uf if nfse.p_ibs_uf is not None else 0.0
        p_ibs_mun = nfse.p_ibs_mun if nfse.p_ibs_mun is not None else 0.0
        p_cbs = nfse.p_cbs if nfse.p_cbs is not None else 0.0

        def tributo(aliquota: float) -> float:
            # Arredondamento comercial sobre decimais exatos (1,575 -> 1,58), como faz o emissor.
            valor = Decimal(str(bc)) * Decimal(str(aliquota)) / 100
            return float(valor.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

        exp_ibs_uf = tributo(p_ibs_uf)
        exp_ibs_mun = tributo(p_ibs_mun)
        exp_cbs = tributo(p_cbs)

        obs_ibs_uf = nfse.v_ibs_uf or 0.0
        obs_ibs_mun = nfse.v_ibs_mun or 0.0
        obs_cbs = nfse.v_cbs or 0.0

        calc_ok = (
            abs(exp_ibs_uf - obs_ibs_uf) < 0.015
            and abs(exp_ibs_mun - obs_ibs_mun) < 0.015
            and abs(exp_cbs - obs_cbs) < 0.015
        )
        checks.append(
            FieldCheck(
                campo="Cálculo IBS / CBS",
                atual=f"IBS UF {format_brl(obs_ibs_uf)} | IBS Mun {format_brl(obs_ibs_mun)} | CBS {format_brl(obs_cbs)}",
                ideal=f"IBS UF {format_brl(exp_ibs_uf)} | IBS Mun {format_brl(exp_ibs_mun)} | CBS {format_brl(exp_cbs)}",
                status="OK" if calc_ok else "AJUSTE",
                detalhe="Valores conferem com a base e alíquotas efetivas." if calc_ok else "Diferença no cálculo dos tributos sobre a base.",
            )
        )
    elif nfse.origem == "XML" and bc > 0:
        # Simulação padrão 2026 (0,10% IBS UF e 0,90% CBS) com redução da classificação
        sim_ibs_uf = round(bc * 0.001 * (1.0 - red_ibs), 2) if (cc_rule and cc_rule.tipo_aliquota != "Sem alíquota") else 0.0
        sim_cbs = round(bc * 0.009 * (1.0 - red_cbs), 2) if (cc_rule and cc_rule.tipo_aliquota != "Sem alíquota") else 0.0
        notes.append(
            f"Simulação às alíquotas-teste (CBS 0,90% / IBS UF 0,10% com redução {int(red_cbs*100)}%): "
            f"IBS UF {format_brl(sim_ibs_uf)} | CBS {format_brl(sim_cbs)} | Total {format_brl(sim_ibs_uf + sim_cbs)}."
        )

    if ideal and ideal.confira:
        notes.append(f"Observação da tabela oficial (coluna Confira): {ideal.confira}")

    if nfse.op_simp_nac == "3":
        notes.append(
            f"Simples Nacional (dentro do DAS) a partir de 01/01/2027 (NT 2026.005): "
            f"informar cAtivSN [{infer_cativ_sn(lc_key)}] e tpRBSN [{cc_rule.tp_rbsn if cc_rule else '1 – Receita bruta - interna'}]."
        )

    # 6. Compatibilidade CNAE x código de serviço da nota
    if resolved_cnpj_info is not None:
        main_cnae = resolved_cnpj_info.cnae_principal
        cnae_p_txt = (
            f"{format_cnae(main_cnae.codigo)} ({main_cnae.descricao})" if main_cnae else "(não informado)"
        )
        atual_txt = f"LC 116 {lc_key or '-'} | CNAE Principal: {cnae_p_txt}"
        compativel = next((s for s in servicos if lc_key in s.itens), None)
        if resolved_cnpj_info.erro or not resolved_cnpj_info.all_cnaes:
            status, ideal_txt = "ALERTA", "Conferir o CNAE manualmente"
            detalhe = resolved_cnpj_info.erro or "CNPJ sem CNAEs retornados pela consulta."
        elif compativel:
            tipo = "Principal" if compativel.cnae.principal else "Secundário"
            status = "OK"
            ideal_txt = f"Compatível com CNAE {tipo} {format_cnae(compativel.cnae.codigo)} ({compativel.cnae.descricao})"
            detalhe = f"Consulta CNPJ ({resolved_cnpj_info.fonte}): código de serviço condiz com a atividade cadastrada."
        elif padrao:
            status = "AJUSTE"
            ideal_txt = (
                f"LC 116 {padrao.regra.item_lc116} + NBS {format_nbs(padrao.regra.nbs)} "
                f"(CNAE {format_cnae(padrao.cnae.codigo)} - {padrao.cnae.descricao})"
            )
            detalhe = "O código de serviço da NFS-e não condiz com nenhum CNAE de serviço deste CNPJ."
        else:
            status, ideal_txt = "ALERTA", "Verificar objeto social e CNAE antes de emitir"
            detalhe = "Nenhum CNAE de serviço mapeado para este CNPJ."
        checks.append(FieldCheck(campo=CAMPO_CNAE, atual=atual_txt, ideal=ideal_txt, status=status, detalhe=detalhe))

        for cnae in sem_mapa:
            checks.append(
                FieldCheck(
                    campo="CNAE sem mapeamento",
                    atual=f"CNAE {format_cnae(cnae.codigo)} ({cnae.descricao})",
                    ideal=f"Incluir o CNAE em REF.T/{NOME_MAPA_CNAE}",
                    status="ALERTA",
                    detalhe="Atividade de serviço sem combinação definida; nenhum código foi presumido para ela.",
                )
            )
        if padrao and padrao.revisar:
            checks.append(
                FieldCheck(
                    campo="Revisão do escritório",
                    atual=f"CNAE {format_cnae(padrao.cnae.codigo)} ({padrao.cnae.descricao})",
                    ideal="Confirmar a combinação antes de enviar ao cliente",
                    status="ALERTA",
                    detalhe=padrao.observacao or "Enquadramento deste CNAE exige confirmação.",
                )
            )

        if not resolved_cnpj_info.erro:
            sec_count = len(resolved_cnpj_info.cnaes_secundarios)
            sn_txt = "Sim" if resolved_cnpj_info.simples_optante else ("Não" if resolved_cnpj_info.simples_optante is False else "-")
            notes.append(
                f"Consulta CNPJ ({resolved_cnpj_info.fonte}): Situação {resolved_cnpj_info.situacao_cadastral or '-'} | "
                f"Simples Nacional: {sn_txt} | CNAE Principal: {cnae_p_txt} (+{sec_count} secundário(s))."
            )
    elif nfse.origem == "XML":
        checks.append(
            FieldCheck(
                campo=CAMPO_CNAE,
                atual=f"LC 116 {lc_key or '-'} | CNAE não consultado",
                ideal="Consultar o CNPJ para definir o padrão pelo CNAE",
                status="ALERTA",
                detalhe="Sem o CNAE, o cruzamento usa apenas os códigos da própria nota.",
            )
        )

    has_adjust = any(c.status == "AJUSTE" for c in checks)
    has_alert = any(c.status == "ALERTA" for c in checks)
    overall = "AJUSTAR" if (has_adjust or has_alert) else "IDEAL"

    return AuditResult(
        nfse=nfse,
        overall_status=overall,
        checks=checks,
        ideal_rule=ideal,
        candidate_rules=candidates,
        notes=notes,
        cnpj_info=resolved_cnpj_info,
        servicos_cnae=servicos,
    )


def build_guide_sections(res: AuditResult, tabela: ReformaTabela) -> list[tuple[str, bool, list[tuple[str, str]]]]:
    """
    Monta os blocos diretos de preenchimento do Emissor Nacional (a partir de 01/01/2027)
    com respostas curtas e objetivas voltadas ao cliente final.
    Os códigos vêm sempre da regra ideal (CNAE de serviço; sem CNAE, o par válido da própria nota).
    """
    n = res.nfse
    r = res.ideal_rule
    lc_key = ctribnac_to_lc116_key(n.ctrib_nac)

    if r:
        # Mantém o desdobro de 6 dígitos da nota quando o item é o mesmo.
        lc_disp = format_ctribnac_display(n.ctrib_nac) if lc_key == r.item_lc116 else r.item_lc116
        lc_desc = r.desc_lc116
        nbs_full = f"{format_nbs(r.nbs)} – {r.desc_nbs}"
    else:
        lc_disp = format_ctribnac_display(n.ctrib_nac) or "-"
        lc_desc = (res.candidate_rules[0].desc_lc116 if res.candidate_rules else n.desc_trib_nac) or "Conforme atividade da empresa"
        opcoes = "; ".join(dict.fromkeys(format_nbs(x.nbs) for x in res.candidate_rules[:8]))
        nbs_full = f"Selecionar com o Escritório: {opcoes}" if opcoes else "Selecionar com o Escritório"

    cst_code = r.cst if r else "Confirmar"
    cst_desc = tabela.cst_desc.get(cst_code, "com o Escritório")
    cc_code = r.cclasstrib if r else "Confirmar"
    cc_desc = r.desc_cclasstrib if r else "com o Escritório"

    valid_cindops = sorted({x.cindop for x in res.candidate_rules if x.cindop}) if r else []
    if len(valid_cindops) > 1:
        cindop_text = " ou ".join(valid_cindops) + " (conforme local da prestação)"
    elif valid_cindops:
        cindop_text = valid_cindops[0]
    else:
        cindop_text = "Confirmar com o Escritório"

    mun_emit = n.emit_mun if n.emit_mun not in ("", "-") else "município do emitente"
    sem_iss = lc_disp.startswith("99")
    # Nota emitida como 99.xx (não incidência) não transfere isso para um serviço com ISSQN.
    trib_cod = "4" if sem_iss else ("1" if lc_key.startswith("99") and r else n.trib_issqn)
    is_imune_nao_inc = "Sim" if trib_cod in ("2", "3", "4") else "Não"
    trib_iss_txt = TRIB_ISSQN_MAP.get(trib_cod, "Operação Tributável")
    ret_iss_txt = "Não" if n.tp_ret_issqn == "1" else TP_RET_ISSQN_MAP.get(n.tp_ret_issqn, "Não")
    pis_txt = PIS_COFINS_CST_MAP.get(n.pis_cofins_cst, "Nenhum")
    aliq_sn_txt = f"{n.p_tot_trib_sn}% (ou alíquota vigente informada pelo Escritório)" if n.p_tot_trib_sn else "Alíquota fornecida pelo Escritório"

    return [
        (
            "1. Identificação e Enquadramento Inicial",
            False,
            [
                ("Preencher as informações IBS/CBS?", "Sim"),
                ("Opção no Simples Nacional", "Optante – Microempresa ou Empresa de Pequeno Porte (ME/EPP)"),
                ("Regime de Apuração dos tributos no SN", "Regime de apuração dos tributos federais e municipal pelo Simples Nacional"),
                ("Trata-se de compra governamental?", "Não"),
                ("Destinatário é o próprio adquirente?", "Sim"),
                ("Intermediário do Serviço", "Intermediário não informado"),
                ("Local da Prestação do Serviço", f"Município da execução (no domicílio fiscal, selecionar {mun_emit})"),
            ],
        ),
        (
            "2. Códigos Fiscais do Serviço e Reforma Tributária (IBS / CBS)",
            True,
            [
                ("Código de Tributação Nacional", f"{lc_disp} – {lc_desc}"),
                ("Imunidade, exportação ou não incidência de ISSQN?", is_imune_nao_inc),
                ("Item da NBS correspondente", nbs_full),
                ("Código de Situação Tributária (CST)", f"{cst_code} – {cst_desc}"),
                ("Código de Classificação Tributária (cClassTrib)", f"{cc_code} – {cc_desc}"),
                ("Código Indicador da Operação (cIndOp)", cindop_text),
            ],
        ),
        (
            "3. Tributação Municipal (ISSQN), Demais Campos e Descrição",
            False,
            [
                ("Tributação do ISSQN sobre o serviço", trib_iss_txt),
                ("Regime Especial de Tributação", REG_ESP_TRIB_MAP.get(n.reg_esp_trib, "Nenhum")),
                ("Exigibilidade do ISSQN suspensa?", "Não"),
                ("Retenção de ISSQN pelo tomador/intermediário?", ret_iss_txt),
                ("Amparado por benefício municipal?", "Não"),
                ("Ajuste à base de cálculo do ISSQN / IBS / CBS?", "Não"),
                ("Situação Tributária do PIS/Cofins", pis_txt),
                ("Alíquota no Simples Nacional", aliq_sn_txt),
                ("Descrição do Serviço", "Descrever objetivamente o serviço prestado"),
                ("Informações Complementares", "Vencimento, chave Pix, dados bancários ou observações comerciais"),
            ],
        ),
    ]


# ---------------------------------------------------------------------------
# PDF do cliente: passo a passo em linguagem simples
# ---------------------------------------------------------------------------

EXPLICA_CINDOP = {
    "Estabelecimento do Prestador/Fornecedor": "se o serviço é feito no seu estabelecimento",
    "Local da Prestação": "se o serviço é feito fora, no local do cliente ou em outro endereço",
    "Endereço do Tomador/Adquirente": "o imposto vai para a cidade do cliente que contratou",
    "Endereço do Destinatário": "o imposto vai para a cidade de quem recebe o serviço",
    "Localidade do Imóvel": "o imposto vai para a cidade onde fica o imóvel ou a obra",
    "Local do Evento": "o imposto vai para a cidade onde acontece o evento",
}


def pendencias(res: AuditResult) -> list[str]:
    """Dúvidas que o escritório precisa resolver antes de o cliente usar o guia (texto para leigo)."""
    avisos: list[str] = []
    lc_key = ctribnac_to_lc116_key(res.nfse.ctrib_nac)
    if res.ideal_rule is None:
        avisos.append("Ainda falta definir o código detalhado (NBS) do seu serviço.")
    if not res.servicos_cnae:
        avisos.append("Não foi possível confirmar sua atividade pelo cadastro do CNPJ.")
        return avisos
    if res.servicos_cnae[0].revisar:
        avisos.append("Sua atividade no CNPJ permite mais de uma interpretação.")
    itens = {i for srv in res.servicos_cnae for i in srv.itens}
    # Códigos 99.xx são só o enquadramento errado de locação etc., não outro serviço.
    if lc_key and not lc_key.startswith("99") and lc_key not in itens:
        avisos.append(
            f"Sua última nota usou o serviço {lc_key}, que não aparece nas atividades do seu CNPJ. "
            "Se você presta mesmo esse serviço, avise o escritório."
        )
    if any(c.campo == "CNAE sem mapeamento" for c in res.checks):
        avisos.append("Seu CNPJ tem uma atividade para a qual ainda não há códigos definidos.")
    return avisos


def _mudancas_em_palavras(res: AuditResult) -> list[str]:
    n, r = res.nfse, res.ideal_rule
    if n.origem != "XML" or r is None:
        return []
    frases: list[str] = []
    lc_key = ctribnac_to_lc116_key(n.ctrib_nac)
    if lc_key and lc_key != r.item_lc116:
        frases.append(f"Código do serviço: estava {format_ctribnac_display(n.ctrib_nac)}, use {r.item_lc116}.")
    nbs = only_digits(n.cnbs)
    if not nbs:
        frases.append(f"NBS: não foi informado. Passe a informar {format_nbs(r.nbs)}.")
    elif nbs != r.nbs:
        frases.append(f"NBS: estava {format_nbs(nbs)}, use {format_nbs(r.nbs)}.")
    if not n.has_ibscbs:
        frases.append("Os campos de IBS e CBS (os novos impostos) não foram preenchidos. Agora são obrigatórios.")
    else:
        if (n.cst_ibscbs, n.cclasstrib) != (r.cst, r.cclasstrib):
            frases.append(
                f"CST e cClassTrib: estava {n.cst_ibscbs or '-'} / {n.cclasstrib or '-'}, use {r.cst} / {r.cclasstrib}."
            )
        validos = sorted({x.cindop for x in res.candidate_rules if x.cindop})
        if validos and n.cindop not in validos:
            frases.append(f"Indicador da operação: estava {n.cindop or 'em branco'}, use {' ou '.join(validos)}.")
    return frases


def render_client_html(res: AuditResult, tabela: ReformaTabela) -> str:
    n, r = res.nfse, res.ideal_rule
    esc = html.escape
    guia = {q: a for _t, _h, pares in build_guide_sections(res, tabela) for q, a in pares}

    if res.servicos_cnae:
        atividade = res.servicos_cnae[0].cnae.descricao
    else:
        atividade = r.desc_lc116 if r else (n.desc_trib_nac or "Confirmar com o escritório")

    # Passo 6: cada opção de local explicada em uma frase.
    locais: list[str] = []
    for x in res.candidate_rules if r else []:
        linha = f"<b>{esc(x.cindop)}</b>: {esc(EXPLICA_CINDOP.get(x.local_incidencia, x.local_incidencia))}"
        if x.cindop and linha not in locais:
            locais.append(linha)
    locais_html = "<br>".join(sorted(locais)) or "Confirmar com o escritório"

    cc = tabela.cclasstrib_map.get(r.cclasstrib) if r else None
    reducao = int(round(cc.red_cbs * 100)) if cc else 0
    sobre_cc = f"Este código dá {reducao}% de redução no IBS e na CBS." if reducao else "Indica tributação normal, sem redução."
    if r and r.cclasstrib == "200052":
        sobre_cc += (
            " A redução só vale se a empresa cumprir a lei: sócios habilitados e registrados no conselho da "
            "profissão, sem sócio que seja empresa, sem atividade diferente da profissão e serviço prestado "
            "pelos próprios sócios. O escritório confirma se é o seu caso; se não for, usa-se 000001."
        )

    codigo = guia["Código de Tributação Nacional"].split(" – ")[0]
    passos = [
        ("Código de Tributação Nacional", esc(codigo), "Diz qual é o seu tipo de serviço. " + esc(r.desc_lc116 if r else "")),
        ("Item da NBS", esc(format_nbs(r.nbs) if r else "Confirmar"), "Detalha o serviço. " + esc(r.desc_nbs if r else "")),
        ("CST (situação tributária)", esc(r.cst if r else "Confirmar"), "Diz como o IBS e a CBS são cobrados."),
        ("cClassTrib (classificação)", esc(r.cclasstrib if r else "Confirmar"), esc(sobre_cc)),
    ]
    linhas_passos = "".join(
        f"<tr><td class='num'>{i}</td><td class='campo'>{esc(campo)}</td><td class='cod'>{cod}</td><td>{expl}</td></tr>"
        for i, (campo, cod, expl) in enumerate(passos, 1)
    )
    linhas_passos += (
        f"<tr><td class='num'>{len(passos) + 1}</td><td class='campo'>cIndOp (indicador da operação)</td>"
        f"<td colspan='2'>Escolha conforme o caso:<br>{locais_html}</td></tr>"
    )

    avisos = pendencias(res)
    aviso_html = ""
    if avisos:
        itens = "".join(f"<li>{esc(x)}</li>" for x in avisos)
        aviso_html = f"<div class='aviso'><b>Antes de emitir, fale com o escritório</b><ul>{itens}</ul></div>"

    mudancas = _mudancas_em_palavras(res)
    mudancas_html = ""
    if mudancas:
        itens = "".join(f"<li>{esc(x)}</li>" for x in mudancas)
        mudancas_html = f"<h2>O que muda em relação à sua última nota</h2><ul class='mudancas'>{itens}</ul>"

    outros_html = ""
    if len(res.servicos_cnae) > 1:
        linhas = "".join(
            f"<tr><td>{esc(s.cnae.descricao)}</td><td class='cod'>{esc(s.regra.item_lc116)}</td>"
            f"<td class='cod'>{esc(format_nbs(s.regra.nbs))}</td><td class='cod'>{esc(s.regra.cst)}</td>"
            f"<td class='cod'>{esc(s.regra.cclasstrib)}</td><td class='cod'>{esc(' ou '.join(s.cindops))}</td></tr>"
            for s in res.servicos_cnae[1:]
        )
        outros_html = (
            "<h2>Fez outro tipo de serviço? Use esta linha</h2>"
            "<table><tr><th style='width:34%'>Se o serviço for</th><th>Código</th><th>NBS</th><th>CST</th>"
            f"<th>cClassTrib</th><th>cIndOp</th></tr>{linhas}</table>"
        )

    demais = [
        (campo, guia[campo])
        for campo in (
            "Preencher as informações IBS/CBS?",
            "Opção no Simples Nacional",
            "Regime de Apuração dos tributos no SN",
            "Trata-se de compra governamental?",
            "Destinatário é o próprio adquirente?",
            "Intermediário do Serviço",
            "Local da Prestação do Serviço",
            "Imunidade, exportação ou não incidência de ISSQN?",
            "Tributação do ISSQN sobre o serviço",
            "Regime Especial de Tributação",
            "Exigibilidade do ISSQN suspensa?",
            "Retenção de ISSQN pelo tomador/intermediário?",
            "Amparado por benefício municipal?",
            "Ajuste à base de cálculo do ISSQN / IBS / CBS?",
            "Situação Tributária do PIS/Cofins",
            "Alíquota no Simples Nacional",
        )
    ]
    demais_html = "".join(f"<tr><td style='width:52%'>{esc(q)}</td><td><b>{esc(a)}</b></td></tr>" for q, a in demais)

    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8" />
<title>Como preencher sua nota fiscal a partir de 2027</title>
<style>
  @page {{ size: A4; margin: 12mm 13mm; }}
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Segoe UI", Arial, sans-serif; color: #1B2430; font-size: 10pt; line-height: 1.4; margin: 0;
         -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  .topo {{ background: #10243E; color: #fff; padding: 12px 16px; border-bottom: 3px solid #B89348; }}
  .topo h1 {{ margin: 0; font-size: 15pt; }}
  .topo p {{ margin: 3px 0 0; font-size: 9.5pt; color: #D7E0EB; }}
  .empresa {{ margin: 9px 0; font-size: 9.5pt; }}
  h2 {{ font-size: 11.5pt; color: #10243E; border-bottom: 2px solid #B89348; padding-bottom: 2px; margin: 13px 0 6px; }}
  table {{ width: 100%; border-collapse: collapse; }}
  tr {{ page-break-inside: avoid; }}
  th, td {{ border: 1px solid #D5DCE5; padding: 5px 7px; vertical-align: top; text-align: left; }}
  th {{ background: #EEF2F6; font-size: 8.8pt; }}
  .num {{ width: 6%; text-align: center; font-weight: 700; background: #10243E; color: #fff; }}
  .campo {{ width: 23%; font-weight: 700; }}
  .cod {{ font-weight: 700; color: #10243E; white-space: nowrap; }}
  .passos .cod {{ font-size: 13pt; width: 19%; }}
  .aviso {{ background: #FEF3C7; border: 1.5px solid #D97706; padding: 8px 12px; margin-top: 8px; }}
  ul {{ margin: 4px 0 0 18px; padding: 0; }}
  .mudancas li {{ margin-bottom: 3px; }}
  .outros {{ font-size: 8.8pt; }}
  .demais td {{ padding: 3px 7px; font-size: 9pt; }}
  .rodape {{ margin-top: 10px; font-size: 8.5pt; color: #5B6470; }}
</style>
</head>
<body>
  <div class="topo">
    <h1>Como preencher sua nota fiscal de serviço</h1>
    <p>A partir de 01/01/2027, a nota pede também os novos impostos: IBS e CBS.</p>
  </div>
  <div class="empresa"><b>{esc(n.emit_nome)}</b> · CNPJ {esc(format_cnpj_cpf(n.emit_cnpj))}<br>Sua atividade: <b>{esc(atividade)}</b></div>
  {aviso_html}
  <h2>Passo a passo: copie estes códigos no Emissor Nacional</h2>
  <table class="passos">{linhas_passos}</table>
  {mudancas_html}
  <div class="outros">{outros_html}</div>
  <h2>Demais campos: marque assim</h2>
  <table class="demais">{demais_html}</table>
  <h2>Por último</h2>
  <ul>
    <li><b>Descrição do serviço:</b> escreva o que você fez, para quem ler entender.</li>
    <li><b>Informações complementares:</b> vencimento, chave Pix ou dados do banco, se quiser.</li>
  </ul>
  <div class="rodape">Ficou em dúvida ou vai fazer um serviço diferente? Fale com o Escritório Contábil antes de emitir. · Emitido em {datetime.now().strftime('%d/%m/%Y')}</div>
</body>
</html>
"""


def _linha_servico(s: ServicoCnae) -> str:
    """Uma combinação completa em marcação aceita tanto pelo HTML quanto pelo ReportLab."""
    esc = html.escape
    r = s.regra
    revisar = " <strong>[CONFIRMAR COM O ESCRITÓRIO]</strong>" if s.revisar else ""
    return (
        f"<strong>CNAE {esc(format_cnae(s.cnae.codigo))}</strong> ({esc(s.cnae.descricao)}): "
        f"LC 116 <strong>{esc(r.item_lc116)}</strong> + NBS <strong>{esc(format_nbs(r.nbs))}</strong> "
        f"({esc(r.desc_nbs)}) • CST {esc(r.cst)} / cClassTrib {esc(r.cclasstrib)} • "
        f"cIndOp {esc(' ou '.join(s.cindops))}{revisar}"
    )


def render_html(
    res: AuditResult,
    tabela: ReformaTabela,
    include_audit_table: bool = True,
    escritorio: marca.Escritorio | None = None,
) -> str:
    """PDF com a identificação do escritório (marca d'água e assinatura), se configurada."""
    return marca.aplicar_no_html(
        _render_documento(res, tabela, include_audit_table),
        escritorio if escritorio is not None else marca.carregar(),
    )


def _render_documento(res: AuditResult, tabela: ReformaTabela, include_audit_table: bool) -> str:
    """Com diagnóstico: PDF técnico do escritório. Sem diagnóstico: PDF simples do cliente."""
    if not include_audit_table:
        return render_client_html(res, tabela)
    n = res.nfse
    esc = html.escape
    is_ideal = res.overall_status == "IDEAL"
    badge_bg = "#EEF6F0" if is_ideal else "#FEF2F2"
    badge_fg = "#1B5E3A" if is_ideal else "#991B1B"
    badge_border = "#A5D6B7" if is_ideal else "#FCA5A5"
    badge_title = (
        "XML JÁ ESTÁ NO PADRÃO IDEAL (SEM ERROS)"
        if is_ideal
        else "DIVERGÊNCIAS ENCONTRADAS — VEJA ONDE ESTÁ O ERRO E QUAL O ACERTO"
    )

    cnae_card_html = ""
    if res.cnpj_info and not res.cnpj_info.erro and res.cnpj_info.cnae_principal:
        cp = res.cnpj_info.cnae_principal
        sec_list = ", ".join(f"{format_cnae(c.codigo)} ({c.descricao})" for c in res.cnpj_info.cnaes_secundarios[:4])
        if len(res.cnpj_info.cnaes_secundarios) > 4:
            sec_list += f" (+{len(res.cnpj_info.cnaes_secundarios) - 4})"
        rec_html = ""
        if res.servicos_cnae:
            padrao, *demais = res.servicos_cnae
            aviso = "" if padrao.cnae.principal else " <em>(o CNAE principal não é o serviço desta guia)</em>"
            demais_html = ""
            if demais:
                linhas = "".join(f"<li>{_linha_servico(s)}</li>" for s in demais)
                demais_html = f"<div style='margin-top:4px;'><strong>Demais atividades de serviço deste CNPJ:</strong><ul style='margin:2px 0 0 16px; padding:0;'>{linhas}</ul></div>"
            rec_html = f"""
            <div style="margin-top:5px; padding-top:4px; border-top:1px dashed #CBD5E1;">
                <div><strong>Combinação padrão desta guia</strong>{aviso}: {_linha_servico(padrao)}</div>
                {demais_html}
            </div>
            """
        cnae_card_html = f"""
        <div class="cnae-card">
            <div><strong>Consulta CNPJ ({esc(res.cnpj_info.fonte)}):</strong> Situação {esc(res.cnpj_info.situacao_cadastral or '-')} •
            <strong>CNAE Principal:</strong> {esc(format_cnae(cp.codigo))} – {esc(cp.descricao)}</div>
            {f'<div style="margin-top:2px; color:#475569;"><strong>CNAEs Secundários:</strong> {esc(sec_list)}</div>' if sec_list else ''}
            {rec_html}
        </div>
        """

    audit_rows_html = ""
    if include_audit_table and n.origem == "XML":
        divergences = [c for c in res.checks if c.status != "OK"]
        fixes_box_html = ""
        if divergences:
            fix_items = []
            for c in divergences:
                tag_cls = "warn" if c.status == "ALERTA" else "err"
                tag_lbl = "ALERTA" if c.status == "ALERTA" else "ERRO / AJUSTAR"
                fix_items.append(
                    f"""
                    <div class="fix-item">
                        <div class="fix-head"><span class="pill {tag_cls}">{tag_lbl}</span> <strong>{esc(c.campo)}</strong></div>
                        <div class="fix-line"><span class="fix-lbl-err">Onde está o erro (XML atual):</span> {esc(c.atual)}</div>
                        <div class="fix-line"><span class="fix-lbl-ok">Qual é o acerto (Padrão Ideal):</span> <strong>{esc(c.ideal)}</strong></div>
                        <div class="fix-note">{esc(c.detalhe)}</div>
                    </div>
                    """
                )
            fixes_box_html = f"""
            <div class="fixes-box">
                <div class="fixes-box-title">Resumo: Onde Está o Erro e Qual o Acerto Recomendado</div>
                {''.join(fix_items)}
            </div>
            """

        rows = []
        for c in res.checks:
            if c.status == "OK":
                st_badge = '<span class="pill ok">IDEAL</span>'
                row_cls = ""
            elif c.status == "ALERTA":
                st_badge = '<span class="pill warn">ALERTA</span>'
                row_cls = ' class="row-warn"'
            else:
                st_badge = '<span class="pill err">AJUSTAR</span>'
                row_cls = ' class="row-err"'
            rows.append(
                f"""
                <tr{row_cls}>
                    <td><strong>{esc(c.campo)}</strong></td>
                    <td>{esc(c.atual)}</td>
                    <td><strong>{esc(c.ideal)}</strong><div class="cell-note">{esc(c.detalhe)}</div></td>
                    <td style="text-align:center;">{st_badge}</td>
                </tr>
                """
            )
        audit_rows_html = f"""
        <div class="section">
            <div class="block-title">Diagnóstico do XML — Erros e Acertos ({esc(n.arquivo)} • NFS-e nº {esc(n.numero_nfse)})</div>
            <div class="status-banner" style="background:{badge_bg}; color:{badge_fg}; border-color:{badge_border};">
                <strong>Resultado:</strong> {esc(badge_title)}
            </div>
            {fixes_box_html}
            <table class="audit-table">
                <thead>
                    <tr>
                        <th style="width:22%;">Campo</th>
                        <th style="width:23%;">Atual no XML (Erro/Atual)</th>
                        <th style="width:43%;">Acerto Recomendado (Padrão Ideal)</th>
                        <th style="width:12%; text-align:center;">Status</th>
                    </tr>
                </thead>
                <tbody>
                    {''.join(rows)}
                </tbody>
            </table>
        </div>
        """

    sections = build_guide_sections(res, tabela)
    blocks_html = []
    for title, highlight, pairs in sections:
        rows_html = "".join(
            f"""
            <tr>
                <td class="col-q">{esc(q)}</td>
                <td class="col-a">{esc(a)}</td>
            </tr>
            """
            for q, a in pairs
        )
        cls = "guide-table highlight-block" if highlight else "guide-table"
        blocks_html.append(
            f"""
            <div class="block-wrap">
                <div class="block-title{' gold' if highlight else ''}">{esc(title)}</div>
                <table class="{cls}">
                    <tbody>
                        {rows_html}
                    </tbody>
                </table>
            </div>
            """
        )

    mun_uf = f"{n.emit_mun}/{n.emit_uf}" if n.emit_uf not in ("", "-") else n.emit_mun

    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8" />
<title>Guia de Emissão NFS-e 2027 - Simples Nacional</title>
<style>
  @page {{
    size: A4;
    margin: 11mm 13mm 10mm 13mm;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: "Times New Roman", Times, Georgia, serif;
    color: #1B2430;
    font-size: 9.5pt;
    line-height: 1.28;
    margin: 0;
  }}
  .header {{
    background: #10243E;
    color: #FFFFFF;
    padding: 13px 18px 11px 18px;
    border-bottom: 3px solid #B89348;
    margin-bottom: 9px;
  }}
  .header-kicker {{
    font-size: 7.5pt;
    letter-spacing: 1.6px;
    text-transform: uppercase;
    color: #DFC388;
    margin-bottom: 3px;
  }}
  .header h1 {{
    margin: 0;
    font-size: 13pt;
    font-weight: 700;
    letter-spacing: 0.3px;
  }}
  .header p {{
    margin: 3px 0 0 0;
    font-size: 8.8pt;
    font-style: italic;
    color: #D7E0EB;
  }}
  .client-card {{
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 6px 18px;
    background: #FAF8F4;
    border: 1px solid #D9CEB8;
    border-left: 4px solid #B89348;
    padding: 6px 12px;
    margin-bottom: 10px;
    font-size: 9pt;
  }}
  .client-card span strong {{
    color: #10243E;
  }}
  .cnae-card {{
    background: #F1F5F9;
    border: 1px solid #CBD5E1;
    border-left: 4px solid #1D4ED8;
    padding: 6px 10px;
    margin-bottom: 9px;
    font-size: 8.3pt;
    color: #1E293B;
  }}
  .block-wrap {{
    margin-bottom: 9px;
    page-break-inside: avoid;
  }}
  .block-title {{
    font-size: 9.2pt;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.25px;
    color: #10243E;
    border-bottom: 1.5px solid #10243E;
    padding-bottom: 2px;
    margin-bottom: 4px;
  }}
  .block-title.gold {{
    color: #7A5A1E;
    border-bottom-color: #B89348;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
  }}
  .guide-table td {{
    border-bottom: 1px solid #E5E7EB;
    padding: 4px 8px;
    vertical-align: top;
    font-size: 9pt;
    overflow-wrap: break-word;
    word-wrap: break-word;
  }}
  .guide-table tr:nth-child(even) td {{
    background: #FAFAFA;
  }}
  .guide-table.highlight-block {{
    border: 1px solid #DFD2B7;
  }}
  .guide-table.highlight-block td {{
    background: #FCFBF8;
    border-bottom: 1px solid #EAE2D0;
  }}
  .guide-table.highlight-block tr:nth-child(even) td {{
    background: #F7F3EA;
  }}
  .col-q {{
    width: 44%;
    font-weight: 700;
    color: #10243E;
  }}
  .col-a {{
    width: 56%;
    color: #1F2937;
  }}
  .highlight-block .col-a {{
    font-weight: 700;
    color: #10243E;
  }}
  .section {{
    margin-bottom: 10px;
    page-break-inside: avoid;
  }}
  .status-banner {{
    border: 1px solid;
    padding: 5px 10px;
    margin-bottom: 6px;
    font-size: 8.8pt;
  }}
  .audit-table th, .audit-table td {{
    border: 1px solid #CBD5E1;
    padding: 4px 6px;
    font-size: 8.2pt;
    text-align: left;
    vertical-align: top;
    overflow-wrap: break-word;
    word-wrap: break-word;
  }}
  .audit-table th {{
    background: #EEF2F6;
    color: #10243E;
  }}
  .audit-table tr.row-err td {{
    background: #FEF2F2;
  }}
  .audit-table tr.row-warn td {{
    background: #FFFBEB;
  }}
  .cell-note {{
    margin-top: 2px;
    font-size: 7.5pt;
    color: #475569;
  }}
  .fixes-box {{
    background: #FFF8F6;
    border: 1px solid #FCA5A5;
    border-left: 4px solid #B91C1C;
    padding: 6px 9px;
    margin-bottom: 7px;
  }}
  .fixes-box-title {{
    font-size: 8.8pt;
    font-weight: 700;
    color: #991B1B;
    margin-bottom: 4px;
    text-transform: uppercase;
  }}
  .fix-item {{
    padding: 4px 0;
    border-top: 1px dashed #FECACA;
    font-size: 8.4pt;
  }}
  .fix-item:first-of-type {{
    border-top: none;
  }}
  .fix-head {{
    margin-bottom: 2px;
    color: #10243E;
  }}
  .fix-line {{
    margin-left: 2px;
  }}
  .fix-lbl-err {{
    font-weight: 700;
    color: #991B1B;
  }}
  .fix-lbl-ok {{
    font-weight: 700;
    color: #166534;
  }}
  .fix-note {{
    margin-left: 2px;
    font-size: 7.8pt;
    color: #475569;
    font-style: italic;
  }}
  .pill {{
    display: inline-block;
    padding: 1px 6px;
    border-radius: 2px;
    font-weight: 700;
    font-size: 7.4pt;
  }}
  .pill.ok {{ background: #E6F4EA; color: #1B5E3A; }}
  .pill.err {{ background: #FCE8E6; color: #991B1B; }}
  .pill.warn {{ background: #FEF3C7; color: #8A5300; }}
  .footer {{
    margin-top: 8px;
    border-top: 1px solid #D9CEB8;
    padding-top: 4px;
    display: flex;
    justify-content: space-between;
    font-size: 7.8pt;
    font-style: italic;
    color: #5B6470;
  }}
</style>
</head>
<body>
  <div class="header">
    <div class="header-kicker">Orientação Fiscal • Emissor Nacional de NFS-e</div>
    <h1>INFORMAÇÕES OBRIGATÓRIAS PARA EMISSÃO DE NFS-e (A PARTIR DE 01/01/2027)</h1>
    <p>Roteiro Padrão para Empresas Optantes pelo Simples Nacional</p>
  </div>

  <div class="client-card">
    <span><strong>Empresa:</strong> {esc(n.emit_nome)}</span>
    <span><strong>CNPJ:</strong> {esc(format_cnpj_cpf(n.emit_cnpj))}</span>
    <span><strong>Município:</strong> {esc(mun_uf)}</span>
  </div>

  {cnae_card_html}

  {audit_rows_html}

  {''.join(blocks_html)}

  <div class="footer">
    <span>Em caso de dúvida sobre a alíquota do Simples Nacional ou mudança de atividade, consulte o Escritório Contábil.</span>
    <span>Emitido em {datetime.now().strftime('%d/%m/%Y')}</span>
  </div>
</body>
</html>
"""


def find_browser_executable() -> Path | None:
    candidates: list[Path] = list(EDGE_PATHS)
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        la = Path(local_app)
        candidates.extend(
            [
                la / "Microsoft" / "Edge" / "Application" / "msedge.exe",
                la / "Google" / "Chrome" / "Application" / "chrome.exe",
                la / "BraveSoftware" / "Brave-Browser" / "Application" / "brave.exe",
            ]
        )

    for cmd_name in ("msedge", "chrome", "brave"):
        found = shutil.which(cmd_name)
        if found:
            candidates.append(Path(found))

    if sys.platform == "win32":
        try:
            import winreg

            for root_hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                for exe_name in ("msedge.exe", "chrome.exe"):
                    subkey = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe_name}"
                    try:
                        with winreg.OpenKey(root_hive, subkey) as key:
                            val, _ = winreg.QueryValueEx(key, "")
                            if val:
                                candidates.append(Path(val))
                    except OSError:
                        pass
        except Exception:  # noqa: BLE001
            pass

    for p in candidates:
        try:
            if p.exists():
                return p
        except OSError:
            continue
    return None


def _resolve_writable_pdf_target(pdf_path: Path) -> Path:
    """Garante destino gravável; se o arquivo estiver aberto em outro programa, usa sufixo numérico."""
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if not pdf_path.exists():
        return pdf_path
    try:
        with open(pdf_path, "ab"):
            return pdf_path
    except OSError:
        for idx in range(2, 100):
            alt = pdf_path.with_name(f"{pdf_path.stem} ({idx}){pdf_path.suffix}")
            if not alt.exists():
                return alt
            try:
                with open(alt, "ab"):
                    return alt
            except OSError:
                continue
        return pdf_path


def _export_pdf_via_browser(browser: Path, html_content: str, out_pdf: Path) -> bool:
    """Tenta gerar PDF usando Edge/Chrome headless com perfil temporário isolado."""
    with tempfile.TemporaryDirectory(prefix="auditor_nfse_pdf_") as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        tmp_html = tmp_dir / "documento.html"
        tmp_pdf = tmp_dir / "saida.pdf"
        user_data = tmp_dir / "browser_profile"
        user_data.mkdir(parents=True, exist_ok=True)
        tmp_html.write_text(html_content, encoding="utf-8")

        base_flags = [
            "--disable-gpu",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-extensions",
            "--disable-background-networking",
            "--allow-file-access-from-files",
            "--no-pdf-header-footer",
            f"--user-data-dir={user_data}",
            f"--print-to-pdf={tmp_pdf}",
            tmp_html.resolve().as_uri(),
        ]
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

        for headless_flag in ("--headless=new", "--headless"):
            for extra in ([], ["--no-sandbox"]):
                cmd = [str(browser), headless_flag, *extra, *base_flags]
                try:
                    proc = subprocess.run(
                        cmd,
                        capture_output=True,
                        text=True,
                        timeout=35,
                        creationflags=creation_flags,
                    )
                except (OSError, subprocess.SubprocessError):
                    continue
                if proc.returncode == 0 and tmp_pdf.exists() and tmp_pdf.stat().st_size > 0:
                    shutil.copyfile(tmp_pdf, out_pdf)
                    return True
    return False


def _export_pdf_reportlab(
    out_pdf: Path,
    res: AuditResult | None = None,
    tabela: ReformaTabela | None = None,
    include_audit_table: bool = False,
    html_content: str = "",
) -> Path:
    """Gerador PDF nativo em Python (ReportLab), usado como fallback confiável sem depender de navegador."""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    navy = colors.HexColor("#10243E")
    gold = colors.HexColor("#B89348")
    gold_dark = colors.HexColor("#7A5A1E")
    cream = colors.HexColor("#FAF8F4")
    cream_border = colors.HexColor("#D9CEB8")
    hl_bg = colors.HexColor("#FCFBF8")
    hl_alt = colors.HexColor("#F7F3EA")
    hl_border = colors.HexColor("#DFD2B7")
    text_dark = colors.HexColor("#1B2430")
    muted = colors.HexColor("#5B6470")
    border_gray = colors.HexColor("#E5E7EB")

    doc = SimpleDocTemplate(
        str(out_pdf),
        pagesize=A4,
        leftMargin=13 * mm,
        rightMargin=13 * mm,
        topMargin=11 * mm,
        bottomMargin=10 * mm,
        title="Guia de Emissão NFS-e 2027 - Simples Nacional",
    )
    avail_w = doc.width

    st_kicker = ParagraphStyle("Kicker", fontName="Times-Roman", fontSize=7.5, leading=10, textColor=colors.HexColor("#DFC388"))
    st_title = ParagraphStyle("Title", fontName="Times-Bold", fontSize=12.5, leading=15, textColor=colors.white)
    st_sub = ParagraphStyle("Sub", fontName="Times-Italic", fontSize=8.8, leading=11, textColor=colors.HexColor("#D7E0EB"))
    st_card = ParagraphStyle("Card", fontName="Times-Roman", fontSize=9, leading=12, textColor=text_dark)
    st_blk = ParagraphStyle("Blk", fontName="Times-Bold", fontSize=9.2, leading=12, textColor=navy)
    st_blk_gold = ParagraphStyle("BlkGold", fontName="Times-Bold", fontSize=9.2, leading=12, textColor=gold_dark)
    st_q = ParagraphStyle("Q", fontName="Times-Bold", fontSize=8.8, leading=11.5, textColor=navy)
    st_a = ParagraphStyle("A", fontName="Times-Roman", fontSize=8.8, leading=11.5, textColor=colors.HexColor("#1F2937"))
    st_a_hl = ParagraphStyle("AHL", fontName="Times-Bold", fontSize=8.8, leading=11.5, textColor=navy)
    st_tbl_h = ParagraphStyle("TH", fontName="Times-Bold", fontSize=8.2, leading=10.5, textColor=navy)
    st_tbl_c = ParagraphStyle("TC", fontName="Times-Roman", fontSize=8.0, leading=10.5, textColor=text_dark)
    st_foot = ParagraphStyle("Foot", fontName="Times-Italic", fontSize=7.8, leading=10, textColor=muted)

    story: list[Any] = []
    esc = html.escape

    header_tbl = Table(
        [
            [
                [
                    Paragraph("ORIENTAÇÃO FISCAL • EMISSOR NACIONAL DE NFS-E", st_kicker),
                    Paragraph("INFORMAÇÕES OBRIGATÓRIAS PARA EMISSÃO DE NFS-e (A PARTIR DE 01/01/2027)", st_title),
                    Paragraph("Roteiro Padrão para Empresas Optantes pelo Simples Nacional", st_sub),
                ]
            ]
        ],
        colWidths=[avail_w],
    )
    header_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), navy),
                ("LINEBELOW", (0, 0), (-1, -1), 2.5, gold),
                ("LEFTPADDING", (0, 0), (-1, -1), 12),
                ("RIGHTPADDING", (0, 0), (-1, -1), 12),
                ("TOPPADDING", (0, 0), (-1, -1), 9),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
            ]
        )
    )
    story.append(header_tbl)
    story.append(Spacer(1, 6))

    if res is None or tabela is None:
        clean_lines = [ln.strip() for ln in re.sub(r"<[^>]+>", "\n", html_content).splitlines() if ln.strip()]
        for ln in clean_lines[:120]:
            story.append(Paragraph(esc(ln), st_a))
            story.append(Spacer(1, 3))
        pagina = marca.montar_reportlab(marca.carregar())
        doc.build(story, onFirstPage=pagina, onLaterPages=pagina)
        return out_pdf

    n = res.nfse
    mun_uf = f"{n.emit_mun}/{n.emit_uf}" if n.emit_uf not in ("", "-") else n.emit_mun
    card_html = (
        f"<b>Empresa:</b> {esc(n.emit_nome)} &nbsp;&nbsp;&nbsp; "
        f"<b>CNPJ:</b> {esc(format_cnpj_cpf(n.emit_cnpj))} &nbsp;&nbsp;&nbsp; "
        f"<b>Município:</b> {esc(mun_uf)}"
    )
    card_tbl = Table([[Paragraph(card_html, st_card)]], colWidths=[avail_w])
    card_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), cream),
                ("BOX", (0, 0), (-1, -1), 0.7, cream_border),
                ("LINEBEFORE", (0, 0), (0, -1), 3.0, gold),
                ("LEFTPADDING", (0, 0), (-1, -1), 9),
                ("RIGHTPADDING", (0, 0), (-1, -1), 9),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.append(card_tbl)
    story.append(Spacer(1, 5))

    if res.cnpj_info and not res.cnpj_info.erro and res.cnpj_info.cnae_principal:
        cp = res.cnpj_info.cnae_principal
        cnae_lines = [
            f"<b>Consulta CNPJ ({esc(res.cnpj_info.fonte)}):</b> Situação {esc(res.cnpj_info.situacao_cadastral or '-')} • "
            f"<b>CNAE Principal:</b> {esc(format_cnae(cp.codigo))} – {esc(cp.descricao)}"
        ]
        if res.cnpj_info.cnaes_secundarios:
            sec_txt = ", ".join(f"{format_cnae(c.codigo)} ({c.descricao})" for c in res.cnpj_info.cnaes_secundarios[:4])
            if len(res.cnpj_info.cnaes_secundarios) > 4:
                sec_txt += f" (+{len(res.cnpj_info.cnaes_secundarios) - 4})"
            cnae_lines.append(f"<font color='#475569'><b>CNAEs Secundários:</b> {esc(sec_txt)}</font>")
        for pos, srv in enumerate(res.servicos_cnae):
            rotulo = "Combinação padrão desta guia" if pos == 0 else "Outra atividade"
            texto = _linha_servico(srv).replace("<strong>", "<b>").replace("</strong>", "</b>")
            cnae_lines.append(f"<b>{rotulo}:</b> {texto}")
        cnae_tbl = Table([[Paragraph("<br/>".join(cnae_lines), st_tbl_c)]], colWidths=[avail_w])
        cnae_tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F1F5F9")),
                    ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#CBD5E1")),
                    ("LINEBEFORE", (0, 0), (0, -1), 3.0, colors.HexColor("#1D4ED8")),
                    ("LEFTPADDING", (0, 0), (-1, -1), 8),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(cnae_tbl)
        story.append(Spacer(1, 6))
    else:
        story.append(Spacer(1, 2))

    if include_audit_table and n.origem == "XML":
        is_ideal = res.overall_status == "IDEAL"
        banner_bg = colors.HexColor("#EEF6F0" if is_ideal else "#FEF2F2")
        banner_bd = colors.HexColor("#A5D6B7" if is_ideal else "#FCA5A5")
        banner_txt = (
            "XML JÁ ESTÁ NO PADRÃO IDEAL (SEM ERROS)"
            if is_ideal
            else "DIVERGÊNCIAS ENCONTRADAS — VEJA ONDE ESTÁ O ERRO E QUAL O ACERTO"
        )
        story.append(Paragraph(f"DIAGNÓSTICO DO XML — ERROS E ACERTOS ({esc(n.arquivo)} • NFS-e nº {esc(n.numero_nfse)})", st_blk))
        story.append(Spacer(1, 3))
        btbl = Table([[Paragraph(f"<b>Resultado:</b> {esc(banner_txt)}", st_card)]], colWidths=[avail_w])
        btbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), banner_bg),
                    ("BOX", (0, 0), (-1, -1), 0.7, banner_bd),
                    ("LEFTPADDING", (0, 0), (-1, -1), 8),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(btbl)
        story.append(Spacer(1, 4))

        divergences = [c for c in res.checks if c.status != "OK"]
        if divergences:
            fix_rows: list[list[Any]] = [
                [Paragraph("<b>RESUMO: ONDE ESTÁ O ERRO E QUAL O ACERTO RECOMENDADO</b>", ParagraphStyle("FixH", parent=st_tbl_h, textColor=colors.HexColor("#991B1B")))]
            ]
            for c in divergences:
                tag_lbl = "ALERTA" if c.status == "ALERTA" else "ERRO / AJUSTAR"
                txt = (
                    f"<b>[{tag_lbl}] {esc(c.campo)}</b><br/>"
                    f"<font color='#991B1B'><b>Onde está o erro (XML atual):</b></font> {esc(c.atual)}<br/>"
                    f"<font color='#166534'><b>Qual é o acerto (Padrão Ideal):</b></font> <b>{esc(c.ideal)}</b><br/>"
                    f"<i><font color='#475569'>{esc(c.detalhe)}</font></i>"
                )
                fix_rows.append([Paragraph(txt, st_tbl_c)])
            ftbl = Table(fix_rows, colWidths=[avail_w])
            ftbl.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFF8F6")),
                        ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#FCA5A5")),
                        ("LINEBEFORE", (0, 0), (0, -1), 3.0, colors.HexColor("#B91C1C")),
                        ("LINEBELOW", (0, 0), (-1, -2), 0.4, colors.HexColor("#FECACA")),
                        ("LEFTPADDING", (0, 0), (-1, -1), 8),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                        ("TOPPADDING", (0, 0), (-1, -1), 4),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ]
                )
            )
            story.append(ftbl)
            story.append(Spacer(1, 5))

        audit_data = [
            [
                Paragraph("Campo", st_tbl_h),
                Paragraph("Atual no XML (Erro/Atual)", st_tbl_h),
                Paragraph("Acerto Recomendado (Padrão Ideal)", st_tbl_h),
                Paragraph("Status", st_tbl_h),
            ]
        ]
        row_bgs: list[tuple[int, Any]] = []
        for idx, c in enumerate(res.checks, 1):
            lbl = "IDEAL" if c.status == "OK" else ("ALERTA" if c.status == "ALERTA" else "AJUSTAR")
            if c.status == "AJUSTE":
                row_bgs.append((idx, colors.HexColor("#FEF2F2")))
            elif c.status == "ALERTA":
                row_bgs.append((idx, colors.HexColor("#FFFBEB")))
            ideal_html = f"<b>{esc(c.ideal)}</b><br/><font size='7.2' color='#475569'>{esc(c.detalhe)}</font>"
            audit_data.append(
                [
                    Paragraph(f"<b>{esc(c.campo)}</b>", st_tbl_c),
                    Paragraph(esc(c.atual), st_tbl_c),
                    Paragraph(ideal_html, st_tbl_c),
                    Paragraph(f"<b>{lbl}</b>", st_tbl_c),
                ]
            )
        atbl = Table(
            audit_data,
            colWidths=[avail_w * 0.22, avail_w * 0.23, avail_w * 0.43, avail_w * 0.12],
            repeatRows=1,
        )
        atbl_style: list[Any] = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EEF2F6")),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]
        for row_idx, bg_col in row_bgs:
            atbl_style.append(("BACKGROUND", (0, row_idx), (-1, row_idx), bg_col))
        atbl.setStyle(TableStyle(atbl_style))
        story.append(atbl)
        story.append(Spacer(1, 8))

    for title, highlight, pairs in build_guide_sections(res, tabela):
        title_tbl = Table([[Paragraph(esc(title.upper()), st_blk_gold if highlight else st_blk)]], colWidths=[avail_w])
        title_tbl.setStyle(
            TableStyle(
                [
                    ("LINEBELOW", (0, 0), (-1, -1), 1.2, gold if highlight else navy),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ]
            )
        )
        story.append(title_tbl)
        story.append(Spacer(1, 3))

        rows_data = [
            [Paragraph(esc(q), st_q), Paragraph(esc(a), st_a_hl if highlight else st_a)]
            for q, a in pairs
        ]
        gtbl = Table(rows_data, colWidths=[avail_w * 0.44, avail_w * 0.56])
        style_cmds: list[Any] = [
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ]
        if highlight:
            style_cmds.append(("BOX", (0, 0), (-1, -1), 0.7, hl_border))
        for idx in range(len(rows_data)):
            if highlight:
                bg = hl_alt if idx % 2 == 1 else hl_bg
                line_col = colors.HexColor("#EAE2D0")
            else:
                bg = colors.HexColor("#FAFAFA") if idx % 2 == 1 else colors.white
                line_col = border_gray
            style_cmds.append(("BACKGROUND", (0, idx), (-1, idx), bg))
            style_cmds.append(("LINEBELOW", (0, idx), (-1, idx), 0.5, line_col))
        gtbl.setStyle(TableStyle(style_cmds))
        story.append(gtbl)
        story.append(Spacer(1, 7))

    foot_tbl = Table(
        [
            [
                Paragraph(
                    "Em caso de dúvida sobre a alíquota do Simples Nacional ou mudança de atividade, consulte o Escritório Contábil.",
                    st_foot,
                ),
                Paragraph(f"Emitido em {datetime.now().strftime('%d/%m/%Y')}", ParagraphStyle("FootR", parent=st_foot, alignment=2)),
            ]
        ],
        colWidths=[avail_w * 0.78, avail_w * 0.22],
    )
    foot_tbl.setStyle(
        TableStyle(
            [
                ("LINEABOVE", (0, 0), (-1, -1), 0.7, cream_border),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(foot_tbl)

    pagina = marca.montar_reportlab(marca.carregar())
    doc.build(story, onFirstPage=pagina, onLaterPages=pagina)
    return out_pdf


def export_pdf(
    html_content: str,
    pdf_path: Path,
    res: AuditResult | None = None,
    tabela: ReformaTabela | None = None,
    include_audit_table: bool = False,
) -> Path:
    target = _resolve_writable_pdf_target(pdf_path)

    browser = find_browser_executable()
    if browser is not None:
        try:
            if _export_pdf_via_browser(browser, html_content, target):
                return target
        except Exception:  # noqa: BLE001
            pass

    return _export_pdf_reportlab(
        target,
        res=res,
        tabela=tabela,
        include_audit_table=include_audit_table,
        html_content=html_content,
    )


def sanitize_filename(name: str, max_len: int = 90) -> str:
    """Remove caracteres inválidos para nomes de arquivo no Windows mantendo leitura clara."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', " ", name or "")
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if not cleaned:
        return "Empresa"
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" .")
    return cleaned or "Empresa"


def build_client_pdf_filename(nfse: NFSeData, fallback_stem: str = "Guia", include_cnpj: bool = False) -> str:
    """Monta o nome do PDF separado pelo nome da empresa (com CNPJ opcional para desempate)."""
    raw_name = (nfse.emit_nome or "").strip()
    base = fallback_stem if raw_name in ("", "-") else raw_name
    safe_name = sanitize_filename(base, max_len=90)
    cnpj_digits = only_digits(nfse.emit_cnpj)
    if include_cnpj and cnpj_digits:
        return f"{safe_name} - {cnpj_digits}.pdf"
    if raw_name in ("", "-") and cnpj_digits:
        return f"{safe_name} - {cnpj_digits}.pdf"
    return f"{safe_name}.pdf"


def find_xml_files(root_dir: Path, recursive: bool = True) -> list[Path]:
    """Localiza arquivos .xml em uma pasta (ou recursivamente a partir da pasta raiz)."""
    iterator = root_dir.rglob("*") if recursive else root_dir.iterdir()
    return sorted(p for p in iterator if p.is_file() and p.suffix.lower() == ".xml")


@dataclass
class BatchExportSummary:
    total_xmls: int = 0
    ideal_count: int = 0
    incorrect_count: int = 0
    duplicate_cnpj_skipped: int = 0
    ignored_invalid_count: int = 0
    ignored_events_count: int = 0
    total_companies: int = 0
    cancelled: bool = False
    generated_pdfs: list[Path] = field(default_factory=list)
    generated_items: list[tuple[str, Path]] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    output_dir: Path | None = None


def run_incorrect_batch_export(
    root_dir: Path,
    output_dir: Path,
    tabela: ReformaTabela,
    include_audit_table: bool = True,
    recursive: bool = True,
    check_cnpj: bool = True,
    progress_cb: Callable[[str, int, int, str, str], None] | None = None,
    cancel_event: Any = None,
) -> BatchExportSummary:
    """
    Fase 1: Varre os XMLs da pasta raiz, descarta eventos e notas inválidas
    (canceladas, substituídas ou com cStat inválido), ignora as conformes (IDEAL)
    e deduplica pelo CNPJ do prestador (puxando sempre o nome da empresa).
    Fase 2: Ordena por nome da empresa e gera PDFs individuais (1/N, 2/N, ...)
    mostrando onde está o erro e qual o acerto recomendado.
    """
    xml_files = find_xml_files(root_dir, recursive=recursive)
    summary = BatchExportSummary(total_xmls=len(xml_files), output_dir=output_dir)
    invalidated_keys: set[str] = set()
    valid_candidates: list[tuple[Path, NFSeData]] = []

    for idx, xf in enumerate(xml_files, 1):
        if cancel_event is not None and cancel_event.is_set():
            summary.cancelled = True
            return summary
        try:
            cls = classify_nfse_xml(xf)
            if cls.kind == "EVENT":
                summary.ignored_events_count += 1
                if cls.cancelled_key:
                    invalidated_keys.add(cls.cancelled_key)
                if progress_cb:
                    progress_cb("scan", idx, len(xml_files), xf.name, "Evento (ignorado)")
                continue

            if cls.kind != "NFSE" or cls.nfse is None:
                summary.ignored_invalid_count += 1
                if progress_cb:
                    progress_cb("scan", idx, len(xml_files), xf.name, "XML não é NFS-e (ignorado)")
                continue

            nfse = cls.nfse
            company_label = nfse.emit_nome if nfse.emit_nome not in ("", "-") else xf.stem
            if progress_cb:
                progress_cb("scan", idx, len(xml_files), xf.name, company_label)

            if nfse.ch_substda:
                invalidated_keys.add(nfse.ch_substda)

            if nfse.invalid_reason:
                summary.ignored_invalid_count += 1
                continue

            valid_candidates.append((xf, nfse))
        except Exception as exc:  # noqa: BLE001
            if progress_cb:
                progress_cb("scan", idx, len(xml_files), xf.name, xf.stem)
            summary.errors.append(f"{xf.name}: {exc}")

    seen_cnpjs: dict[str, list[tuple[Path, NFSeData, AuditResult]]] = {}
    unnamed_targets: list[tuple[Path, NFSeData, AuditResult]] = []

    usados: dict[str, list[str]] = {}
    for _xf, nota_valida in valid_candidates:
        if nota_valida.ch_nfse and nota_valida.ch_nfse in invalidated_keys:
            continue
        item = ctribnac_to_lc116_key(nota_valida.ctrib_nac)
        usados.setdefault(only_digits(nota_valida.emit_cnpj), []).append(item)

    for xf, nfse in valid_candidates:
        if cancel_event is not None and cancel_event.is_set():
            summary.cancelled = True
            return summary

        if nfse.ch_nfse and nfse.ch_nfse in invalidated_keys:
            summary.ignored_invalid_count += 1
            continue

        cnpj_info: CnpjInfo | None = None
        if check_cnpj and len(only_digits(nfse.emit_cnpj)) == 14:
            cnpj_info = fetch_cnpj_info(nfse.emit_cnpj)
            if nfse.emit_nome in ("", "-") and cnpj_info.razao_social:
                nfse.emit_nome = cnpj_info.razao_social

        res = audit_nfse(
            nfse, tabela, cnpj_info=cnpj_info, check_cnpj=False,
            itens_usados=usados.get(only_digits(nfse.emit_cnpj)),
        )
        if res.overall_status == "IDEAL":
            summary.ideal_count += 1
            continue

        summary.incorrect_count += 1
        cnpj_key = only_digits(nfse.emit_cnpj)
        if cnpj_key:
            if cnpj_key in seen_cnpjs:
                summary.duplicate_cnpj_skipped += 1
            seen_cnpjs.setdefault(cnpj_key, []).append((xf, nfse, res))
        else:
            unnamed_targets.append((xf, nfse, res))

    escolhidos = []
    for cnpj_key, itens in seen_cnpjs.items():
        res_guia = escolher_nota_do_guia([x[2] for x in itens], usados.get(cnpj_key))
        xf, nfse, res = next(x for x in itens if x[2] is res_guia)
        if nfse.emit_nome in ("", "-"):
            nfse.emit_nome = next((x[1].emit_nome for x in itens if x[1].emit_nome not in ("", "-")), nfse.emit_nome)
        escolhidos.append((xf, nfse, res))

    pending_targets = escolhidos + unnamed_targets
    pending_targets.sort(
        key=lambda item: (
            (item[1].emit_nome if item[1].emit_nome not in ("", "-") else item[0].stem).casefold(),
            only_digits(item[1].emit_cnpj),
        )
    )
    summary.total_companies = len(pending_targets)

    # Verifica nomes repetidos entre CNPJs distintos para desempatar com CNPJ só quando necessário
    name_counts: dict[str, int] = {}
    for xf, nfse, _res in pending_targets:
        base_name = build_client_pdf_filename(nfse, xf.stem, include_cnpj=False).casefold()
        name_counts[base_name] = name_counts.get(base_name, 0) + 1

    for idx, (xf, nfse, res) in enumerate(pending_targets, 1):
        if cancel_event is not None and cancel_event.is_set():
            summary.cancelled = True
            break
        company_label = nfse.emit_nome if nfse.emit_nome not in ("", "-") else xf.stem
        if progress_cb:
            progress_cb("pdf", idx, summary.total_companies, xf.name, company_label)
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
            base_key = build_client_pdf_filename(nfse, xf.stem, include_cnpj=False).casefold()
            need_cnpj = name_counts.get(base_key, 0) > 1
            pdf_name = build_client_pdf_filename(nfse, xf.stem, include_cnpj=need_cnpj)
            pdf_out = export_pdf(
                render_html(res, tabela, include_audit_table=False),
                output_dir / pdf_name,
                res=res,
                tabela=tabela,
                include_audit_table=False,
            )
            if include_audit_table:
                export_pdf(
                    render_html(res, tabela, include_audit_table=True),
                    output_dir / "Escritorio" / pdf_name,
                    res=res,
                    tabela=tabela,
                    include_audit_table=True,
                )
            summary.generated_pdfs.append(pdf_out)
            summary.generated_items.append((company_label, pdf_out))
        except Exception as exc:  # noqa: BLE001
            summary.errors.append(f"{company_label} ({xf.name}): {exc}")

    return summary


def print_console_report(res: AuditResult, pdf_path: Path | None) -> None:
    n = res.nfse
    print("=" * 80)
    if n.origem == "XML":
        print(f"ARQUIVO: {n.arquivo} | NFS-e: {n.numero_nfse} | Emissão: {n.data_emissao}")
    print(f"PRESTADOR: {n.emit_nome} ({format_cnpj_cpf(n.emit_cnpj)}) - {n.emit_mun}")
    print("-" * 80)
    if res.overall_status == "IDEAL":
        print("RESULTADO: [CONFORME] Este documento já está no padrão IDEAL pela tabela REF.T!")
    else:
        print("RESULTADO: [AJUSTES NECESSÁRIOS] Foram encontradas divergências em relação à tabela REF.T:")
    print()
    for c in res.checks:
        print(f"  [{c.status}] {c.campo}")
        print(f"      Atual : {c.atual}")
        print(f"      Ideal : {c.ideal}")
        print(f"      Motivo: {c.detalhe}")
    if res.notes:
        print("\nObservações:")
        for note in res.notes:
            print(f"  - {note}")
    if pdf_path:
        print(f"\nPDF gerado com sucesso em: {pdf_path}")
    print("=" * 80)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Audita XML de NFS-e contra a tabela da Reforma Tributária (REF.T) e gera guia em PDF."
    )
    parser.add_argument("entrada", nargs="?", help="Caminho de um arquivo .xml ou pasta contendo XMLs.")
    parser.add_argument("--excel", default=str(DEFAULT_EXCEL), help="Caminho da planilha Tabela-cClassTrib-CST-IBS-CBS-Servicos.xlsx")
    parser.add_argument("--saida-pdf", help="Caminho do PDF de saída (quando houver 1 entrada).")
    parser.add_argument("--pasta-pdf", default=str(DEFAULT_OUTPUT_DIR), help="Pasta padrão para salvar os PDFs gerados.")
    parser.add_argument("--sem-pdf", action="store_true", help="Apenas exibe a auditoria no terminal, sem gerar PDF.")
    parser.add_argument("--incluir-diagnostico", action="store_true", help="Inclui quadro técnico de conferência do XML no PDF.")
    parser.add_argument("--sem-cnpj", action="store_true", help="Não consulta o CNAE do CNPJ (usa só os códigos da nota).")
    # Modo manual (sem XML), útil para montar guia de preenchimento por CNAE/serviço
    parser.add_argument("--lc116", help="Código LC 116 manual (ex: 17.19.01 ou 17.06).")
    parser.add_argument("--nbs", help="Código NBS manual (ex: 113022100).")
    parser.add_argument("--empresa", default="EMPRESA MODELO LTDA", help="Nome da empresa (modo manual).")
    parser.add_argument("--cnpj", default="", help="CNPJ da empresa (modo manual).")
    parser.add_argument("--municipio", default="Cidade Exemplo", help="Município do emitente (modo manual).")
    parser.add_argument("--aliquota-sn", default="", help="Alíquota do Simples Nacional (modo manual).")

    args = parser.parse_args()
    tabela = ReformaTabela(Path(args.excel))

    if args.lc116 or args.nbs:
        nfse = NFSeData(
            origem="MANUAL",
            emit_nome=args.empresa,
            emit_cnpj=args.cnpj,
            emit_mun=args.municipio,
            ctrib_nac=only_digits(args.lc116),
            cnbs=only_digits(args.nbs),
            p_tot_trib_sn=args.aliquota_sn,
            has_ibscbs=True,
        )
        res = audit_nfse(nfse, tabela)
        pdf_out = None
        if not args.sem_pdf:
            slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", args.empresa).strip("_") or "guia"
            target = Path(args.saida_pdf) if args.saida_pdf else Path(args.pasta_pdf) / f"Guia_2027_{slug}.pdf"
            pdf_out = export_pdf(
                render_html(res, tabela, include_audit_table=args.incluir_diagnostico),
                target,
                res=res,
                tabela=tabela,
                include_audit_table=args.incluir_diagnostico,
            )
        print_console_report(res, pdf_out)
        return 0

    if not args.entrada:
        parser.print_help()
        return 1

    target_in = Path(args.entrada)
    if not target_in.exists():
        print(f"Erro: caminho não encontrado: {target_in}", file=sys.stderr)
        return 1

    xml_files = sorted(target_in.glob("*.xml")) if target_in.is_dir() else [target_in]
    if not xml_files:
        print(f"Nenhum arquivo .xml encontrado em {target_in}", file=sys.stderr)
        return 1

    for xf in xml_files:
        nfse = parse_nfse_xml(xf)
        res = audit_nfse(nfse, tabela, check_cnpj=not args.sem_cnpj)
        pdf_out = None
        if not args.sem_pdf:
            if args.saida_pdf and len(xml_files) == 1:
                pdf_target = Path(args.saida_pdf)
            else:
                pdf_target = Path(args.pasta_pdf) / f"Auditoria_Guia_{xf.stem}.pdf"
            pdf_out = export_pdf(
                render_html(res, tabela, include_audit_table=args.incluir_diagnostico),
                pdf_target,
                res=res,
                tabela=tabela,
                include_audit_table=args.incluir_diagnostico,
            )
        print_console_report(res, pdf_out)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
