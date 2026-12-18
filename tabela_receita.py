"""Gera a planilha de referência do VHM a partir dos dados públicos da Receita Federal.

Fonte: repositório oficial da calculadora da Reforma Tributária
    https://github.com/ReceitaFederal/calculadora-rtc-regime-regular  (licença MIT)

Os dados estão em scripts SQL (Flyway, SQLite). Este script:
  1. baixa a pasta flyway/sql de um commit do repositório (ou usa uma cópia local);
  2. aplica os scripts na ordem, como a própria Receita faz, num banco SQLite temporário;
  3. extrai as combinações vigentes numa data de referência e grava o .xlsx no formato do VHM.

No programa: Configurações → "Atualizar tabela da Receita". Pela linha de comando:
    python tabela_receita.py                       # último commit, vigência de hoje
    python tabela_receita.py --data 2027-01-01     # vigência em outra data
    python tabela_receita.py --commit 0d4b073...   # commit específico
    python tabela_receita.py --sql-local pasta     # pasta que contém flyway/sql (sem internet)
"""
from __future__ import annotations

import argparse
import json
import re
import sqlite3
import sys
import tempfile
import urllib.request
from datetime import date, datetime
from pathlib import Path

from typing import Callable

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

REPO = "ReceitaFederal/calculadora-rtc-regime-regular"
RAIZ = Path(__file__).resolve().parent
SAIDA_PADRAO = RAIZ / "REF.T" / "tabela_reforma_receita.xlsx"
AVISO_MIT = (
    "MIT License — Copyright (c) 2026 Receita Federal do Brasil. "
    "Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated "
    "documentation files (the \"Software\"), to deal in the Software without restriction, including without limitation "
    "the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to "
    "permit persons to whom the Software is furnished to do so, subject to the following conditions: The above copyright "
    "notice and this permission notice shall be included in all copies or substantial portions of the Software. "
    "THE SOFTWARE IS PROVIDED \"AS IS\", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO "
    "THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE "
    "AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, "
    "TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE."
)


# ----------------------------------------------------------------------------- download
def _get(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "VHM-gerador-planilha"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return resp.read()


def baixar_sql(commit: str, destino: Path, progresso: Callable[[str], None] | None = None) -> str:
    """Baixa flyway/sql do commit indicado (ou do último da main). Devolve o hash completo do commit."""
    if not commit:
        commit = json.loads(_get(f"https://api.github.com/repos/{REPO}/commits/main"))["sha"]
    arvore = json.loads(_get(f"https://api.github.com/repos/{REPO}/git/trees/{commit}?recursive=1"))
    arquivos = [i["path"] for i in arvore["tree"] if i["type"] == "blob" and i["path"].startswith("flyway/sql/")]
    if not arquivos:
        raise SystemExit("Nenhum script encontrado em flyway/sql nesse commit.")
    for i, caminho in enumerate(arquivos, 1):
        alvo = destino / caminho
        alvo.parent.mkdir(parents=True, exist_ok=True)
        alvo.write_bytes(_get(f"https://raw.githubusercontent.com/{REPO}/{commit}/{caminho}"))
        if progresso:
            progresso(f"Baixando dados da Receita ({i}/{len(arquivos)})...")
    return commit


# ----------------------------------------------------------------------------- banco
def montar_banco(pasta_repo: Path, banco: Path) -> str:
    """Aplica beforeMigrate, o script-base B*, V0002...Vn e afterMigrate. Devolve o nome do último script."""
    base = pasta_repo / "flyway" / "sql"
    versoes = sorted((base / "manutencao").glob("V*.sql"), key=lambda p: int(re.match(r"V(\d+)__", p.name).group(1)))
    linhas_base = sorted(p for p in (base / "criacao").glob("*.sql") if re.match(r"B\d+__", p.name))
    if not linhas_base:
        raise SystemExit("Script-base (B*.sql) não encontrado em flyway/sql/criacao.")
    ordem = [base / "criacao" / "beforeMigrate.sql", linhas_base[-1]]
    ordem += versoes + [base / "criacao" / "afterMigrate.sql"]
    con = sqlite3.connect(banco)
    con.isolation_level = None
    try:
        for arq in ordem:
            sql = arq.read_text(encoding="utf-8")
            # Como o Flyway: cada migração numa transação, exceto as que mudam PRAGMA foreign_keys.
            transacao = arq.name.startswith("V") and not re.search(r"(?im)^\s*PRAGMA\s+foreign_keys", sql)
            try:
                con.executescript(("BEGIN;\n" + sql + "\nCOMMIT;") if transacao else sql)
            except sqlite3.Error as exc:
                raise SystemExit(f"Falha ao aplicar {arq.name}: {exc}") from exc
        if con.execute("PRAGMA integrity_check").fetchone()[0] != "ok" or con.execute("PRAGMA foreign_key_check").fetchall():
            raise SystemExit("O banco montado não passou na verificação de integridade.")
    finally:
        con.close()
    return versoes[-1].name


# ----------------------------------------------------------------------------- extração
def _br(data_iso: str | None) -> str | None:
    return datetime.strptime(data_iso[:10], "%Y-%m-%d").strftime("%d/%m/%Y") if data_iso else None


def _vigente(prefixo: str) -> str:
    return f"({prefixo}_INICIO_VIGENCIA <= :ref AND ({prefixo}_FIM_VIGENCIA IS NULL OR {prefixo}_FIM_VIGENCIA >= :ref))"


def extrair(banco: Path, referencia: str) -> dict[str, list[list]]:
    con = sqlite3.connect(banco)
    p = {"ref": referencia}
    ibs_cbs = "(SELECT TRST_SITR_ID FROM TRIBUTO_SITUACAO_TRIBUTARIA WHERE TRST_TBTO_ID IN (2,3,4) AND TRST_FIM_VIGENCIA IS NULL)"

    cst = [
        [r[0], r[1], _br(r[2]), r[3]]
        for r in con.execute(f"""
            SELECT s.SITR_CD, s.SITR_DESCRICAO, s.SITR_INICIO_VIGENCIA,
                   (SELECT COUNT(*) FROM CLASSIFICACAO_TRIBUTARIA c WHERE c.CLTR_SITR_ID = s.SITR_ID AND {_vigente('c.CLTR')})
            FROM SITUACAO_TRIBUTARIA s
            WHERE s.SITR_ID IN {ibs_cbs} AND {_vigente('s.SITR')}
            ORDER BY s.SITR_CD""", p)
    ]

    cclass = []
    for r in con.execute(f"""
            SELECT s.SITR_CD, s.SITR_DESCRICAO, c.CLTR_CD, c.CLTR_DESCRICAO, c.CLTR_TIPO_ALIQUOTA,
                   (SELECT PERE_VALOR FROM PERCENTUAL_REDUCAO WHERE PERE_CLTR_ID = c.CLTR_ID AND PERE_TBTO_ID = 2 AND {_vigente('PERE')}),
                   (SELECT PERE_VALOR FROM PERCENTUAL_REDUCAO WHERE PERE_CLTR_ID = c.CLTR_ID AND PERE_TBTO_ID = 3 AND {_vigente('PERE')}),
                   c.CLTR_IN_APROPRIACAO_CREDITOS_ADQUIRENTES_CBS, c.CLTR_IN_CREDITO_PRESUMIDO_ADQUIRENTE,
                   c.CLTR_NOMENCLATURA, c.CLTR_ANEXO,
                   (SELECT GROUP_CONCAT(sigla, ', ') FROM (SELECT t.TPDF_SIGLA AS sigla FROM TIPO_DFE_CLASSIFICACAO d
                     JOIN TIPO_DFE t ON t.TPDF_ID = d.TDCL_TPDF_ID
                     WHERE d.TDCL_CLTR_ID = c.CLTR_ID AND {_vigente('d.TDCL')} ORDER BY t.TPDF_ID)),
                   (SELECT f.FDLG_TEXTO_CURTO FROM FUNDAMENTACAO_CLASSIFICACAO fc JOIN FUNDAMENTACAO_LEGAL f ON f.FDLG_ID = fc.FDCL_FDLG_ID
                     WHERE fc.FDCL_CLTR_ID = c.CLTR_ID AND {_vigente('fc.FDCL')} LIMIT 1),
                   (SELECT f.FDLG_TEXTO FROM FUNDAMENTACAO_CLASSIFICACAO fc JOIN FUNDAMENTACAO_LEGAL f ON f.FDLG_ID = fc.FDCL_FDLG_ID
                     WHERE fc.FDCL_CLTR_ID = c.CLTR_ID AND {_vigente('fc.FDCL')} LIMIT 1),
                   c.CLTR_INICIO_VIGENCIA, c.CLTR_FIM_VIGENCIA, c.CLTR_DATA_ATUALIZACAO,
                   (SELECT TRBS_CD || ' – ' || TRBS_DESCRICAO FROM TIPO_RECEITA_BRUTA_SIMPLES_NACIONAL WHERE TRBS_CD = c.CLTR_TPRBSN
                     ORDER BY TRBS_INICIO_VIGENCIA DESC LIMIT 1)
            FROM CLASSIFICACAO_TRIBUTARIA c JOIN SITUACAO_TRIBUTARIA s ON s.SITR_ID = c.CLTR_SITR_ID
            WHERE s.SITR_ID IN {ibs_cbs} AND {_vigente('c.CLTR')}
            ORDER BY c.CLTR_CD""", p):
        r = list(r)
        r[5] = (r[5] or 0) / 100
        r[6] = (r[6] or 0) / 100
        r[7] = "Sim" if r[7] else "Não"
        r[8] = "Sim" if r[8] else "Não"
        r[14], r[15], r[16] = _br(r[14]), _br(r[15]), _br(r[16])
        r[13] = (r[13] or "").replace("\\n", "\n")  # a base guarda quebras de linha como o texto "\n"
        cclass.append(r)

    servicos = [
        [r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], "Sim" if r[9] else "Não", "Sim" if r[10] else "Não", _br(r[11]), None]
        for r in con.execute(f"""
            SELECT l.LSLC_CD, l.LSLC_DESCRICAO, x.CNIL_NBS_CD, n.NBS_DESCRICAO, i.IOIC_CD, i.IOIC_LOCAL_INCIDENCIA,
                   s.SITR_CD, c.CLTR_CD, c.CLTR_DESCRICAO, x.CNIL_IN_PS_ONEROSA, x.CNIL_IN_ADQ_EXTERIOR, x.CNIL_INICIO_VIGENCIA
            FROM CLASSIF_NBS_INDOP_LC x
            JOIN LISTA_SERVICOS_LC_116 l ON l.LSLC_CD = x.CNIL_LSLC_CD
            JOIN NBS n ON n.NBS_CD = x.CNIL_NBS_CD
            JOIN INDICADOR_OPERACAO_IBS_CBS i ON i.IOIC_ID = x.CNIL_IOIC_ID
            JOIN CLASSIFICACAO_TRIBUTARIA c ON c.CLTR_ID = x.CNIL_CLTR_ID
            JOIN SITUACAO_TRIBUTARIA s ON s.SITR_ID = c.CLTR_SITR_ID
            WHERE {_vigente('x.CNIL')}
            ORDER BY x.CNIL_ID""", p)
    ]
    con.close()
    return {"CST IBS-CBS": cst, "cClassTrib IBS-CBS": cclass, "Serviços (LC 116)": servicos}


# ----------------------------------------------------------------------------- planilha
CABECALHOS = {
    "CST IBS-CBS": ["CST", "Descrição", "Vale a partir de", "Qtd. de cClassTrib"],
    "cClassTrib IBS-CBS": [
        "CST", "Situação", "cClassTrib", "Descrição", "Tipo de alíquota", "% redução CBS", "% redução IBS",
        "Comprador toma crédito?", "Crédito presumido p/ comprador?", "Classifica por", "Anexo LC 214",
        "Notas fiscais em que se usa", "Base legal", "Texto da lei", "Vale a partir de", "Vale até", "Atualizada em",
        "Simples: tipo de receita (tpRBSN, a partir de 2027)",
    ],
    "Serviços (LC 116)": [
        "Item LC 116", "Serviço (LC 116)", "NBS", "Descrição NBS", "cIndOp", "Local de incidência", "CST", "cClassTrib",
        "Descrição cClassTrib", "Prestação onerosa?", "Comprador no exterior?", "Vale a partir de", "Confira",
    ],
}


def gravar(dados: dict[str, list[list]], saida: Path, commit: str, ultimo: str, referencia: str) -> None:
    wb = openpyxl.Workbook()
    leia = wb.active
    leia.title = "Leia-me"
    linhas = [
        "Tabela de referência do VHM Auditor NFS-e — IBS e CBS (Reforma Tributária, LC 214/2025)",
        "",
        "Gerada automaticamente a partir dos dados públicos da Receita Federal, sem alteração de conteúdo.",
        f"Fonte: github.com/{REPO}",
        f"Commit: {commit}   |   Último script aplicado: {ultimo}",
        f"Vigência considerada: {_br(referencia)}   |   Gerada em: {datetime.now():%d/%m/%Y %H:%M}",
        f"Linhas: {len(dados['Serviços (LC 116)'])} combinações de serviço, {len(dados['cClassTrib IBS-CBS'])} classificações, "
        f"{len(dados['CST IBS-CBS'])} CST.",
        "",
        "Material de apoio, sem vínculo com a Receita Federal. Confira sempre a legislação e a versão mais recente.",
        "Para atualizar: no VHM, Configurações → Atualizar tabela da Receita (veja docs/03-trocar-planilha.md).",
        "",
        "Licença dos dados de origem:",
        AVISO_MIT,
    ]
    for texto in linhas:
        leia.append([texto])
    leia.column_dimensions["A"].width = 140
    leia["A1"].font = Font(bold=True, size=13)

    cab_fill = PatternFill("solid", fgColor="10243E")
    for aba, cab in CABECALHOS.items():
        ws = wb.create_sheet(aba)
        ws.append(cab)
        for linha in dados[aba]:
            ws.append(linha)
        for i, _ in enumerate(cab, 1):
            celula = ws.cell(row=1, column=i)
            celula.font = Font(bold=True, color="FFFFFF")
            celula.fill = cab_fill
            celula.alignment = Alignment(wrap_text=True, vertical="center")
            ws.column_dimensions[get_column_letter(i)].width = 14 if i not in (2, 4, 9, 14) else 48
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(saida)


def gerar(
    saida: Path,
    commit: str = "",
    data_ref: str | None = None,
    sql_local: Path | None = None,
    progresso: Callable[[str], None] | None = None,
) -> dict[str, object]:
    """Baixa (ou usa a cópia local), monta o banco e grava a planilha. Devolve um resumo."""
    aviso = progresso or (lambda _m: None)
    data_ref = data_ref or date.today().isoformat()
    with tempfile.TemporaryDirectory(prefix="vhm_receita_") as tmp:
        tmp_path = Path(tmp)
        if sql_local:
            pasta, commit = Path(sql_local), commit or "(cópia local)"
        else:
            aviso(f"Consultando github.com/{REPO}...")
            pasta, commit = tmp_path, baixar_sql(commit, tmp_path, aviso)
        aviso("Montando a base oficial (pode levar um minuto)...")
        ultimo = montar_banco(pasta, tmp_path / "receita.db")
        dados = extrair(tmp_path / "receita.db", data_ref)
    if not dados["Serviços (LC 116)"]:
        raise SystemExit(f"Nenhuma combinação de serviço vigente em {data_ref}.")
    aviso("Gravando a planilha...")
    gravar(dados, Path(saida), commit, ultimo, data_ref)
    return {
        "saida": Path(saida), "commit": commit, "ultimo": ultimo, "data": data_ref,
        "servicos": len(dados["Serviços (LC 116)"]), "classificacoes": len(dados["cClassTrib IBS-CBS"]),
        "cst": len(dados["CST IBS-CBS"]),
    }


def origem(planilha: Path) -> str:
    """Resumo da procedência gravado na aba Leia-me (vazio se a planilha não for gerada por este módulo)."""
    try:
        wb = openpyxl.load_workbook(planilha, read_only=True, data_only=True)
        try:
            if "Leia-me" not in wb.sheetnames:
                return ""
            linhas = [str(r[0]) for r in wb["Leia-me"].iter_rows(values_only=True, max_row=8) if r and r[0]]
        finally:
            wb.close()
    except Exception:  # noqa: BLE001
        return ""
    commit = next((x.split("Commit:")[1].split("|")[0].strip()[:7] for x in linhas if x.startswith("Commit:")), "")
    vig = next((x.split("Vigência considerada:")[1].split("|")[0].strip() for x in linhas if x.startswith("Vigência")), "")
    return f"Dados da Receita Federal, vigência {vig}, commit {commit}" if commit else ""


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--commit", default="", help="Commit do repositório da Receita (padrão: o mais recente).")
    ap.add_argument("--data", default=date.today().isoformat(), help="Data de vigência AAAA-MM-DD (padrão: hoje).")
    ap.add_argument("--sql-local", help="Pasta que contém flyway/sql já baixada (não acessa a internet).")
    ap.add_argument("--saida", default=str(SAIDA_PADRAO), help="Arquivo .xlsx de saída.")
    args = ap.parse_args()

    r = gerar(Path(args.saida), args.commit, args.data, Path(args.sql_local) if args.sql_local else None, print)
    print(f"Pronto: {r['saida']}")
    print(f"  {r['servicos']} combinações de serviço | {r['classificacoes']} classificações | {r['cst']} CST | "
          f"commit {str(r['commit'])[:12]} | vigência {r['data']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
