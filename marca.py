"""Identificação do escritório: dados pelo CNPJ, marca d'água e assinatura técnica dos PDFs."""
from __future__ import annotations

import html
import json
import os
from dataclasses import asdict, dataclass, fields
from itertools import combinations
from pathlib import Path
from typing import Any

ASSINATURA = "Documento gerado e análise técnica realizada por:"


@dataclass
class Escritorio:
    cnpj: str = ""
    razao_social: str = ""
    nome_fantasia: str = ""
    endereco: str = ""
    telefone: str = ""
    email: str = ""
    responsavel: str = ""
    marca_ativa: bool = True

    @property
    def nome(self) -> str:
        return (self.nome_fantasia or self.razao_social).strip()


def caminho_config() -> Path:
    return Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "Auditor_NFSe" / "escritorio.json"


def carregar(caminho: Path | None = None) -> Escritorio:
    try:
        dados = json.loads((caminho or caminho_config()).read_text(encoding="utf-8"))
        nomes = {f.name for f in fields(Escritorio)}
        return Escritorio(**{k: v for k, v in dados.items() if k in nomes})
    except (OSError, ValueError, TypeError, AttributeError):
        return Escritorio()


def salvar(escritorio: Escritorio, caminho: Path | None = None) -> None:
    alvo = caminho or caminho_config()
    alvo.parent.mkdir(parents=True, exist_ok=True)
    alvo.write_text(json.dumps(asdict(escritorio), ensure_ascii=False, indent=2), encoding="utf-8")


def _digitos(valor: Any) -> str:
    return "".join(ch for ch in str(valor or "") if ch.isdigit())


def _telefone(valor: Any) -> str:
    d = _digitos(valor)
    if len(d) in (10, 11):
        return f"({d[:2]}) {d[2:-4]}-{d[-4:]}"
    return str(valor or "").strip()


def _cep(valor: Any) -> str:
    d = _digitos(valor)
    return f"{d[:5]}-{d[5:]}" if len(d) == 8 else str(valor or "").strip()


def _endereco(tipo: Any, rua: Any, numero: Any, compl: Any, bairro: Any, cidade: Any, uf: Any, cep: Any) -> str:
    logradouro = " ".join(str(x).strip() for x in (tipo, rua) if x)
    linha = ", ".join(str(x).strip() for x in (logradouro, numero, compl) if x)
    cidade_uf = "/".join(str(x).strip() for x in (cidade, uf) if x)
    cep_txt = f"CEP {_cep(cep)}" if cep else ""
    return " - ".join(x for x in (linha, str(bairro or "").strip(), cidade_uf, cep_txt) if x)


def _de_brasilapi(d: dict[str, Any]) -> Escritorio:
    return Escritorio(
        razao_social=d.get("razao_social") or "",
        nome_fantasia=d.get("nome_fantasia") or "",
        endereco=_endereco(
            d.get("descricao_tipo_de_logradouro"), d.get("logradouro"), d.get("numero"), d.get("complemento"),
            d.get("bairro"), d.get("municipio"), d.get("uf"), d.get("cep"),
        ),
        telefone=_telefone(d.get("ddd_telefone_1")),
        email=(d.get("email") or "").lower(),
    )


def _de_cnpjws(d: dict[str, Any]) -> Escritorio:
    e = d.get("estabelecimento") or {}
    return Escritorio(
        razao_social=d.get("razao_social") or "",
        nome_fantasia=e.get("nome_fantasia") or "",
        endereco=_endereco(
            e.get("tipo_logradouro"), e.get("logradouro"), e.get("numero"), e.get("complemento"), e.get("bairro"),
            (e.get("cidade") or {}).get("nome"), (e.get("estado") or {}).get("sigla"), e.get("cep"),
        ),
        telefone=_telefone(f"{e.get('ddd1') or ''}{e.get('telefone1') or ''}"),
        email=(e.get("email") or "").lower(),
    )


def _de_receitaws(d: dict[str, Any]) -> Escritorio:
    if str(d.get("status") or "").upper() == "ERROR":
        raise ValueError(str(d.get("message") or "CNPJ não encontrado"))
    return Escritorio(
        razao_social=d.get("nome") or "",
        nome_fantasia=d.get("fantasia") or "",
        endereco=_endereco(
            "", d.get("logradouro"), d.get("numero"), d.get("complemento"), d.get("bairro"),
            d.get("municipio"), d.get("uf"), _digitos(d.get("cep")),
        ),
        telefone=(d.get("telefone") or "").split("/")[0].strip(),
        email=(d.get("email") or "").lower(),
    )


def buscar_escritorio(cnpj: str, timeout: float = 8.0) -> Escritorio:
    """Consulta o CNPJ nas mesmas APIs públicas usadas na auditoria."""
    import auditor_nfse

    digitos = _digitos(cnpj)
    if len(digitos) != 14:
        raise ValueError("Informe o CNPJ com 14 números.")
    erro = "sem resposta"
    for url, leitor in (
        (f"https://brasilapi.com.br/api/cnpj/v1/{digitos}", _de_brasilapi),
        (f"https://publica.cnpj.ws/cnpj/{digitos}", _de_cnpjws),
        (f"https://receitaws.com.br/v1/cnpj/{digitos}", _de_receitaws),
    ):
        try:
            achado = leitor(auditor_nfse._fetch_json(url, timeout=timeout))
        except (ValueError, OSError) as exc:
            erro = str(exc)
            continue
        if achado.razao_social:
            achado.cnpj = digitos
            return achado
    raise ValueError(f"Não foi possível consultar o CNPJ: {erro}")


def cnpj_formatado(cnpj: str) -> str:
    d = _digitos(cnpj)
    return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}" if len(d) == 14 else cnpj


def linha_contato(e: Escritorio) -> str:
    partes = (e.razao_social or e.nome, f"CNPJ {cnpj_formatado(e.cnpj)}" if e.cnpj else "", e.endereco, e.telefone, e.email)
    return " · ".join(p for p in partes if p)


_CONECTIVOS = {"e", "de", "da", "do", "das", "dos", "&", "-"}


def quebrar_nome(nome: str, limite: int = 22) -> list[str]:
    """Divide o nome no menor número de linhas, com comprimentos o mais parecidos possível."""
    palavras = nome.split()
    melhor: list[str] = [" ".join(palavras)]
    for total in range(1, len(palavras) + 1):
        opcoes = []
        for cortes in combinations(range(1, len(palavras)), total - 1):
            limites = (0, *cortes, len(palavras))
            linhas = [" ".join(palavras[i:j]) for i, j in zip(limites, limites[1:])]
            tamanhos = [len(x) for x in linhas]
            pendurados = sum(x.split()[-1].lower() in _CONECTIVOS for x in linhas[:-1])
            opcoes.append(((pendurados, max(tamanhos) - min(tamanhos), max(tamanhos)), linhas))
        melhor = min(opcoes)[1]
        # Uma palavra sozinha maior que o limite não tem como ser dividida.
        if max(len(x) for x in melhor) <= max(limite, max((len(p) for p in palavras), default=0)):
            break
    return melhor


def tamanho_marca(linhas: list[str]) -> int:
    """Corpo da letra (pt) para a maior linha caber com folga na largura da página A4."""
    return max(18, min(44, int(620 / max(max(len(x) for x in linhas), 1))))


def aplicar_no_html(documento: str, e: Escritorio) -> str:
    """Acrescenta a marca d'água (repetida em cada página) e a assinatura ao fim do documento."""
    esc = html.escape
    bloco = ""
    if e.marca_ativa and e.nome:
        linhas = quebrar_nome(e.nome)
        nome = "".join(f"<div>{esc(x)}</div>" for x in linhas)
        cnpj = f"<span>CNPJ {esc(cnpj_formatado(e.cnpj))}</span>" if e.cnpj else ""
        bloco += (
            "<style>.marca-dagua{position:fixed;top:0;left:0;right:0;bottom:0;display:flex;flex-direction:column;"
            "justify-content:center;align-items:center;text-align:center;"
            f"font-family:Georgia,'Times New Roman',serif;font-size:{tamanho_marca(linhas)}pt;font-weight:700;"
            "color:#10243E;opacity:.075;z-index:9999;pointer-events:none;line-height:1.2}"
            ".marca-dagua div{white-space:nowrap}"
            ".marca-dagua span{font-size:14pt;font-weight:400;margin-top:6pt}</style>"
            f'<div class="marca-dagua">{nome}{cnpj}</div>'
        )
    if e.responsavel.strip():
        contato = linha_contato(e)
        # A margem extra no corpo vale para todas as páginas; o bloco fixo se repete em cada uma.
        bloco += (
            "<style>body{padding-left:11mm !important}"
            ".assinatura-lateral{position:fixed;top:0;bottom:0;left:0;width:9mm;display:flex;align-items:center;"
            "justify-content:center;border-right:1px solid #B89348;font-family:'Times New Roman',Times,serif;"
            "color:#10243E}"
            ".assinatura-lateral .texto{writing-mode:vertical-rl;transform:rotate(180deg);white-space:nowrap;"
            "text-align:center;line-height:1.15;font-size:10pt}"
            ".assinatura-lateral small{font-size:7pt;color:#5B6470}</style>"
            f'<div class="assinatura-lateral"><div class="texto">{ASSINATURA} <strong>{esc(e.responsavel.strip())}</strong>'
            + (f"<br><small>{esc(contato)}</small>" if contato else "")
            + "</div></div>"
        )
    return documento.replace("</body>", bloco + "</body>", 1) if bloco else documento


def montar_reportlab(e: Escritorio):
    """Função de página do gerador reserva: assinatura na lateral esquerda e marca d'água."""
    from reportlab.lib import colors

    def pagina(canvas, doc) -> None:
        largura, altura = doc.pagesize
        if e.responsavel.strip():
            canvas.saveState()
            canvas.setFillColor(colors.HexColor("#10243E"))
            canvas.translate(20, altura / 2)
            canvas.rotate(90)
            canvas.setFont("Times-Roman", 10)
            canvas.drawCentredString(0, 2, f"{ASSINATURA} {e.responsavel.strip()}")
            canvas.setFont("Times-Roman", 6.5)
            canvas.drawCentredString(0, -7, linha_contato(e))
            canvas.restoreState()
        if not (e.marca_ativa and e.nome):
            return
        canvas.saveState()
        canvas.setFillColor(colors.HexColor("#10243E"), alpha=0.075)
        linhas = quebrar_nome(e.nome)
        corpo = tamanho_marca(linhas)
        passo = corpo * 1.2
        y = altura / 2 + passo * len(linhas) / 2
        canvas.setFont("Times-Bold", corpo)
        for linha in linhas:
            y -= passo
            canvas.drawCentredString(largura / 2, y, linha)
        if e.cnpj:
            canvas.setFont("Times-Roman", 14)
            canvas.drawCentredString(largura / 2, y - 24, f"CNPJ {cnpj_formatado(e.cnpj)}")
        canvas.restoreState()

    return pagina
