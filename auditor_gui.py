"""
Interface gráfica (tema claro) para o Auditor de NFS-e — Reforma Tributária (REF.T).

Tela com abas para:
- Auditoria NFS-e: selecionar um XML de NFS-e (ou pasta de XMLs), cruzar com a
  planilha oficial integrada REF.T com quebra automática de linha (sem cortar textos)
  e gerar o PDF de orientação direta ao cliente;
- Configurações: visualizar a planilha integrada fixa do aplicativo e, somente se
  desejar, selecionar uma planilha personalizada ou restaurar o padrão integrado.
"""

from __future__ import annotations

import json
import os
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable

import marca
import sobre
import tabela_receita
import tema
from tema import px
from auditor_nfse import (
    DEFAULT_EXCEL,
    DEFAULT_OUTPUT_DIR,
    AuditResult,
    BatchExportSummary,
    FieldCheck,
    PlanilhaInvalida,
    ReformaTabela,
    audit_nfse,
    build_client_pdf_filename,
    classify_nfse_xml,
    export_pdf,
    find_xml_files,
    preparar_mapa_do_usuario,
    validar_planilha,
    format_cnpj_cpf,
    render_html,
    run_incorrect_batch_export,
)

# Paleta (ver tema.py)
BG_MAIN = tema.IVORY
BG_CARD = tema.CARD
BG_HEADER = tema.INK
BG_SUBTLE = "#FAF8F3"
BORDER_COLOR = tema.HAIRLINE
TEXT_PRIMARY = tema.TEXT
TEXT_MUTED = tema.MUTED
ACCENT_DARK = tema.INK
OK_BG = "#E7F2EA"
OK_FG = "#1F5C3A"
WARN_BG = "#FBF1D9"
WARN_FG = "#7A5410"
ERR_FG = "#8F2D2D"

ROW_STYLE_MAP = {
    "OK": ("#FFFFFF", OK_FG, OK_BG, "IDEAL"),
    "AJUSTE": ("#FDF6F4", ERR_FG, "#F6E1DD", "AJUSTE"),
    "ALERTA": ("#FEFAF0", WARN_FG, WARN_BG, "ALERTA"),
}
SELECTED_ROW_BG = "#F1E8D2"


def _get_config_path() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA", str(Path.home())))
    return base / "Auditor_NFSe" / "config.json"


class AuditTable(tk.Frame):
    """Tabela com quebra de linha automática e altura dinâmica por linha para não cortar códigos/textos."""

    COL_RATIOS = (0.22, 0.23, 0.43, 0.12)
    MIN_WIDTHS = (140, 150, 260, 82)
    HEADERS = ("Campo / Regra", "Valor Atual no XML", "Padrão Ideal (Tabela REF.T)", "Situação")

    def __init__(self, parent: tk.Misc, on_select: Callable[[int], None] | None = None) -> None:
        super().__init__(parent, bg=BG_CARD)
        self.MIN_WIDTHS = tuple(px(w) for w in type(self).MIN_WIDTHS)
        self._on_select = on_select
        self._rows_meta: list[dict[str, object]] = []
        self._selected_idx: int | None = None
        self._last_width: int = 0
        self._col_widths: list[int] = list(self.MIN_WIDTHS)

        # Cabeçalho fixo
        self.header_frame = tk.Frame(self, bg=tema.INK)
        self.header_frame.pack(fill="x", padx=(0, 16))
        for col_idx, title in enumerate(self.HEADERS):
            anchor = "center" if col_idx == 3 else "w"
            lbl = tk.Label(
                self.header_frame,
                text=title,
                bg=tema.INK,
                fg="#F3E7CC",
                font=("Segoe UI", 9, "bold"),
                anchor=anchor,
                padx=8,
                pady=7,
            )
            lbl.grid(row=0, column=col_idx, sticky="nsew")
            self.header_frame.columnconfigure(col_idx, minsize=self._col_widths[col_idx])

        # Área rolável para as linhas
        body_wrap = tk.Frame(self, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1)
        body_wrap.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(body_wrap, bg=BG_CARD, highlightthickness=0, bd=0)
        self.ysb = ttk.Scrollbar(body_wrap, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.ysb.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.ysb.pack(side="right", fill="y")

        self.rows_container = tk.Frame(self.canvas, bg=BG_CARD)
        self._canvas_win = self.canvas.create_window((0, 0), window=self.rows_container, anchor="nw")

        self.rows_container.bind("<Configure>", self._on_rows_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self._bind_mousewheel(self.canvas)
        self._bind_mousewheel(self.rows_container)

    def _bind_mousewheel(self, widget: tk.Misc) -> None:
        widget.bind("<Enter>", lambda _e: self.canvas.bind_all("<MouseWheel>", self._on_mousewheel))
        widget.bind("<Leave>", lambda _e: self.canvas.unbind_all("<MouseWheel>"))

    def _on_mousewheel(self, event: tk.Event) -> None:
        if self.rows_container.winfo_reqheight() > self.canvas.winfo_height():
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _on_rows_configure(self, _event: tk.Event) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _compute_col_widths(self, total_width: int) -> list[int]:
        usable = max(total_width, sum(self.MIN_WIDTHS))
        widths = [max(self.MIN_WIDTHS[i], int(usable * self.COL_RATIOS[i])) for i in range(4)]
        diff = usable - sum(widths)
        widths[2] = max(self.MIN_WIDTHS[2], widths[2] + diff)
        return widths

    def _on_canvas_configure(self, event: tk.Event) -> None:
        new_w = event.width
        if new_w < 50:
            return
        self.canvas.itemconfigure(self._canvas_win, width=new_w)
        if abs(new_w - self._last_width) < 2:
            return
        self._last_width = new_w
        self._col_widths = self._compute_col_widths(new_w)
        self._apply_column_widths()

    def _apply_column_widths(self) -> None:
        for col_idx, col_w in enumerate(self._col_widths):
            self.header_frame.columnconfigure(col_idx, minsize=col_w)

        for meta in self._rows_meta:
            row_frame: tk.Frame = meta["frame"]  # type: ignore[assignment]
            labels: list[tk.Label] = meta["wrap_labels"]  # type: ignore[assignment]
            for col_idx, col_w in enumerate(self._col_widths):
                row_frame.columnconfigure(col_idx, minsize=col_w)
            for col_idx, lbl in enumerate(labels):
                lbl.configure(wraplength=max(60, self._col_widths[col_idx] - px(18)))

    def clear(self) -> None:
        for meta in self._rows_meta:
            meta["frame"].destroy()  # type: ignore[attr-defined]
        self._rows_meta.clear()
        self._selected_idx = None
        self.canvas.yview_moveto(0)

    def set_checks(self, checks: list[FieldCheck]) -> None:
        self.clear()
        canvas_w = self.canvas.winfo_width()
        if canvas_w >= 50:
            self._col_widths = self._compute_col_widths(canvas_w)
            self._last_width = canvas_w

        for idx, chk in enumerate(checks):
            bg, fg, pill_bg, status_label = ROW_STYLE_MAP.get(
                chk.status, ("#FFFFFF", TEXT_PRIMARY, "#E2E8F0", chk.status)
            )
            row_frame = tk.Frame(
                self.rows_container,
                bg=bg,
                highlightbackground=BORDER_COLOR,
                highlightthickness=1,
                cursor="hand2",
            )
            row_frame.pack(fill="x", pady=(0, 1))

            wrap_labels: list[tk.Label] = []
            text_cells = (
                (chk.campo, ("Segoe UI", 9, "bold"), TEXT_PRIMARY),
                (chk.atual, ("Segoe UI", 9), TEXT_PRIMARY),
                (chk.ideal, ("Segoe UI", 9, "bold"), ACCENT_DARK),
            )
            all_widgets: list[tk.Misc] = [row_frame]

            for col_idx, (txt, font_spec, cell_fg) in enumerate(text_cells):
                col_w = self._col_widths[col_idx]
                row_frame.columnconfigure(col_idx, minsize=col_w)
                lbl = tk.Label(
                    row_frame,
                    text=txt,
                    bg=bg,
                    fg=cell_fg,
                    font=font_spec,
                    justify="left",
                    anchor="nw",
                    wraplength=max(60, col_w - px(18)),
                    padx=8,
                    pady=7,
                    cursor="hand2",
                )
                lbl.grid(row=0, column=col_idx, sticky="nsew")
                wrap_labels.append(lbl)
                all_widgets.append(lbl)

            # Coluna de situação
            row_frame.columnconfigure(3, minsize=self._col_widths[3])
            status_cell = tk.Frame(row_frame, bg=bg, cursor="hand2")
            status_cell.grid(row=0, column=3, sticky="nsew")
            badge = tk.Label(
                status_cell,
                text=status_label,
                bg=pill_bg,
                fg=fg,
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=3,
                cursor="hand2",
            )
            badge.pack(expand=True, pady=6)
            all_widgets.extend([status_cell, badge])

            for w in all_widgets:
                w.bind("<Button-1>", lambda _e, i=idx: self.select_row(i))
                self._bind_mousewheel(w)

            self._rows_meta.append(
                {
                    "frame": row_frame,
                    "wrap_labels": wrap_labels,
                    "status_cell": status_cell,
                    "default_bg": bg,
                }
            )

        self._apply_column_widths()
        self.canvas.yview_moveto(0)

    def select_row(self, idx: int) -> None:
        if not (0 <= idx < len(self._rows_meta)):
            return
        if self._selected_idx is not None and 0 <= self._selected_idx < len(self._rows_meta):
            self._set_row_bg(self._selected_idx, str(self._rows_meta[self._selected_idx]["default_bg"]))
        self._selected_idx = idx
        self._set_row_bg(idx, SELECTED_ROW_BG)
        if self._on_select:
            self._on_select(idx)

    def _set_row_bg(self, idx: int, bg: str) -> None:
        meta = self._rows_meta[idx]
        meta["frame"].configure(bg=bg)  # type: ignore[attr-defined]
        meta["status_cell"].configure(bg=bg)  # type: ignore[attr-defined]
        for lbl in meta["wrap_labels"]:  # type: ignore[attr-defined]
            lbl.configure(bg=bg)


class BatchProgressDialog(tk.Toplevel):
    """Janela de acompanhamento ao vivo do lote (Empresa 1/N, 2/N... pelo nome da empresa)."""

    def __init__(self, parent: tk.Tk, total_xmls: int, on_cancel: Callable[[], None], output_dir: Path) -> None:
        super().__init__(parent)
        self.title("Processamento em Lote — Pasta Raiz")
        self.geometry(f"{px(680)}x{px(460)}")
        self.minsize(px(560), px(360))
        tema.barra_de_titulo_escura(self)
        self.configure(bg=BG_MAIN)
        self.transient(parent)
        self._on_cancel = on_cancel
        self._output_dir = output_dir
        self._finished = False

        header = tk.Frame(self, bg=BG_HEADER, padx=14, pady=10)
        header.pack(fill="x")
        tk.Label(
            header,
            text="Auditoria da Pasta Raiz e Geração de PDFs (Somente Incorretos)",
            bg=BG_HEADER,
            fg="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")
        tk.Label(
            header,
            text=f"{total_xmls} arquivo(s) XML localizado(s) • Agrupamento por CNPJ e exibição pelo nome da empresa",
            bg=BG_HEADER,
            fg="#CBD5E1",
            font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(2, 0))

        body = tk.Frame(self, bg=BG_MAIN, padx=14, pady=12)
        body.pack(fill="both", expand=True)

        self.phase_var = tk.StringVar(value="Fase 1/2: Lendo e auditando XMLs...")
        self.detail_var = tk.StringVar(value="Iniciando varredura...")
        tk.Label(body, textvariable=self.phase_var, bg=BG_MAIN, fg=ACCENT_DARK, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Label(body, textvariable=self.detail_var, bg=BG_MAIN, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 8))

        self.progress = ttk.Progressbar(body, mode="determinate", maximum=max(1, total_xmls), value=0)
        self.progress.pack(fill="x", pady=(0, 10))

        btn_bar = tk.Frame(body, bg=BG_MAIN)
        btn_bar.pack(side="bottom", fill="x")
        self.open_btn = tema.Botao(btn_bar, "Abrir Pasta dos PDFs", self._open_folder, "ouro")
        self.open_btn.configure(state="disabled")
        self.open_btn.pack(side="left")

        self.action_btn = tema.Botao(btn_bar, "Cancelar", self._on_action_btn, "perigo")
        self.action_btn.pack(side="right")

        log_wrap = tk.Frame(body, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1)
        log_wrap.pack(fill="both", expand=True, pady=(0, 10))
        self.log_text = tk.Text(
            log_wrap,
            bg=BG_CARD,
            fg=TEXT_PRIMARY,
            font=("Segoe UI", 8),
            relief="flat",
            wrap="word",
            state="disabled",
            padx=8,
            pady=6,
        )
        ysb = ttk.Scrollbar(log_wrap, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=ysb.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

        self.protocol("WM_DELETE_WINDOW", self._on_action_btn)

    def _open_folder(self) -> None:
        if self._output_dir.exists():
            os.startfile(str(self._output_dir))

    def _on_action_btn(self) -> None:
        if self._finished:
            self.destroy()
        else:
            self.action_btn.configure(state="disabled", text="Cancelando...")
            self._on_cancel()

    def append_log(self, line: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", line + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def update_progress(self, phase: str, current: int, total: int, filename: str, company_name: str) -> None:
        if phase == "scan":
            self.phase_var.set(f"Fase 1/2 — Lendo XMLs ({current}/{total})")
            self.detail_var.set(f"Empresa: {company_name} ({filename})")
        else:
            self.phase_var.set(f"Fase 2/2 — Gerando PDFs: Empresa {current}/{total}")
            self.detail_var.set(f"Empresa {current}/{total}: {company_name}")
            if current == 1:
                self.append_log(f"--- Iniciando geração de {total} PDF(s) por nome da empresa ---")
            self.append_log(f"[{current}/{total}] {company_name}")
        self.progress.configure(maximum=max(1, total), value=current)

    def mark_finished(self, summary: BatchExportSummary) -> None:
        self._finished = True
        gerados = len(summary.generated_pdfs)
        ignorados_total = summary.ignored_invalid_count + summary.ignored_events_count
        status_title = "Cancelado pelo usuário" if summary.cancelled else "Concluído!"
        self.phase_var.set(f"{status_title} — {gerados} PDF(s) gerado(s) de {summary.total_companies} empresa(s)")
        self.detail_var.set(
            f"XMLs lidos: {summary.total_xmls} • Canceladas/Inválidas/Eventos ignorados: {ignorados_total} • "
            f"Conformes (IDEAL): {summary.ideal_count} • Duplicados CNPJ: {summary.duplicate_cnpj_skipped}"
        )
        self.progress.configure(maximum=max(1, summary.total_companies or 1), value=gerados if summary.total_companies else 1)
        self.append_log("")
        self.append_log("=== RESUMO DO LOTE ===")
        self.append_log(f"• XMLs encontrados: {summary.total_xmls}")
        self.append_log(f"• Eventos (cancelamento/substituição) ignorados: {summary.ignored_events_count}")
        self.append_log(f"• Notas canceladas, substituídas ou inválidas ignoradas: {summary.ignored_invalid_count}")
        self.append_log(f"• Conformes (IDEAL - sem PDF): {summary.ideal_count}")
        self.append_log(f"• Incorretos válidos encontrados: {summary.incorrect_count}")
        self.append_log(f"• Repetidos do mesmo CNPJ ignorados: {summary.duplicate_cnpj_skipped}")
        self.append_log(f"• PDFs gerados (separados por empresa): {gerados}")
        if summary.errors:
            self.append_log(f"• Erros de leitura ({len(summary.errors)}):")
            for err in summary.errors[:10]:
                self.append_log(f"  - {err}")
        if gerados > 0:
            self.append_log(f"• Pasta dos PDFs: {self._output_dir}")
            self.open_btn.configure(state="normal")
        self.action_btn.configure(state="normal", text="Fechar", estilo="escuro")


class AuditorApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"{sobre.MARCA} — Auditor NFS-e (IBS / CBS)")
        tema.aplicar_icone(self.root)
        tema.definir_escala(self.root)
        largura = min(px(1220), self.root.winfo_screenwidth() - px(40))
        altura = min(px(800), self.root.winfo_screenheight() - px(90))
        self.root.geometry(f"{largura}x{altura}+{px(20)}+{px(10)}")
        self.root.minsize(min(px(1060), largura), min(px(640), altura))
        self.root.configure(bg=BG_MAIN)

        self.tabela: ReformaTabela | None = None
        self.current_result: AuditResult | None = None
        self.last_pdf_path: Path | None = None
        self._batch_running: bool = False
        self._audit_seq: int = 0

        initial_excel, is_custom = self._resolve_startup_excel()
        self._is_custom_excel = is_custom
        self.excel_var = tk.StringVar(value=str(initial_excel))
        self.excel_mode_var = tk.StringVar()
        self.excel_stats_var = tk.StringVar(value="Carregando tabela oficial...")
        self.xml_path_var = tk.StringVar()
        self.include_diag_var = tk.BooleanVar(value=False)
        self.check_cnpj_var = tk.BooleanVar(value=True)
        self.status_bar_var = tk.StringVar(value="Carregando tabela oficial integrada da Reforma Tributária (REF.T)...")

        self._setup_styles()
        self._build_ui()
        self._refresh_excel_mode_labels()
        self._load_table_async()

    def _resolve_startup_excel(self) -> tuple[Path, bool]:
        cfg_path = _get_config_path()
        if cfg_path.exists():
            try:
                data = json.loads(cfg_path.read_text(encoding="utf-8"))
                custom = data.get("custom_excel")
                if custom:
                    p = Path(custom)
                    if p.exists():
                        return p, True
            except Exception:  # noqa: BLE001
                pass
        return DEFAULT_EXCEL, False

    def _save_excel_preference(self, custom_path: Path | None) -> None:
        cfg_path = _get_config_path()
        try:
            cfg_path.parent.mkdir(parents=True, exist_ok=True)
            payload = {"custom_excel": str(custom_path) if custom_path else None}
            cfg_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass

    def _setup_styles(self) -> None:
        tema.aplicar_estilos_ttk()
        tema.barra_de_titulo_escura(self.root)

    def _build_ui(self) -> None:
        lateral = tk.Frame(self.root, bg=tema.INK, width=px(218))
        lateral.pack(side="left", fill="y")
        lateral.pack_propagate(False)
        marca_app = tk.Frame(lateral, bg=tema.INK)
        marca_app.pack(fill="x", padx=px(20), pady=(px(24), px(26)))
        tema.rotulo(marca_app, "VHM", 24, "#F6EFDD", familia=tema.SERIF).pack(anchor="w")
        tema.rotulo(marca_app, "AUDITOR NFS-e  ·  IBS / CBS", 8, tema.GOLD, "bold").pack(anchor="w")
        tk.Frame(marca_app, bg=tema.GOLD, height=px(2), width=px(46)).pack(anchor="w", pady=(px(10), 0))

        principal = tk.Frame(self.root, bg=BG_MAIN)
        principal.pack(side="left", fill="both", expand=True)

        rodape = tk.Frame(principal, bg=BG_MAIN, padx=px(24), pady=px(6))
        rodape.pack(side="bottom", fill="x")
        tk.Label(rodape, textvariable=self.status_bar_var, bg=BG_MAIN, fg=TEXT_MUTED, font=(tema.SANS, 8)).pack(side="left")

        topo = tk.Frame(principal, bg=BG_MAIN, padx=px(24))
        topo.pack(fill="x", pady=(px(18), px(10)))
        self.titulo_var = tk.StringVar()
        self.subtitulo_var = tk.StringVar()
        tk.Label(topo, textvariable=self.titulo_var, bg=BG_MAIN, fg=tema.INK, font=(tema.SERIF, 17)).pack(anchor="w")
        tk.Label(topo, textvariable=self.subtitulo_var, bg=BG_MAIN, fg=TEXT_MUTED, font=(tema.SANS, 9)).pack(anchor="w")

        palco = tk.Frame(principal, bg=BG_MAIN)
        palco.pack(fill="both", expand=True, padx=px(16))
        palco.rowconfigure(0, weight=1)
        palco.columnconfigure(0, weight=1)

        self.tab_audit = tk.Frame(palco, bg=BG_MAIN)
        self.tab_office = tk.Frame(palco, bg=BG_MAIN)
        self.tab_settings = tk.Frame(palco, bg=BG_MAIN)
        paginas = (
            ("auditoria", "Auditoria", self.tab_audit, "Auditoria de NFS-e",
             "Cruzamento do XML com o CNAE e a tabela REF.T, com guia para o cliente"),
            ("escritorio", "Escritório", self.tab_office, "Identidade do escritório",
             "Marca d'água e assinatura técnica aplicadas aos PDFs"),
            ("config", "Configurações", self.tab_settings, "Configurações",
             "Planilha oficial e pasta dos relatórios"),
        )
        self._paginas: dict[str, tuple[tk.Frame, str, str]] = {}
        self._nav: dict[str, tuple[tk.Frame, tk.Label]] = {}
        for chave, nome, pagina, titulo, sub in paginas:
            pagina.grid(row=0, column=0, sticky="nsew")
            self._paginas[chave] = (pagina, titulo, sub)
            item = tk.Frame(lateral, bg=tema.INK, cursor="hand2", takefocus=1,
                            highlightthickness=1, highlightbackground=tema.INK, highlightcolor=tema.GOLD)
            item.pack(fill="x")
            barra = tk.Frame(item, bg=tema.INK, width=px(4))
            barra.pack(side="left", fill="y")
            texto = tk.Label(item, text=nome, bg=tema.INK, fg="#AEB8C8", font=(tema.SANS, 10), anchor="w",
                             padx=px(16), pady=px(11), cursor="hand2")
            texto.pack(side="left", fill="x", expand=True)
            self._nav[chave] = (barra, texto)
            for alvo, evento in ((item, "<Button-1>"), (texto, "<Button-1>"), (item, "<Return>"), (item, "<space>")):
                alvo.bind(evento, lambda _e, c=chave: self._mostrar_pagina(c))

        pe = tk.Frame(lateral, bg=tema.INK)
        pe.pack(side="bottom", fill="x", padx=px(18), pady=px(14))
        credito = tk.Label(pe, text=f"{sobre.MARCA} · {sobre.AUTOR}", bg=tema.INK, fg="#3F5069",
                           font=(tema.SANS, 7), cursor="hand2", anchor="w")
        credito.pack(side="bottom", anchor="w", pady=(px(10), 0))
        credito.bind("<Button-1>", lambda _e: self._abrir_sobre())
        tema.Botao(pe, "Abrir pasta de PDFs", self._open_pdf_folder, "ouro").pack(side="bottom", anchor="w")

        self._build_audit_tab()
        self._build_office_tab()
        self._build_settings_tab()
        self._mostrar_pagina("auditoria")

    def _abrir_sobre(self) -> None:
        janela = tk.Toplevel(self.root)
        janela.title(f"Sobre o {sobre.MARCA}")
        janela.configure(bg=tema.INK)
        janela.resizable(False, False)
        janela.transient(self.root)
        tema.barra_de_titulo_escura(janela)
        caixa = tk.Frame(janela, bg=tema.INK, padx=px(34), pady=px(26))
        caixa.pack()
        tema.rotulo(caixa, sobre.MARCA, 30, "#F6EFDD", familia=tema.SERIF).pack()
        tema.rotulo(caixa, sobre.NOME.upper(), 8, tema.GOLD, "bold").pack()
        tk.Frame(caixa, bg=tema.GOLD, height=px(2), width=px(50)).pack(pady=px(12))
        for linha in (f"Versão {sobre.VERSAO}", sobre.DIREITOS, "", "Uso e redistribuição permitidos somente",
                      "sem modificação. Veja o arquivo LICENSE."):
            tema.rotulo(caixa, linha, 9, "#C9D1DE").pack()
        tema.Botao(caixa, "Fechar", janela.destroy, "ouro").pack(pady=(px(16), 0))
        janela.bind("<Escape>", lambda _e: janela.destroy())
        janela.grab_set()

    def _mostrar_pagina(self, chave: str) -> None:
        pagina, titulo, sub = self._paginas[chave]
        pagina.tkraise()
        self.titulo_var.set(titulo)
        self.subtitulo_var.set(sub)
        for nome, (barra, texto) in self._nav.items():
            ativo = nome == chave
            fundo = tema.INK_SOFT if ativo else tema.INK
            barra.configure(bg=tema.GOLD if ativo else tema.INK)
            texto.configure(bg=fundo, fg="#F6EFDD" if ativo else "#AEB8C8",
                            font=(tema.SANS, 10, "bold" if ativo else "normal"))

    # ------------------------------------------------------------------ escritório
    def _build_office_tab(self) -> None:
        dados = marca.carregar()
        self._office_vars = {
            nome: tk.StringVar(value=getattr(dados, nome))
            for nome in ("cnpj", "razao_social", "nome_fantasia", "endereco", "telefone", "email", "responsavel")
        }
        self._office_vars["cnpj"].set(marca.cnpj_formatado(dados.cnpj))
        self.marca_ativa_var = tk.BooleanVar(value=dados.marca_ativa)
        self.office_status_var = tk.StringVar(value="")

        corpo = tk.Frame(self.tab_office, bg=BG_MAIN, padx=px(8), pady=px(4))
        corpo.pack(fill="both", expand=True)
        corpo.columnconfigure(0, weight=3)
        corpo.columnconfigure(1, weight=2)
        corpo.rowconfigure(0, weight=1)

        form = tema.cartao(corpo)
        form.grid(row=0, column=0, sticky="nsew", padx=(0, px(10)))
        form.columnconfigure(0, weight=1)
        form.columnconfigure(1, weight=1)

        def rotular(texto: str, linha: int, coluna: int = 0, colunas: int = 2) -> tk.Frame:
            caixa = tk.Frame(form, bg=BG_CARD)
            caixa.grid(row=linha, column=coluna, columnspan=colunas, sticky="ew", padx=(0, px(8)), pady=(0, px(7)))
            tema.rotulo(caixa, texto, 8, tema.GOLD_DARK, "bold").pack(anchor="w")
            return caixa

        linha_cnpj = rotular("CNPJ DO ESCRITÓRIO", 0)
        dentro = tk.Frame(linha_cnpj, bg=BG_CARD)
        dentro.pack(fill="x")
        self.office_search_btn = tema.Botao(dentro, "Buscar dados", self._buscar_escritorio, "escuro")
        self.office_search_btn.pack(side="right", padx=(px(8), 0))
        caixa_cnpj = tema.campo(dentro, self._office_vars["cnpj"])
        caixa_cnpj.pack(side="left", fill="x", expand=True)
        caixa_cnpj.entrada.bind("<Return>", lambda _e: self._buscar_escritorio())

        for texto, nome, linha, coluna, colunas in (
            ("RAZÃO SOCIAL", "razao_social", 1, 0, 2),
            ("NOME NA MARCA D'ÁGUA (FANTASIA)", "nome_fantasia", 2, 0, 2),
            ("ENDEREÇO", "endereco", 3, 0, 2),
            ("TELEFONE", "telefone", 4, 0, 1),
            ("E-MAIL", "email", 4, 1, 1),
            ("ANÁLISE TÉCNICA REALIZADA POR (NOME)", "responsavel", 5, 0, 2),
        ):
            tema.campo(rotular(texto, linha, coluna, colunas), self._office_vars[nome]).pack(fill="x")

        tema.Chave(form, "Aplicar marca d'água nos PDFs", self.marca_ativa_var,
                   command=self._alterou_escritorio).grid(row=6, column=0, columnspan=2, sticky="w", pady=(px(4), px(10)))
        acoes = tk.Frame(form, bg=BG_CARD)
        acoes.grid(row=7, column=0, columnspan=2, sticky="w")
        tema.Botao(acoes, "Salvar", self._salvar_escritorio, "ouro").pack(side="left")
        tk.Label(acoes, textvariable=self.office_status_var, bg=BG_CARD, fg=TEXT_MUTED,
                 font=(tema.SANS, 9), padx=px(10)).pack(side="left")

        previa = tema.cartao(corpo)
        previa.grid(row=0, column=1, sticky="nsew")
        tema.rotulo(previa, "PRÉVIA DA PÁGINA", 8, tema.GOLD_DARK, "bold").pack(anchor="w")
        self.previa_canvas = tk.Canvas(previa, bg="#EFEBE1", highlightthickness=0, width=px(250), height=px(320))
        self.previa_canvas.pack(fill="both", expand=True, pady=(px(8), 0))
        self.previa_canvas.bind("<Configure>", lambda _e: self._desenhar_previa())
        for var in self._office_vars.values():
            var.trace_add("write", lambda *_a: self._alterou_escritorio())

    def _escritorio_do_formulario(self) -> marca.Escritorio:
        valores = {nome: var.get().strip() for nome, var in self._office_vars.items()}
        valores["cnpj"] = "".join(c for c in valores["cnpj"] if c.isdigit())
        return marca.Escritorio(**valores, marca_ativa=self.marca_ativa_var.get())

    def _alterou_escritorio(self) -> None:
        self.office_status_var.set("Alterações ainda não salvas")
        self._desenhar_previa()

    def _desenhar_previa(self) -> None:
        tela = self.previa_canvas
        largura, altura = tela.winfo_width(), tela.winfo_height()
        if largura < 80 or altura < 80:
            return
        tela.delete("all")
        e = self._escritorio_do_formulario()
        w = min(largura - px(20), (altura - px(20)) / 1.414)
        h = w * 1.414
        x, y = (largura - w) / 2, (altura - h) / 2
        tela.create_rectangle(x + px(3), y + px(4), x + w + px(3), y + h + px(4), fill="#DCD5C5", outline="")
        tela.create_rectangle(x, y, x + w, y + h, fill="#FFFFFF", outline=BORDER_COLOR)
        tela.create_rectangle(x + w * .07, y + h * .05, x + w * .93, y + h * .14, fill=tema.INK, outline="")
        tela.create_line(x + w * .07, y + h * .14, x + w * .93, y + h * .14, fill=tema.GOLD, width=2)
        for i in range(11):
            yy = y + h * (.2 + i * .055)
            tela.create_line(x + w * .07, yy, x + w * (.93 if i % 3 else .7), yy, fill="#E7E3D9", width=px(3))
        if e.marca_ativa and e.nome:
            linhas = marca.quebrar_nome(e.nome)
            corpo = max(8, int(w * marca.tamanho_marca(linhas) / 595))
            passo = corpo * 1.25
            topo = y + h * .5 - passo * (len(linhas) - 1) / 2
            for i, linha in enumerate(linhas):
                tela.create_text(x + w / 2, topo + passo * i, text=linha, fill="#C3C7D0",
                                 font=(tema.SERIF, -corpo, "bold"))
            if e.cnpj:
                tela.create_text(x + w / 2, topo + passo * len(linhas), text=f"CNPJ {marca.cnpj_formatado(e.cnpj)}",
                                 fill="#C3C7D0", font=(tema.SERIF, -max(7, int(w * .025))))
        if e.responsavel:
            tela.create_line(x + w * .065, y + h * .03, x + w * .065, y + h * .97, fill=tema.GOLD)
            tela.create_text(x + w * .035, y + h * .5, angle=90, fill=tema.INK,
                             font=("Times New Roman", -max(7, int(w * .028))),
                             text=f"{marca.ASSINATURA} {e.responsavel}")

    def _buscar_escritorio(self) -> None:
        if str(self.office_search_btn["state"]) == "disabled":
            return
        cnpj = self._office_vars["cnpj"].get()
        self.office_search_btn.configure(state="disabled", text="Buscando...")
        self.office_status_var.set("Consultando o CNPJ...")

        def concluir(achado: marca.Escritorio | None, erro: str) -> None:
            self.office_search_btn.configure(state="normal", text="Buscar dados")
            if achado is None:
                self.office_status_var.set("")
                messagebox.showwarning("CNPJ do escritório", erro)
                return
            for nome in ("razao_social", "nome_fantasia", "endereco", "telefone", "email"):
                self._office_vars[nome].set(getattr(achado, nome))
            self._office_vars["cnpj"].set(marca.cnpj_formatado(achado.cnpj))
            self.office_status_var.set("Dados encontrados. Confira e clique em Salvar.")

        def trabalho() -> None:
            try:
                achado, erro = marca.buscar_escritorio(cnpj), ""
            except Exception as exc:  # noqa: BLE001
                achado, erro = None, str(exc)
            self.root.after(0, lambda: concluir(achado, erro))

        threading.Thread(target=trabalho, daemon=True).start()

    def _salvar_escritorio(self) -> None:
        try:
            marca.salvar(self._escritorio_do_formulario())
        except OSError as exc:
            messagebox.showerror("Não foi possível salvar", str(exc))
            return
        self.office_status_var.set("Salvo. Os próximos PDFs já saem assim.")

    def _build_audit_tab(self) -> None:
        container = tk.Frame(self.tab_audit, bg=BG_MAIN, padx=8, pady=8)
        container.pack(fill="both", expand=True)

        # Card de entrada e ações
        top_card = tk.Frame(container, bg=BG_CARD, padx=12, pady=10, highlightbackground=BORDER_COLOR, highlightthickness=1)
        top_card.pack(fill="x", pady=(0, 8))

        label_row = tk.Frame(top_card, bg=BG_CARD)
        label_row.pack(fill="x")
        tk.Label(label_row, text="Arquivo XML da NFS-e:", bg=BG_CARD, fg=ACCENT_DARK, font=("Segoe UI", 9, "bold")).pack(side="left")
        tema.Chave(label_row, "PDF técnico (escritório) em vez do PDF do cliente", self.include_diag_var).pack(side="right")

        tema.Chave(label_row, "Consultar CNAE do CNPJ online", self.check_cnpj_var).pack(side="right", padx=(0, px(14)))

        row_in = tk.Frame(top_card, bg=BG_CARD)
        row_in.pack(fill="x", pady=(5, 8))
        tema.campo(row_in, self.xml_path_var).pack(side="left", fill="x", expand=True, padx=(0, px(8)))
        tema.Botao(row_in, "Selecionar XML...", self._choose_xml, "contorno").pack(side="left", padx=(0, 6))
        tema.Botao(row_in, "Auditar Pasta...", self._audit_folder, "contorno").pack(side="left")

        row_actions = tk.Frame(top_card, bg=BG_CARD)
        row_actions.pack(fill="x")
        for texto, comando, estilo in (
            ("Cruzar com Tabela (Auditar)", self._run_xml_audit, "escuro"),
            ("Gerar PDF para o Cliente", self._generate_xml_pdf, "ouro"),
            ("Lote Incorretos (Pasta Raiz)...", self._audit_root_incorrect_batch, "contorno"),
            ("Abrir Último PDF", self._open_last_pdf, "contorno"),
        ):
            tema.Botao(row_actions, texto, comando, estilo).pack(side="left", padx=(0, px(8)))

        # Banner de status
        self.banner_frame = tk.Frame(container, bg="#EFEADD", padx=px(14), pady=px(8), highlightbackground=BORDER_COLOR, highlightthickness=1)
        self.banner_frame.pack(fill="x", pady=(0, 8))
        self.banner_title_lbl = tk.Label(
            self.banner_frame,
            text="Selecione um arquivo .xml e clique em 'Cruzar com Tabela (Auditar)'.",
            bg="#EFEADD",
            fg=TEXT_PRIMARY,
            font=("Segoe UI", 10, "bold"),
        )
        self.banner_title_lbl.pack(anchor="w")
        self.banner_sub_lbl = tk.Label(
            self.banner_frame,
            text="Na tela você vê a conferência técnica; o PDF gerado vai direto e limpo para o cliente.",
            bg="#EFEADD",
            fg=TEXT_MUTED,
            font=("Segoe UI", 8),
        )
        self.banner_sub_lbl.pack(anchor="w")

        # Painel de detalhes (para o escritório)
        detail_card = tk.Frame(container, bg=BG_CARD, padx=10, pady=8, highlightbackground=BORDER_COLOR, highlightthickness=1)
        detail_card.pack(side="bottom", fill="x")
        tk.Label(detail_card, text="Detalhes Técnicos (Escritório):", bg=BG_CARD, fg=ACCENT_DARK, font=("Segoe UI", 8, "bold")).pack(
            anchor="w"
        )
        self.detail_text = tk.Text(detail_card, height=3, bg=BG_SUBTLE, fg=TEXT_PRIMARY, relief="flat", font=("Segoe UI", 8), wrap="word")
        self.detail_text.pack(fill="x", pady=(4, 0))
        self.detail_text.configure(state="disabled")

        # Tabela com quebra de linha automática (não corta Padrão Ideal)
        table_card = tk.Frame(container, bg=BG_CARD, padx=8, pady=8, highlightbackground=BORDER_COLOR, highlightthickness=1)
        table_card.pack(fill="both", expand=True, pady=(0, 8))

        self.audit_table = AuditTable(table_card, on_select=self._on_row_select)
        self.audit_table.pack(fill="both", expand=True)

    def _build_settings_tab(self) -> None:
        container = tk.Frame(self.tab_settings, bg=BG_MAIN, padx=14, pady=14)
        container.pack(fill="both", expand=True)

        # Card da planilha integrada / customizada
        sheet_card = tk.Frame(container, bg=BG_CARD, padx=16, pady=14, highlightbackground=BORDER_COLOR, highlightthickness=1)
        sheet_card.pack(fill="x", pady=(0, 12))

        tk.Label(
            sheet_card,
            text="Planilha Oficial da Reforma Tributária (REF.T)",
            bg=BG_CARD,
            fg=ACCENT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w")

        tk.Label(
            sheet_card,
            text="O programa já vem com a tabela oficial da Reforma Tributária, gerada dos dados públicos da Receita Federal. "
            "Quando a Receita publicar dados novos, clique em \"Atualizar tabela da Receita\" (precisa de internet). "
            "Também é possível escolher outra planilha .xlsx no mesmo formato (docs/03-trocar-planilha.md).",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
            wraplength=820,
            justify="left",
        ).pack(anchor="w", pady=(4, 10))

        mode_row = tk.Frame(sheet_card, bg=BG_CARD)
        mode_row.pack(fill="x", pady=(0, 8))
        self.mode_badge_lbl = tk.Label(
            mode_row,
            textvariable=self.excel_mode_var,
            bg=OK_BG,
            fg=OK_FG,
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        )
        self.mode_badge_lbl.pack(side="left")

        tk.Label(
            mode_row,
            textvariable=self.excel_stats_var,
            bg=BG_CARD,
            fg=TEXT_PRIMARY,
            font=("Segoe UI", 9),
            padx=12,
        ).pack(side="left")

        tk.Label(sheet_card, text="Planilha em uso:", bg=BG_CARD, fg=ACCENT_DARK, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tema.campo(sheet_card, self.excel_var, state="readonly").pack(fill="x", pady=(4, 12))

        btn_row = tk.Frame(sheet_card, bg=BG_CARD)
        btn_row.pack(fill="x")
        self.update_table_btn = tema.Botao(btn_row, "Atualizar tabela da Receita", self._atualizar_tabela_receita, "ouro")
        self.update_table_btn.pack(side="left", padx=(0, px(8)))
        tema.Botao(btn_row, "Escolher planilha...", self._choose_excel, "escuro").pack(side="left", padx=(0, px(8)))
        self.reset_excel_btn = tema.Botao(btn_row, "Voltar à tabela que veio com o programa", self._reset_default_excel, "contorno")
        self.reset_excel_btn.pack(side="left")

        # Pasta dos PDFs e mapa de CNAE lado a lado (cabem em janelas baixas)
        linha_inferior = tk.Frame(container, bg=BG_MAIN)
        linha_inferior.pack(fill="x")
        linha_inferior.columnconfigure(0, weight=1, uniform="cartoes")
        linha_inferior.columnconfigure(1, weight=1, uniform="cartoes")
        pdf_card = tk.Frame(linha_inferior, bg=BG_CARD, padx=16, pady=14, highlightbackground=BORDER_COLOR, highlightthickness=1)
        pdf_card.grid(row=0, column=0, sticky="nsew", padx=(0, px(6)))
        tk.Label(
            pdf_card,
            text="Pasta de Destino dos Relatórios PDF",
            bg=BG_CARD,
            fg=ACCENT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w")
        tk.Label(
            pdf_card,
            text=str(DEFAULT_OUTPUT_DIR),
            wraplength=px(400),
            justify="left",
            bg=BG_SUBTLE,
            fg=TEXT_PRIMARY,
            font=("Segoe UI", 9),
            anchor="w",
            padx=8,
            pady=6,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
        ).pack(fill="x", pady=(6, 10))
        tema.Botao(pdf_card, "Abrir Pasta de PDFs", self._open_pdf_folder, "escuro").pack(anchor="w")

        mapa_card = tema.cartao(linha_inferior, padx=16, pady=14)
        mapa_card.grid(row=0, column=1, sticky="nsew", padx=(px(6), 0))
        tk.Label(mapa_card, text="Mapa de CNAE → serviço", bg=BG_CARD, fg=ACCENT_DARK, font=("Segoe UI", 11, "bold")).pack(anchor="w")
        tk.Label(
            mapa_card,
            text="Define o código, o NBS e a classificação recomendados para cada CNAE. A primeira linha de cada CNAE é o padrão. "
            "Salve o arquivo e rode a auditoria de novo; não precisa reiniciar. Veja docs/04-mapa-de-cnae.md.",
            bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9), wraplength=px(400), justify="left",
        ).pack(anchor="w", pady=(4, 10))
        tema.Botao(mapa_card, "Editar mapa de CNAE (abre no Excel)", self._editar_mapa, "escuro").pack(anchor="w")

    def _refresh_excel_mode_labels(self) -> None:
        da_receita = bool(tabela_receita.origem(Path(self.excel_var.get())))
        if self._is_custom_excel:
            self.excel_mode_var.set("TABELA DA RECEITA ATUALIZADA" if da_receita else "PLANILHA PERSONALIZADA")
            self.mode_badge_lbl.configure(bg=OK_BG if da_receita else WARN_BG, fg=OK_FG if da_receita else WARN_FG)
            self.reset_excel_btn.configure(state="normal")
        else:
            self.excel_mode_var.set("TABELA DA RECEITA" if da_receita else "PLANILHA PADRÃO")
            self.mode_badge_lbl.configure(bg=OK_BG, fg=OK_FG)
            self.reset_excel_btn.configure(state="disabled")

    def _load_table_async(self) -> None:
        excel_path = Path(self.excel_var.get())

        def worker() -> None:
            try:
                tab = ReformaTabela(excel_path)
                self.root.after(0, lambda: self._on_table_loaded(tab, None))
            except Exception as exc:  # noqa: BLE001
                self.root.after(0, lambda err=exc: self._on_table_loaded(None, err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_table_loaded(self, tab: ReformaTabela | None, err: Exception | None) -> None:
        if err or tab is None:
            if self._is_custom_excel:
                # Se uma planilha personalizada falhar, volta para a padrão (se ela existir)
                self._is_custom_excel = False
                self._save_excel_preference(None)
                self.excel_var.set(str(DEFAULT_EXCEL))
                self._refresh_excel_mode_labels()
                messagebox.showwarning(
                    "Aviso na Planilha Personalizada",
                    f"Não foi possível usar a planilha escolhida:\n{err}\n\nO aplicativo voltou à planilha padrão.",
                )
                self._load_table_async()
                return
            self.excel_stats_var.set("Planilha de referência não carregada.")
            self.status_bar_var.set("Escolha a planilha de referência em Configurações para começar.")
            self._mostrar_pagina("config")
            if isinstance(err, FileNotFoundError):
                messagebox.showinfo(
                    "Falta a planilha de referência",
                    "Para auditar, o programa precisa da planilha oficial da Reforma Tributária "
                    "(.xlsx com as abas CST IBS-CBS, cClassTrib IBS-CBS e Serviços (LC 116)).\n\n"
                    "Clique em OK e escolha o arquivo. Isso é feito uma única vez.\n"
                    "O formato está explicado em docs/03-trocar-planilha.md.",
                )
                self._choose_excel()
            else:
                messagebox.showerror("Planilha de referência", str(err))
            return

        self.tabela = tab
        stats = f"{len(tab.servicos)} regras de serviços (LC 116) e {len(tab.cclasstrib_map)} classificações."
        procedencia = tabela_receita.origem(Path(self.excel_var.get()))
        self.excel_stats_var.set(f"{stats}  {procedencia}." if procedencia else stats)
        self.status_bar_var.set(f"Tabela carregada: {stats}")
        if self.xml_path_var.get().strip() and Path(self.xml_path_var.get().strip()).exists():
            self._run_xml_audit()

    def _choose_excel(self) -> None:
        path = filedialog.askopenfilename(title="Selecionar Planilha REF.T", filetypes=[("Planilhas Excel", "*.xlsx")])
        if path:
            chosen = Path(path)
            try:
                validar_planilha(chosen)
            except (PlanilhaInvalida, FileNotFoundError) as exc:
                messagebox.showerror("Planilha fora do formato", str(exc))
                return
            self._is_custom_excel = True
            self.excel_var.set(str(chosen))
            self._save_excel_preference(chosen)
            self._refresh_excel_mode_labels()
            self.status_bar_var.set("Carregando planilha REF.T personalizada...")
            self._load_table_async()

    def _atualizar_tabela_receita(self) -> None:
        if str(self.update_table_btn["state"]) == "disabled":
            return
        if not messagebox.askyesno(
            "Atualizar tabela da Receita",
            "O programa vai baixar os dados públicos mais recentes da Receita Federal (cerca de 5 MB, do repositório "
            "oficial da calculadora da Reforma Tributária no GitHub) e montar uma tabela nova.\n\n"
            "Nenhum dado seu ou dos seus clientes é enviado. Leva cerca de um minuto. Continuar?",
        ):
            return
        destino = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "Auditor_NFSe" / tabela_receita.SAIDA_PADRAO.name
        provisorio = destino.with_suffix(".tmp.xlsx")
        self.update_table_btn.configure(state="disabled", text="Atualizando...")

        def avisar(msg: str) -> None:
            self.root.after(0, lambda: self.status_bar_var.set(msg))

        def concluir(resumo: dict | None, erro: str) -> None:
            self.update_table_btn.configure(state="normal", text="Atualizar tabela da Receita")
            if resumo is None:
                self.status_bar_var.set("A tabela não foi atualizada.")
                messagebox.showerror("Atualizar tabela da Receita",
                                     f"Não foi possível atualizar. A tabela atual continua em uso.\n\n{erro}")
                return
            self._is_custom_excel = True
            self.excel_var.set(str(destino))
            self._save_excel_preference(destino)
            self._refresh_excel_mode_labels()
            self._load_table_async()
            messagebox.showinfo(
                "Tabela atualizada",
                f"Tabela da Receita atualizada: {resumo['regras']} regras de serviço e "
                f"{resumo['classificacoes']} classificações (commit {str(resumo['commit'])[:7]}).",
            )

        def trabalho() -> None:
            try:
                destino.parent.mkdir(parents=True, exist_ok=True)
                resumo = tabela_receita.gerar(provisorio, progresso=avisar)
                validar_planilha(provisorio)
                lida = ReformaTabela(provisorio)  # confere que o programa consegue ler antes de trocar
                provisorio.replace(destino)
                resumo["regras"], resumo["classificacoes"] = len(lida.servicos), len(lida.cclasstrib_map)
                resultado, erro = resumo, ""
            except BaseException as exc:  # noqa: BLE001 - SystemExit também vem do gerador
                provisorio.unlink(missing_ok=True)
                resultado, erro = None, str(exc) or exc.__class__.__name__
            self.root.after(0, lambda: concluir(resultado, erro))

        threading.Thread(target=trabalho, daemon=True).start()

    def _reset_default_excel(self) -> None:
        self._is_custom_excel = False
        self.excel_var.set(str(DEFAULT_EXCEL))
        self._save_excel_preference(None)
        self._refresh_excel_mode_labels()
        self.status_bar_var.set("Voltando à tabela que veio com o programa...")
        self._load_table_async()

    def _choose_xml(self) -> None:
        path = filedialog.askopenfilename(title="Selecionar XML da NFS-e", filetypes=[("Arquivos XML", "*.xml"), ("Todos", "*.*")])
        if path:
            self.xml_path_var.set(path)
            self._run_xml_audit()

    def _set_details(self, lines: list[str]) -> None:
        self.detail_text.configure(state="normal")
        self.detail_text.delete("1.0", "end")
        self.detail_text.insert("1.0", "\n".join(lines))
        self.detail_text.configure(state="disabled")

    def _apply_audit_result(self, res: AuditResult) -> None:
        nfse = res.nfse
        self.current_result = res
        self.audit_table.set_checks(res.checks)

        cnae_sub = ""
        if res.cnpj_info and not res.cnpj_info.erro and res.cnpj_info.cnae_principal:
            cp = res.cnpj_info.cnae_principal
            cnae_sub = f" • CNAE: {cp.codigo}"

        if res.overall_status == "IDEAL":
            self._set_banner(
                OK_BG,
                OK_FG,
                f"CONFORME — {nfse.arquivo} já está no padrão IDEAL!",
                f"Prestador: {nfse.emit_nome} ({format_cnpj_cpf(nfse.emit_cnpj)}) • NFS-e nº {nfse.numero_nfse} • Emissão: {nfse.data_emissao}{cnae_sub}",
            )
            self.status_bar_var.set(f"Auditoria concluída: {nfse.arquivo} está no padrão IDEAL.")
        else:
            self._set_banner(
                WARN_BG,
                WARN_FG,
                f"AJUSTES RECOMENDADOS — {nfse.arquivo} possui divergências frente à tabela REF.T",
                f"Prestador: {nfse.emit_nome} ({format_cnpj_cpf(nfse.emit_cnpj)}) • NFS-e nº {nfse.numero_nfse} • Emissão: {nfse.data_emissao}{cnae_sub}",
            )
            self.status_bar_var.set(f"Auditoria concluída: {nfse.arquivo} requer ajustes.")

        self._set_details(res.notes or ["Todas as validações concluídas."])

    def _run_xml_audit(self, on_complete: Callable[[], None] | None = None) -> None:
        if not self.tabela:
            messagebox.showinfo("Aguarde", "A planilha REF.T ainda está sendo carregada.")
            return
        xml_str = self.xml_path_var.get().strip()
        if not xml_str:
            messagebox.showwarning("XML não selecionado", "Selecione um arquivo .xml primeiro.")
            return
        xml_path = Path(xml_str)
        if not xml_path.exists():
            messagebox.showerror("Arquivo não encontrado", f"Arquivo não encontrado:\n{xml_path}")
            return

        try:
            cls = classify_nfse_xml(xml_path)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Erro ao ler XML", f"Falha ao processar o XML:\n{exc}")
            return

        if cls.kind != "NFSE" or cls.nfse is None:
            self.current_result = None
            self.audit_table.clear()
            self._set_banner(
                WARN_BG,
                WARN_FG,
                f"ARQUIVO IGNORADO — {xml_path.name}",
                cls.reason or "Este XML não representa uma NFS-e emitida.",
            )
            self._set_details([cls.reason or "Arquivo ignorado por não ser uma NFS-e válida."])
            return

        nfse = cls.nfse
        if nfse.invalid_reason:
            self.current_result = None
            self.audit_table.clear()
            self._set_banner(
                "#FEE2E2",
                ERR_FG,
                f"NOTA NÃO VÁLIDA — {nfse.arquivo} ({nfse.invalid_reason})",
                f"Prestador: {nfse.emit_nome} ({format_cnpj_cpf(nfse.emit_cnpj)}) • NFS-e nº {nfse.numero_nfse}",
            )
            self._set_details([f"Esta nota foi identificada como inválida ({nfse.invalid_reason}) e não é considerada na auditoria."])
            return

        tabela = self.tabela
        check_cnpj = self.check_cnpj_var.get()
        if not check_cnpj:
            res = audit_nfse(nfse, tabela, check_cnpj=False)
            self._apply_audit_result(res)
            if on_complete:
                on_complete()
            return

        self._audit_seq += 1
        seq = self._audit_seq
        self.status_bar_var.set(f"Consultando CNAE do CNPJ {format_cnpj_cpf(nfse.emit_cnpj)} e auditando...")
        self._set_banner(
            "#EFEADD",
            TEXT_PRIMARY,
            f"Consultando CNPJ e auditando {nfse.arquivo}...",
            f"Prestador: {nfse.emit_nome} ({format_cnpj_cpf(nfse.emit_cnpj)})",
        )

        def worker() -> None:
            res = audit_nfse(nfse, tabela, check_cnpj=True)

            def finish() -> None:
                if seq != self._audit_seq:
                    return
                self._apply_audit_result(res)
                if on_complete:
                    on_complete()

            self.root.after(0, finish)

        threading.Thread(target=worker, daemon=True).start()

    def _on_row_select(self, idx: int) -> None:
        if not self.current_result:
            return
        if 0 <= idx < len(self.current_result.checks):
            c = self.current_result.checks[idx]
            lines = [f"[{c.status}] {c.campo}: {c.detalhe}", ""] + self.current_result.notes
            self._set_details(lines)

    def _set_banner(self, bg: str, fg: str, title: str, sub: str) -> None:
        self.banner_frame.configure(bg=bg)
        self.banner_title_lbl.configure(bg=bg, fg=fg, text=title)
        self.banner_sub_lbl.configure(bg=bg, fg=fg, text=sub)

    def _generate_xml_pdf(self) -> None:
        if not self.tabela:
            return
        if not self.current_result or self.current_result.nfse.arquivo != Path(self.xml_path_var.get().strip()).name:
            self._run_xml_audit(on_complete=self._generate_xml_pdf)
            return

        default_name = build_client_pdf_filename(
            self.current_result.nfse,
            Path(self.current_result.nfse.arquivo).stem,
        )
        target = DEFAULT_OUTPUT_DIR / default_name
        self._export_pdf_async(self.current_result, target)

    def _audit_folder(self) -> None:
        if not self.tabela:
            messagebox.showinfo("Aguarde", "A planilha REF.T ainda está sendo carregada.")
            return
        if self._batch_running:
            messagebox.showinfo("Processamento em andamento", "Aguarde a conclusão do lote atual.")
            return
        folder = filedialog.askdirectory(title="Selecionar Pasta com XMLs")
        if not folder:
            return
        xmls = find_xml_files(Path(folder), recursive=False)
        if not xmls:
            messagebox.showinfo("Sem XMLs", "Nenhum arquivo .xml encontrado na pasta escolhida.")
            return

        tabela = self.tabela
        include_diag = self.include_diag_var.get()
        check_cnpj = self.check_cnpj_var.get()
        self._batch_running = True
        self.status_bar_var.set(f"Auditando {len(xmls)} XML(s) em lote...")

        def worker() -> None:
            ok_count = 0
            adj_count = 0
            ignored_count = 0
            last_pdf: Path | None = None
            errors: list[str] = []
            invalidated_keys: set[str] = set()
            valid_notes = []

            for idx, xf in enumerate(xmls, 1):
                self.root.after(0, lambda i=idx, tot=len(xmls), name=xf.name: self.status_bar_var.set(f"Lendo XML ({i}/{tot}): {name}"))
                try:
                    cls = classify_nfse_xml(xf)
                    if cls.kind == "EVENT":
                        ignored_count += 1
                        if cls.cancelled_key:
                            invalidated_keys.add(cls.cancelled_key)
                        continue
                    if cls.kind != "NFSE" or cls.nfse is None:
                        ignored_count += 1
                        continue
                    if cls.nfse.ch_substda:
                        invalidated_keys.add(cls.nfse.ch_substda)
                    if cls.nfse.invalid_reason:
                        ignored_count += 1
                        continue
                    valid_notes.append((xf, cls.nfse))
                except Exception as exc:  # noqa: BLE001
                    errors.append(f"{xf.name}: {exc}")

            for idx, (xf, nfse) in enumerate(valid_notes, 1):
                if nfse.ch_nfse and nfse.ch_nfse in invalidated_keys:
                    ignored_count += 1
                    continue
                self.root.after(
                    0,
                    lambda i=idx, tot=len(valid_notes), name=nfse.emit_nome: self.status_bar_var.set(f"Gerando PDF ({i}/{tot}): {name}"),
                )
                try:
                    res = audit_nfse(nfse, tabela, check_cnpj=check_cnpj)
                    if res.overall_status == "IDEAL":
                        ok_count += 1
                    else:
                        adj_count += 1
                    pdf_path = DEFAULT_OUTPUT_DIR / build_client_pdf_filename(nfse, xf.stem, include_cnpj=True)
                    last_pdf = export_pdf(
                        render_html(res, tabela, include_audit_table=include_diag),
                        pdf_path,
                        res=res,
                        tabela=tabela,
                        include_audit_table=include_diag,
                    )
                except Exception as exc:  # noqa: BLE001
                    errors.append(f"{xf.name}: {exc}")

            def finish() -> None:
                self._batch_running = False
                if last_pdf:
                    self.last_pdf_path = last_pdf
                self.status_bar_var.set(
                    f"Lote concluído: {ok_count} IDEAL, {adj_count} com ajustes, {ignored_count} inválida(s)/evento(s), {len(errors)} erro(s)."
                )
                msg = (
                    f"Auditoria em lote concluída!\n\n"
                    f"• XMLs no padrão IDEAL: {ok_count}\n"
                    f"• XMLs com ajustes/alertas: {adj_count}\n"
                    f"• Canceladas, substituídas ou eventos ignorados: {ignored_count}\n"
                    f"• Erros de leitura: {len(errors)}\n\n"
                    f"PDFs salvos em:\n{DEFAULT_OUTPUT_DIR}"
                )
                if errors:
                    msg += "\n\nDetalhes dos erros:\n" + "\n".join(errors[:5])
                messagebox.showinfo("Resultado do Lote", msg)

            self.root.after(0, finish)

        threading.Thread(target=worker, daemon=True).start()

    def _audit_root_incorrect_batch(self) -> None:
        if not self.tabela:
            messagebox.showinfo("Aguarde", "A planilha REF.T ainda está sendo carregada.")
            return
        if self._batch_running:
            messagebox.showinfo("Processamento em andamento", "Aguarde a conclusão do lote atual.")
            return
        folder = filedialog.askdirectory(title="Selecionar Pasta Raiz com XMLs (inclui todas as subpastas)")
        if not folder:
            return

        root_dir = Path(folder)
        xmls = find_xml_files(root_dir, recursive=True)
        if not xmls:
            messagebox.showinfo("Sem XMLs", "Nenhum arquivo .xml encontrado na pasta raiz e subpastas.")
            return

        tabela = self.tabela
        check_cnpj = self.check_cnpj_var.get()
        batch_dir = DEFAULT_OUTPUT_DIR / f"Lote_Incorretos_{datetime.now():%Y%m%d_%H%M%S}"
        cancel_event = threading.Event()
        dlg = BatchProgressDialog(self.root, total_xmls=len(xmls), on_cancel=cancel_event.set, output_dir=batch_dir)

        self._batch_running = True
        self.status_bar_var.set(f"Fase 1/2: Lendo {len(xmls)} XML(s) da pasta raiz...")

        def on_progress(phase: str, idx: int, total: int, filename: str, company_name: str) -> None:
            def _ui_update() -> None:
                if phase == "scan":
                    self.status_bar_var.set(f"Lendo XML ({idx}/{total}): {company_name}")
                else:
                    self.status_bar_var.set(f"Gerando PDF — Empresa {idx}/{total}: {company_name}")
                if dlg.winfo_exists():
                    dlg.update_progress(phase, idx, total, filename, company_name)

            self.root.after(0, _ui_update)

        def worker() -> None:
            summary = run_incorrect_batch_export(
                root_dir=root_dir,
                output_dir=batch_dir,
                tabela=tabela,
                include_audit_table=True,
                recursive=True,
                check_cnpj=check_cnpj,
                progress_cb=on_progress,
                cancel_event=cancel_event,
            )

            def finish() -> None:
                self._batch_running = False
                gerados = len(summary.generated_pdfs)
                if summary.generated_pdfs:
                    self.last_pdf_path = summary.generated_pdfs[-1]
                self.status_bar_var.set(
                    f"Lote raiz concluído: {gerados} PDF(s) gerado(s) | "
                    f"{summary.ideal_count} IDEAL | {summary.duplicate_cnpj_skipped} CNPJ duplicado ignorado."
                )
                if dlg.winfo_exists():
                    dlg.mark_finished(summary)

            self.root.after(0, finish)

        threading.Thread(target=worker, daemon=True).start()

    def _export_pdf_async(self, res: AuditResult, target: Path) -> None:
        if not self.tabela:
            return
        tabela = self.tabela
        include_diag = self.include_diag_var.get()
        self.status_bar_var.set(f"Gerando PDF: {target.name}...")

        def worker() -> None:
            try:
                pdf_out = export_pdf(
                    render_html(res, tabela, include_audit_table=include_diag),
                    target,
                    res=res,
                    tabela=tabela,
                    include_audit_table=include_diag,
                )
                self.root.after(0, lambda: self._on_pdf_done(pdf_out, None))
            except Exception as exc:  # noqa: BLE001
                self.root.after(0, lambda err=exc: self._on_pdf_done(None, err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_pdf_done(self, pdf_out: Path | None, err: Exception | None) -> None:
        if err or pdf_out is None:
            self.status_bar_var.set(f"Erro ao gerar PDF: {err}")
            messagebox.showerror("Erro ao gerar PDF", f"Não foi possível gerar o PDF:\n{err}")
            return
        self.last_pdf_path = pdf_out
        self.status_bar_var.set(f"PDF gerado com sucesso: {pdf_out}")
        if messagebox.askyesno("PDF Gerado", f"PDF salvo em:\n{pdf_out}\n\nDeseja abrir o PDF agora?"):
            os.startfile(str(pdf_out))

    def _open_last_pdf(self) -> None:
        if self.last_pdf_path and self.last_pdf_path.exists():
            os.startfile(str(self.last_pdf_path))
        else:
            messagebox.showinfo("Nenhum PDF ainda", "Gere um PDF primeiro para abri-lo por aqui.")

    def _editar_mapa(self) -> None:
        try:
            os.startfile(str(preparar_mapa_do_usuario()))
        except OSError as exc:
            messagebox.showerror("Mapa de CNAE", f"Não foi possível abrir o arquivo:\n{exc}")

    def _open_pdf_folder(self) -> None:
        DEFAULT_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        os.startfile(str(DEFAULT_OUTPUT_DIR))


def main() -> None:
    tema.preparar_dpi()
    tema.identificar_app()
    root = tk.Tk()
    AuditorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
