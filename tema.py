"""Identidade visual do aplicativo: cores, escala de tela e componentes em Tkinter puro."""
from __future__ import annotations

import sys
import tkinter as tk
from pathlib import Path
from tkinter import font as tkfont
from tkinter import ttk
from typing import Callable

INK = "#0B1626"        # azul-noite da barra lateral
INK_SOFT = "#16263D"
GOLD = "#C6A15B"       # champanhe
GOLD_HOVER = "#D8B774"
GOLD_DARK = "#80642B"  # texto dourado sobre fundo claro
IVORY = "#F6F3EC"
CARD = "#FFFFFF"
HAIRLINE = "#E5DECF"
TEXT = "#1C2533"
MUTED = "#6B7280"

SERIF = "Georgia"
SANS = "Segoe UI"

_ESCALA = 1.0


def preparar_dpi() -> None:
    """Chamar antes de criar a janela: evita o texto borrado em telas com zoom."""
    if sys.platform == "win32":
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (OSError, AttributeError):
            pass


def identificar_app() -> None:
    """Faz a barra de tarefas do Windows usar o ícone do VHM, e não o do Python."""
    if sys.platform == "win32":
        try:
            import ctypes

            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("VHM.AuditorNFSe")
        except (OSError, AttributeError):
            pass


def aplicar_icone(janela: tk.Tk) -> None:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    arquivo = str(base / "recursos" / "vhm.ico")
    try:
        janela.iconbitmap(default=arquivo)
    except tk.TclError:
        return
    if sys.platform != "win32":
        return
    # O Tk entrega à barra de tarefas um ícone pequeno ampliado; aqui vão os tamanhos certos.
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.WinDLL("user32")
        user32.LoadImageW.restype = wintypes.HANDLE
        user32.LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int,
                                      ctypes.c_int, wintypes.UINT]
        user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.GetParent.restype = wintypes.HWND
        user32.GetParent.argtypes = [wintypes.HWND]
        janela.update_idletasks()
        hwnd = user32.GetParent(janela.winfo_id())
        escala = max(1.0, janela.winfo_fpixels("1i") / 96.0)
        for tipo, base_px in ((1, 48), (0, 16)):  # ICON_BIG (barra de tarefas) e ICON_SMALL (título)
            lado = int(round(base_px * escala))
            icone = user32.LoadImageW(None, arquivo, 1, lado, lado, 0x10)  # IMAGE_ICON, LR_LOADFROMFILE
            if icone:
                user32.SendMessageW(hwnd, 0x80, tipo, icone)  # WM_SETICON
    except (OSError, AttributeError):
        pass


def definir_escala(root: tk.Tk) -> None:
    global _ESCALA
    _ESCALA = max(1.0, root.winfo_fpixels("1i") / 96.0)


def px(valor: float) -> int:
    return int(round(valor * _ESCALA))


def barra_de_titulo_escura(janela: tk.Misc) -> None:
    if sys.platform != "win32":
        return
    try:
        import ctypes

        janela.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(janela.winfo_id())
        # 20 = modo escuro; 35 = cor da barra (Windows 11), no formato 0x00BBGGRR.
        for atributo, valor in ((20, 1), (35, 0x0026160B)):
            dado = ctypes.c_int(valor)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, atributo, ctypes.byref(dado), ctypes.sizeof(dado))
    except (OSError, AttributeError):
        pass


# nome -> (fundo, fundo ao passar o mouse, texto, borda)
ESTILOS = {
    "ouro": (GOLD, GOLD_HOVER, INK, GOLD),
    "escuro": (INK, INK_SOFT, "#F3E7CC", INK),
    "contorno": (CARD, "#F3EEE2", TEXT, "#D6CBB2"),
    "perigo": ("#8F2D2D", "#A83A3A", "#FFFFFF", "#8F2D2D"),
}


class Botao(tk.Canvas):
    """Botão arredondado. Aceita configure(state=, text=, estilo=) como um tk.Button."""

    def __init__(self, parent: tk.Misc, text: str, command: Callable[[], None], estilo: str = "escuro") -> None:
        super().__init__(parent, highlightthickness=0, bd=0, bg=parent.cget("bg"), takefocus=1, cursor="hand2")
        self._texto, self._comando, self._estilo = text, command, estilo
        self._estado, self._sobre, self._foco = "normal", False, False
        self._fonte = tkfont.Font(family=SANS, size=9, weight="bold")
        self.bind("<Enter>", lambda _e: self._marcar(sobre=True))
        self.bind("<Leave>", lambda _e: self._marcar(sobre=False))
        self.bind("<FocusIn>", lambda _e: self._marcar(foco=True))
        self.bind("<FocusOut>", lambda _e: self._marcar(foco=False))
        for evento in ("<ButtonRelease-1>", "<Return>", "<space>"):
            self.bind(evento, self._acionar)
        self._desenhar()

    def _marcar(self, sobre: bool | None = None, foco: bool | None = None) -> None:
        self._sobre = self._sobre if sobre is None else sobre
        self._foco = self._foco if foco is None else foco
        self._desenhar()

    def _acionar(self, evento: tk.Event) -> None:
        fora = str(evento.type) == "ButtonRelease" and not (
            0 <= evento.x <= self.winfo_width() and 0 <= evento.y <= self.winfo_height()
        )
        if self._estado != "disabled" and not fora:
            self._comando()

    def _desenhar(self) -> None:
        largura = self._fonte.measure(self._texto) + px(32)
        altura = self._fonte.metrics("linespace") + px(16)
        tk.Canvas.configure(self, width=largura, height=altura)
        fundo, fundo_sobre, texto, borda = ESTILOS[self._estilo]
        if self._estado == "disabled":
            fundo, texto, borda = "#E9E6DF", "#A3A099", "#E9E6DF"
        elif self._sobre:
            fundo = fundo_sobre
        self.delete("all")
        r, x0, y0, x1, y1 = px(9), 1, 1, largura - 2, altura - 2
        pontos = [
            x0 + r, y0, x0 + r, y0, x1 - r, y0, x1 - r, y0, x1, y0, x1, y0 + r, x1, y0 + r, x1, y1 - r, x1, y1 - r,
            x1, y1, x1 - r, y1, x1 - r, y1, x0 + r, y1, x0 + r, y1, x0, y1, x0, y1 - r, x0, y1 - r, x0, y0 + r,
            x0, y0 + r, x0, y0,
        ]
        self.create_polygon(pontos, smooth=True, fill=fundo, outline=GOLD_DARK if self._foco else borda,
                            width=2 if self._foco else 1)
        self.create_text(largura / 2, altura / 2, text=self._texto, fill=texto, font=self._fonte)

    def configure(self, cnf=None, **kw):  # type: ignore[override]
        self._estado = str(kw.pop("state", self._estado))
        self._texto = kw.pop("text", self._texto)
        self._estilo = kw.pop("estilo", self._estilo)
        if cnf or kw:
            tk.Canvas.configure(self, cnf, **kw)
        self._desenhar()

    config = configure

    def cget(self, chave: str):  # type: ignore[override]
        if chave == "state":
            return self._estado
        if chave == "text":
            return self._texto
        return super().cget(chave)

    __getitem__ = cget


def cartao(parent: tk.Misc, padx: int = 16, pady: int = 14) -> tk.Frame:
    return tk.Frame(parent, bg=CARD, padx=px(padx), pady=px(pady), highlightbackground=HAIRLINE,
                    highlightthickness=1)


def rotulo(parent: tk.Misc, texto: str, tamanho: int = 9, cor: str = TEXT, peso: str = "normal",
           familia: str = SANS, **kw) -> tk.Label:
    return tk.Label(parent, text=texto, bg=parent.cget("bg"), fg=cor, font=(familia, tamanho, peso), **kw)


def campo(parent: tk.Misc, variavel: tk.StringVar, **kw) -> tk.Frame:
    """Entrada de texto com moldura fina que fica dourada quando está em uso."""
    moldura = tk.Frame(parent, bg=CARD, highlightbackground="#D6CBB2", highlightcolor=GOLD, highlightthickness=1)
    entrada = tk.Entry(moldura, textvariable=variavel, relief="flat", bd=0, bg=CARD, fg=TEXT,
                       insertbackground=INK, font=(SANS, 10), readonlybackground="#FAF8F3", **kw)
    entrada.pack(fill="x", padx=px(9), pady=px(6))
    entrada.bind("<FocusIn>", lambda _e: moldura.configure(highlightbackground=GOLD), add="+")
    entrada.bind("<FocusOut>", lambda _e: moldura.configure(highlightbackground="#D6CBB2"), add="+")
    moldura.entrada = entrada  # type: ignore[attr-defined]
    return moldura


def aplicar_estilos_ttk() -> None:
    estilo = ttk.Style()
    estilo.theme_use("clam")
    estilo.configure(".", font=(SANS, 9), background=IVORY, foreground=TEXT)
    estilo.configure("TCheckbutton", background=CARD, foreground=TEXT, font=(SANS, 9), focuscolor=CARD,
                     indicatorsize=px(12), indicatormargin=(0, 0, px(6), 0))
    estilo.map("TCheckbutton", background=[("active", CARD)],
               indicatorbackground=[("selected", INK), ("!selected", CARD)],
               indicatorforeground=[("selected", GOLD_HOVER)])
    estilo.configure("Vertical.TScrollbar", background="#D9D1BF", troughcolor=IVORY, bordercolor=IVORY,
                     lightcolor="#D9D1BF", darkcolor="#D9D1BF", arrowcolor=GOLD_DARK)
    estilo.configure("Horizontal.TProgressbar", background=GOLD, troughcolor="#EAE4D6", bordercolor="#EAE4D6",
                     lightcolor=GOLD, darkcolor=GOLD)


class Chave(tk.Frame):
    """Interruptor liga/desliga ligado a um tk.BooleanVar (substitui a caixa de seleção)."""

    def __init__(self, parent: tk.Misc, text: str, variable: tk.BooleanVar,
                 command: Callable[[], None] | None = None) -> None:
        super().__init__(parent, bg=parent.cget("bg"), cursor="hand2", takefocus=1, highlightthickness=1,
                         highlightbackground=parent.cget("bg"), highlightcolor=GOLD)
        self._var, self._comando = variable, command
        self._pino = tk.Canvas(self, width=px(34), height=px(18), bg=self.cget("bg"), highlightthickness=0, bd=0)
        self._pino.pack(side="left")
        texto = tk.Label(self, text=text, bg=self.cget("bg"), fg=TEXT, font=(SANS, 9), padx=px(7))
        texto.pack(side="left")
        for alvo, evento in ((self._pino, "<Button-1>"), (texto, "<Button-1>"), (self, "<space>"), (self, "<Return>")):
            alvo.bind(evento, self._alternar)
        variable.trace_add("write", lambda *_a: self._desenhar())
        self._desenhar()

    def _alternar(self, _evento: tk.Event) -> None:
        self._var.set(not self._var.get())
        if self._comando:
            self._comando()

    def _desenhar(self) -> None:
        ligado = bool(self._var.get())
        largura, altura = px(34), px(18)
        cor = INK if ligado else "#CFC8B8"
        self._pino.delete("all")
        self._pino.create_oval(0, 0, altura - 1, altura - 1, fill=cor, outline=cor)
        self._pino.create_oval(largura - altura, 0, largura - 1, altura - 1, fill=cor, outline=cor)
        self._pino.create_rectangle(altura / 2, 0, largura - altura / 2, altura - 1, fill=cor, outline=cor)
        x = largura - altura + px(3) if ligado else px(3)
        self._pino.create_oval(x, px(3), x + altura - px(7), altura - px(4),
                               fill=GOLD_HOVER if ligado else "#FFFFFF", outline="")
