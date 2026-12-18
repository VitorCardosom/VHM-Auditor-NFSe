"""Gera vhm.ico. Os tamanhos pequenos são desenhados à parte: reduzir a arte grande apaga a moldura e afina o V."""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

FUNDO, MOLDURA, LETRA = (21, 18, 12, 255), (201, 169, 106, 255), (243, 218, 160, 255)


def quadro(tam: int) -> Image.Image:
    f = 8  # desenha maior e reduz, para suavizar as bordas
    n = tam * f
    img = Image.new("RGBA", (n, n), FUNDO)
    d = ImageDraw.Draw(img)
    margem = 0 if tam < 24 else max(1, round(tam * 0.07)) * f
    traco = max(1, round(tam / 32)) * f
    d.rectangle([margem, margem, n - 1 - margem, n - 1 - margem], outline=MOLDURA, width=traco)
    altura = 0.74 if tam <= 24 else 0.66 if tam <= 48 else 0.58
    nome = "timesbd.ttf" if tam <= 64 else "times.ttf"
    corpo = n
    while True:  # corpo em que o V ocupa a altura desejada
        fonte = ImageFont.truetype(nome, corpo)
        x0, y0, x1, y1 = d.textbbox((0, 0), "V", font=fonte)
        if y1 - y0 <= n * altura:
            break
        corpo -= f
    d.text(((n - (x1 - x0)) / 2 - x0, (n - (y1 - y0)) / 2 - y0), "V", font=fonte, fill=LETRA)
    return img.resize((tam, tam), Image.LANCZOS)


if __name__ == "__main__":
    tamanhos = [256, 128, 96, 64, 48, 40, 32, 24, 20, 16]
    quadros = [quadro(t) for t in tamanhos]
    quadros[0].save(Path(__file__).with_name("vhm.ico"), sizes=[(t, t) for t in tamanhos], append_images=quadros[1:])
