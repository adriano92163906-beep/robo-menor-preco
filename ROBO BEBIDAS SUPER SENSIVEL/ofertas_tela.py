"""
Le da IMAGEM da tela os precos riscados (preco antigo = oferta).

O app nao informa o preco antigo no texto de acessibilidade; ele so aparece
desenhado, riscado, embaixo do preco. Aqui:
  1. roda o OCR do Windows na tela inteira (acha nomes e precos);
  2. olha logo abaixo de cada preco se tem texto cinza (o preco riscado);
  3. se tiver, recorta, amplia, apaga o risco e le o numero.
"""

import re
import subprocess
from pathlib import Path

from PIL import Image

PASTA = Path(__file__).resolve().parent
OCR = PASTA / "ocr_windows.ps1"


def ocr(imagem):
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                        "-File", str(OCR), str(imagem)],
                       capture_output=True, timeout=90)
    linhas = []
    for l in r.stdout.decode("utf-8", "replace").splitlines():
        p = l.split(";", 4)
        if len(p) == 5 and p[0].isdigit():
            linhas.append({"x": int(p[0]), "y": int(p[1]), "w": int(p[2]), "h": int(p[3]), "t": p[4]})
    return linhas


def preco(texto):
    m = re.search(r"(\d{1,3}(?:\.\d{3})*,\d{2})", texto.replace(" ", ""))
    return float(m.group(1).replace(".", "").replace(",", ".")) if m else None


def tem_texto_cinza(img, caixa):
    reg = img.crop(caixa).convert("L")
    escuros = sum(reg.histogram()[:200])
    return escuros > 40


def ler_riscado(img, caixa, temp, escala=3, limiar=0.5, folga=1):
    reg = img.crop(caixa).convert("L")
    reg = reg.resize((reg.width * escala, reg.height * escala), Image.BICUBIC)
    w, h = reg.size
    px = reg.load()
    tinta = [[px[x, y] < 200 for x in range(w)] for y in range(h)]
    xs = [x for y in range(h) for x in range(w) if tinta[y][x]]
    if not xs:
        return None
    span = max(1, max(xs) - min(xs))
    risco = [False] * h
    for y in range(h):
        if sum(tinta[y]) > span * limiar:
            for k in range(max(0, y - folga), min(h, y + folga + 1)):
                risco[k] = True
    saida = Image.new("L", (w, h), 255)
    sp = saida.load()
    for x in range(w):
        for y in range(h):
            if risco[y]:
                a = y
                while a > 0 and risco[a]:
                    a -= 1
                b = y
                while b < h - 1 and risco[b]:
                    b += 1
                preto = tinta[a][x] and tinta[b][x]
            else:
                preto = tinta[y][x]
            if preto:
                sp[x, y] = 0
    saida.save(temp)
    for l in ocr(temp):
        v = preco(l["t"])
        if v:
            return v
    return None


def ler_ofertas(png):
    """Devolve [{'nome', 'preco', 'preco_antigo'}] dos cartoes visiveis na imagem."""
    img = Image.open(png)
    linhas = ocr(png)
    precos = [l for l in linhas if l["t"].strip().startswith("R$") and l["x"] > img.width * 0.55]
    nomes = [l for l in linhas if l["x"] < img.width * 0.55]
    achados = []
    for p in precos:
        valor = preco(p["t"])
        if valor is None:
            continue
        nome = min(nomes, key=lambda n: abs(n["y"] - p["y"]), default=None)
        nome = nome["t"] if nome and abs(nome["y"] - p["y"]) < 25 else ""
        caixa = (max(0, p["x"] - 90), p["y"] + p["h"] + 4,
                 min(img.width, p["x"] + p["w"] + 25), min(img.height, p["y"] + p["h"] + 46))
        antigo = None
        if caixa[3] > caixa[1] and tem_texto_cinza(img, caixa):
            antigo = ler_riscado(img, caixa, Path(png).with_suffix(".riscado.png"))
            if antigo is not None and antigo <= valor:
                antigo = None  # leitura nao faz sentido (antigo tem que ser maior)
        achados.append({"nome": nome, "preco": valor, "preco_antigo": antigo})
    return achados


if __name__ == "__main__":
    import sys
    for a in ler_ofertas(sys.argv[1]):
        print(a)
