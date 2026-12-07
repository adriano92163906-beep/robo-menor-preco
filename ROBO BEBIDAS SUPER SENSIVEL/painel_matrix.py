"""
Painel estilo Matrix para o Robo Menor Preco V2.

Roda o robo_menor_preco_v2.py por baixo (com os mesmos argumentos) e mostra:
  - letreiro NOVA ERA
  - etapas com a atual destacada
  - resultado de cada busca
  - chuva de numeros verde a direita
  - barra de progresso embaixo

Uso:  python painel_matrix.py --fila fila_acougue_bovino.csv --executar
"""

import os
import queue
import random
import re
import shutil
import subprocess
import sys
import threading
import time
from pathlib import Path

PASTA = Path(__file__).resolve().parent
ROBO = PASTA / "robo_menor_preco_v2.py"

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass
os.system("")  # liga as cores ANSI no console do Windows

ESC = "\x1b["
VERDE = ESC + "38;5;46m"
VERDE_MEIO = ESC + "38;5;34m"
VERDE_ESCURO = ESC + "38;5;22m"
BRANCO = ESC + "97m"
CINZA = ESC + "38;5;244m"
AMARELO = ESC + "38;5;226m"
VERMELHO = ESC + "38;5;196m"
NEGRITO = ESC + "1m"
RESET = ESC + "0m"

FONTE = {
    "N": ["█   █", "██  █", "█ █ █", "█  ██", "█   █"],
    "O": [" ███ ", "█   █", "█   █", "█   █", " ███ "],
    "V": ["█   █", "█   █", "█   █", " █ █ ", "  █  "],
    "A": [" ███ ", "█   █", "█████", "█   █", "█   █"],
    "E": ["█████", "█    ", "████ ", "█    ", "█████"],
    "R": ["████ ", "█   █", "████ ", "█  █ ", "█   █"],
    " ": ["   ", "   ", "   ", "   ", "   "],
}

ETAPAS = [
    "Conferindo emulador e tela do app",
    "Pesquisando os termos no Menor Preco",
    "Lendo todas as variacoes de cada corte",
    "Gravando o Excel e o CSV",
]


def letreiro(texto, escala=2):
    linhas = ["", "", "", "", ""]
    for letra in texto:
        for i, l in enumerate(FONTE.get(letra, FONTE[" "])):
            linhas[i] += "".join(c * escala for c in l) + " " * escala
    return linhas


class Estado:
    def __init__(self):
        self.etapa = 0
        self.total = 0
        self.atual = 0
        self.termo = ""
        self.detalhe = "Iniciando..."
        self.resultados = []      # (termo, status, texto)
        self.fim = False
        self.excel = ""
        self.erro = False
        self.planejamento = False
        self.ultimas = []         # ultimas linhas do robo


def ler_robo(proc, fila):
    for linha in iter(proc.stdout.readline, ""):
        fila.put(linha.rstrip("\n"))
    fila.put(None)


def processar(linha, e):
    e.ultimas = (e.ultimas + [linha])[-4:]
    m = re.match(r"\[(\d+)/(\d+)\]\s+(.*)", linha)
    if "TELA CONFIRMADA" in linha:
        e.etapa = max(e.etapa, 1)
        e.detalhe = "Tela confirmada"
    elif "TELA COM PROBLEMAS" in linha or "Parei antes" in linha:
        e.erro = True
        e.detalhe = "Problema na tela do emulador"
    elif m:
        e.etapa = 1
        e.atual, e.total, e.termo = int(m.group(1)), int(m.group(2)), m.group(3)
        e.detalhe = f"Pesquisando {e.termo}"
    elif "PESQUISA ENVIADA" in linha:
        e.etapa = 2
        e.detalhe = f"Lendo variacoes de {e.termo}"
    elif re.search(r"(CONCLUIDO|SEM_RESULTADO):", linha):
        st = "CONCLUIDO" if "CONCLUIDO" in linha else "SEM_RESULTADO"
        n = re.search(r"(\d+) ligados", linha)
        e.resultados.append((e.termo, st, f"{n.group(1) if n else 0} variacoes"))
    elif linha.strip().startswith("ERRO"):
        e.resultados.append((e.termo, "ERRO", linha.strip()[:40]))
        e.erro = True
    elif "aguardando" in linha:
        e.detalhe = "Pausa entre pesquisas " + linha.strip().replace("aguardando", "").strip()
    elif "Reaproveitado" in linha:
        t = linha.split(":", 1)[-1].strip()
        e.resultados.append((t.split(" (")[0], "REAPROVEITADO", t.split("(")[-1].rstrip(")")))
    elif "LOTE FINALIZADO" in linha:
        e.etapa = 3
        e.detalhe = "Gravando arquivos"
    elif linha.startswith("EXCEL:"):
        e.excel = linha.split(":", 1)[1].strip()
    elif "MODO PLANEJAMENTO" in linha:
        e.planejamento = True
    elif "SELECIONADOS PARA ESTA RODADA" in linha:
        try:
            e.total = int(linha.split(":")[-1])
        except ValueError:
            pass


class Chuva:
    def __init__(self):
        self.colunas = {}

    def quadro(self, x0, largura, altura):
        tela = {}
        for x in range(x0, x0 + largura, 2):
            c = self.colunas.get(x)
            if c is None or c["y"] - c["len"] > altura:
                c = {"y": random.randint(-altura, 0), "len": random.randint(6, altura),
                     "vel": random.choice((1, 1, 2)),
                     "chars": [random.choice("0123456789") for _ in range(altura + 40)]}
                self.colunas[x] = c
            c["y"] += c["vel"]
            if random.random() < 0.3:
                c["chars"][random.randrange(len(c["chars"]))] = random.choice("0123456789")
            for k in range(c["len"]):
                y = c["y"] - k
                if 0 <= y < altura:
                    cor = BRANCO if k == 0 else (VERDE if k < c["len"] * 0.4 else
                                                 VERDE_MEIO if k < c["len"] * 0.75 else VERDE_ESCURO)
                    tela[(x, y)] = cor + c["chars"][y % len(c["chars"])]
        return tela


def desenhar(e, chuva, inicio):
    cols, lins = shutil.get_terminal_size((120, 32))
    esquerda = min(max(60, int(cols * 0.5)), cols - 10)
    buf = [ESC + "H"]
    tela = [[" "] * cols for _ in range(lins)]
    cor = [[""] * cols for _ in range(lins)]

    def escrever(y, x, texto, c=""):
        if 0 <= y < lins:
            for i, ch in enumerate(texto):
                if 0 <= x + i < esquerda:
                    tela[y][x + i] = ch
                    cor[y][x + i] = c

    escala = 2 if esquerda >= 100 else 1
    for i, l in enumerate(letreiro("NOVA ERA", escala)):
        escrever(1 + i, 2, l, VERDE + NEGRITO)
    escrever(7, 2, "ROBO MENOR PRECO  -  TODAS AS VARIACOES DE CADA CORTE", BRANCO)

    for i, nome in enumerate(ETAPAS):
        if e.fim and not e.erro:
            marca, c = "✔", VERDE
        elif i < e.etapa:
            marca, c = "✔", VERDE_MEIO
        elif i == e.etapa:
            marca, c = "▶", BRANCO + NEGRITO
        else:
            marca, c = "·", CINZA
        escrever(9 + i, 2, f"{marca} {nome}", c)

    y = 14
    escrever(y, 2, "RESULTADOS", VERDE + NEGRITO)
    espaco = max(0, lins - y - 6)
    for termo, st, txt in e.resultados[-espaco:]:
        y += 1
        c = VERDE if st == "CONCLUIDO" else AMARELO if st in ("SEM_RESULTADO",) else \
            VERMELHO if st == "ERRO" else VERDE_MEIO
        rot = {"CONCLUIDO": "OK", "SEM_RESULTADO": "SEM RESULTADO",
               "ERRO": "ERRO", "REAPROVEITADO": "JA FEITO HOJE"}[st]
        escrever(y, 4, f"{termo[:26]:<27}{rot:<15}{txt}", c)

    # chuva a direita
    for (x, yy), s in chuva.quadro(esquerda + 1, cols - esquerda - 2, lins - 4).items():
        tela[yy][x] = s
        cor[yy][x] = "#"

    # rodape: etapa + barra
    total = max(1, e.total)
    feitas = len([r for r in e.resultados if r[1] != "REAPROVEITADO"])
    pct = 1.0 if e.fim else min(1.0, feitas / total) if e.total else 0.0
    seg = int(time.monotonic() - inicio)
    etapa_txt = f"ETAPA {min(e.etapa + 1, 4)} de 4 - {e.detalhe}"
    if e.total:
        etapa_txt += f"   ({min(e.atual, e.total)}/{e.total})"
    escrever(lins - 3, 2, etapa_txt[: esquerda - 3], BRANCO + NEGRITO)
    largura_barra = min(50, esquerda - 16)
    cheio = int(largura_barra * pct)
    escrever(lins - 2, 2, "█" * cheio, VERDE)
    escrever(lins - 2, 2 + cheio, "░" * (largura_barra - cheio), VERDE_ESCURO)
    escrever(lins - 2, 4 + largura_barra, f"{int(pct * 100):>3}%  {seg // 60:02d}:{seg % 60:02d}", VERDE)

    for yy in range(lins - 1):
        linha = []
        ultima = None
        for x in range(cols):
            c = cor[yy][x]
            if c == "#":
                linha.append(tela[yy][x])
                ultima = "#"
                continue
            if c != ultima:
                linha.append(RESET + c)
                ultima = c
            linha.append(tela[yy][x])
        buf.append("".join(linha) + RESET + ("\n" if yy < lins - 2 else ""))
    sys.stdout.write("".join(buf))
    sys.stdout.flush()


def main():
    args = sys.argv[1:]
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    proc = subprocess.Popen([sys.executable, "-u", str(ROBO), *args], cwd=PASTA,
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            text=True, encoding="utf-8", errors="replace", env=env)
    fila = queue.Queue()
    threading.Thread(target=ler_robo, args=(proc, fila), daemon=True).start()

    e, chuva, inicio = Estado(), Chuva(), time.monotonic()
    log = []
    sys.stdout.write(ESC + "?1049h" + ESC + "?25l" + ESC + "2J")
    try:
        while True:
            try:
                while True:
                    linha = fila.get_nowait()
                    if linha is None:
                        e.fim = True
                        break
                    log.append(linha)
                    processar(linha, e)
            except queue.Empty:
                pass
            desenhar(e, chuva, inicio)
            if e.fim:
                break
            time.sleep(0.08)
        if e.erro:
            e.detalhe = "Parou com problema - confira o emulador. Aperte uma tecla para fechar"
        elif e.planejamento:
            e.detalhe = "Planejamento concluido. Aperte uma tecla para fechar"
        else:
            e.detalhe = "CONCLUIDO! Abrindo o Excel... Aperte uma tecla para fechar"
        if e.excel and not e.erro:
            try:
                os.startfile(e.excel)
            except Exception:
                pass
        import msvcrt
        while not msvcrt.kbhit():  # chuva continua ate apertar uma tecla
            desenhar(e, chuva, inicio)
            time.sleep(0.08)
        msvcrt.getch()
    except KeyboardInterrupt:
        proc.terminate()
    finally:
        sys.stdout.write(RESET + ESC + "?25h" + ESC + "?1049l")
        sys.stdout.flush()
    proc.wait()


if __name__ == "__main__":
    main()
