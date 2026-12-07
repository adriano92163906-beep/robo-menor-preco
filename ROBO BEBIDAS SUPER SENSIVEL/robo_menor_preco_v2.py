"""
ROBO MENOR PRECO - V2
=====================

Pesquisa produtos no aplicativo Menor Preco (emulador Android) e traz
TODAS as variacoes ligadas a palavra pesquisada.
Exemplo: "ACEM BOV" -> acem kg, acem corte, acem em pedacos, acem vacuo,
acem moido... de todas as lojas que aparecerem.

Diferencas para a versao antiga:
  * Le a tela pela acessibilidade do Android (adb + uiautomator).
    Nao precisa de Appium nem de WebView depuravel.
  * Busca por NOME: corta a descricao ate a palavra "BOV"
    (ex.: "CONTRA FILE BOV FRIBOI 1953 KG CONG" -> "CONTRA FILE BOV").
  * Rola a lista ate o fim e junta todos os cartoes.
  * Classifica cada cartao: variacao (KG, CORTE, PEDACO, VACUO...),
    rede (IG / NOVA ERA / CONCORRENTE).
  * Gera CSV + Excel com as variacoes e um resumo por produto.

Modos (por seguranca, o padrao NAO pesquisa nada):
  python robo_menor_preco_v2.py --fila fila.csv                 -> planejamento
  python robo_menor_preco_v2.py --verificar-tela                -> confere emulador/app
  python robo_menor_preco_v2.py --fila fila.csv --executar      -> pesquisa de verdade
  python robo_menor_preco_v2.py --termo "ACEM BOV" --executar   -> uma busca avulsa
"""

import argparse
import csv
import random
import re
import sqlite3
import subprocess
import sys
import time
import unicodedata
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ==========================================
# CONFIGURACOES
# ==========================================

PASTA = Path(__file__).resolve().parent
ADB = Path.home() / "AppData/Local/Android/Sdk/platform-tools/adb.exe"
PACOTE_APP = "br.gov.rs.procergs.mpbr"

PASTA_CONTROLE = PASTA / "controle"
BANCO = PASTA_CONTROLE / "historico_robo_v2.db"
PASTA_RESULTADOS = PASTA / "RESULTADOS"   # robo de bebidas super sensivel: resultados ficam nesta pasta
PASTA_AUDITORIA = PASTA_RESULTADOS / "_auditoria"   # arquivos tecnicos (txt/csv/imagens)

sys.path.insert(0, str(PASTA))
from ofertas_tela import ler_ofertas  # noqa: E402

LIMITE_DIARIO = 200
ESPERA_APOS_BUSCA = 7        # segundos ate a primeira leitura
MAX_ROLAGENS = 40            # trava de seguranca por busca
ROLAGENS_SEM_NOVIDADE = 2    # para quando 2 rolagens seguidas nao trazem nada novo

PALAVRAS_BOV = {"BOV", "BOVINO", "BOVINA", "BOVINOS"}

# Cortes conhecidos (para descricoes que nao tem a palavra BOV).
CORTES = [
    "MIOLO ALCATRA", "CORACAO ALC", "CONTRA FILE", "COXAO MOLE", "COXAO DURO",
    "FILE MIGNON", "CARNE MOIDA", "COSTELA", "PICANHA", "ALCATRA", "ACEM",
    "MAMINHA", "FRALDINHA", "PATINHO", "CUPIM", "MUSCULO", "LAGARTO",
    "PALETA", "PEITO", "CHULETA", "FIGADO", "RABADA", "MOCOTO",
]

# Palavras que identificam a variacao do produto.
VARIACOES = [
    ("MOID", "MOIDA"), ("PEDAC", "PEDACO"), ("PED", "PEDACO"),
    ("VAC", "VACUO"), ("FRAC", "FRACIONADO"), ("CORT", "CORTE"),
    ("BIF", "BIFE"), ("TIRA", "TIRAS"), ("FATIAD", "FATIADA"),
    ("FAT", "FATIADA"), ("ISCA", "ISCAS"), ("CUBO", "CUBOS"),
    ("STROGONOFF", "STROGONOFF"), ("ASSAD", "ASSADA"), ("TEMPER", "TEMPERADA"),
    ("RESF", "RESFRIADO"), ("CONG", "CONGELADO"), ("S/OSSO", "SEM OSSO"),
    ("C/OSSO", "COM OSSO"), ("TRAD", "TRADICIONAL"), ("BDJA", "BANDEJA"),
    ("CAPA", "CAPA"), ("ARANHA", "ARANHA"), ("MINDINHA", "MINDINHA"),
    ("MINGA", "MINDINHA"), ("RIPA", "RIPA"), ("MATURAT", "MATURATTA"),
    ("TRASEIR", "TRASEIRA"), ("DIANTEIR", "DIANTEIRA"),
    ("KG", "KG"), ("KGR", "KG"), ("500G", "500 G"), ("500GR", "500 G"),
    ("500GRM", "500 G"), ("1KG", "1 KG"),
]

REDES = [
    ("IRMAOS GONCALVES", "IG"),
    ("NOVA ERA", "NOVA ERA (nossa rede)"),
]


# ==========================================
# TEXTO
# ==========================================

def normalizar(texto):
    texto = unicodedata.normalize("NFKD", str(texto or ""))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto.upper()).strip()


def tokens(texto):
    return [t for t in re.split(r"[\s\-.,()]+", normalizar(texto)) if t]


def termo_da_descricao(descricao):
    """Regra: pesquisar a descricao ate a palavra BOV."""
    partes = normalizar(descricao).split()
    desc = normalizar(descricao)
    # "DIANTEIRO BOV RESF KG ACEM" / "TRASEIRO BOV ... ALCATRA": o corte vem no fim.
    # Pesquisar so "TRASEIRO BOV" nao acha o produto nos concorrentes.
    if partes[:1] and partes[0] in ("DIANTEIRO", "TRASEIRO"):
        for corte in sorted(CORTES, key=len, reverse=True):
            if corte in desc:
                return corte + " BOV"
    for i, p in enumerate(partes):
        if p in PALAVRAS_BOV:
            return " ".join(partes[: i + 1])
    for corte in sorted(CORTES, key=len, reverse=True):
        if desc.startswith(corte):
            return corte + " BOV"
    return (partes[0] + " BOV") if partes else ""


def palavras_chave(termo):
    return [t for t in tokens(termo) if t not in PALAVRAS_BOV]


NAO_E_CARNE = ("HAMB", "CALDO", "SAZON", "MACARRAO", "NISSIN", "SALSICHA", "EMPANAD",
               "ALMONDEGA", "KIBE", "QUIBE", "NUGGET", "TEMPERO", "PATE", "SOPA",
               "SALGADINHO", "BISCOITO", "MOLHO", "LASANHA", "PIZZA", "COXINHA",
               "PASTEL", "ESFIHA", "RACAO", "PETISCO", "SACHE", "MIOJO", "CONSERVA",
               "ENLATAD", "SALAME", "MORTADELA", "PRESUNTO", "APRESUNTADO")


def eh_relevante(nome, termo):
    """O cartao e ligado a palavra se tiver todas as palavras-chave do termo
    (aceitando abreviacao: ALC = ALCATRA, TRAS = TRASEIRA) e for CARNE de verdade
    (fora hamburguer, caldo, macarrao, embutidos, racao...)."""
    sinonimos = {"FGO": "FRANGO", "FRANGOS": "FRANGO", "FRG": "FRANGO"}
    nome_t = [sinonimos.get(t, t) for t in tokens(nome)]
    termo_n = normalizar(termo)
    if termo_n.isdigit():
        return True  # busca por EAN: o proprio app ja traz so o produto daquele codigo
    termo_t = [sinonimos.get(t, t) for t in tokens(termo)]
    eh_bov = any(t in PALAVRAS_BOV for t in termo_t)
    eh_frango = "FRANGO" in termo_t or any(t in ("COXA", "SOBRECOXA", "ASA", "MOELA") for t in termo_t)
    if eh_bov or eh_frango:
        if any(t.startswith(x) for t in nome_t for x in NAO_E_CARNE + ("LING", "STEAK", "TEMPERAD")):
            return False
        if eh_bov and not any(t in PALAVRAS_BOV or t == "CARNE" for t in nome_t):
            return False
        if eh_frango and "FRANGO" not in nome_t:
            return False
    ignorar = PALAVRAS_BOV | {"FRANGO", "E", "DE", "DA", "DO", "COM"}
    for chave in [t for t in termo_t if t not in ignorar]:
        if not any(t.startswith(chave) or chave.startswith(t) and len(t) >= 3
                   for t in nome_t):
            return False
    return True


def variacoes_do_nome(nome):
    achadas = []
    for t in tokens(nome):
        for prefixo, rotulo in VARIACOES:
            if t == prefixo or (len(prefixo) >= 3 and t.startswith(prefixo)):
                if rotulo not in achadas:
                    achadas.append(rotulo)
                break
    return ", ".join(achadas)


def rede_da_loja(loja):
    loja_n = normalizar(loja)
    for chave, rotulo in REDES:
        if chave in loja_n:
            return rotulo
    return "CONCORRENTE"


def para_preco(texto):
    m = re.search(r"(\d{1,3}(?:\.\d{3})*,\d{2})", texto)
    return float(m.group(1).replace(".", "").replace(",", ".")) if m else None


# ==========================================
# ADB / TELA
# ==========================================

def adb(*args, timeout=40):
    r = subprocess.run([str(ADB), *args], capture_output=True, timeout=timeout)
    return r.stdout.decode("utf-8", "replace")


def ler_tela(tentativas=3):
    """Le a arvore de acessibilidade. A primeira leitura as vezes vem sem o
    conteudo da WebView, por isso tenta de novo."""
    for _ in range(tentativas):
        adb("shell", "uiautomator", "dump", "/sdcard/robo_v2.xml", timeout=60)
        xml = adb("shell", "cat", "/sdcard/robo_v2.xml")
        nos = []
        for m in re.finditer(r"<node ([^>]*?)/?>", xml):
            a = m.group(1)
            def attr(n):
                x = re.search(r' %s="([^"]*)"' % n, a)
                return x.group(1) if x else ""
            b = re.findall(r"\d+", attr("bounds"))
            nos.append({
                "texto": attr("text").replace("&amp;", "&").replace("&quot;", '"'),
                "classe": attr("class").split(".")[-1],
                "caixa": tuple(int(v) for v in b) if len(b) == 4 else (0, 0, 0, 0),
            })
        if any(n["classe"] == "EditText" for n in nos):
            return nos
        time.sleep(2)
    return nos


def centro(caixa):
    x1, y1, x2, y2 = caixa
    return str((x1 + x2) // 2), str((y1 + y2) // 2)


def achar(nos, classe=None, texto=None):
    for n in nos:
        if classe and n["classe"] != classe:
            continue
        if texto and n["texto"] != texto:
            continue
        if n["caixa"][2] > n["caixa"][0] and n["caixa"][3] > n["caixa"][1]:
            return n
    return None


def cartoes(nos):
    """Cartao do app = botao com texto 'PRODUTO — LOJA — R$ 0,00'."""
    lista = []
    for n in nos:
        t = n["texto"]
        if n["classe"] == "Button" and " — " in t and "R$" in t:
            partes = [p.strip() for p in t.split(" — ")]
            precos = re.findall(r"R\$\s*[\d.,]+", t)
            lista.append({
                "rotulo": t,
                "produto": partes[0],
                "loja": partes[1] if len(partes) > 2 else "",
                "preco": para_preco(precos[0]) if precos else None,
                "preco_original": para_preco(precos[1]) if len(precos) > 1 else None,
            })
    return lista


def sem_resultado(nos):
    return any("Nenhum resultado" in n["texto"] for n in nos)


def manter_acordado(ligar):
    """Enquanto o robo roda: o Windows nao suspende nem apaga a tela, e o emulador
    fica com a tela sempre ligada. Ao terminar, volta tudo ao normal."""
    try:
        import ctypes
        ES_CONTINUOUS, ES_SYSTEM_REQUIRED, ES_DISPLAY_REQUIRED = 0x80000000, 0x00000001, 0x00000002
        estado = ES_CONTINUOUS | (ES_SYSTEM_REQUIRED | ES_DISPLAY_REQUIRED if ligar else 0)
        ctypes.windll.kernel32.SetThreadExecutionState(estado)
    except Exception:
        pass
    try:
        adb("shell", "svc", "power", "stayon", "true" if ligar else "false", timeout=20)
        if ligar:
            adb("shell", "input", "keyevent", "KEYCODE_WAKEUP", timeout=20)
    except Exception:
        pass


def verificar_tela(mostrar=True):
    problemas = []
    dispositivos = adb("devices")
    if "\tdevice" not in dispositivos:
        problemas.append("Nenhum emulador pronto no adb (abra o emulador).")
        return problemas
    foco = adb("shell", "dumpsys", "window")
    if PACOTE_APP not in foco.split("mCurrentFocus", 1)[-1][:300]:
        problemas.append("O app Menor Preco nao esta aberto na frente.")
    nos = ler_tela()
    if not achar(nos, texto="Pesquisar"):
        problemas.append("Aba Pesquisa nao confirmada.")
    if not achar(nos, classe="EditText"):
        problemas.append("Campo de pesquisa nao visivel.")
    if mostrar:
        print("EMULADOR:", "OK" if "\tdevice" in dispositivos else "FALHA")
        print("ABA PESQUISA:", "CONFIRMADA" if achar(nos, texto="Pesquisar") else "NAO")
        print("CAMPO DE PESQUISA:", "VISIVEL" if achar(nos, classe="EditText") else "NAO")
        print("TELA CONFIRMADA" if not problemas else "TELA COM PROBLEMAS:")
        for p in problemas:
            print("  -", p)
    return problemas


def digitar(texto):
    seguro = texto.replace(" ", "%s")
    seguro = re.sub(r"([\\'\"`$&|;<>()])", r"\\\1", seguro)
    adb("shell", "input", "text", "'" + seguro + "'")


ULTIMOS_CARTOES = set()   # cartoes da busca anterior: para nao ler a tela velha quando o app demora


def limpar_campo():
    """Esvazia o campo pelo X do app ("Limpar busca"). DEL em sequencia se perde com o emulador lento."""
    for _ in range(4):
        nos = ler_tela()
        campo = achar(nos, classe="EditText")
        if not campo:
            raise RuntimeError("Campo de pesquisa nao encontrado.")
        if not campo["texto"]:
            return campo
        x = achar(nos, texto="Limpar busca")
        if x:
            adb("shell", "input", "tap", *centro(x["caixa"]))
        else:
            adb("shell", "input", "tap", *centro(campo["caixa"]))
            adb("shell", "input", "keyevent", "KEYCODE_MOVE_END")
            adb("shell", "input", "keyevent", *(["KEYCODE_DEL"] * 40))
        time.sleep(1.5)
    raise RuntimeError("Nao consegui esvaziar o campo de pesquisa.")


def esperar_campo(termo, segundos=8):
    """Le o campo ate ficar igual ao termo (o texto digitado pode levar alguns segundos para aparecer)."""
    fim = time.time() + segundos
    while True:
        campo = achar(ler_tela(), classe="EditText")
        lido = campo["texto"] if campo else "?"
        if campo and normalizar(lido) == normalizar(termo):
            return True, lido
        if time.time() > fim:
            return False, lido
        time.sleep(1)


def preencher_campo(termo, log, tentativas=3):
    """Digita o termo e confere o campo ANTES de pesquisar.
    O teclado do emulador as vezes troca a ordem dos digitos (17898... virou 17988...) ou trava sem escrever:
    entao fecha e abre o teclado, esvazia o campo e digita de novo, mais devagar (3 caracteres por vez)."""
    lido = "?"
    for tentativa in range(1, tentativas + 1):
        campo = limpar_campo()
        adb("shell", "input", "tap", *centro(campo["caixa"]))
        time.sleep(1)
        if tentativa == 1:
            digitar(termo)
        else:
            for i in range(0, len(termo), 3):
                digitar(termo[i:i + 3])
                time.sleep(0.5)
        ok, lido = esperar_campo(termo)
        if ok:
            return
        log.append(f"(campo ficou com '{lido}' - digitando de novo mais devagar, tentativa {tentativa + 1})")
        print(f"  campo ficou com '{lido}' - digitando de novo mais devagar")
        if "mInputShown=true" in adb("shell", "dumpsys", "input_method"):
            adb("shell", "input", "keyevent", "KEYCODE_BACK")   # fecha o teclado travado (abre de novo no toque)
            time.sleep(1.5)
    raise RuntimeError(f"O campo ficou com '{lido}' em vez de '{termo}' ({tentativas} tentativas).")


def pesquisar(termo, log):
    global ULTIMOS_CARTOES
    preencher_campo(termo, log)
    adb("shell", "input", "keyevent", "KEYCODE_ENTER")
    log.append(f"PESQUISA ENVIADA: {termo}")
    print("  PESQUISA ENVIADA")
    time.sleep(ESPERA_APOS_BUSCA)

    vistos = {}
    sem_novidade = 0
    nos = ler_tela()
    # app lento: espera a tela da busca nova (campo com o termo e cartoes diferentes dos da busca anterior)
    for _ in range(4):
        campo = achar(nos, classe="EditText")
        rotulos = {c["rotulo"] for c in cartoes(nos)}
        campo_ok = not campo or normalizar(campo["texto"]) == normalizar(termo)
        if campo_ok and not (rotulos and rotulos == ULTIMOS_CARTOES):
            break
        log.append("(tela ainda da busca anterior - esperando o app)")
        time.sleep(3)
        nos = ler_tela()
    campo = achar(nos, classe="EditText")
    if campo and normalizar(campo["texto"]) != normalizar(termo):
        raise RuntimeError(f"O campo ficou com '{campo['texto']}' em vez de '{termo}'.")
    ULTIMOS_CARTOES = {c["rotulo"] for c in cartoes(nos)}
    if sem_resultado(nos) and not cartoes(nos):
        log.append("Nenhum resultado (confirmado pelo app)")
        return [], "SEM_RESULTADO"

    ofertas = []  # precos riscados lidos da imagem da tela
    for rolagem in range(MAX_ROLAGENS + 1):
        try:
            adb("shell", "screencap", "-p", "/sdcard/robo_v2.png")
            png = PASTA_AUDITORIA / "_tela.png"
            PASTA_AUDITORIA.mkdir(parents=True, exist_ok=True)
            adb("pull", "/sdcard/robo_v2.png", str(png))
            ofertas += [o for o in ler_ofertas(png) if o["preco_antigo"]]
        except Exception as erro:
            log.append(f"(aviso: leitura de oferta falhou nesta tela: {erro})")
        novos = 0
        for c in cartoes(nos):
            if c["rotulo"] not in vistos:
                vistos[c["rotulo"]] = c
                novos += 1
                log.append(c["rotulo"])
        sem_novidade = sem_novidade + 1 if novos == 0 else 0
        if sem_novidade >= ROLAGENS_SEM_NOVIDADE:
            break
        adb("shell", "input", "swipe", "1280", "1300", "1280", "350", "700")
        time.sleep(1.5)
        nos = ler_tela()

    # volta ao topo para a proxima busca
    for _ in range(12):
        adb("shell", "input", "swipe", "1280", "400", "1280", "1450", "120")
    # liga o preco riscado ao cartao certo (mesmo preco + nome parecido)
    from difflib import SequenceMatcher
    for c in vistos.values():
        for o in ofertas:
            if c["preco"] == o["preco"] and SequenceMatcher(
                    None, normalizar(c["produto"]), normalizar(o["nome"])).ratio() >= 0.75:
                c["preco_original"] = o["preco_antigo"]
                antigo_txt = f"{o['preco_antigo']:.2f}".replace(".", ",")
                log.append(f"OFERTA: {c['rotulo']} (de R$ {antigo_txt})")
                break
    status = "CONCLUIDO" if vistos else "SEM_RESULTADO"
    return list(vistos.values()), status


# ==========================================
# HISTORICO (SQLite proprio, novo)
# ==========================================

def banco():
    PASTA_CONTROLE.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(BANCO, timeout=30)
    con.execute("""
        CREATE TABLE IF NOT EXISTS consultas (
            data TEXT NOT NULL, termo TEXT NOT NULL, status TEXT NOT NULL,
            iniciado_em TEXT NOT NULL, finalizado_em TEXT,
            cartoes INTEGER, relevantes INTEGER, arquivo TEXT, observacao TEXT,
            PRIMARY KEY (data, termo))""")
    con.commit()
    return con


def hoje():
    return datetime.now().strftime("%Y-%m-%d")


def agora():
    return datetime.now().isoformat(timespec="seconds")


def feitos_hoje(con):
    return {r[0]: r[1] for r in con.execute(
        "SELECT termo, status FROM consultas WHERE data=?", (hoje(),))}


def reservar(con, termo):
    try:
        con.execute("INSERT INTO consultas (data, termo, status, iniciado_em) VALUES (?,?,?,?)",
                    (hoje(), termo, "INICIADO", agora()))
        con.commit()
        return True
    except sqlite3.IntegrityError:
        return False


def finalizar(con, termo, status, cartoes_n=0, relevantes=0, arquivo="", obs=""):
    con.execute("""UPDATE consultas SET status=?, finalizado_em=?, cartoes=?, relevantes=?,
                   arquivo=?, observacao=? WHERE data=? AND termo=?""",
                (status, agora(), cartoes_n, relevantes, arquivo, obs[:500], hoje(), termo))
    con.commit()


# ==========================================
# FILA
# ==========================================

def _ler_csv(caminho):
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        amostra = f.read(2048)
        f.seek(0)
        sep = ";" if amostra.count(";") >= amostra.count(",") else ","
        return list(csv.DictReader(f, delimiter=sep))


def _ler_xlsx(caminho):
    from openpyxl import load_workbook
    ws = load_workbook(caminho, read_only=True, data_only=True).worksheets[0]
    linhas = list(ws.iter_rows(values_only=True))
    if not linhas:
        return []
    cab = [str(c or "").strip() for c in linhas[0]]
    saida = []
    for r in linhas[1:]:
        d = {cab[i]: ("" if v is None else str(v).strip()) for i, v in enumerate(r) if i < len(cab)}
        for k in ("Termo", "EAN"):  # Excel pode transformar EAN em numero (7891000100103.0)
            if re.fullmatch(r"\d+\.0", d.get(k, "")):
                d[k] = d[k][:-2]
        if not d.get("Termo") and re.fullmatch(r"\d{8,14}", d.get("EAN", "")):
            d["Termo"] = d["EAN"]
        if d.get("Descricao") or d.get("Termo"):
            saida.append(d)
    return saida


def ler_fila(caminho):
    """Aceita um arquivo (.csv/.xlsx) ou uma PASTA: le todas as planilhas dela."""
    caminho = Path(caminho)
    if not caminho.is_absolute():
        caminho = PASTA / caminho
    if caminho.is_dir():
        arquivos = sorted(p for p in caminho.iterdir()
                          if p.suffix.lower() in (".xlsx", ".csv") and not p.name.startswith("~$"))
        if not arquivos:
            raise ValueError(f"Nenhuma planilha na pasta {caminho}.")
    else:
        arquivos = [caminho]
    linhas = []
    for arq in arquivos:
        linhas += _ler_xlsx(arq) if arq.suffix.lower() == ".xlsx" else _ler_csv(arq)
    for l in linhas:
        if not l.get("Descricao"):
            l["Descricao"] = l.get("Termo", "")
    if not linhas:
        raise ValueError("A lista esta vazia: preencha a coluna 'Termo'.")
    for l in linhas:
        manual = (l.get("Termo") or "").strip()
        l["Termo"] = normalizar(manual) if manual else termo_da_descricao(l["Descricao"])
    return linhas


# ==========================================
# RELATORIO
# ==========================================

def gerar_relatorio(pasta, fila, resultados, status_por_termo):
    """Planilha UNICA, linha por linha: Produto | Empresa | Preco | Preco antigo | Oferta.
    Organizada por corte pesquisado, do mais barato para o mais caro."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Menor Preco"
    ws["A1"] = f"MENOR PRECO   |   {datetime.now():%d/%m/%Y %H:%M}"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1E7B34")
    ws.merge_cells("A1:F1")
    ws.row_dimensions[1].height = 24
    ws.append([])
    ws.append(["Produto", "Empresa", "Preco", "Preco antigo", "Oferta", "Rede"])
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2B2B2B")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for col, w in zip("ABCDEF", (46, 42, 12, 13, 9, 14)):
        ws.column_dimensions[col].width = w

    fina = Side(style="thin", color="D9D9D9")
    fundo_corte = PatternFill("solid", fgColor="D9EAD3")
    fundo_oferta = PatternFill("solid", fgColor="FFF2CC")
    termos = list(dict.fromkeys(l["Termo"] for l in fila))
    nome_do_termo = {}
    for l in fila:
        nome_do_termo.setdefault(l["Termo"], l.get("Descricao") or l["Termo"])
    for termo in termos:
        lista = [r for r in resultados.get(termo, []) if r["relevante"] and r["preco"]]
        titulo = f"{nome_do_termo[termo]}  (EAN {termo})" if termo.isdigit() else termo
        estoque = next((l.get("Estoque Geral") for l in fila
                        if l["Termo"] == termo and l.get("Estoque Geral")), "")
        if estoque:
            titulo += f"   |   Estoque geral: {estoque}"
        if termo not in resultados:
            continue  # ainda nao pesquisado (ex.: passou do limite do dia)
        ws.append([titulo + (f"   ({len(lista)} ofertas)" if lista else "   (nao achou no app)")])
        lin = ws.max_row
        ws.merge_cells(f"A{lin}:F{lin}")
        ws[f"A{lin}"].font = Font(bold=True, color="1E5631")
        ws[f"A{lin}"].fill = fundo_corte
        for r in sorted(lista, key=lambda x: x["preco"]):
            rede = {"IG": "IG", "CONCORRENTE": "Concorrente"}.get(r["rede"], "Nova Era")
            oferta = "SIM" if r["preco_original"] else ""
            ws.append([r["produto"].title(), r["loja"].title(), r["preco"],
                       r["preco_original"], oferta, rede])
            lin = ws.max_row
            for c in ws[lin]:
                c.border = Border(bottom=fina)
            ws[f"C{lin}"].number_format = ws[f"D{lin}"].number_format = 'R$ #,##0.00'
            ws[f"C{lin}"].font = Font(bold=True)
            ws[f"E{lin}"].alignment = ws[f"F{lin}"].alignment = Alignment(horizontal="center")
            if oferta:
                for c in ws[lin]:
                    c.fill = fundo_oferta
                ws[f"E{lin}"].font = Font(bold=True, color="9C5700")
            if rede == "IG":
                ws[f"F{lin}"].font = Font(bold=True, color="9C0006")
    ws.freeze_panes = "A4"

    PASTA_RESULTADOS.mkdir(parents=True, exist_ok=True)
    destino = PASTA_RESULTADOS / f"Menor_Preco_{datetime.now():%Y-%m-%d}.xlsx"
    try:
        wb.save(destino)
    except PermissionError:  # arquivo aberto no Excel
        destino = PASTA_RESULTADOS / f"Menor_Preco_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
        wb.save(destino)
    return destino


def gerar_resumo_por_produto(pasta, fila, resultados, status_por_termo):
    """(Reserva) Uma linha por produto nosso, comparando com IG e concorrente."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.formatting.rule import CellIsRule

    def curto(nome):
        n = normalizar(nome)
        for lixo in ("CARNE BOV ", "CARNE BOVINA "):
            n = n.replace(lixo, "")
        return n.title()

    def mesma_unidade(nome, unidade):
        pacote = bool(re.search(r"\d+\s*(G|GR|GRM|GRS)\b", normalizar(nome)))
        return pacote if "G" in normalizar(unidade).replace("KG", "") else not pacote

    def real(v):
        return f"{v:.2f}".replace(".", ",")

    wb = Workbook()
    ws = wb.active
    ws.title = "Menor Preco"
    verde_ne = "1E7B34"
    ws["A1"] = f"MENOR PRECO - ACOUGUE BOVINO   |   {datetime.now():%d/%m/%Y %H:%M}"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=verde_ne)
    ws.merge_cells("A1:K1")
    ws.row_dimensions[1].height = 24

    cab = ["SKU", "Nosso produto", "Nosso preco", "IG - produto", "IG preco",
           "Concorrente", "Conc. preco", "Menor preco", "Diferenca", "Situacao",
           "Outras variacoes do IG"]
    ws.append([])
    ws.append(cab)
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2B2B2B")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col, w in zip("ABCDEFGHIJK", (9, 40, 11, 36, 10, 40, 11, 11, 11, 14, 60)):
        ws.column_dimensions[col].width = w

    fina = Side(style="thin", color="D0D0D0")
    linha = 3
    for l in fila:
        linha += 1
        termo = l["Termo"]
        unidade = l.get("Unidade", "kg") or "kg"
        rel = [r for r in resultados.get(termo, [])
               if r["relevante"] and r["preco"] and mesma_unidade(r["produto"], unidade)]
        ig = sorted([r for r in rel if r["rede"] == "IG"], key=lambda r: r["preco"])
        conc = sorted([r for r in rel if r["rede"] == "CONCORRENTE"], key=lambda r: r["preco"])
        outras, vistos = [], set()
        for r in ig[1:]:
            k = curto(r["produto"])
            if k not in vistos and k != curto(ig[0]["produto"]):
                vistos.add(k)
                outras.append(f"{k} {real(r['preco'])}")
        try:
            nosso = float(str(l.get("NossoPreco", "")).replace(",", "."))
        except ValueError:
            nosso = None
        st = status_por_termo.get(termo, "")
        ws.append([
            int(l["SKU"]) if str(l.get("SKU", "")).isdigit() else l.get("SKU"),
            l["Descricao"], nosso,
            curto(ig[0]["produto"]) if ig else ("nao achou no app" if st else "nao pesquisado"),
            ig[0]["preco"] if ig else None,
            f"{conc[0]['loja'].title()} - {curto(conc[0]['produto'])}" if conc else "",
            conc[0]["preco"] if conc else None,
            f'=IF(COUNT(E{linha},G{linha})=0,"",MIN(E{linha},G{linha}))',
            f'=IF(OR(C{linha}="",H{linha}=""),"",C{linha}-H{linha})',
            f'=IF(I{linha}="","sem comparar",IF(I{linha}>0,"MAIS CARO",IF(I{linha}<0,"MAIS BARATO","IGUAL")))',
            "  |  ".join(outras),
        ])
        for c in ws[linha]:
            c.border = Border(bottom=fina)
            c.alignment = Alignment(vertical="center", wrap_text=c.column in (2, 4, 6, 11))
        for col in "CEGHI":
            ws[f"{col}{linha}"].number_format = 'R$ #,##0.00'

    vermelho = PatternFill("solid", fgColor="F8D7DA")
    verde = PatternFill("solid", fgColor="D4EDDA")
    faixa = f"J4:J{linha}"
    ws.conditional_formatting.add(faixa, CellIsRule(operator="equal", formula=['"MAIS CARO"'],
                                  fill=vermelho, font=Font(bold=True, color="9C0006")))
    ws.conditional_formatting.add(faixa, CellIsRule(operator="equal", formula=['"MAIS BARATO"'],
                                  fill=verde, font=Font(bold=True, color="155724")))
    ws.conditional_formatting.add(f"I4:I{linha}", CellIsRule(operator="greaterThan", formula=["0"],
                                  font=Font(bold=True, color="9C0006")))
    ws.conditional_formatting.add(f"I4:I{linha}", CellIsRule(operator="lessThan", formula=["0"],
                                  font=Font(bold=True, color="155724")))
    ws.freeze_panes = "C4"
    ws.auto_filter.ref = f"A3:K{linha}"
    ws.append([])
    ws.append([f'=COUNTIF(J4:J{linha},"MAIS CARO")&" itens mais caros  |  "&'
               f'COUNTIF(J4:J{linha},"MAIS BARATO")&" itens mais baratos"'])
    ws.cell(ws.max_row, 1).font = Font(bold=True)
    ws.append(["Confira se o produto do concorrente e mesmo equivalente antes de usar o preco."])
    ws.cell(ws.max_row, 1).font = Font(italic=True, color="777777")

    PASTA_RESULTADOS.mkdir(parents=True, exist_ok=True)
    destino = PASTA_RESULTADOS / f"Menor_Preco_{datetime.now():%Y-%m-%d}.xlsx"
    try:
        wb.save(destino)
    except PermissionError:  # arquivo aberto no Excel
        destino = PASTA_RESULTADOS / f"Menor_Preco_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
        wb.save(destino)
    return destino


def gerar_relatorio_detalhado(pasta, fila, resultados, status_por_termo):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    cab_fonte = Font(bold=True, color="FFFFFF")
    cab_fundo = PatternFill("solid", fgColor="7B1E1E")

    def aba(ws, cab, larguras):
        ws.append(cab)
        for c in ws[1]:
            c.font, c.fill = cab_fonte, cab_fundo
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, w in enumerate(larguras, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

    skus_por_termo = {}
    for l in fila:
        skus_por_termo.setdefault(l["Termo"], []).append(str(l.get("SKU", "")))

    # 1) Resumo por produto
    ws = wb.active
    ws.title = "Resumo por produto"
    aba(ws, ["SKU", "Nosso produto", "Termo pesquisado", "Nosso preco (R$)",
             "IG menor preco (R$)", "IG produto (menor)", "IG - todas as variacoes",
             "Concorrente menor preco (R$)", "Concorrente loja", "Concorrente produto",
             "Nova Era no app (R$)", "Qtd variacoes", "Status"],
        [10, 38, 20, 12, 12, 38, 70, 13, 30, 38, 12, 10, 14])
    def mesma_unidade(nome, unidade):
        # pacote em gramas (500 G) nao se compara com preco por kg, e vice-versa
        pacote = bool(re.search(r"\d+\s*(G|GR|GRM|GRS)\b", normalizar(nome)))
        return pacote if "G" in normalizar(unidade).replace("KG", "") else not pacote

    for l in fila:
        termo = l["Termo"]
        unidade = l.get("Unidade", "kg") or "kg"
        rel = [r for r in resultados.get(termo, [])
               if r["relevante"] and mesma_unidade(r["produto"], unidade)]
        ig = sorted([r for r in rel if r["rede"] == "IG" and r["preco"]], key=lambda r: r["preco"])
        conc = sorted([r for r in rel if r["rede"] == "CONCORRENTE" and r["preco"]], key=lambda r: r["preco"])
        ne = sorted([r for r in rel if r["rede"].startswith("NOVA ERA") and r["preco"]], key=lambda r: r["preco"])
        ig_txt, vistos = [], set()
        for r in ig:
            if r["produto"] not in vistos:
                vistos.add(r["produto"])
                ig_txt.append(f"{r['produto']} R$ {r['preco']:.2f}".replace(".", ","))
        try:
            nosso = float(str(l.get("NossoPreco", "")).replace(",", "."))
        except ValueError:
            nosso = None
        ws.append([
            l.get("SKU"), l["Descricao"], termo, nosso,
            ig[0]["preco"] if ig else None, ig[0]["produto"] if ig else "nao tem",
            " | ".join(ig_txt) if ig_txt else "nao tem",
            conc[0]["preco"] if conc else None, conc[0]["loja"] if conc else "nao tem",
            conc[0]["produto"] if conc else "",
            ne[0]["preco"] if ne else None, len(rel),
            status_por_termo.get(termo, "NAO PESQUISADO"),
        ])
    for row in ws.iter_rows(min_row=2):
        for idx in (3, 4, 7, 10):
            row[idx].number_format = "#,##0.00"
        row[6].alignment = Alignment(wrap_text=True, vertical="top")

    # 2) Todas as variacoes ligadas a palavra
    ws2 = wb.create_sheet("Todas as variacoes")
    aba(ws2, ["Termo pesquisado", "Produto no app", "Variacao", "Loja", "Rede",
              "Preco (R$)", "Preco original (R$)", "Oferta?", "SKUs da fila"],
        [20, 44, 30, 40, 22, 11, 13, 9, 22])
    for termo, lista in resultados.items():
        for r in sorted([x for x in lista if x["relevante"]],
                        key=lambda x: (x["rede"] != "IG", x["preco"] or 0)):
            ws2.append([termo, r["produto"], r["variacao"], r["loja"], r["rede"], r["preco"],
                        r["preco_original"], "Sim" if r["preco_original"] else "",
                        ", ".join(skus_por_termo.get(termo, []))])
    for row in ws2.iter_rows(min_row=2):
        row[5].number_format = row[6].number_format = "#,##0.00"

    # 3) Tudo o que apareceu (inclusive o que nao e ligado a palavra)
    ws3 = wb.create_sheet("Tudo que apareceu")
    aba(ws3, ["Termo pesquisado", "Produto no app", "Loja", "Preco (R$)", "Ligado a palavra?"],
        [20, 44, 40, 11, 16])
    for termo, lista in resultados.items():
        for r in lista:
            ws3.append([termo, r["produto"], r["loja"], r["preco"], "Sim" if r["relevante"] else "Nao"])

    destino = pasta / "relatorio_menor_preco.xlsx"
    wb.save(destino)
    return destino


# ==========================================
# PROGRAMA PRINCIPAL
# ==========================================

def main():
    p = argparse.ArgumentParser(description="Robo Menor Preco V2")
    p.add_argument("--fila", help="CSV com SKU;Descricao;... (coluna Termo opcional)")
    p.add_argument("--termo", help="pesquisa avulsa, ex.: \"ACEM BOV\"")
    p.add_argument("--limite", type=int, default=0, help="maximo de pesquisas nesta rodada")
    p.add_argument("--intervalo", type=int, default=20, help="segundos entre pesquisas (padrao 20)")
    p.add_argument("--consultas-manuais-hoje", type=int, default=0)
    p.add_argument("--verificar-tela", action="store_true")
    p.add_argument("--executar", action="store_true", help="pesquisa de verdade no app")
    p.add_argument("--so-relatorio", action="store_true",
                   help="refaz o Excel com o que ja foi pesquisado hoje, sem pesquisar")
    p.add_argument("--repetir-hoje", action="store_true",
                   help="pesquisa de novo termos ja feitos hoje (conta no limite diario)")
    a = p.parse_args()

    print("================================")
    print("   ROBO MENOR PRECO - V2")
    print("================================")

    if a.verificar_tela and not a.executar:
        verificar_tela()
        return

    if a.termo:
        fila = [{"SKU": "", "Descricao": a.termo, "Termo": normalizar(a.termo)}]
    elif a.fila:
        fila = ler_fila(a.fila)
    else:
        p.error("informe --fila ou --termo")

    termos = list(dict.fromkeys(l["Termo"] for l in fila))
    con = banco()
    ja = feitos_hoje(con)
    usados = len(ja) + a.consultas_manuais_hoje
    saldo = max(0, LIMITE_DIARIO - usados)
    # termo "feito hoje" so conta se o arquivo da busca ainda existe
    # (se a pasta foi apagada, pesquisa de novo para nao faltar na planilha)
    validos = {t for t, arq, st in con.execute(
        "SELECT termo, arquivo, status FROM consultas WHERE data=?", (hoje(),))
        if st in ("CONCLUIDO", "SEM_RESULTADO") and (st == "SEM_RESULTADO" or (arq and Path(arq).exists()))}
    pendentes = termos if a.repetir_hoje else [t for t in termos if t not in validos]
    selecionados = pendentes[: min(saldo, a.limite or len(pendentes))]

    print(f"PRODUTOS NA FILA: {len(fila)}")
    print(f"TERMOS UNICOS: {len(termos)}")
    for t in termos:
        qtd = sum(1 for l in fila if l["Termo"] == t)
        marca = f"(ja feito hoje: {ja[t]})" if t in ja else ""
        print(f"  - {t:<28} {qtd} produto(s) {marca}")
    print(f"BANCO HOJE: {len(ja)}  |  MANUAIS: {a.consultas_manuais_hoje}  |  SALDO: {saldo}")
    print(f"SELECIONADOS PARA ESTA RODADA: {len(selecionados)}")

    if a.so_relatorio:
        selecionados = []
    elif not a.executar:
        print("\nMODO PLANEJAMENTO - nenhuma pesquisa foi enviada.")
        print("Para pesquisar de verdade, acrescente --executar")
        return

    if selecionados:
        problemas = verificar_tela()
        if problemas:
            print("\nParei antes de pesquisar. Corrija a tela e rode de novo.")
            return

    pasta = PASTA_AUDITORIA / datetime.now().strftime("%Y-%m-%d_%H%M")
    pasta.mkdir(parents=True, exist_ok=True)
    resultados, status_por_termo = {}, dict(ja)

    for i, termo in enumerate(selecionados, 1):
        print(f"\n[{i}/{len(selecionados)}] {termo}")
        chave, n = termo, 2
        while chave in feitos_hoje(con):
            chave = f"{termo} ({n})"
            n += 1
        if not reservar(con, chave):
            print("  ja registrado hoje - pulando")
            continue
        log = []
        arquivo = pasta / (re.sub(r"[^A-Z0-9]+", "_", termo) + ".txt")
        try:
            cards, status = pesquisar(termo, log)
            for c in cards:
                c["relevante"] = eh_relevante(c["produto"], termo)
                c["variacao"] = variacoes_do_nome(c["produto"])
                c["rede"] = rede_da_loja(c["loja"])
            resultados[termo] = cards
            rel = sum(1 for c in cards if c["relevante"])
            arquivo.write_text("\n".join(log), encoding="utf-8")
            finalizar(con, chave, status, len(cards), rel, str(arquivo))
            status_por_termo[termo] = status
            print(f"  {status}: {len(cards)} cartoes, {rel} ligados a palavra")
        except Exception as erro:
            arquivo.write_text("\n".join(log + [f"ERRO: {erro}"]), encoding="utf-8")
            finalizar(con, chave, "ERRO", obs=str(erro))
            status_por_termo[termo] = "ERRO"
            print(f"  ERRO: {erro}")
            print("  Parando por seguranca (nao repetir automaticamente).")
            break
        if i < len(selecionados):
            espera = a.intervalo + random.randint(0, max(1, a.intervalo // 2))
            print(f"  aguardando {espera}s...")
            time.sleep(espera)

    # Termos da fila ja pesquisados hoje em rodadas anteriores: reaproveita
    # o que foi lido (arquivo .txt da busca), sem pesquisar de novo.
    for termo, arq, st in con.execute(
            "SELECT termo, arquivo, status FROM consultas WHERE data=?", (hoje(),)):
        if termo in termos and termo not in resultados and st == "SEM_RESULTADO":
            resultados[termo] = []   # ja pesquisado hoje sem resultado: aparece no Excel como "nao achou no app"
            continue
        if termo in termos and termo not in resultados and st == "CONCLUIDO" and arq and Path(arq).exists():
            linhas = Path(arq).read_text(encoding="utf-8").splitlines()
            antigos = cartoes([{"texto": linha, "classe": "Button"}
                               for linha in linhas if not linha.startswith(("OFERTA:", "(aviso"))])
            riscados = {}
            for linha in linhas:
                m = re.match(r"OFERTA: (.*) \(de R\$ ([\d.,]+)\)$", linha)
                if m:
                    riscados[m.group(1)] = para_preco(m.group(2))
            for c in antigos:
                c["preco_original"] = riscados.get(c["rotulo"], c["preco_original"])
                c["relevante"] = eh_relevante(c["produto"], termo)
                c["variacao"] = variacoes_do_nome(c["produto"])
                c["rede"] = rede_da_loja(c["loja"])
            resultados[termo] = antigos
            print(f"Reaproveitado de rodada anterior hoje: {termo} ({len(antigos)} cartoes)")

    # CSV com tudo
    csv_saida = pasta / "ofertas.csv"
    with open(csv_saida, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Termo", "Produto", "Variacao", "Loja", "Rede", "Preco", "PrecoOriginal", "LigadoAPalavra"])
        for termo, lista in resultados.items():
            for r in lista:
                w.writerow([termo, r["produto"], r["variacao"], r["loja"], r["rede"],
                            str(r["preco"] or "").replace(".", ","),
                            str(r["preco_original"] or "").replace(".", ","),
                            "Sim" if r["relevante"] else "Nao"])
    xlsx = gerar_relatorio(pasta, fila, resultados, status_por_termo)
    print("\n================================")
    print("LOTE FINALIZADO")
    print(f"CSV:   {csv_saida}")
    print(f"EXCEL: {xlsx}")
    print("================================")


# Trava unica para TODOS os robos que usam o emulador (RoboMenorPreco e ROBO DO ACOUGUE):
# dois robos ao mesmo tempo digitam no mesmo campo e misturam as buscas.
TRAVA = Path.home() / "AppData/Local/RoboMenorPreco/robo_rodando.lock"


def pid_vivo(pid):
    saida = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH"], capture_output=True, text=True).stdout
    return f" {pid} " in f" {saida} "


def travar():
    import os
    TRAVA.parent.mkdir(parents=True, exist_ok=True)
    if TRAVA.exists():
        try:
            dono = TRAVA.read_text(encoding="utf-8").split("|")
            if pid_vivo(int(dono[0])):
                print("\nJA TEM UM ROBO USANDO O EMULADOR (" + (dono[1] if len(dono) > 1 else "PID " + dono[0]) + ").")
                print("Espere ele terminar. Dois robos juntos misturam as buscas.")
                print("ROBO PAROU: outro robo ja esta rodando.")
                sys.exit(1)
        except (ValueError, OSError):
            pass
    TRAVA.write_text(f"{os.getpid()}|{PASTA.name} desde {datetime.now():%H:%M}", encoding="utf-8")


def destravar():
    import os
    try:
        if TRAVA.exists() and TRAVA.read_text(encoding="utf-8").split("|")[0] == str(os.getpid()):
            TRAVA.unlink()
    except OSError:
        pass


if __name__ == "__main__":
    acordado = "--executar" in sys.argv and "--so-relatorio" not in sys.argv
    if acordado:
        travar()
        manter_acordado(True)
        print("TELA SEMPRE LIGADA: o PC e o emulador nao vao suspender durante a coleta.")
    try:
        main()
    finally:
        if acordado:
            manter_acordado(False)
            destravar()
