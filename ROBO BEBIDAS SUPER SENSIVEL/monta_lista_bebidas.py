"""Monta LISTA_BEBIDAS\\lista_bebidas_super_sensivel.xlsx para o robo pesquisar no Menor Preco
SO pelo EAN de cada produto.

Entrada: a planilha mais nova da pasta PLANILHA_BEBIDAS (colunas seqproduto, descricao, EAN).
Cada EAN vira uma busca. EAN repetido em mais de um produto e pesquisado uma vez so.
"""
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

sys.stdout.reconfigure(encoding="utf-8")
PASTA = Path(__file__).resolve().parent
ENTRADA = PASTA / "PLANILHA_BEBIDAS"
SAIDA = PASTA / "LISTA_BEBIDAS" / "lista_bebidas_super_sensivel.xlsx"


def digito_ok(ean):
    """Confere o digito verificador (EAN-8, UPC-12, EAN-13, GTIN-14)."""
    if not re.fullmatch(r"\d{8}|\d{12,14}", ean):
        return False
    corpo, dv = ean[:-1], int(ean[-1])
    soma = sum(int(d) * (3 if i % 2 == 0 else 1) for i, d in enumerate(reversed(corpo)))
    return (10 - soma % 10) % 10 == dv


def limpar_ean(v):
    s = "" if v is None else str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return re.sub(r"\D", "", s)


def achar_coluna(cab, *nomes):
    for i, c in enumerate(cab):
        if str(c or "").strip().lower() in nomes:
            return i
    raise SystemExit(f"Nao achei a coluna {nomes[0]!r} na planilha. Colunas: {cab}")


def main():
    planilhas = sorted((p for p in ENTRADA.glob("*.xlsx") if not p.name.startswith("~$")),
                       key=lambda p: p.stat().st_mtime)
    if not planilhas:
        raise SystemExit(f"Coloque a planilha dos produtos em {ENTRADA}")
    origem = planilhas[-1]
    ws = load_workbook(origem, read_only=True, data_only=True).worksheets[0]
    linhas = list(ws.iter_rows(values_only=True))
    cab = linhas[0]
    c_seq = achar_coluna(cab, "seqproduto", "sku", "codigo")
    c_desc = achar_coluna(cab, "descricao", "descrição", "produto")
    c_ean = achar_coluna(cab, "ean", "codigo de barras", "código de barras")

    por_ean, sem_ean = {}, []
    for r in linhas[1:]:
        if not r or all(v is None for v in r):
            continue
        seq = "" if r[c_seq] is None else str(r[c_seq]).strip().removesuffix(".0")
        desc = str(r[c_desc] or "").strip()
        ean = limpar_ean(r[c_ean])
        if not ean:
            sem_ean.append((seq, desc))
            continue
        por_ean.setdefault(ean, []).append((seq, desc))

    wb = Workbook()
    p = wb.active
    p.title = "Pesquisar"
    cab_p = ["Termo", "Tipo de pesquisa", "Descricao", "SKU", "EAN", "Qtd produtos", "Obs"]
    p.append(cab_p)
    avisos = 0
    for ean, prods in por_ean.items():
        obs = []
        if not digito_ok(ean):
            obs.append("EAN com digito verificador errado - conferir no cadastro")
            avisos += 1
        if len(prods) > 1:
            obs.append("mesmo EAN em " + ", ".join(s for s, _ in prods))
        p.append([ean, "EAN", prods[0][1], prods[0][0], ean, len(prods), "; ".join(obs)])

    prod = wb.create_sheet("Produtos")
    prod.append(["SKU", "Descricao", "EAN pesquisado"])
    for ean, prods in por_ean.items():
        for seq, desc in prods:
            prod.append([seq, desc, ean])
    for seq, desc in sem_ean:
        prod.append([seq, desc, "SEM EAN - nao pesquisado"])

    verde = PatternFill("solid", fgColor="1E7B34")
    for aba, larguras in ((p, [17, 15, 46, 10, 17, 12, 50]), (prod, [10, 46, 24])):
        for i, w in enumerate(larguras):
            aba.column_dimensions[chr(65 + i)].width = w
        for c in aba[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = verde
            c.alignment = Alignment(horizontal="center")
        aba.freeze_panes = "A2"
        for row in aba.iter_rows(min_row=2):
            for c in row:
                if aba.cell(1, c.column).value in ("Termo", "EAN", "EAN pesquisado"):
                    c.number_format = "@"  # texto: nao perde o zero da frente

    SAIDA.parent.mkdir(exist_ok=True)
    wb.save(SAIDA)
    print(f"Planilha usada: {origem.name}")
    print(f"Produtos: {sum(len(v) for v in por_ean.values()) + len(sem_ean)}  |  "
          f"buscas por EAN: {len(por_ean)}  |  sem EAN: {len(sem_ean)}  |  "
          f"EAN para conferir: {avisos}")
    print(f"Lista salva em: {SAIDA}")


if __name__ == "__main__":
    main()
