"""
ROBÔ IG — coleta os preços do site do Irmãos Gonçalves (irmaosgoncalves.com.br) pelo CHROME DO EMULADOR.

Como funciona
  • Usa a aba do site aberta no Chrome do emulador (mesma loja escolhida em "Retirar em", ex.: Porto Velho).
  • Para cada departamento, pede as páginas da lista do mesmo jeito que o botão "Ver mais produtos" do site
    (/api/produto/pesquisar?categoria=...&pagina=N), com pausa entre uma página e outra.
  • Se o site mostrar qualquer verificação (anti-robô) ou responder diferente, o robô PARA e salva o que já coletou.
  • Salva o Excel em resultados_ig\\IG_Precos_<loja>_<data>.xlsx (uma linha por produto) + um resumo por departamento.

Uso
  python robo_ig.py                     -> todos os departamentos
  python robo_ig.py --departamento açougue --departamento bebidas
  python robo_ig.py --continuar         -> continua de onde parou (mesmo dia)
  python robo_ig.py --pausa 2.5         -> segundos entre páginas (padrão 2,0 a 3,5)
"""
import argparse
import json
import os
import random
import sys
import time
from datetime import datetime
from pathlib import Path

PASTA = Path(__file__).resolve().parent
sys.path.insert(0, str(PASTA))
import cdp_chrome as cdp  # noqa: E402

SITE = "https://www.irmaosgoncalves.com.br"
SAIDA = PASTA / "resultados_ig"
VERDE, VERDE2, AMARELO, VERMELHO, BRANCO, FIM = "\033[32m", "\033[1;92m", "\033[1;93m", "\033[1;91m", "\033[1;97m", "\033[0m"

# JavaScript rodado DENTRO da aba do emulador: o mesmo pedido que o botão "Ver mais produtos" faz
JS_PAGINA = """async (categoria, pagina) => {
  const app = JSON.parse(decodeURIComponent((document.cookie.match(/(?:^|; )app=([^;]*)/) || [])[1] || '%7B%7D'));
  const url = '/api/produto/pesquisar?&categoria=' + encodeURIComponent(categoria).replace(/%2F/g, '/') + '&pagina=' + pagina + '&janela=true';
  const r = await fetch(url, {headers: {'content-type': 'application/json', 'x-empresa': String(app.empresa || ''),
                                        'x-tipo-envio': String(app.tipoEnvio || ''), 'x-cart': 'undefined'}});
  const tipo = r.headers.get('content-type') || '';
  if (!r.ok || !tipo.includes('json')) return {erro: 'HTTP ' + r.status + ' ' + tipo.slice(0, 40)};
  const j = await r.json();
  return {paginas: j.paginas, qtd: j.qtdProdutos, produtos: (j.produtos || []).map(p => ({
    id: p.id, ref: p.referencia, nome: p.nome, marca: p.marca, dep: p.departamento, cat: p.categoria, sub: p.subCategoria,
    valor: p.valor, antigo: p.valorAntigo, desconto: p.percentualDesconto, kg: p.valorKg, unidade: p.unidade,
    peso: p.pesoUnitario, estoque: p.estoque, url: p.url}))};
}"""

JS_LOJA = """(() => {
  const app = JSON.parse(decodeURIComponent((document.cookie.match(/(?:^|; )app=([^;]*)/) || [])[1] || '%7B%7D'));
  const base = Object.values((window.__NUXT__ || {}).data || {}).find(x => x && x.categorias && x.cidades) || {};
  const cidade = (base.cidades || []).find(c => c.id === app.cidade);
  return {empresa: app.empresa, cidade: cidade ? cidade.descricao : String(app.cidade || ''), tipoEnvio: app.tipoEnvio,
          departamentos: (base.categorias || []).map(c => ({id: c.id, nome: c.nome, url: c.url})),
          verificacao: /captcha|verifica[çc][ãa]o|are you a robot|access denied/i.test(document.body.innerText.slice(0, 3000))};
})()"""


def log(cor, txt):
    print(f"{cor}{txt}{FIM}", flush=True)


def manter_acordado(ligar):
    """Enquanto roda: o Windows não suspende e o emulador fica com a tela ligada."""
    try:
        import ctypes
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000000 | (0x00000003 if ligar else 0))
    except Exception:
        pass
    try:
        cdp.adb("shell", "svc", "power", "stayon", "true" if ligar else "false", timeout=20)
    except Exception:
        pass


def abrir_site():
    """Pega a aba do IG no Chrome do emulador (ou abre o site na primeira aba)."""
    abas = [a for a in cdp.abrir_chrome() if a.get("type") == "page"]
    if not abas:
        raise RuntimeError("o Chrome do emulador não tem nenhuma aba aberta — abra o Chrome no emulador")
    ig = [a for a in abas if "irmaosgoncalves" in a.get("url", "")]
    aba = cdp.Aba((ig or abas)[0]["webSocketDebuggerUrl"])
    if not ig or "/categoria/" not in ig[0].get("url", ""):
        aba.ir(SITE + "/categoria/a%C3%A7ougue")
        time.sleep(2)
    return aba


def salvar_excel(produtos, loja, caminho, resumo_dep):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Produtos IG"
    cab = ["Departamento", "Categoria", "Subcategoria", "Código IG", "Referência", "Produto", "Marca", "Preço", "Preço antigo",
           "Em oferta", "% desconto", "Preço por kg", "Unidade", "Peso unitário (g)", "Em estoque", "Link"]
    ws.append(cab)
    for p in produtos:
        oferta = bool(p.get("antigo")) and (p.get("antigo") or 0) > (p.get("valor") or 0)
        ws.append([p.get("dep"), p.get("cat"), p.get("sub"), int(p["id"]) if str(p.get("id", "")).isdigit() else p.get("id"),
                   p.get("ref"), p.get("nome"), p.get("marca"), p.get("valor"), p.get("antigo") if oferta else None,
                   "Sim" if oferta else "Não", round(p["desconto"], 2) if oferta and p.get("desconto") else None,
                   p.get("kg"), p.get("unidade"), p.get("peso"), "Sim" if p.get("estoque") else "Não",
                   SITE + "/produto" + p["url"] if p.get("url") else None])
    vermelho, branco = PatternFill("solid", start_color="C00000", end_color="C00000"), Font(bold=True, color="FFFFFF")
    for c in ws[1]:
        c.fill, c.font = vermelho, branco
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col, w in zip("ABCDEFGHIJKLMNOP", [20, 22, 24, 10, 11, 48, 16, 10, 11, 9, 10, 11, 8, 10, 9, 50]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for i in (7, 8, 11):
            row[i].number_format = "#,##0.00"
        row[10].number_format = '0.00"%"'
        if row[9].value == "Sim":
            row[9].fill = PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C")
    ws.freeze_panes = "G2"
    ws.auto_filter.ref = f"A1:P{len(produtos) + 1}"
    r = wb.create_sheet("Resumo")
    r.append([f"IRMÃOS GONÇALVES — loja {loja} — coletado em {datetime.now():%d/%m/%Y %H:%M} pelo Chrome do emulador"])
    r.append([])
    r.append(["Departamento", "Produtos coletados", "Produtos no site", "Em oferta", "Situação"])
    for c in r[3]:
        c.fill, c.font = vermelho, branco
    for d in resumo_dep:
        r.append([d["nome"], d["coletados"], d.get("site"), d.get("ofertas"), d.get("situacao")])
    r.append(["Total", sum(d["coletados"] for d in resumo_dep), sum(d.get("site") or 0 for d in resumo_dep),
              sum(d.get("ofertas") or 0 for d in resumo_dep), ""])
    for col, w in zip("ABCDE", [34, 18, 16, 12, 40]):
        r.column_dimensions[col].width = w
    r["A1"].font = Font(bold=True, size=13)
    wb.save(caminho)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--departamento", action="append", default=[], help="parte do nome do departamento (pode repetir)")
    ap.add_argument("--continuar", action="store_true", help="continua a coleta de hoje de onde parou")
    ap.add_argument("--pausa", type=float, default=None, help="segundos entre páginas (padrão: 2,0 a 3,5 aleatório)")
    a = ap.parse_args()
    SAIDA.mkdir(exist_ok=True)
    log(VERDE2, "\n=== ROBÔ IG — preços do Irmãos Gonçalves pelo Chrome do emulador ===\n")
    manter_acordado(True)
    try:
        aba = abrir_site()
        info = aba.js(JS_LOJA)
        if info.get("verificacao"):
            log(VERMELHO, "O site está pedindo uma verificação no Chrome do emulador. Resolva no emulador e rode de novo.")
            return 2
        loja = info.get("cidade") or "?"
        log(BRANCO, f"Loja do site: {loja} (empresa {info.get('empresa')}) — é a loja escolhida em 'Retirar em' no emulador.")
        deps = info.get("departamentos") or []
        if a.departamento:
            f = [x.lower() for x in a.departamento]
            deps = [d for d in deps if any(x in d["nome"].lower() or x in d["url"].lower() for x in f)]
        if not deps:
            log(VERMELHO, "Não achei os departamentos na página. Abra o site do IG no Chrome do emulador e rode de novo.")
            return 2
        log(VERDE, f"Departamentos: {len(deps)} — " + ", ".join(d["nome"] for d in deps))
        hoje = datetime.now().strftime("%Y-%m-%d")
        progresso = SAIDA / f"_andamento_{hoje}.json"
        estado = json.loads(progresso.read_text("utf-8")) if (a.continuar and progresso.exists()) else {"feitos": {}, "produtos": {}}
        produtos = estado["produtos"]
        parou = None
        t0 = time.time()
        for n, d in enumerate(deps, 1):
            if d["url"] in estado["feitos"]:
                log(VERDE, f"[{n}/{len(deps)}] {d['nome']}: já coletado ({estado['feitos'][d['url']]['coletados']} produtos)")
                continue
            log(BRANCO, f"[{n}/{len(deps)}] {d['nome']}…")
            pagina, total_pag, qtd_site, achados = 1, None, None, 0
            while True:
                r = aba.js(f"({JS_PAGINA})({json.dumps(d['url'])}, {pagina})")
                if not r or r.get("erro"):
                    parou = f"{d['nome']} página {pagina}: {r.get('erro') if r else 'sem resposta'}"
                    break
                total_pag, qtd_site = r.get("paginas") or 1, r.get("qtd")
                for p in r["produtos"]:
                    produtos[str(p["id"])] = p
                    achados += 1
                print(f"{VERDE}   página {pagina}/{total_pag} · {achados} de {qtd_site} produtos{FIM}", end="\r", flush=True)
                if pagina >= total_pag or not r["produtos"]:
                    break
                pagina += 1
                time.sleep(a.pausa if a.pausa else random.uniform(2.0, 3.5))
            print()
            if parou:
                log(VERMELHO, "PAREI: " + parou + " — o site respondeu diferente (pode ser verificação anti-robô).")
                break
            ofertas = sum(1 for p in produtos.values() if p.get("dep") == d["nome"] and (p.get("antigo") or 0) > (p.get("valor") or 0))
            estado["feitos"][d["url"]] = {"nome": d["nome"], "coletados": achados, "site": qtd_site, "ofertas": ofertas,
                                          "situacao": "ok" if achados >= (qtd_site or 0) else "coletou menos que o site informa"}
            progresso.write_text(json.dumps(estado, ensure_ascii=False), "utf-8")
            log(VERDE2, f"   ✓ {d['nome']}: {achados} produtos ({ofertas} em oferta) · {int(time.time() - t0)}s no total")
            time.sleep(random.uniform(3, 6))
        resumo = [dict(nome=v["nome"], **{k: v[k] for k in ("coletados", "site", "ofertas", "situacao")}) for v in estado["feitos"].values()]
        if parou:
            resumo.append(dict(nome="(parou aqui)", coletados=0, site=None, ofertas=None, situacao=parou))
        lista = sorted(produtos.values(), key=lambda p: (p.get("dep") or "", p.get("cat") or "", p.get("sub") or "", p.get("nome") or ""))
        caminho = SAIDA / f"IG_Precos_{loja.strip().replace(' ', '_')}_{hoje}.xlsx"
        salvar_excel(lista, loja.strip(), caminho, resumo)
        log(VERDE2, f"\nPRONTO: {len(lista)} produtos · Excel: {caminho}")
        if parou:
            log(AMARELO, "A coleta parou antes do fim. Para continuar depois: python robo_ig.py --continuar")
        return 1 if parou else 0
    finally:
        manter_acordado(False)


if __name__ == "__main__":
    os.system("")          # liga as cores no terminal do Windows
    sys.exit(main())
