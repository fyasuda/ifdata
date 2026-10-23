"""Coleta de sentenças do TJSP (e-SAJ / CJPG) sobre cassação de habilitação.

Uso:
    python tjsp_cjpg.py coletar  [--inicio 2025-10-01 --fim 2026-09-30] [--saida dados]
    python tjsp_cjpg.py extrair  [--saida dados]      # HTML bruto -> sentencas.csv
    python tjsp_cjpg.py resumo   [--saida dados]      # contagens preliminares

A coleta grava o HTML bruto de cada página (permite re-extrair sem baixar de novo)
e é retomável: páginas já salvas não são baixadas outra vez.
"""
import argparse
import csv
import datetime as dt
import hashlib
import re
import sys
import time
from collections import Counter
from pathlib import Path

import requests
from bs4 import BeautifulSoup

BASE = "https://esaj.tjsp.jus.br/cjpg"
POR_PAGINA = 10  # fixo no CJPG

# Sintaxe da pesquisa livre do e-SAJ: E, OU, NAO, "frase exata", curinga *
CONSULTAS_PADRAO = [
    '"cassação do direito de dirigir"',
    '"cassação da habilitação"',
    '"cassação da CNH"',
    'cassação E habilitação E DETRAN',
]

RE_CNJ = re.compile(r"\d{7}-\d{2}\.\d{4}\.8\.26\.\d{4}")
RE_TOTAL = re.compile(r"Resultados\s+\d+\s+a\s+\d+\s+de\s+([\d.]+)", re.I)
CAMPOS = ["Classe", "Assunto", "Magistrado", "Comarca", "Foro", "Vara",
          "Data de Disponibilização"]

HEADERS = {"User-Agent": "Mozilla/5.0 (pesquisa academica; coleta com pausa)"}


def meses(inicio: dt.date, fim: dt.date):
    """Quebra o período em janelas mensais (reduz páginas por consulta)."""
    atual = inicio
    while atual <= fim:
        prox = (atual.replace(day=1) + dt.timedelta(days=32)).replace(day=1)
        yield atual, min(prox - dt.timedelta(days=1), fim)
        atual = prox


def params_busca(consulta, ini, fim):
    return {
        "conversationId": "",
        "dadosConsulta.pesquisaLivre": consulta,
        "tipoNumero": "UNIFICADO",
        "numeroDigitoAnoUnificado": "",
        "foroNumeroUnificado": "",
        "dadosConsulta.nuProcesso": "",
        "dadosConsulta.nuProcessoAntigo": "",
        "classeTreeSelection.values": "",
        "classeTreeSelection.text": "",
        "assuntoTreeSelection.values": "",
        "assuntoTreeSelection.text": "",
        "agenteSelectedEntitiesList": "",
        "contadoragente": "0",
        "contadorMaioragente": "0",
        "cdAgente": "",
        "nmAgente": "",
        "dadosConsulta.dtInicio": ini.strftime("%d/%m/%Y"),
        "dadosConsulta.dtFim": fim.strftime("%d/%m/%Y"),
        "varasTreeSelection.values": "",
        "varasTreeSelection.text": "",
        "dadosConsulta.ordenacao": "DESC",
    }


def get(sess, url, pausa, **kw):
    for tentativa in range(5):
        try:
            r = sess.get(url, timeout=60, **kw)
            if r.status_code == 200:
                time.sleep(pausa)
                return r
            print(f"  HTTP {r.status_code} em {url}", file=sys.stderr)
        except requests.RequestException as e:
            print(f"  erro de rede: {e}", file=sys.stderr)
        time.sleep(pausa * 2 ** (tentativa + 1))
    raise RuntimeError(f"falha ao baixar {url}")


def total_resultados(html: str) -> int:
    m = RE_TOTAL.search(BeautifulSoup(html, "html.parser").get_text(" "))
    return int(m.group(1).replace(".", "")) if m else 0


def coletar(args):
    saida = Path(args.saida) / "raw"
    fim = dt.date.fromisoformat(args.fim) if args.fim else dt.date.today()
    inicio = (dt.date.fromisoformat(args.inicio) if args.inicio
              else fim - dt.timedelta(days=365))
    consultas = args.consulta or CONSULTAS_PADRAO

    for consulta in consultas:
        cid = hashlib.md5(consulta.encode()).hexdigest()[:8]
        (Path(args.saida) / "raw").mkdir(parents=True, exist_ok=True)
        (Path(args.saida) / "raw" / f"consulta_{cid}.txt").write_text(consulta, encoding="utf-8")
        for ini, f in meses(inicio, fim):
            pasta = saida / cid / ini.strftime("%Y-%m")
            pasta.mkdir(parents=True, exist_ok=True)
            sess = requests.Session()
            sess.headers.update(HEADERS)
            get(sess, f"{BASE}/", args.pausa)
            r = get(sess, f"{BASE}/pesquisar.do", args.pausa,
                    params=params_busca(consulta, ini, f))
            (pasta / "p0001.html").write_bytes(r.content)
            total = total_resultados(r.text)
            paginas = -(-total // POR_PAGINA)
            print(f"[{consulta}] {ini:%Y-%m}: {total} sentenças, {paginas} páginas")
            for p in range(2, paginas + 1):
                arq = pasta / f"p{p:04d}.html"
                if arq.exists():
                    continue
                r = get(sess, f"{BASE}/trocarDePagina.do", args.pausa,
                        params={"pagina": p, "conversationId": ""})
                arq.write_bytes(r.content)


def parse_pagina(html: bytes):
    soup = BeautifulSoup(html, "html.parser")
    for tr in soup.select("tr.fundocinza1"):
        txt = tr.get_text("\n", strip=True)
        m = RE_CNJ.search(txt)
        if not m:
            continue
        reg = {"processo": m.group(0)}
        for campo in CAMPOS:
            mc = re.search(rf"{campo}\s*:\s*(.+)", txt)
            reg[campo] = mc.group(1).strip() if mc else ""
        # inteiro teor fica num div oculto; pega o maior bloco de texto
        blocos = [d.get_text(" ", strip=True) for d in tr.find_all("div")]
        reg["texto"] = max(blocos, key=len) if blocos else txt
        link = tr.select_one("a[name]")
        reg["cd_documento"] = link.get("name", "") if link else ""
        yield reg


# Heurística grosseira do dispositivo; a análise de mérito vem depois.
RESULTADOS = [
    ("parcialmente procedente", r"parcialmente procedente|procedente em parte|concedo parcialmente a seguran"),
    ("improcedente", r"julgo improcedente|improcedente[s]? o[s]? pedido|denego a seguran"),
    ("procedente", r"julgo procedente|procedente[s]? o[s]? pedido|concedo a seguran"),
    ("extinto sem mérito", r"sem (resolu|julgamento) d[oe] m[ée]rito|indefiro a (peti|inicial)"),
    ("homologação/acordo", r"homologo"),
]


def classificar(texto: str) -> str:
    t = texto.lower()
    trecho = t[-4000:]  # dispositivo costuma estar no fim
    for rotulo, rx in RESULTADOS:
        if re.search(rx, trecho):
            return rotulo
    return "não identificado"


def extrair(args):
    raw = Path(args.saida) / "raw"
    vistos, linhas = set(), []
    for arq in sorted(raw.glob("*/*/p*.html")):
        for reg in parse_pagina(arq.read_bytes()):
            chave = (reg["processo"], reg["Data de Disponibilização"])
            if chave in vistos:
                continue
            vistos.add(chave)
            reg["resultado_heuristico"] = classificar(reg["texto"])
            linhas.append(reg)
    destino = Path(args.saida) / "sentencas.csv"
    cols = ["processo", *CAMPOS, "resultado_heuristico", "cd_documento", "texto"]
    with destino.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        w.writerows(linhas)
    print(f"{len(linhas)} sentenças únicas -> {destino}")


def resumo(args):
    with (Path(args.saida) / "sentencas.csv").open(encoding="utf-8") as fh:
        linhas = list(csv.DictReader(fh))
    print(f"Total: {len(linhas)} sentenças "
          f"({len({l['processo'] for l in linhas})} processos)\n")
    for campo in ["resultado_heuristico", "Classe", "Assunto", "Comarca"]:
        print(f"== {campo} ==")
        for valor, n in Counter(l[campo] for l in linhas).most_common(15):
            print(f"{n:6d}  {valor}")
        print()


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("comando", choices=["coletar", "extrair", "resumo"])
    ap.add_argument("--saida", default="dados")
    ap.add_argument("--inicio", help="AAAA-MM-DD (padrão: hoje - 365 dias)")
    ap.add_argument("--fim", help="AAAA-MM-DD (padrão: hoje)")
    ap.add_argument("--consulta", action="append",
                    help="termo da pesquisa livre (repetível); substitui os padrões")
    ap.add_argument("--pausa", type=float, default=1.5,
                    help="segundos entre requisições (não reduza muito: risco de bloqueio)")
    args = ap.parse_args()
    {"coletar": coletar, "extrair": extrair, "resumo": resumo}[args.comando](args)


if __name__ == "__main__":
    main()
