#!/usr/bin/env python3
"""Saldo da carteira de crédito PJ por segmento prudencial (S1..S5), via IF.data/BCB.

Uso:
    python3 carteira_pj_por_segmento.py --listar 202406        # mostra relatórios e colunas disponíveis
    python3 carteira_pj_por_segmento.py 202312 202406 202412    # calcula para as datas-base

Fonte: API Olinda do Banco Central (IfDataCadastro e IfDataValores), só biblioteca padrão.
O relatório e a coluna são localizados pelo nome; use --relatorio/--coluna para forçar outros.
"""
import argparse
import csv
import json
import re
import sys
import unicodedata
import urllib.parse
import urllib.request
from collections import defaultdict

BASE = "https://olinda.bcb.gov.br/olinda/servico/IFDATA/versao/v1/odata/"
TIPO_PRUDENCIAL = 1  # conglomerados prudenciais e instituições independentes


def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return s.lower()


def get(recurso, params, extra=""):
    q = "&".join(f"@{k}={urllib.parse.quote(str(v))}" for k, v in params.items())
    url = f"{BASE}{recurso}?{q}&$format=json{extra}"
    with urllib.request.urlopen(url, timeout=300) as r:
        return json.load(r)["value"]


def valores(anomes, relatorio, extra=""):
    return get(
        "IfDataValores(AnoMes=@AnoMes,TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)",
        {"AnoMes": anomes, "TipoInstituicao": TIPO_PRUDENCIAL, "Relatorio": f"'{relatorio}'"},
        extra,
    )


def listar(anomes):
    for rel in range(1, 21):
        try:
            linhas = valores(anomes, rel, "&$top=500")
        except Exception as e:
            print(f"Relatório {rel}: erro ({e})")
            continue
        if not linhas:
            continue
        print(f"\nRelatório {rel}: {linhas[0].get('NomeRelatorio')}")
        for col in sorted({l.get("NomeColuna") for l in linhas}):
            print(f"    - {col}")


def achar_relatorio(anomes, padrao):
    for rel in range(1, 21):
        try:
            linhas = valores(anomes, rel, "&$top=1")
        except Exception:
            continue
        if linhas and re.search(padrao, norm(linhas[0].get("NomeRelatorio"))):
            return rel, linhas[0]["NomeRelatorio"]
    sys.exit(f"Nenhum relatório casa com /{padrao}/ em {anomes}. Rode --listar.")


def mapa_segmentos(anomes):
    cad = get("IfDataCadastro(AnoMes=@AnoMes)", {"AnoMes": anomes})
    if not cad:
        sys.exit(f"Cadastro vazio para {anomes}.")
    campo = next((c for c in ("Sr", "SegmentoResolucao", "Segmento") if c in cad[0]), None)
    if not campo:
        sys.exit(f"Campo de segmento não encontrado no cadastro. Campos: {list(cad[0])}")
    seg = {}
    for c in cad:
        s = (c.get(campo) or "").strip()
        if not s:
            continue
        seg.setdefault(c.get("CodInst"), s)
        if c.get("CodConglomeradoPrudencial"):
            seg.setdefault(c["CodConglomeradoPrudencial"], s)
    return seg


def calcular(anomes, rel_padrao, col_padrao):
    rel, nome_rel = achar_relatorio(anomes, rel_padrao)
    linhas = valores(anomes, rel)
    seg = mapa_segmentos(anomes)
    colunas = {l["NomeColuna"] for l in linhas if re.search(col_padrao, norm(l.get("NomeColuna")))}
    if len(colunas) != 1:
        sys.exit(f"{anomes}: coluna ambígua/ausente para /{col_padrao}/: {sorted(colunas)}. Use --coluna.")
    coluna = colunas.pop()
    soma, n, sem_seg = defaultdict(float), defaultdict(int), []
    for l in linhas:
        if l["NomeColuna"] != coluna or l.get("Saldo") is None:
            continue
        s = seg.get(l["CodInst"], "sem segmento")
        if s == "sem segmento":
            sem_seg.append(l["CodInst"])
        soma[s] += float(l["Saldo"])
        n[s] += 1
    print(f"\n{anomes} | relatório {rel} '{nome_rel}' | coluna '{coluna}'", file=sys.stderr)
    if sem_seg:
        print(f"  aviso: {len(sem_seg)} instituições sem segmento (ex.: {sem_seg[:5]})", file=sys.stderr)
    return [(anomes, s, n[s], soma[s]) for s in sorted(soma)]


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("datas", nargs="+", type=int, help="datas-base AAAAMM (trimestrais)")
    p.add_argument("--listar", action="store_true", help="lista relatórios/colunas da 1ª data e sai")
    p.add_argument("--relatorio", default=r"pessoa juridica.*modalidade", help="regex do nome do relatório")
    p.add_argument("--coluna", default=r"^total.*juridica", help="regex do nome da coluna de total PJ")
    p.add_argument("--saida", default="carteira_pj_por_segmento.csv")
    a = p.parse_args()
    if a.listar:
        return listar(a.datas[0])
    resultado = [r for d in a.datas for r in calcular(d, a.relatorio, a.coluna)]
    with open(a.saida, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["AnoMes", "Segmento", "NumInstituicoes", "SaldoCarteiraPJ"])
        w.writerows(resultado)
    for r in resultado:
        print(f"{r[0]}  {r[1]:<14} {r[2]:>4} inst.  {r[3]:>22,.2f}")
    print(f"\nGravado em {a.saida}", file=sys.stderr)


if __name__ == "__main__":
    main()
