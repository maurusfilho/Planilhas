# -*- coding: utf-8 -*-
"""Atualiza as planilhas HLM com PDFs de acerto de contas — um comando só.

    python3 scripts/acertos/atualizar.py --planilhas PASTA_PLANILHAS --pdfs PASTA_OU_ARQUIVOS... --saida PASTA_SAIDA

- Cada PDF é lido (ler_acerto.py) e conferido (soma, taxa, saldo).
- O PDF vai para a planilha cuja CONFIG › Nome do empreendimento é igual à "OBRA ..." do acerto.
- Obra sem planilha: cria uma nova a partir do modelo, copiando os cadastros (sócios, taxa, categorias,
  etapas, equipe) da primeira planilha encontrada.
- Itens que já estão na planilha não são lançados de novo (pode rodar quantas vezes quiser).
- Gera <OBRA>_Gestao.xlsm na pasta de saída + RELATORIO_IMPORTACAO.md com a conferência e os alertas.
"""
import argparse
import datetime as dt
import glob
import os
import re
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
import importar as imp  # noqa: E402
import ler_acerto  # noqa: E402
import planilha_io as io  # noqa: E402

# células de CONFIG que são específicas de cada obra (não são copiadas para uma obra nova)
CONFIG_PROPRIA = {"C5": None, "C7": "", "C8": "", "D5": "", "D9": "", "D10": "", "C12": 0, "D12": "", "C13": 0,
                  "D13": "", "C21": 0, "D21": "", "C24": 0, "D24": ""}


def nome_emp(snap):
    return str(snap["cells"].get("CONFIG", {}).get("C5", "")).strip()


def nova_planilha(base, emp, inicio):
    """Snapshot de uma obra nova: só os cadastros da base (sem lançamentos, vendas, notas)."""
    cfg = dict(base["cells"].get("CONFIG", {}))
    for k, v in CONFIG_PROPRIA.items():
        if v in (None, "", 0):
            cfg.pop(k, None)
        if v == 0:
            cfg[k] = 0
    cfg["C5"] = emp
    cfg["C9"] = {"d": inicio.isoformat()}
    cfg["D9"] = "Mês do primeiro acerto recebido."
    cfg["C10"] = 18
    cfg["D10"] = "A INFORMAR — prazo previsto da obra em meses."
    return {"cells": {"CONFIG": cfg}, "guia": []}


def arquivo_planilha(emp):
    return re.sub(r"[^A-Za-z0-9]+", "_", emp.strip()).strip("_") + "_Gestao.xlsm"


def coletar_pdfs(caminhos):
    out = []
    for c in caminhos:
        if os.path.isdir(c):
            out += sorted(glob.glob(os.path.join(c, "**", "*.pdf"), recursive=True))
            out += sorted(glob.glob(os.path.join(c, "**", "*.PDF"), recursive=True))
        else:
            out.append(c)
    return out


def rodar(pasta_planilhas, pdfs, saida, ref_mes=None):
    os.makedirs(saida, exist_ok=True)
    snaps, origem = {}, {}
    for p in sorted(glob.glob(os.path.join(pasta_planilhas, "*.xls[xm]"))):
        if os.path.basename(p).startswith("~$"):
            continue
        s = io.extrair(p)
        e = nome_emp(s)
        if e:
            snaps[imp.norm(e)] = s
            origem[imp.norm(e)] = p

    lidos, ignorados = [], []
    for p in coletar_pdfs(pdfs):
        try:
            ac = ler_acerto.ler(p)
        except Exception as e:  # noqa: BLE001
            ignorados.append((os.path.basename(p), str(e)))
            continue
        if not ac["emp"] or not ac["caixa"]:
            ignorados.append((ac["arquivo"], "não identifiquei a obra ou o caixa (com/sem nota)"))
            continue
        lidos.append(ac)

    # PDF repetido (mesmo acerto enviado 2×): fica o primeiro
    vistos, unicos = set(), []
    for ac in lidos:
        k = (imp.norm(ac["emp"]),) + imp.chave_acerto(ac)
        if k in vistos:
            ignorados.append((ac["arquivo"], "mesmo acerto já enviado em outro arquivo"))
            continue
        vistos.add(k)
        unicos.append(ac)

    criadas = []
    por_emp = {}
    for ac in unicos:
        e = imp.norm(ac["emp"])
        if e not in snaps:
            if not snaps:
                raise SystemExit("nenhuma planilha base na pasta %s" % pasta_planilhas)
            base = next(iter(snaps.values()))
            (a1, m1), _ = ac["periodo"]
            ini = min([dt.date(a["periodo"][0][0], a["periodo"][0][1], 1) for a in unicos if imp.norm(a["emp"]) == e])
            snaps[e] = nova_planilha(base, ac["emp"], ini)
            criadas.append(ac["emp"])
        por_emp.setdefault(e, []).append(ac)

    relatorio = []
    for e, acs in por_emp.items():
        outras = {nome_emp(s): s for k, s in snaps.items() if k != e}
        rel = imp.importar(snaps[e], acs, outras)
        # mês do ACERTO MENSAL: o último mês de competência recebido
        ult = max(dt.datetime(a["competencia"][0], a["competencia"][1], 1) for a in acs)
        cel = snaps[e]["cells"].setdefault("ACERTO MENSAL", {})
        atual = io._dec(cel.get("C5")) if cel.get("C5") else None
        if not isinstance(atual, dt.datetime) or ult > atual:
            cel["C5"] = {"d": ult.date().isoformat()}
        relatorio.append((nome_emp(snaps[e]), rel))

    cruz = imp.marcar_cruzados({nome_emp(s): s for s in snaps.values()}) if len(snaps) > 1 else 0
    cruzados = _listar_cruzados(snaps)

    geradas = []
    for e, s in snaps.items():
        destino = os.path.join(saida, arquivo_planilha(nome_emp(s)))
        mudou = e in por_emp and any(r["novos"] or r["aportes"] for _, rr in relatorio if imp.norm(_) == e for r in rr)
        if mudou or e not in origem:
            io.gerar(s, destino)
            geradas.append(destino)
    md = escrever_relatorio(relatorio, ignorados, criadas, geradas, cruzados)
    with open(os.path.join(saida, "RELATORIO_IMPORTACAO.md"), "w", encoding="utf-8") as f:
        f.write(md)
    return snaps, relatorio, geradas, md


def brl(v):
    s = "{:,.2f}".format(abs(v)).replace(",", "X").replace(".", ",").replace("X", ".")
    return ("−" if v < 0 else "") + "R$ " + s


def _listar_cruzados(snaps):
    out = []
    for s in snaps.values():
        for aba, cols, cd, cobs, cv in (("DESPESAS", imp.COL_D, "G", "P", "J"), ("FOLHA PAG", imp.COL_F, "N", "N", "I")):
            for r in io.linhas(s, aba, cols):
                if "rateio entre obras" in str(r.get(cobs, "")):
                    mc = imp._mes_comp(r, aba)
                    out.append((nome_emp(s), mc, str(r.get(cd, "")).split("||")[0].strip(), r.get(cv)))
    return sorted(out, key=lambda x: (x[1], x[2], x[0]))


def escrever_relatorio(relatorio, ignorados, criadas, geradas, cruzados=()):
    L = ["# Importação de acertos — %s" % dt.datetime.now().strftime("%d/%m/%Y %H:%M"), ""]
    if criadas:
        L += ["**Planilha nova criada:** " + ", ".join(criadas), ""]
    for emp, rel in relatorio:
        L += ["## %s" % emp, ""]
        L += ["| Acerto | Caixa | Itens novos | Folha | Aportes | Já estavam | Contas do PDF |", "|---|---|---|---|---|---|---|"]
        for r in rel:
            (a1, m1), (a2, m2) = r["periodo"]
            ok = all(c[0] for c in r["conferencia"])
            L.append("| %02d-%02d/%d | %s | %d | %d | %d | %d | %s |" % (
                m1, m2, a2, "com nota" if r["caixa"] == "OFICIAL" else "sem nota", r["novos"], r["folha"],
                r["aportes"], r["ja"], "✔ batem" if ok else "✖ NÃO batem"))
        L.append("")
        for r in rel:
            prob = [c[1] for c in r["conferencia"] if not c[0]]
            if prob or r["alertas"] or r["avisos"] or r["removidos"]:
                (a1, m1), (a2, m2) = r["periodo"]
                L.append("**%s** (%02d-%02d, %s)" % (r["arquivo"], m1, m2, "com nota" if r["caixa"] == "OFICIAL" else "sem nota"))
                for p in prob:
                    L.append("- ✖ conta não bate: " + p)
                for p in r["avisos"]:
                    L.append("- ⚠ " + p)
                for p in r["removidos"]:
                    L.append("- substituído pelo acerto completo: " + p)
                for p in r["alertas"]:
                    L.append("- ⚠ " + p)
                L.append("")
    if cruzados:
        L += ["## Itens iguais nas duas obras (mesmo mês e valor)", "", "| Obra | Mês | Item | Valor |", "|---|---|---|---|"]
        L += ["| %s | %02d/%d | %s | %s |" % (e, mc[1], mc[0], d, brl(float(v))) for e, mc, d, v in cruzados]
        L.append("")
    if ignorados:
        L += ["## Arquivos não importados", ""] + ["- %s — %s" % x for x in ignorados] + [""]
    if geradas:
        L += ["## Planilhas geradas", ""] + ["- " + os.path.basename(g) for g in geradas] + [""]
    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--planilhas", required=True, help="pasta com as planilhas atuais (.xlsm)")
    ap.add_argument("--pdfs", nargs="+", required=True, help="PDFs de acerto ou pastas com PDFs")
    ap.add_argument("--saida", required=True, help="pasta onde gravar as planilhas atualizadas")
    a = ap.parse_args()
    _, _, geradas, md = rodar(a.planilhas, a.pdfs, a.saida)
    print(md)


if __name__ == "__main__":
    main()
