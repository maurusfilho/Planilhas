# -*- coding: utf-8 -*-
"""Lê um PDF de ACERTO DE CONTAS (com texto, não escaneado) e devolve os dados estruturados.

Formato esperado (o que o escritório manda):
    ACERTO DE CONTAS CAIXA OFICIAL ... ( COM NOTA )   |   ... CAIXA ESPECIAL ( SEM NOTA )
    OBRA <NOME>
    <MÊS> / <MÊS> <ANO>
    RESTANTE APORTADO EM ... <valor>   |   SALDO TRANSPORTADO ... NEGATIVO - <valor>
    Nº  DESCRIMINAÇÃO  VALOR
    1   ...            1.234,56
    TOTAL gasto ...          / TOTAL COM ADMINISTRAÇÃO / DIVIDIDO ... / SALDO RESTANTE ...
    <SÓCIO> aportou <datas>  <valor>      (opcional)
    TOTAL APORTADO / RESTANTE ENTRE GASTOS E APORTES   (opcional)
    COMPUTADO EM  MM/AAAA
"""
import os
import re
import subprocess
import unicodedata

MESES = {"JANEIRO": 1, "FEVEREIRO": 2, "MARCO": 3, "ABRIL": 4, "MAIO": 5, "JUNHO": 6, "JULHO": 7,
         "AGOSTO": 8, "SETEMBRO": 9, "OUTUBRO": 10, "NOVEMBRO": 11, "DEZEMBRO": 12,
         "JAN": 1, "FEV": 2, "MAR": 3, "ABR": 4, "MAI": 5, "JUN": 6, "JUL": 7, "AGO": 8,
         "SET": 9, "OUT": 10, "NOV": 11, "DEZ": 12}
RE_VAL = r"-?\s?\d{1,3}(?:\.\d{3})*,\d{2}"


def sem_acento(s):
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != "Mn")


def valor(s):
    s = s.replace(" ", "")
    neg = s.startswith("-")
    v = float(s.lstrip("-").replace(".", "").replace(",", "."))
    return -v if neg else v


def texto_pdf(caminho):
    out = subprocess.run(["pdftotext", "-layout", caminho, "-"], capture_output=True, text=True, check=True)
    return out.stdout


def nome_limpo(caminho):
    """Nome do arquivo sem o prefixo de upload (ex.: 'eb7cc991-')."""
    b = os.path.basename(caminho)
    return re.sub(r"^[0-9a-f]{8}-", "", b)


def ler(caminho, texto=None):
    t = texto if texto is not None else texto_pdf(caminho)
    linhas = t.splitlines()
    T = sem_acento(t).upper()
    if "ACERTO DE CONTAS" not in T:
        raise ValueError("não é um acerto de contas (falta o título 'ACERTO DE CONTAS')")

    caixa = None
    if re.search(r"SEM NOTA|ESPECIAL", T):
        caixa = "ESPECIAL"
    if re.search(r"COM NOTA|OFICIAL", T):
        caixa = "OFICIAL"
    m = re.search(r"\bOBRA\s+([A-Z0-9][A-Z0-9 \-]*?)\s*$", T, re.M)
    emp = re.sub(r"\s+", " ", m.group(1)).strip() if m else None

    # período: "SETEMBRO / OUTUBRO 2026"
    nomes = "|".join(sorted(MESES, key=len, reverse=True))
    m = re.search(r"\b(%s)\s*(?:/|E|A|-)\s*(%s)\s+(20\d\d)\b" % (nomes, nomes), T)
    if m:
        m1, m2, ano = MESES[m.group(1)], MESES[m.group(2)], int(m.group(3))
        a1 = ano - 1 if m1 > m2 else ano
        periodo = ((a1, m1), (ano, m2))
    else:
        m = re.search(r"\b(%s)\s+(20\d\d)\b" % nomes, T)
        if not m:
            raise ValueError("não achei o período (ex.: 'SETEMBRO / OUTUBRO 2026')")
        periodo = ((int(m.group(2)), MESES[m.group(1)]),) * 2
    mc = re.search(r"COMPUTADO EM\s+(\d{2})/(20\d\d)", T)
    competencia = (int(mc.group(2)), int(mc.group(1))) if mc else periodo[1]

    saldo_ini = 0.0
    itens, aportes, avisos, totais = [], [], [], {}
    soltas, vendas = [], []   # linhas com valor depois dos totais (aportes sem "aportou", vendas, comissões)
    fase = "cab"
    pend_label = None
    for ln in linhas:
        U = sem_acento(ln).upper().strip()
        if not U:
            continue
        vals = re.findall(RE_VAL, ln)
        ult = vals[-1] if vals and re.search(RE_VAL + r"\s*$", ln) else None
        if fase == "cab":
            if re.match(r"N[ºO°]?\s+DESCRI", U) or "DESCRIMINA" in U or "DISCRIMINA" in U:
                fase = "itens"
                continue
            if "RESTANTE APORTADO" in U or "SALDO TRANSPORTADO" in U or "SALDO ANTERIOR" in U:
                if ult:
                    v = valor(ult)
                    neg = "NEGATIVO" in U or re.search(r"-\s*" + RE_VAL.replace("-?\\s?", "") + r"\s*$", ln)
                    saldo_ini = -abs(v) if neg else v
            continue
        if fase == "itens":
            if "TOTAL" in U and "GASTO" in U:
                fase = "totais"
            else:
                m = re.match(r"^\s*(\d{1,3})\s+(.*?)\s*$", ln)
                if m:
                    n = int(m.group(1))
                    resto = m.group(2)
                    mv = re.search(r"\s(" + RE_VAL + r")\s*$", " " + resto)
                    if mv:
                        desc = resto[: len(resto) - len(mv.group(1))].strip() if resto.endswith(mv.group(1)) else re.sub(RE_VAL + r"\s*$", "", resto).strip()
                        itens.append({"n": n, "desc": re.sub(r"\s{2,}", " ", desc), "valor": valor(mv.group(1))})
                    elif resto.strip():
                        itens.append({"n": n, "desc": re.sub(r"\s{2,}", " ", resto.strip()), "valor": None})
                elif ult:
                    avisos.append("linha com valor fora da lista de itens: %s" % ln.strip())
                continue
        # totais e o que vem depois
        U2 = re.sub(r"^\d+\s+", "", U)
        rot = None
        if "TOTAL" in U2 and "GASTO" in U2:
            rot = "gasto"
        elif "TOTAL COM ADM" in U2:
            rot = "com_adm"
        elif U2.startswith("DIVIDIDO"):
            rot = "por_socio"
        elif "SALDO RESTANTE" in U2:
            rot = "saldo"
        elif "TOTAL APORTADO" in U2:
            rot = "aportado"
        elif "RESTANTE ENTRE" in U2:
            rot = "saldo_final"
        elif "APORTOU" in U2:
            ms = re.match(r"\s*(.+?)\s+APORTOU\s*(.*?)\s*(" + RE_VAL + r")?\s*$", U2)
            if ms:
                datas = re.findall(r"\d{2}/\d{2}/\d{2,4}", ms.group(2))
                aportes.append({"socio": ms.group(1).strip(), "datas": datas,
                                "valor": valor(ms.group(3)) if ms.group(3) else None})
            continue
        elif U2.startswith("COMPUTADO") or U2.startswith("OBS"):
            if U2.startswith("OBS"):
                totais["obs"] = ln.strip()
            continue
        if rot:
            if ult:
                v = valor(ult)
                if rot in ("saldo", "saldo_final") and ("NEGATIVO" in U2 or "-" in ln.split(ult)[0][-6:] or ult.strip().startswith("-")):
                    v = -abs(v)
                totais[rot] = v
            else:
                pend_label = rot
            continue
        if pend_label and ult and re.match(r"^\s*" + RE_VAL + r"\s*$", ln):
            totais[pend_label] = valor(ult)
            pend_label = None
            continue
        if ult and not re.match(r"^\s*\d+\s*$", ln):
            rot_l = U2[: U2.rfind(sem_acento(ult).upper().strip())].strip() if sem_acento(ult).upper().strip() in U2 else U2
            datas = re.findall(r"\d{2}/\d{2}/\d{2,4}", rot_l)
            mv = re.search(r"\bVENDA\b.*?APT\S*\s*(\d+)", rot_l)
            mc = re.search(r"COMISS", rot_l)
            if mv:
                vendas.append({"tipo": "venda", "unidade": mv.group(1), "datas": datas, "valor": valor(ult),
                               "desc": re.sub(r"\s{2,}.*$", "", ln.strip()), "sinal": "SINAL" in rot_l or "ENTRADA" in rot_l})
            elif mc:
                mu = re.search(r"APT\S*\s*(\d+)", rot_l)
                vendas.append({"tipo": "comissao", "unidade": mu.group(1) if mu else None, "datas": datas,
                               "valor": valor(ult), "desc": re.sub(r"\s{2,}.*$", "", ln.strip())})
            else:
                soltas.append({"socio": re.sub(r"\s+(COM|SEM)\s+ADMINISTRACAO.*$", "", rot_l).strip(),
                               "datas": datas, "valor": valor(ult), "linha": ln.strip()})

    # aportes escritos só com o nome do sócio (sem "aportou"): aceitos se fecham com o TOTAL APORTADO
    if not aportes and soltas and totais.get("aportado") and abs(sum(x["valor"] for x in soltas) - totais["aportado"]) <= 0.05:
        aportes = [{"socio": x["socio"], "datas": x["datas"], "valor": x["valor"]} for x in soltas]
        soltas = []
    for x in soltas:
        avisos.append("linha não reconhecida depois dos totais: %s" % x["linha"])
    # aportes sem valor por linha: completa com o total ÷ nº (só se todos vazios)
    if aportes and all(a["valor"] is None for a in aportes) and totais.get("aportado"):
        for a in aportes:
            a["valor"] = round(totais["aportado"] / len(aportes), 2)

    ac = {"arquivo": nome_limpo(caminho), "emp": emp, "caixa": caixa, "periodo": periodo,
          "competencia": competencia, "saldo_ini": saldo_ini, "itens": itens, "aportes": aportes,
          "totais": totais, "avisos": avisos, "vendas": vendas}
    ac["conferencia"] = conferir(ac)
    return ac


def conferir(ac, taxa=0.15):
    """Refaz as contas do acerto. Devolve lista de (ok, texto)."""
    out = []
    t = ac["totais"]
    soma = round(sum(i["valor"] or 0 for i in ac["itens"]), 2)
    if "gasto" in t:
        out.append((abs(soma - t["gasto"]) <= 0.05, "soma dos itens %.2f × TOTAL gasto %.2f" % (soma, t["gasto"])))
    else:
        out.append((False, "não achei o TOTAL gasto (soma dos itens = %.2f)" % soma))
    if "gasto" in t and "com_adm" in t:
        out.append((abs(t["gasto"] * (1 + taxa) - t["com_adm"]) <= 0.05,
                    "TOTAL × %.2f = %.2f × TOTAL COM ADM %.2f" % (1 + taxa, t["gasto"] * (1 + taxa), t["com_adm"])))
    if "com_adm" in t and "saldo" in t:
        calc = ac["saldo_ini"] - t["com_adm"]
        out.append((abs(calc - t["saldo"]) <= 0.05, "saldo anterior %.2f − com adm = %.2f × SALDO RESTANTE %.2f" % (ac["saldo_ini"], calc, t["saldo"])))
    if ac["aportes"]:
        sa = round(sum(a["valor"] or 0 for a in ac["aportes"]), 2)
        if "aportado" in t:
            out.append((abs(sa - t["aportado"]) <= 0.05, "soma dos aportes %.2f × TOTAL APORTADO %.2f" % (sa, t["aportado"])))
        if "saldo_final" in t and "saldo" in t:
            calc = t["saldo"] + sa + _liq_vendas(ac)
            out.append((abs(calc - t["saldo_final"]) <= 0.05, "saldo + aportes = %.2f × RESTANTE %.2f" % (calc, t["saldo_final"])))
    if ac.get("vendas") and not ac["aportes"] and "saldo_final" in t and "saldo" in t:
        calc = t["saldo"] + _liq_vendas(ac)
        out.append((abs(calc - t["saldo_final"]) <= 0.05, "saldo + vendas − comissões = %.2f × RESTANTE %.2f" % (calc, t["saldo_final"])))
    return out


def _liq_vendas(ac):
    return sum(v["valor"] if v["tipo"] == "venda" else -v["valor"] for v in ac.get("vendas", []))


if __name__ == "__main__":
    import json
    import sys
    for p in sys.argv[1:]:
        try:
            a = ler(p)
        except ValueError as e:
            print(p, "→", e)
            continue
        print(json.dumps({k: v for k, v in a.items() if k != "itens"}, ensure_ascii=False, default=str))
        print("  itens:", len(a["itens"]))
