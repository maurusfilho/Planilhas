# -*- coding: utf-8 -*-
"""Acrescenta os itens de acertos (lidos por ler_acerto.py) ao snapshot de uma planilha HLM.

- Não duplica: cada item vira uma linha com a origem "<arquivo> · item N" na observação; um item
  que já está na planilha (mesmo caixa, mesmo período, mesmo nº) é ignorado.
- Se a planilha tinha um lançamento agregado "PDF FALTANTE" para o período, ele é removido quando
  o acerto completo chega.
- Classifica categoria/etapa pelos lançamentos parecidos que já existem na planilha
  (e, se não houver parecido, por palavras-chave).
- Marca alertas na observação (⚠): item repetido no mesmo acerto, item com data repetido de outro
  acerto, item igual lançado na outra obra no mesmo mês.
"""
import calendar
import datetime as dt
import re
import unicodedata

import planilha_io as io

COL_D = "A C D E F G H I J K L P".split()
COL_F = "A C D F G H I K L N".split()
COL_A = "A C D E F".split()

STOP = set("DE DA DO DAS DOS E P/ PARA COM SEM A O AS OS NO NA EM ETC C/N C/ POR".split())


def norm(s):
    s = "".join(ch for ch in unicodedata.normalize("NFD", str(s)) if unicodedata.category(ch) != "Mn").upper()
    return re.sub(r"\s+", " ", s).strip()


def tokens(s):
    s = norm(s)
    s = re.sub(r"\d{1,2}/\d{1,2}(/\d{2,4})?", " ", s)
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    return {w for w in s.split() if w not in STOP and not w.isdigit() and len(w) > 1}


def sem_datas(s):
    s = norm(s)
    s = re.sub(r"\(?\s*\d{1,2}\s*A\s*\d{1,2}/\d{1,2}(/\d{2,4})?\s*\)?", " ", s)
    s = re.sub(r"\d{1,2}/\d{1,2}(/\d{2,4})?", " ", s)
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def tem_data(s):
    return bool(re.search(r"\d{1,2}/\d{1,2}/\d{2,4}", str(s)))


def tem_ref_tempo(s):
    """Descrição com data ou mês de referência (ex.: 15/10/26, 10/2026, 09 e 10/26)."""
    return bool(re.search(r"\d{1,2}/\d{2,4}", str(s)))


def chave_cmp(desc):
    n = re.sub(r"[^A-Z0-9/ ]", " ", norm(desc))
    n = re.sub(r"\s+", " ", n).strip()
    return n if tem_ref_tempo(desc) else sem_datas(desc)


# ------------------------------------------------------------------ chave do acerto
def chave_origem(texto):
    """De uma observação/arquivo, devolve (caixa, mes1, mes2, ano, item) — item pode ser None."""
    t = norm(texto)
    m = re.search(r"(COM|SEM)_NOTA.*?(\d{2})_E_(\d{2})_(?:DE_)?(20\d\d)", t)
    if not m:
        return None
    it = re.search(r"ITEM (\d+)", t)
    caixa = "OFICIAL" if m.group(1) == "COM" else "ESPECIAL"
    return (caixa, int(m.group(2)), int(m.group(3)), int(m.group(4)), int(it.group(1)) if it else None)


def chave_acerto(ac):
    (a1, m1), (a2, m2) = ac["periodo"]
    return (ac["caixa"], m1, m2, a2)


# ------------------------------------------------------------------ datas
def fim_mes(a, m):
    return dt.datetime(a, m, calendar.monthrange(a, m)[1])


def data_item(desc, ac):
    """Data do item: a data escrita na descrição, se cair no período (±1 mês); senão dia 15 do mês de competência."""
    (a1, m1), (a2, m2) = ac["periodo"]
    ini = dt.datetime(a1, m1, 1)
    fim = fim_mes(a2, m2)
    for d, m, a in re.findall(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", desc):
        try:
            a = int(a)
            a = a + 2000 if a < 100 else a
            x = dt.datetime(a, int(m), int(d))
        except ValueError:
            continue
        if ini <= x <= fim:
            return x
    ac_a, ac_m = ac["competencia"]
    return dt.datetime(ac_a, ac_m, 15)


def quinzena(desc, ac):
    """(data, rótulo) de uma linha de folha a partir de 'DE 01 a 15/10/2026' / '(16 a 31/10/26)'."""
    m = re.search(r"(\d{1,2})\s*A\s*(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", norm(desc))
    if m:
        d1, d2, mes = int(m.group(1)), int(m.group(2)), int(m.group(3))
        ano = m.group(4)
        ano = (int(ano) + 2000 if int(ano) < 100 else int(ano)) if ano else ac["competencia"][0]
        d2 = min(d2, calendar.monthrange(ano, mes)[1])
        rot = "1ª Quinzena (01-15)" if d1 <= 1 or d2 <= 15 else "2ª Quinzena (16-fim)"
        return dt.datetime(ano, mes, d2), rot
    return data_item(desc, ac), "Mensal"


# ------------------------------------------------------------------ classificação
RE_FOLHA_NOME = re.compile(r"(?:M[AÃÂ]O DE OBRA|QUINZENA)\s+(?:DO |DA )?(SERVENTE|PEDREIRO|CARPINTEIRO|ARMADOR|ELETRICISTA|ENCANADOR|PINTOR|MESTRE)\s+([A-Z][A-Z ]+?)(?:\s*\(|\s+13|\s+ENCOSTADO|\s*$)")

REGRAS = [  # (regex na descrição normalizada, categoria, etapa)
    (r"INSS|FGTS", "Encargos Trabalhistas (INSS, FGTS)", "15 Administração da Obra"),
    (r"ENTULHO|CACAMBA", "Retiradas e Entulho (caçambas)", "02 Serviços Preliminares e Canteiro"),
    (r"CAFE|ALMOCO|CESTA.? BASICA|LANCHE|AGUA MINERAL", "Diárias e Alimentação", "15 Administração da Obra"),
    (r"ENERGISA|CAGEPA|INTERNET|TELEFONE", "Concessionárias (água, luz, internet)", "15 Administração da Obra"),
    (r"ESCRITORIO|CONTADOR|TARIFA|ENDERECO DIGITAL|CESTA DE RELACIONAMENTO|INTEGRALIZACAO|CAPITAL", "Escritório e Administrativo", "15 Administração da Obra"),
    (r"PROJETO|RESPONSABILIDADE TECNICA|\bART\b|\bRRT\b|PLOTAGEM|NBR|COPIAS? DAS PLANTAS", "Projetos e Consultorias", "01 Projetos e Legalização"),
    (r"CERTIDAO|CARTORIO|FIRMA|PREFEITURA|\bISS\b|IPTU|ALVARA|TAXA", "Taxas, Licenças, IPTU e Cartório", "01 Projetos e Legalização"),
    (r"ALUGUEL|LOCACAO|BETONEIRA|VIBRADOR|MAKITA|MARTELET|ANDAIME|GUINCHO|SERRA CIRCULAR", "Equipamentos, Ferramentas e Locações", "02 Serviços Preliminares e Canteiro"),
    (r"FRETE|TRANSPORTE DA|CARRETO", "Fretes e Transporte", "02 Serviços Preliminares e Canteiro"),
    (r"BOTA|LUVA.? DE|OCULOS|EPI|FARDA|FARDAMENTO|EXAME|VALE TRANSPORTE|TRANSPORTE DO SERVENTE|UNIFORME", "EPI, Uniformes e Saúde Ocupacional", "15 Administração da Obra"),
    (r"COMISSAO|CORRETAGEM|CORRETOR", "Comissões e Corretagem", "16 Comercial e Vendas"),
    (r"ADIANTAMENTO|EMPREITA|ASSENTAMENTO|APLICACAO|PINTOR|PARCELA DO|MAO DE OBRA", "Empreitas e Serviços Terceirizados", None),
    (r"CABO|DISJUNTOR|TOMADA|ELETRODUTO|ELETRIC|QUADRO|CAIXA DE MEDICAO|CX 4X2|INTERRUPTOR", "Material Hidráulico e Elétrico", "08 Instalações Elétricas"),
    (r"TUBO|JOELHO|LUVA|REGISTRO|TORNEIRA|SIFAO|ENGATE|VALVULA|HIDRO|AGUA FRIA|ESGOTO|CISTERNA|CAIXA D.AGUA|CONEXO", "Material Hidráulico e Elétrico", "07 Instalações Hidrossanitárias"),
    (r"CIMENTO|AREIA|BRITA|PEDRA|TIJOLO|BLOCO|ARGAMASSA|CAL\b", "Materiais e Insumos", "05 Alvenaria e Vedações"),
    (r"FERRO|VERGALHAO|VARAO|ARAME|TRELICA|LAJE|GRAUTE?H?|TABUA|MADEIRITE|ESTRIBO|CONCRETO", "Materiais e Insumos", "04 Estrutura"),
    (r"MANTA|IMPERMEABILIZ|VEDALIT|VIAPLUS", "Materiais e Insumos", "06 Cobertura e Impermeabilização"),
    (r"COLA AC|REJUNTE|CERAMICA|PORCELANATO|PISO|GRANITO|SOLEIRA|GESSO|MASSA CORRIDA|INTERTRAVADO", "Materiais e Insumos", "09 Revestimentos e Pisos"),
    (r"PORTA|PORTAO|JANELA|FECHADURA|ALIZAR|ESQUADRIA|VIDRO|CORRIMAO|CANTONEIRA", "Materiais e Insumos", "10 Esquadrias e Vidros"),
    (r"TINTA|SELADOR|PINTURA|LIXA", "Materiais e Insumos", "11 Pintura"),
    (r"VASO|BACIA|LOUCA|METAL|ACABAMENTO", "Materiais e Insumos", "12 Louças, Metais e Acabamentos"),
]


PRIORIDADE = [  # palavras que decidem sozinhas (antes de procurar lançamentos parecidos)
    (r"APLICACAO DE MANTA|MAO DE OBRA .*IMPERMEAB", "Empreitas e Serviços Terceirizados", "06 Cobertura e Impermeabilização"),
    (r"MANTA ASFALT|PAGO MANTA|IMPERMEABILIZ|VEDALIT|VIAPLUS", "Materiais e Insumos", "06 Cobertura e Impermeabilização"),
    (r"PARCELA DO PINTOR|\bPINTOR\b", "Empreitas e Serviços Terceirizados", "11 Pintura"),
    (r"COPIAS? DE CHAVES?|SACOS? DE LIXO|VASSOURA|RODO|PANO DE CHAO", "Outros Gastos", "14 Limpeza e Entrega"),
    (r"^INSS|^FGTS|\bINSS\b|\bFGTS\b", "Encargos Trabalhistas (INSS, FGTS)", "15 Administração da Obra"),
]

RECORRENTES = r"CAFE|ALUGUEL|ESCRITORIO|INTERNET|ENERGISA|CAGEPA|CONTADOR|INSS|FGTS|TARIFA|CESTA DE RELAC|INTEGRALIZACAO|ENDERECO DIGITAL|MARTELET|SERRA CIRCULAR|MAKITA|RESPONSABILIDADE|ENTULHO|FOLHA|MAO DE OBRA"


class Classificador:
    def __init__(self, snaps):
        self.base = []   # (tokens, categoria, etapa)
        for s in snaps:
            for r in io.linhas(s, "DESPESAS", COL_D):
                if r.get("G") and r.get("D") and "PDF FALTANTE" not in str(r.get("P", "")):
                    self.base.append((tokens(r["G"]), r["D"], r.get("E")))

    def __call__(self, desc):
        n = norm(desc)
        for rx, cat, et in PRIORIDADE:
            if re.search(rx, n):
                return cat, et
        tk = tokens(desc)
        melhor, sc = None, 0.0
        for t2, cat, et in self.base:
            if not tk or not t2:
                continue
            j = len(tk & t2) / len(tk | t2)
            if j > sc:
                melhor, sc = (cat, et), j
        if melhor and sc >= 0.5:
            return melhor
        n = norm(desc)
        for rx, cat, et in REGRAS:
            if re.search(rx, n):
                return cat, (et or (melhor[1] if melhor else "02 Serviços Preliminares e Canteiro"))
        if melhor and sc >= 0.25:
            return melhor
        return "Outros Gastos", "02 Serviços Preliminares e Canteiro"


# ------------------------------------------------------------------ sócios
def mapear_socio(nome, socios):
    n = norm(nome)
    for s in socios:
        if norm(s) == n:
            return s
    # "MAURUS" sozinho = MAURUS PAI (quando há MAURUS PAI e MAURUS FILHO)
    cands = [s for s in socios if norm(s).split()[0] == n.split()[0]]
    if len(cands) == 1:
        return cands[0]
    pai = [s for s in cands if "PAI" in norm(s)]
    if pai and len(n.split()) == 1:
        return pai[0]
    return nome


def socios_de(snap):
    c = snap["cells"].get("CONFIG", {})
    out = []
    for r in range(29, 35):
        v = c.get("B%d" % r)
        if v:
            out.append(v)
    return out


def equipe_de(snap):
    c = snap["cells"].get("CONFIG", {})
    return {norm(c["M%d" % r]): (r, c["M%d" % r]) for r in range(6, 46) if c.get("M%d" % r)}


def add_equipe(snap, nome, funcao):
    c = snap["cells"].setdefault("CONFIG", {})
    for r in range(6, 46):
        if not c.get("M%d" % r):
            c["M%d" % r] = nome
            c["N%d" % r] = funcao
            return


# ------------------------------------------------------------------ importação
def itens_existentes(snap):
    """{(caixa,m1,m2,ano): {item: linha}} e lista de linhas 'PDF FALTANTE'."""
    ex, faltante = {}, []
    for aba, cols, cobs in (("DESPESAS", COL_D, "P"), ("FOLHA PAG", COL_F, "N")):
        for r in io.linhas(snap, aba, cols):
            obs = str(r.get(cobs, ""))
            if "PDF FALTANTE" in obs:
                faltante.append((aba, r))
                continue
            k = chave_origem(obs)
            if k and k[4] is not None:
                ex.setdefault(k[:4], {})[k[4]] = (aba, r)
    for r in io.linhas(snap, "APORTES", COL_A):
        k = chave_origem(str(r.get("E", "")))
        if k:
            ex.setdefault(k[:4], {}).setdefault("aportes", []).append(r)
    return ex, faltante


def _faltante_do_periodo(faltante, ac):
    (a1, m1), (a2, m2) = ac["periodo"]
    rot = "COM NOTA" if ac["caixa"] == "OFICIAL" else "SEM NOTA"
    out = []
    for aba, r in faltante:
        g = norm(r.get("G", ""))
        if rot in g and ("%02d E %02d" % (m1, m2) in g or "%02d/%s" % (m1, str(a1)[2:]) in g or
                         ("%02d" % m1 in g and "%02d" % m2 in g)):
            out.append((aba, r))
    return out


def importar(snap, acertos, outras=None):
    """Acrescenta os acertos ao snapshot. Devolve o relatório (lista de dicts por acerto)."""
    outras = outras or {}
    classif = Classificador([snap] + list(outras.values()))
    socios = socios_de(snap)
    rel = []
    for ac in sorted(acertos, key=lambda a: (a["periodo"][1], a["caixa"])):
        ex, faltante = itens_existentes(snap)
        k = chave_acerto(ac)
        ja = ex.get(k, {})
        r_ac = {"arquivo": ac["arquivo"], "emp": ac["emp"], "caixa": ac["caixa"], "periodo": ac["periodo"],
                "conferencia": ac["conferencia"], "avisos": list(ac["avisos"]), "novos": 0, "ja": 0,
                "folha": 0, "aportes": 0, "alertas": [], "removidos": []}
        rel.append(r_ac)
        com_valor = [i for i in ac["itens"] if i["valor"]]
        faltam = [i for i in com_valor if i["n"] not in ja]
        r_ac["ja"] = len(com_valor) - len(faltam)
        if not faltam and (not ac["aportes"] or ja.get("aportes")):
            continue
        # remove o agregado "PDF FALTANTE" do período
        for aba, r in _faltante_do_periodo(faltante, ac):
            cols = COL_D if aba == "DESPESAS" else COL_F
            io.gravar_linha(snap, aba, r["_linha"], {c: None for c in cols})
            r_ac["removidos"].append("%s linha %d: %s (R$ %.2f)" % (aba, r["_linha"], r.get("G", ""), r.get("J") or 0))
        # repetições dentro do acerto
        grupos = {}
        for i in com_valor:
            grupos.setdefault((chave_cmp(i["desc"]), round(i["valor"], 2)), []).append(i["n"])
        rep = {n: g for g in grupos.values() if len(g) > 1 for n in g}
        # itens com data repetidos de outros acertos do mesmo caixa
        anteriores = {}
        prev = [kk for kk in ex if kk[0] == ac["caixa"] and (kk[3], kk[2]) < (k[3], k[2])]
        prev = max(prev, key=lambda x: (x[3], x[2]), default=None)
        for kk, its in ex.items():
            if kk != prev:
                continue
            for n, par in its.items():
                if n == "aportes":
                    continue
                aba, r = par
                d = r.get("G") if aba == "DESPESAS" else str(r.get("N", "")).split("||")[0]
                v = r.get("J") if aba == "DESPESAS" else r.get("I")
                if d and v:
                    anteriores.setdefault((norm(d).strip(), round(float(v), 2)), "%02d-%02d" % (kk[1], kk[2]))
        equipe = equipe_de(snap)
        origem = re.sub(r"[^A-Za-z0-9_.\-]", "_", ac["arquivo"])
        for i in faltam:
            desc, v = i["desc"], round(i["valor"], 2)
            notas = []
            if i["n"] in rep:
                outros = [x for x in rep[i["n"]] if x != i["n"]]
                notas.append("⚠ possível duplicidade: mesmo item e valor também no item %s deste acerto" % ", ".join(map(str, outros)))
            kk = (norm(desc).strip(), v)
            if kk in anteriores:
                if tem_data(desc):
                    notas.append("⚠ igual a um item do acerto %s (mesma descrição, data e valor) — conferir se não foi pago 2×" % anteriores[kk])
                elif not re.search(RECORRENTES, norm(desc)):
                    notas.append("⚠ repete exatamente um item do acerto %s — compra nova ou lançado de novo?" % anteriores[kk])
            src = "%s · item %d" % (origem, i["n"])
            obs = src + ("  ||  " + " | ".join(notas) if notas else "")
            if notas:
                r_ac["alertas"].append("item %d — %s (R$ %.2f): %s" % (i["n"], desc, v, " | ".join(n_[2:] for n_ in notas)))
            n = norm(desc)
            mf = RE_FOLHA_NOME.search(n)
            if mf or n.startswith("FOLHA DE PAGAMENTO") or re.search(r"\bVIGIA\b|DIARISTA", n):
                if mf:
                    funcao = mf.group(1).title()
                    nome_n = mf.group(2).strip()
                    if norm(nome_n) in equipe:
                        colab = equipe[norm(nome_n)][1]
                    else:
                        colab = nome_n.title()
                        add_equipe(snap, colab, funcao)
                        equipe = equipe_de(snap)
                elif n.startswith("FOLHA DE PAGAMENTO"):
                    colab = "Equipe — folha não oficial"
                    if norm(colab) not in equipe:
                        add_equipe(snap, colab, "Equipe (vários)")
                        equipe = equipe_de(snap)
                else:
                    colab = "Diaristas e avulsos"
                    if norm(colab) not in equipe:
                        add_equipe(snap, colab, "Diarista / vigia")
                        equipe = equipe_de(snap)
                if "13" in n and "PARCELA" in n:
                    data, quinz = data_item(desc, ac), "Mensal"
                elif colab == "Diaristas e avulsos":
                    data, quinz = data_item(desc, ac), "Avulso"
                else:
                    data, quinz = quinzena(desc, ac)
                if colab == "Diaristas e avulsos":
                    etapa = "15 Administração da Obra"
                else:
                    etapa = _etapa_colab(snap, colab) or _etapa_colab(snap, None, so_equipe=True) or "04 Estrutura"
                rr = io.proxima_linha(snap, "FOLHA PAG")
                io.gravar_linha(snap, "FOLHA PAG", rr, {"A": data, "C": quinz, "D": colab, "F": etapa, "G": ac["caixa"],
                                                        "H": 1.0, "I": v, "N": desc + "  ||  " + obs})
                r_ac["folha"] += 1
            else:
                cat, etapa = classif(desc)
                rr = io.proxima_linha(snap, "DESPESAS")
                io.gravar_linha(snap, "DESPESAS", rr, {"A": data_item(desc, ac), "C": ac["caixa"], "D": cat, "E": etapa,
                                                       "G": desc, "J": v, "K": "PAGO", "P": obs})
            r_ac["novos"] += 1
        # aportes
        if ac["aportes"] and not ja.get("aportes"):
            ca, cm = ac["competencia"]
            for a in ac["aportes"]:
                if not a["valor"]:
                    continue
                s = mapear_socio(a["socio"], socios)
                rr = io.proxima_linha(snap, "APORTES")
                desc = "Aporte computado em %02d/%d (depósitos em %s) — %s · %s" % (
                    cm, ca, ", ".join(a["datas"]) or "data não informada",
                    "conta oficial" if ac["caixa"] == "OFICIAL" else "caixa especial", origem)
                io.gravar_linha(snap, "APORTES", rr, {"A": dt.datetime(ca, cm, 28), "C": s, "D": "Transferência", "E": desc, "F": a["valor"]})
                r_ac["aportes"] += 1
                if s not in socios:
                    r_ac["alertas"].append("sócio '%s' não está cadastrado em CONFIG" % a["socio"])
        # vendas (RECEBIMENTOS) e comissões (DESPESAS) informadas depois dos totais
        for vd in ac.get("vendas", []):
            data = None
            for d_ in vd["datas"]:
                try:
                    dd, mm, aa = map(int, d_.split("/"))
                    data = dt.datetime(aa + 2000 if aa < 100 else aa, mm, dd)
                except ValueError:
                    pass
            data = data or data_item("", ac)
            if vd["tipo"] == "venda":
                ja_r = any(r.get("C") == vd["unidade"] and abs(float(r.get("F") or 0) - vd["valor"]) < 0.005
                           for r in io.linhas(snap, "RECEBIMENTOS", "A C F".split()))
                if not ja_r:
                    rr = io.proxima_linha(snap, "RECEBIMENTOS")
                    io.gravar_linha(snap, "RECEBIMENTOS", rr, {"A": data, "C": vd["unidade"],
                                    "E": "Sinal / Entrada" if vd.get("sinal") else "Outros", "F": vd["valor"],
                                    "G": "RECEBIDO", "H": "Transferência", "I": vd["desc"] + " · " + origem})
                    r_ac["novos"] += 1
                    r_ac["alertas"].append("venda lançada em RECEBIMENTOS (apto %s, %s) — confira o cadastro da unidade em VENDAS" % (vd["unidade"], "%.2f" % vd["valor"]))
            else:
                ja_c = any(r.get("D") == "Comissões e Corretagem" and abs(float(r.get("J") or 0) - vd["valor"]) < 0.005
                           for r in io.linhas(snap, "DESPESAS", COL_D))
                if not ja_c:
                    rr = io.proxima_linha(snap, "DESPESAS")
                    io.gravar_linha(snap, "DESPESAS", rr, {"A": data, "C": ac["caixa"], "D": "Comissões e Corretagem",
                                    "E": "16 Comercial e Vendas", "G": vd["desc"], "J": vd["valor"], "K": "PAGO",
                                    "P": origem + " · após o total"})
                    r_ac["novos"] += 1
        # conferência do que ficou na planilha para este acerto
        r_ac["na_planilha"] = round(_total_na_planilha(snap, k), 2)
    return rel


def _etapa_colab(snap, colab, so_equipe=False):
    ult = None
    for r in io.linhas(snap, "FOLHA PAG", COL_F):
        if so_equipe and r.get("D") == "Diaristas e avulsos":
            continue
        if (colab is None or r.get("D") == colab) and r.get("F"):
            ult = r["F"]
    return ult


def _mes_comp(r, aba):
    """Mês de competência de uma linha: pelo acerto de origem (2º mês do período); senão pela data."""
    k = chave_origem(str(r.get("P" if aba == "DESPESAS" else "N", "")))
    if k:
        return (k[3], k[2])
    d = r.get("A")
    return (d.year, d.month) if d else None


def marcar_cruzados(snaps):
    """Marca, nas duas obras, itens com mesma descrição e valor no mesmo mês de competência."""
    idx = {}
    for emp, s in snaps.items():
        for aba, cols, cd, cv in (("DESPESAS", COL_D, "G", "J"), ("FOLHA PAG", COL_F, "N", "I")):
            for r in io.linhas(s, aba, cols):
                d = str(r.get(cd, "")).split("||")[0]
                v = r.get(cv)
                mc = _mes_comp(r, aba)
                if not d or not v or not mc or len(sem_datas(d)) < 6:
                    continue
                idx.setdefault((mc, chave_cmp(d), round(float(v), 2)), []).append((emp, s, aba, r))
    n = 0
    for (mc, _, _), lst in idx.items():
        emps = {e for e, *_ in lst}
        if len(emps) < 2:
            continue
        for emp, s, aba, r in lst:
            outra = ", ".join(sorted(e for e in emps if e != emp))
            col = "P" if aba == "DESPESAS" else "N"
            obs = str(r.get(col, ""))
            if "rateio entre obras" in obs or "PDF FALTANTE" in obs:
                continue
            nota = "⚠ item igual no %s (mesmo mês e valor) — rateio entre obras ou lançado nas duas?" % outra
            io.gravar_linha(s, aba, r["_linha"], {col: obs + ("  ||  " if "||" not in obs or aba == "FOLHA PAG" else " | ") + nota})
            n += 1
    return n


def _total_na_planilha(snap, k):
    t = 0.0
    for aba, cols, cobs, cv in (("DESPESAS", COL_D, "P", "J"), ("FOLHA PAG", COL_F, "N", "I")):
        for r in io.linhas(snap, aba, cols):
            kk = chave_origem(str(r.get(cobs, "")))
            if kk and kk[:4] == k and r.get(cv):
                t += float(r[cv]) * (float(r.get("H") or 1) if aba == "FOLHA PAG" else 1)
    return t
