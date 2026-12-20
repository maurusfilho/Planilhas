# -*- coding: utf-8 -*-
"""Extrai os dados digitados de uma planilha HLM (.xlsm/.xlsx) e regenera a planilha
pelo modelo (scripts/gerar_planilha.py), preservando fórmulas, gráficos e macro.

Só os VALORES digitados (células sem fórmula) são copiados; tudo o que é fórmula vem
do modelo. Assim a planilha pode ser reconstruída a qualquer momento com dados novos.

Formato do "snapshot" (JSON):
  {"cells": {"ABA": {"B5": valor, ...}}}
  datas são gravadas como {"d": "AAAA-MM-DD"}.
"""
import datetime as dt
import json
import os
import re
import sys

import openpyxl
from openpyxl.utils import column_index_from_string, coordinate_to_tuple, get_column_letter

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(AQUI))
import gerar_planilha as gp  # noqa: E402

# abas cujas células digitadas são copiadas (a partir da linha indicada)
ABAS_DADOS = {
    "CONFIG": 5,
    "DESPESAS": 6,
    "FOLHA PAG": 4,
    "APORTES": 6,
    "VENDAS": 4,
    "RECEBIMENTOS": 6,
    "ORÇAMENTO": 6,
    "FLUXO DE CAIXA": 6,
    "ACERTO MENSAL": 5,
}
# colunas de cada aba onde ficam os dados digitados (evita copiar rótulos/fórmulas)
COLS_DADOS = {
    "DESPESAS": "A C D E F G H I J K L P",
    "FOLHA PAG": "A C D F G H I K L N",
    "APORTES": "A C D E F",
    "RECEBIMENTOS": "A C E F G H I",
}


def _enc(v):
    if isinstance(v, dt.datetime):
        return {"d": v.date().isoformat()}
    if isinstance(v, dt.date):
        return {"d": v.isoformat()}
    return v


def _dec(v):
    if isinstance(v, dict) and "d" in v:
        return dt.datetime.fromisoformat(v["d"])
    return v


def _eh_formula(v):
    return (isinstance(v, str) and v.startswith("=")) or type(v).__name__ in ("ArrayFormula", "DataTableFormula")


def extrair(caminho):
    """Lê a planilha e devolve o snapshot com os valores digitados."""
    wb = openpyxl.load_workbook(caminho, data_only=False, keep_vba=False)
    snap = {"cells": {}}
    for aba, r0 in ABAS_DADOS.items():
        if aba not in wb.sheetnames:
            continue
        ws = wb[aba]
        cols = COLS_DADOS.get(aba)
        cols = [column_index_from_string(c) for c in cols.split()] if cols else None
        out = {}
        for row in ws.iter_rows(min_row=r0):
            for c in row:
                if c.value is None or _eh_formula(c.value):
                    continue
                if cols and c.column not in cols:
                    continue
                if aba in COLS_DADOS and c.row < 6:   # notas de cabeçalho das abas de lançamento
                    if not (aba == "FOLHA PAG" and c.row == 4):
                        continue
                out[c.coordinate] = _enc(c.value)
        snap["cells"][aba] = out
    snap["guia"] = _extrair_guia(wb)
    return snap


GUIA_MARCA = "DADOS QUE FALTAM"   # seções acrescentadas ao GUIA (além do texto fixo do modelo)


def _extrair_guia(wb):
    """Seções extras do GUIA (notas próprias do empreendimento), depois do texto fixo do modelo."""
    if "GUIA" not in wb.sheetnames:
        return []
    ws = wb["GUIA"]
    secs, atual, ativo = [], None, False
    for r in range(4, ws.max_row + 1):
        k, v = ws.cell(r, 2).value, ws.cell(r, 3).value
        if k and v is None and (GUIA_MARCA in str(k) or ativo):
            ativo = True
            atual = [str(k), []]
            secs.append(atual)
        elif ativo and k and atual is not None:
            atual[1].append([str(k), "" if v is None else str(v)])
    return secs


def _celulas_modelo(ws):
    """Mapa (linha, coluna) -> célula já escrita pelo modelo (xlsxwriter)."""
    return ws.table


def gerar(snap, saida, macro=None):
    """Regenera a planilha a partir do modelo + snapshot."""
    if macro is None:
        macro = saida.lower().endswith(".xlsm")

    def preencher(ws, wb, fm):
        for aba, cells in snap["cells"].items():
            w = ws.get(aba)
            if w is None:
                continue
            tab = _celulas_modelo(w)
            for coord, v in cells.items():
                r, c = coordinate_to_tuple(coord)
                r -= 1
                c -= 1
                antiga = tab.get(r, {}).get(c)
                fmt = getattr(antiga, "format", None)
                tipo = type(antiga).__name__ if antiga is not None else ""
                if "Formula" in tipo and aba not in ("ACERTO MENSAL",):
                    continue   # o modelo tem fórmula aqui: a fórmula prevalece
                v = _dec(v)
                if isinstance(v, dt.datetime):
                    w.write_datetime(r, c, v, fmt)
                elif isinstance(v, bool):
                    w.write_boolean(r, c, v, fmt)
                elif isinstance(v, (int, float)):
                    w.write_number(r, c, v, fmt)
                else:
                    w.write_string(r, c, str(v), fmt)

        gu, r, f_sec, f_gk, f_gv = ws["_guia"]
        for sec, itens in snap.get("guia", []):
            gu.merge_range(r, 1, r, 2, sec, f_sec)
            r += 1
            for k, v in itens:
                gu.write(r, 1, k, f_gk)
                gu.write(r, 2, v, f_gv)
                gu.set_row(r, 15 * max(1, (len(v) // 95) + 1))
                r += 1
            r += 1

    gp.build(saida, macro=macro, dados=preencher)
    return saida


def salvar_json(snap, caminho):
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(snap, f, ensure_ascii=False, indent=0)


def ler_json(caminho):
    with open(caminho, encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------- utilidades de linhas
def linhas(snap, aba, cols, r0=6):
    """Lista de dicionários {col: valor} por linha (só linhas com algum valor)."""
    cells = snap["cells"].get(aba, {})
    por_linha = {}
    for coord, v in cells.items():
        m = re.match(r"([A-Z]+)(\d+)$", coord)
        col, r = m.group(1), int(m.group(2))
        if r < r0 or col not in cols:
            continue
        por_linha.setdefault(r, {})[col] = _dec(v)
    return [dict(_linha=r, **por_linha[r]) for r in sorted(por_linha)]


def proxima_linha(snap, aba, col_chave="A", r0=6):
    cells = snap["cells"].get(aba, {})
    usadas = [int(re.match(r"[A-Z]+(\d+)$", k).group(1)) for k in cells]
    usadas = [r for r in usadas if r >= r0]
    return (max(usadas) + 1) if usadas else r0


def gravar_linha(snap, aba, r, valores):
    cells = snap["cells"].setdefault(aba, {})
    for col, v in valores.items():
        if v is None or v == "":
            cells.pop("%s%d" % (col, r), None)
        else:
            cells["%s%d" % (col, r)] = _enc(v)


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Extrai os dados de uma planilha HLM e regenera pelo modelo.")
    ap.add_argument("entrada")
    ap.add_argument("saida")
    a = ap.parse_args()
    s = extrair(a.entrada)
    gerar(s, a.saida)
    print("ok", a.saida, {k: len(v) for k, v in s["cells"].items()})
