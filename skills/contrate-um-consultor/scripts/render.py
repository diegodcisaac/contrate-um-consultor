#!/usr/bin/env python3
"""Renderizador do contrate-um-consultor.

Lê um arquivo storyline.json (spec própria, documentada em
references/spec.md) e gera dois arquivos:

  <nome>.pptx          deck editável (gráficos nativos do PowerPoint);
                       o desenho está em visual.py
  <nome>-fontes.xlsx   caderno de fontes, uma aba por slide de conteúdo,
                       com fórmulas vivas para os números calculados

Uso:
  python render.py storyline.json [--saida pasta] [--tema claro]
                    [--letra inter|arial]

Código original, escrito para esta skill. Requer python-pptx e openpyxl.
"""
import argparse
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from visual import APELIDOS, TEMA_PADRAO, TEMAS, Deck, nome_fonte


# ---------------------------------------------------------------- planilha
def montar_planilha(spec, pagina_de):
    wb = Workbook()
    fontes = {f["id"]: f for f in spec.get("fontes", [])}
    numeros = spec.get("numeros", [])
    slides = spec["slides"]
    cab_fill = PatternFill("solid", fgColor="1A1D1F")
    cab_font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
    base_font = Font(name="Calibri", size=10)

    def cabecalho(ws, titulos, larguras):
        for j, (t, w) in enumerate(zip(titulos, larguras), 1):
            c = ws.cell(row=1, column=j, value=t)
            c.fill, c.font = cab_fill, cab_font
            c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"

    # índice
    ws = wb.active
    ws.title = "Índice"
    cabecalho(ws, ["Página", "Slide", "Título de ação",
                   "Números com fonte", "Total de números"],
              [10, 26, 90, 20, 18])
    linha = 2
    for sl in slides:
        do_slide = [n for n in numeros if n.get("slide") == sl["id"]]
        com_fonte = sum(1 for n in do_slide
                        if n.get("fonte_id") or n.get("formula"))
        for j, v in enumerate([pagina_de[sl["id"]], sl["id"],
                               sl["titulo_acao"], com_fonte,
                               len(do_slide)], 1):
            c = ws.cell(row=linha, column=j, value=v)
            c.font = base_font
            c.alignment = Alignment(vertical="center", wrap_text=(j == 3))
        ws.row_dimensions[linha].height = 28
        linha += 1

    # uma aba por slide; primeiro mapeia células para as fórmulas vivas
    celula_de = {}
    abas = {}
    for sl in slides:
        nome_aba = f"p{pagina_de[sl['id']]}"
        ws = wb.create_sheet(nome_aba)
        abas[sl["id"]] = ws
        cabecalho(ws, ["ID", "Rótulo", "Valor", "Unidade", "Fonte",
                       "Período", "URL", "Trecho", "Acesso", "Tipo"],
                  [14, 42, 16, 14, 30, 14, 44, 60, 14, 16])
        ws.cell(row=2, column=1, value=sl["titulo_acao"]).font = Font(
            name="Calibri", size=10, italic=True, color="5A6B7B")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=10)
        linha = 3
        for n in [x for x in numeros if x.get("slide") == sl["id"]]:
            celula_de[n["id"]] = f"'{nome_aba}'!C{linha}"
            linha += 1

    for sl in slides:
        ws = abas[sl["id"]]
        linha = 3
        for n in [x for x in numeros if x.get("slide") == sl["id"]]:
            f = fontes.get(n.get("fonte_id") or "", {})
            tipo = ("calculado" if n.get("formula")
                    else "faltante (?)" if n.get("faltante")
                    else "ilustrativo" if n.get("ilustrativo")
                    else "estimativa" if n.get("estimativa") else "fonte")
            valores = [n["id"], n["rotulo"], None, n.get("unidade", ""),
                       nome_fonte(f) if f else "",
                       n.get("periodo") or f.get("periodo", ""),
                       f.get("url", ""), f.get("trecho", ""),
                       f.get("acesso", ""), tipo]
            for j, v in enumerate(valores, 1):
                c = ws.cell(row=linha, column=j, value=v)
                c.font = base_font
                c.alignment = Alignment(vertical="center",
                                        wrap_text=(j in (2, 7, 8)))
            cel = ws.cell(row=linha, column=3)
            if n.get("formula") and n.get("entradas"):
                expr = n["formula"]
                for entrada in n["entradas"]:
                    expr = expr.replace("{" + entrada + "}",
                                        celula_de.get(entrada, "0"))
                cel.value = "=" + expr
            else:
                cel.value = n.get("valor")
            cel.number_format = '#,##0.00'
            ws.row_dimensions[linha].height = 30
            linha += 1

    # cálculos
    ws = wb.create_sheet("Cálculos")
    cabecalho(ws, ["ID", "Rótulo", "Resultado (fórmula viva)",
                   "Fórmula", "Premissas"],
              [14, 46, 26, 52, 70])
    linha = 2
    for n in numeros:
        if not n.get("formula"):
            continue
        valores = [n["id"], n["rotulo"], f"={celula_de[n['id']]}",
                   n["formula"], "; ".join(n.get("premissas", []))]
        for j, v in enumerate(valores, 1):
            c = ws.cell(row=linha, column=j, value=v)
            c.font = base_font
            c.alignment = Alignment(vertical="center",
                                    wrap_text=(j in (2, 4, 5)))
        ws.cell(row=linha, column=3).number_format = '#,##0.00'
        ws.row_dimensions[linha].height = 32
        linha += 1
    return wb


def main():
    ap = argparse.ArgumentParser(description="Renderiza um deck "
                                     "contrate-um-consultor a partir do "
                                     "storyline.json")
    ap.add_argument("spec")
    ap.add_argument("--saida", default=None)
    ap.add_argument("--tema", default=None, choices=[*TEMAS, *APELIDOS])
    ap.add_argument("--letra", default=None, choices=["inter", "arial"])
    args = ap.parse_args()

    caminho = Path(args.spec)
    spec = json.loads(caminho.read_text(encoding="utf-8"))
    tema = args.tema or spec["meta"].get("tema", TEMA_PADRAO)
    if tema not in {*TEMAS, *APELIDOS}:
        print(f"tema desconhecido: {tema}", file=sys.stderr)
        return 2
    saida = Path(args.saida) if args.saida else caminho.parent
    saida.mkdir(parents=True, exist_ok=True)
    nome = caminho.stem

    letra = args.letra or spec["meta"].get("letra", "inter")
    visual = Deck(spec, tema, letra, caminho.parent)
    deck = visual.montar()
    pptx_path = saida / f"{nome}.pptx"
    deck.save(pptx_path)
    xlsx_path = saida / f"{nome}-fontes.xlsx"
    montar_planilha(spec, visual.pagina_de).save(xlsx_path)
    print(f"ok: {pptx_path} ({len(deck.slides)} "
          f"slides) · {xlsx_path}")
    for aperto in visual.apertos:
        print(f"NÃO CABE  {aperto}. Divida o slide ou encurte o texto. "
              "Em fonte, use o campo 'curto'",
              file=sys.stderr)
    return 1 if visual.apertos else 0


if __name__ == "__main__":
    sys.exit(main())
