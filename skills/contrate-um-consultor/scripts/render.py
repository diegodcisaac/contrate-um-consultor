#!/usr/bin/env python3
"""Renderizador do contrate-um-consultor.

Lê um arquivo storyline.json (spec própria, documentada em
references/spec.md) e gera dois arquivos:

  <nome>.pptx          deck editável (barras, colunas, linhas e cascata são
                       gráficos nativos; as outras composições são formas)
  <nome>-fontes.xlsx   caderno de fontes, uma aba por slide de conteúdo,
                       com fórmulas vivas para os números calculados

Uso:
  python render.py storyline.json [--saida pasta] [--tema azul_noturno]

O desenho mora em visual.py. Código original, escrito para esta skill.
Requer python-pptx e openpyxl.
"""
import argparse
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from visual import BASE, M, TEMAS, TOPO, UTIL, Visual

# Tipo de slide -> composição que o desenha dentro da área do corpo.
CORPO = {
    "ranking": "ranking", "grafico_barras": "colunas", "colunas": "colunas",
    "cascata": "cascata", "grafico_linha": "linhas", "linha": "linhas",
    "inclinacao": "inclinacao", "unidades": "unidades",
    "base": "base",
    "cem": "cem", "pontos": "pontos", "halteres": "halteres",
    "composicao": "composicao", "intervalo": "intervalo",
    "equacao": "equacao", "placar": "placar", "frentes": "frentes",
    "opcoes": "opcoes", "gatilhos": "gatilhos", "tabela": "tabela",
    "bullets": "argumento",
}
# Tipos que tomam o slide inteiro e desenham a própria leitura.
INTEIROS = {"numero_grande": "numero", "contraste": "contraste"}
DIVISOR_A_PARTIR_DE = 14


def usa_divisor(spec):
    pedido = spec["meta"].get("divisores")
    if pedido is not None:
        return bool(pedido)
    return len(spec["slides"]) >= DIVISOR_A_PARTIR_DE


def paginar(spec):
    """Página de cada slide de conteúdo: capa = 1, sumário = 2."""
    pagina, atual, mapa = 2, None, {}
    secoes = {s["id"] for s in spec.get("secoes", [])}
    for sl in spec["slides"]:
        sec = sl.get("secao")
        if usa_divisor(spec) and sec in secoes and sec != atual:
            pagina += 1
            atual = sec
        pagina += 1
        mapa[sl["id"]] = pagina
    return mapa


class Deck(Visual):
    def __init__(self, spec, tema):
        super().__init__(spec, tema)
        self.fontes = {f["id"]: f for f in spec.get("fontes", [])}
        self.numeros = spec.get("numeros", [])

    def conteudo(self, sl):
        self.onde = f"slide {sl['id']}"
        tipo = sl["tipo"]
        if tipo == "declaracao":
            s = self.novo(sl.get("tom", "escuro"))
            self.declaracao(s, sl)
            self.rodape(s, sl)
            return
        s = self.novo(sl.get("tom", "claro"))
        self.moldura(s, sl)
        if tipo in INTEIROS:
            getattr(self, INTEIROS[tipo])(s, sl)
            self.rodape(s, sl)
            return
        area, nota = self.area(sl)
        if tipo == "equacao":
            area = (M, TOPO, UTIL, BASE - TOPO)
            fim = self.equacao(s, sl, area)
            self.leitura(s, sl, x=M, y=fim + .34, w=UTIL,
                         h=BASE - fim - .34, colunas=3)
        else:
            getattr(self, CORPO[tipo])(s, sl, area)
            if nota is not None:
                self.leitura(s, sl, **nota)
        self.rodape(s, sl)

    def montar(self):
        paginas = paginar(self.spec)
        por_secao = {}
        for sl in self.spec["slides"]:
            por_secao.setdefault(sl.get("secao"), []).append(
                paginas[sl["id"]])
        secoes = {s["id"]: (i + 1, s["titulo"])
                  for i, s in enumerate(self.spec.get("secoes", []))}
        self.capa()
        self.sumario(por_secao)
        atual = None
        for sl in self.spec["slides"]:
            sec = sl.get("secao")
            if usa_divisor(self.spec) and sec in secoes and sec != atual:
                numero, titulo = secoes[sec]
                self.divisor(numero, titulo, [
                    (paginas[x["id"]], x["titulo_acao"])
                    for x in self.spec["slides"] if x.get("secao") == sec])
                atual = sec
            self.conteudo(sl)
        if self.spec["meta"].get("modo") != "slide_unico":
            self.lacunas()
        self.proximos_passos()
        self.apendice_fontes()
        return self.prs


# ---------------------------------------------------------------- planilha
def montar_planilha(spec):
    wb = Workbook()
    fontes = {f["id"]: f for f in spec.get("fontes", [])}
    numeros = spec.get("numeros", [])
    slides = spec["slides"]
    pagina_de = paginar(spec)

    cab_fill = PatternFill("solid", fgColor="12263A")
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
                       f.get("nome", ""), f.get("periodo", ""),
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
    ap.add_argument("--tema", default=None, choices=list(TEMAS))
    args = ap.parse_args()

    caminho = Path(args.spec)
    spec = json.loads(caminho.read_text(encoding="utf-8"))
    tema = args.tema or spec["meta"].get("tema", "azul_noturno")
    if tema not in TEMAS:
        print(f"tema desconhecido: {tema}", file=sys.stderr)
        return 2
    saida = Path(args.saida) if args.saida else caminho.parent
    saida.mkdir(parents=True, exist_ok=True)
    nome = caminho.stem

    montador = Deck(spec, tema)
    deck = montador.montar()
    deck.core_properties.author = spec["meta"].get("autor", "")
    deck.core_properties.last_modified_by = spec["meta"].get("autor", "")
    deck.core_properties.title = spec["meta"].get("titulo", "")
    pptx_path = saida / f"{nome}.pptx"
    deck.save(pptx_path)
    xlsx_path = saida / f"{nome}-fontes.xlsx"
    planilha = montar_planilha(spec)
    planilha.properties.creator = spec["meta"].get("autor", "")
    planilha.save(xlsx_path)
    for a in montador.avisos:
        print(f"AVISO  {a}")
    print(f"ok: {pptx_path} ({montador.pagina} slides) · {xlsx_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
