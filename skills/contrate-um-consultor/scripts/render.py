#!/usr/bin/env python3
"""Renderizador do contrate-um-consultor.

Lê um arquivo storyline.json (spec própria, documentada em
references/spec.md) e gera dois arquivos:

  <nome>.pptx          deck editável (gráficos nativos do PowerPoint)
  <nome>-fontes.xlsx   caderno de fontes, uma aba por slide de conteúdo,
                       com fórmulas vivas para os números calculados

Uso:
  python render.py storyline.json [--saida pasta] [--tema azul_noturno]

Código original, escrito para esta skill. Requer python-pptx e openpyxl.
"""
import argparse
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- temas
TEMAS = {
    "azul_noturno": {
        "fundo": "FFFFFF", "tinta": "12263A", "suave": "5A6B7B",
        "destaque": "1F5FA8", "apoio": "B9C9D8", "linha": "D8E1EA",
        "capa_fundo": "12263A", "capa_tinta": "FFFFFF",
        "series": ["1F5FA8", "8FA9C4", "C7D5E4", "E0A458"],
    },
    "grafite": {
        "fundo": "FFFFFF", "tinta": "1C1C1E", "suave": "6B6B70",
        "destaque": "B03A2E", "apoio": "C9C9CE", "linha": "E3E3E6",
        "capa_fundo": "1C1C1E", "capa_tinta": "FFFFFF",
        "series": ["3A3A3E", "9A9AA0", "CFCFD4", "B03A2E"],
    },
    "verde_mata": {
        "fundo": "FFFFFF", "tinta": "17352B", "suave": "5F7268",
        "destaque": "1E7A5A", "apoio": "A9C6B8", "linha": "DCE7E0",
        "capa_fundo": "17352B", "capa_tinta": "FFFFFF",
        "series": ["1E7A5A", "7FAE9B", "C2D8CC", "D9A441"],
    },
}

FONTE = "Calibri"
LARG, ALT = Inches(13.333), Inches(7.5)
MARGEM = Inches(0.65)


def cor(hexstr):
    return RGBColor.from_string(hexstr)


def fmt_num(valor, casas=1):
    """Formata número no padrão brasileiro: 1.234,5"""
    if valor is None:
        return "?"
    s = f"{valor:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


class Deck:
    def __init__(self, spec, tema):
        self.spec = spec
        self.t = TEMAS[tema]
        self.prs = Presentation()
        self.prs.slide_width = LARG
        self.prs.slide_height = ALT
        self.branco = self.prs.slide_layouts[6]
        self.pagina = 0
        self.fontes = {f["id"]: f for f in spec.get("fontes", [])}
        self.numeros = spec.get("numeros", [])

    # ---------------------------------------------------------- primitivas
    def novo_slide(self, fundo=None):
        s = self.prs.slides.add_slide(self.branco)
        fundo = fundo or self.t["fundo"]
        forma = s.shapes.add_shape(1, 0, 0, LARG, ALT)
        forma.fill.solid()
        forma.fill.fore_color.rgb = cor(fundo)
        forma.line.fill.background()
        forma.shadow.inherit = False
        self.pagina += 1
        return s

    def texto(self, slide, x, y, larg, alt, conteudo, tamanho=14,
              negrito=False, cor_hex=None, alinhamento=PP_ALIGN.LEFT,
              ancora=MSO_ANCHOR.TOP, espacamento=1.05):
        caixa = slide.shapes.add_textbox(x, y, larg, alt)
        tf = caixa.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = ancora
        linhas = conteudo if isinstance(conteudo, list) else [conteudo]
        for i, linha in enumerate(linhas):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = alinhamento
            p.line_spacing = espacamento
            if isinstance(linha, dict):
                trechos = linha.get("trechos", [])
                p.space_before = Pt(linha.get("antes", 0))
                p.space_after = Pt(linha.get("depois", 0))
            else:
                trechos = [{"texto": linha}]
            for tr in trechos:
                r = p.add_run()
                r.text = tr.get("texto", "")
                r.font.name = FONTE
                r.font.size = Pt(tr.get("tamanho", tamanho))
                r.font.bold = tr.get("negrito", negrito)
                r.font.italic = tr.get("italico", False)
                r.font.color.rgb = cor(tr.get("cor", cor_hex or self.t["tinta"]))
        return caixa

    def regua(self, slide, x, y, larg, cor_hex=None, espessura=1.0):
        forma = slide.shapes.add_shape(1, x, y, larg, Pt(espessura))
        forma.fill.solid()
        forma.fill.fore_color.rgb = cor(cor_hex or self.t["linha"])
        forma.line.fill.background()
        forma.shadow.inherit = False
        return forma

    def rodape(self, slide, slide_spec=None):
        partes = []
        if slide_spec:
            nomes = []
            for fid in slide_spec.get("fontes", []):
                f = self.fontes.get(fid)
                if f:
                    rotulo = f["nome"]
                    if f.get("periodo"):
                        rotulo += f" ({f['periodo']})"
                    nomes.append(rotulo)
            if nomes:
                partes.append("Fonte: " + "; ".join(nomes) + ".")
            ids = {n["id"] for n in self.numeros
                   if n.get("slide") == slide_spec.get("id")}
            if any(n.get("ilustrativo") for n in self.numeros
                   if n["id"] in ids):
                partes.append("Números ilustrativos — caso fictício.")
            if any(n.get("valor") is None for n in self.numeros
                   if n["id"] in ids):
                partes.append("DADO NECESSÁRIO (?) — ver caderno de fontes.")
        if partes:
            self.texto(slide, MARGEM, ALT - Inches(0.52),
                       LARG - 2 * MARGEM - Inches(0.7), Inches(0.4),
                       " ".join(partes), tamanho=9, cor_hex=self.t["suave"])
        self.texto(slide, LARG - MARGEM - Inches(0.6), ALT - Inches(0.52),
                   Inches(0.6), Inches(0.4), str(self.pagina), tamanho=9,
                   cor_hex=self.t["suave"], alinhamento=PP_ALIGN.RIGHT)

    # ---------------------------------------------------------- slides
    def capa(self):
        m = self.spec["meta"]
        s = self.novo_slide(fundo=self.t["capa_fundo"])
        self.regua(s, MARGEM, Inches(1.55), Inches(1.1),
                   cor_hex=self.t["destaque"], espessura=3)
        self.texto(s, MARGEM, Inches(1.85), LARG - 2 * MARGEM, Inches(2.2),
                   m["titulo"], tamanho=40, negrito=True,
                   cor_hex=self.t["capa_tinta"], espacamento=1.02)
        if m.get("subtitulo"):
            self.texto(s, MARGEM, Inches(4.15), LARG - 2 * MARGEM,
                       Inches(1.0), m["subtitulo"], tamanho=18,
                       cor_hex=self.t["apoio"])
        rodape = " · ".join(x for x in [m.get("cliente"), m.get("data"),
                                        m.get("autor")] if x)
        self.texto(s, MARGEM, ALT - Inches(0.95), LARG - 2 * MARGEM,
                   Inches(0.5), rodape, tamanho=12, cor_hex=self.t["apoio"])

    def sumario(self):
        s = self.novo_slide()
        self.texto(s, MARGEM, Inches(0.45), LARG - 2 * MARGEM, Inches(0.5),
                   "Sumário executivo", tamanho=13, negrito=True,
                   cor_hex=self.t["destaque"])
        self.texto(s, MARGEM, Inches(0.9), LARG - 2 * MARGEM, Inches(1.1),
                   self.spec["pensamento_governante"], tamanho=24,
                   negrito=True, espacamento=1.08)
        self.regua(s, MARGEM, Inches(2.15), LARG - 2 * MARGEM)
        y = 2.45
        for i, item in enumerate(self.spec["sumario_executivo"], 1):
            self.texto(s, MARGEM, Inches(y), Inches(0.55), Inches(0.5),
                       str(i), tamanho=18, negrito=True,
                       cor_hex=self.t["destaque"])
            self.texto(s, MARGEM + Inches(0.6), Inches(y + 0.03),
                       LARG - 2 * MARGEM - Inches(0.6), Inches(0.85),
                       item["texto"], tamanho=15, espacamento=1.12)
            y += 0.98
        self.rodape(s)

    def divisor(self, numero, titulo):
        s = self.novo_slide(fundo=self.t["capa_fundo"])
        self.texto(s, MARGEM, Inches(2.6), Inches(2), Inches(1),
                   f"{numero:02d}", tamanho=44, negrito=True,
                   cor_hex=self.t["destaque"])
        self.texto(s, MARGEM, Inches(3.7), LARG - 2 * MARGEM, Inches(1.4),
                   titulo, tamanho=30, negrito=True,
                   cor_hex=self.t["capa_tinta"], espacamento=1.05)
        self.rodape(s)

    def cabecalho(self, s, slide_spec):
        self.texto(s, MARGEM, Inches(0.42), LARG - 2 * MARGEM, Inches(1.25),
                   slide_spec["titulo_acao"], tamanho=23, negrito=True,
                   espacamento=1.08)
        if slide_spec.get("unidade"):
            self.texto(s, MARGEM, Inches(1.62), LARG - 2 * MARGEM,
                       Inches(0.35), slide_spec["unidade"], tamanho=11,
                       cor_hex=self.t["suave"], )
        self.regua(s, MARGEM, Inches(2.02), LARG - 2 * MARGEM)

    def lateral(self, s, slide_spec, x, larg):
        lat = slide_spec.get("lateral")
        if not lat:
            return
        self.regua(s, x, Inches(2.3), Pt(2.5), cor_hex=self.t["destaque"])
        # régua vertical fina
        forma = s.shapes.add_shape(1, x, Inches(2.3), Pt(2.5), Inches(4.2))
        forma.fill.solid()
        forma.fill.fore_color.rgb = cor(self.t["destaque"])
        forma.line.fill.background()
        forma.shadow.inherit = False
        linhas = []
        if lat.get("titulo"):
            linhas.append({"trechos": [{"texto": lat["titulo"],
                                        "negrito": True, "tamanho": 14}],
                           "depois": 8})
        for b in lat.get("bullets", []):
            linhas.append({"trechos": [{"texto": "—  " + b, "tamanho": 12.5}],
                           "depois": 7})
        self.texto(s, x + Inches(0.28), Inches(2.3), larg - Inches(0.28),
                   Inches(4.3), linhas, espacamento=1.14)

    def grafico(self, s, slide_spec, x, y, larg, alt):
        dados = slide_spec["dados"]
        cd = CategoryChartData()
        cd.categories = dados["categorias"]
        for serie in dados["series"]:
            cd.add_series(serie["nome"],
                          [v if v is not None else 0
                           for v in serie["valores"]])
        tipo = (XL_CHART_TYPE.LINE_MARKERS
                if slide_spec["tipo"] == "grafico_linha"
                else XL_CHART_TYPE.COLUMN_CLUSTERED)
        forma = s.shapes.add_chart(tipo, x, y, larg, alt, cd)
        graf = forma.chart
        graf.has_title = False
        graf.has_legend = len(dados["series"]) > 1
        if graf.has_legend:
            graf.legend.position = XL_LEGEND_POSITION.BOTTOM
            graf.legend.include_in_layout = False
            graf.legend.font.size = Pt(10)
            graf.legend.font.name = FONTE
        eixo_cat = graf.category_axis
        eixo_cat.tick_labels.font.size = Pt(10.5)
        eixo_cat.tick_labels.font.name = FONTE
        eixo_cat.format.line.color.rgb = cor(self.t["linha"])
        eixo_val = graf.value_axis
        eixo_val.has_major_gridlines = True
        eixo_val.major_gridlines.format.line.color.rgb = cor(self.t["linha"])
        eixo_val.tick_labels.font.size = Pt(9.5)
        eixo_val.tick_labels.font.name = FONTE
        eixo_val.tick_labels.number_format = '#.##0'
        if dados.get("maximo"):
            eixo_val.maximum_scale = dados["maximo"]
        casas = dados.get("casas_decimais", 1)
        for i, serie in enumerate(graf.series):
            meta = dados["series"][i]
            cor_serie = (self.t["destaque"] if meta.get("destaque")
                         else self.t["series"][i % len(self.t["series"])])
            if slide_spec["tipo"] == "grafico_linha":
                serie.format.line.color.rgb = cor(cor_serie)
                serie.format.line.width = Pt(2.75 if meta.get("destaque")
                                             else 1.75)
                serie.smooth = False
            else:
                serie.format.fill.solid()
                serie.format.fill.fore_color.rgb = cor(cor_serie)
            serie.has_data_labels = True
            rot = serie.data_labels
            rot.font.size = Pt(10)
            rot.font.name = FONTE
            rot.font.bold = bool(meta.get("destaque"))
            rot.font.color.rgb = cor(self.t["tinta"])
            rot.number_format = '#.##0' + (',' + '0' * casas if casas else '')
            if slide_spec["tipo"] != "grafico_linha":
                rot.position = XL_LABEL_POSITION.OUTSIDE_END
        return forma

    def conteudo(self, slide_spec):
        s = self.novo_slide()
        self.cabecalho(s, slide_spec)
        tem_lateral = bool(slide_spec.get("lateral"))
        larg_corpo = (Inches(8.1) if tem_lateral
                      else LARG - 2 * MARGEM)
        tipo = slide_spec["tipo"]
        if tipo in ("grafico_barras", "grafico_linha"):
            self.grafico(s, slide_spec, MARGEM, Inches(2.3),
                         larg_corpo, Inches(4.35))
        elif tipo == "numero_grande":
            n = slide_spec["numero"]
            self.texto(s, MARGEM, Inches(2.7), larg_corpo, Inches(1.6),
                       n["valor"], tamanho=72, negrito=True,
                       cor_hex=self.t["destaque"])
            self.texto(s, MARGEM, Inches(4.45), larg_corpo, Inches(0.6),
                       n["rotulo"], tamanho=17, negrito=True)
            if n.get("contexto"):
                self.texto(s, MARGEM, Inches(5.1), larg_corpo, Inches(1.1),
                           n["contexto"], tamanho=13.5,
                           cor_hex=self.t["suave"], espacamento=1.2)
        elif tipo == "tabela":
            tab = slide_spec["tabela"]
            linhas = [tab["cabecalhos"]] + tab["linhas"]
            forma = s.shapes.add_table(len(linhas), len(tab["cabecalhos"]),
                                       MARGEM, Inches(2.35), larg_corpo,
                                       Inches(0.42 * len(linhas)))
            tabela = forma.table
            larguras = tab.get("larguras")
            if larguras:
                total = sum(larguras)
                for j, w in enumerate(larguras):
                    tabela.columns[j].width = Emu(
                        int(larg_corpo * w / total))
            for i, linha in enumerate(linhas):
                for j, celula in enumerate(linha):
                    c = tabela.cell(i, j)
                    c.text = str(celula)
                    c.vertical_anchor = MSO_ANCHOR.MIDDLE
                    c.margin_left = Inches(0.12)
                    c.margin_right = Inches(0.08)
                    for p in c.text_frame.paragraphs:
                        p.alignment = (PP_ALIGN.LEFT if j == 0
                                       else PP_ALIGN.RIGHT)
                        for r in p.runs:
                            r.font.name = FONTE
                            r.font.size = Pt(12.5)
                            r.font.bold = (i == 0)
                            r.font.color.rgb = cor(
                                "FFFFFF" if i == 0 else self.t["tinta"])
                    c.fill.solid()
                    c.fill.fore_color.rgb = cor(
                        self.t["tinta"] if i == 0
                        else ("F2F5F8" if i % 2 == 0 else "FFFFFF"))
        elif tipo == "bullets":
            linhas = [{"trechos": [{"texto": "—  " + b, "tamanho": 15}],
                       "depois": 12}
                      for b in slide_spec.get("bullets", [])]
            self.texto(s, MARGEM, Inches(2.45), larg_corpo, Inches(4.2),
                       linhas, espacamento=1.2)
        if tem_lateral:
            self.lateral(s, slide_spec, MARGEM + Inches(8.45),
                         LARG - MARGEM - (MARGEM + Inches(8.45)))
        self.rodape(s, slide_spec)

    def proximos_passos(self):
        passos = self.spec.get("proximos_passos", [])
        if not passos:
            return
        s = self.novo_slide()
        self.texto(s, MARGEM, Inches(0.45), LARG - 2 * MARGEM, Inches(0.6),
                   "Próximos passos", tamanho=24, negrito=True)
        self.regua(s, MARGEM, Inches(1.25), LARG - 2 * MARGEM)
        y = 1.7
        for p in passos:
            self.texto(s, MARGEM, Inches(y), Inches(7.6), Inches(0.8),
                       p["acao"], tamanho=15, espacamento=1.15)
            self.texto(s, Inches(8.6), Inches(y), Inches(2.2), Inches(0.5),
                       p.get("responsavel", ""), tamanho=13,
                       cor_hex=self.t["suave"])
            self.texto(s, Inches(10.9), Inches(y), Inches(1.8), Inches(0.5),
                       p.get("prazo", ""), tamanho=13, negrito=True,
                       cor_hex=self.t["destaque"],
                       alinhamento=PP_ALIGN.RIGHT)
            y += 0.92
        self.rodape(s)

    def apendice_fontes(self):
        if not self.spec.get("fontes"):
            return
        s = self.novo_slide()
        self.texto(s, MARGEM, Inches(0.45), LARG - 2 * MARGEM, Inches(0.6),
                   "Apêndice — fontes", tamanho=24, negrito=True)
        self.regua(s, MARGEM, Inches(1.25), LARG - 2 * MARGEM)
        linhas = []
        for f in self.spec["fontes"]:
            trecho = f["nome"]
            if f.get("periodo"):
                trecho += f", {f['periodo']}"
            if f.get("url"):
                trecho += f" — {f['url']}"
            if f.get("acesso"):
                trecho += f" (acesso em {f['acesso']})"
            linhas.append({"trechos": [{"texto": "—  " + trecho,
                                        "tamanho": 11.5}], "depois": 6})
        self.texto(s, MARGEM, Inches(1.55), LARG - 2 * MARGEM, Inches(5.2),
                   linhas, espacamento=1.15)
        self.rodape(s)

    def montar(self):
        self.capa()
        self.sumario()
        secoes = {s["id"]: (i + 1, s["titulo"])
                  for i, s in enumerate(self.spec.get("secoes", []))}
        atual = None
        for slide_spec in self.spec["slides"]:
            sec = slide_spec.get("secao")
            if sec and sec != atual and sec in secoes:
                numero, titulo = secoes[sec]
                self.divisor(numero, titulo)
                atual = sec
            self.conteudo(slide_spec)
        self.proximos_passos()
        self.apendice_fontes()
        return self.prs


# ---------------------------------------------------------------- planilha
def montar_planilha(spec):
    wb = Workbook()
    fontes = {f["id"]: f for f in spec.get("fontes", [])}
    numeros = spec.get("numeros", [])
    slides = spec["slides"]
    # páginas: capa=1, sumário=2, divisores e conteúdos na ordem
    pagina_de = {}
    pagina = 2
    atual = None
    for sl in slides:
        if sl.get("secao") and sl["secao"] != atual:
            pagina += 1
            atual = sl["secao"]
        pagina += 1
        pagina_de[sl["id"]] = pagina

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
            cel.number_format = '#.##0,00'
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
        ws.cell(row=linha, column=3).number_format = '#.##0,00'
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

    deck = Deck(spec, tema).montar()
    pptx_path = saida / f"{nome}.pptx"
    deck.save(pptx_path)
    xlsx_path = saida / f"{nome}-fontes.xlsx"
    montar_planilha(spec).save(xlsx_path)
    print(f"ok: {pptx_path} ({len(deck.slides.__iter__.__self__._sldIdLst)} "
          f"slides) · {xlsx_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
