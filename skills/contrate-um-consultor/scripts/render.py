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
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION,
                             XL_LABEL_POSITION, XL_MARKER_STYLE)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt, Emu

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- temas
# Disciplina de cor: tinta quase preta, UM acento, seu tint de 30% para
# comparação/contexto, wash de 12% para painéis e dois cinzas. Nenhuma
# segunda cor de destaque compete com a mensagem.
TEMAS = {
    "azul_noturno": {
        "fundo": "FFFFFF", "tinta": "101820", "suave": "66727E",
        "destaque": "1F5FA8", "linha": "D9E0E7",
        "capa_fundo": "102A43", "capa_tinta": "FFFFFF",
    },
    "grafite": {
        "fundo": "FFFFFF", "tinta": "17181A", "suave": "6B6B70",
        "destaque": "B03A2E", "linha": "E1E1E4",
        "capa_fundo": "17181A", "capa_tinta": "FFFFFF",
    },
    "verde_mata": {
        "fundo": "FFFFFF", "tinta": "12211B", "suave": "63736A",
        "destaque": "1E7A5A", "linha": "DCE5DF",
        "capa_fundo": "12372A", "capa_tinta": "FFFFFF",
    },
}

FONTE = "Calibri"
LARG, ALT = Inches(13.333), Inches(7.5)
# Grade fixa (polegadas): margens laterais de 0,55; título entre 0,38 e
# 1,35; conteúdo até 6,80; rodapé entre 7,02 e 7,30.
MARGEM = Inches(0.55)
LARG_UTIL = LARG - 2 * MARGEM
CONTEUDO_Y = Inches(1.80)
CONTEUDO_FIM = Inches(6.80)
RODAPE_Y = Inches(7.02)


def cor(hexstr):
    return RGBColor.from_string(hexstr)


def mistura(hexstr, percentual, fundo="FFFFFF"):
    """Mistura uma cor com o fundo: 30 = tint, 12 = wash."""
    canais = []
    for i in (0, 2, 4):
        frente = int(hexstr[i:i + 2], 16)
        base = int(fundo[i:i + 2], 16)
        canais.append(round(base + (frente - base) * percentual / 100))
    return "".join(f"{c:02X}" for c in canais)


def so_um_slide(spec):
    return spec.get("meta", {}).get("modo") == "slide_unico"


def usa_divisores(spec):
    """Divisor de seção só ajuda em apresentação longa (10+ slides).

    `meta.divisores` (true/false) decide quando a pessoa quer o contrário.
    """
    escolha = spec["meta"].get("divisores")
    if escolha is not None:
        return bool(escolha)
    return len(spec["slides"]) >= 10


def nome_fonte(fonte):
    """Nome da fonte com quem a citou, quando o original não foi aberto."""
    nome = fonte["nome"]
    if fonte.get("via"):
        nome += f", via {fonte['via']}"
    return nome


def fmt_num(valor, casas=1):
    """Formata número no padrão brasileiro: 1.234,5"""
    if valor is None:
        return "?"
    s = f"{valor:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


class Deck:
    def __init__(self, spec, tema):
        self.spec = spec
        self.t = dict(TEMAS[tema])
        acento = self.t["destaque"]
        self.t["tint"] = mistura(acento, 30)
        self.t["wash"] = mistura(acento, 12)
        self.t["apoio"] = mistura(acento, 38)
        self.t["cinza"] = "9AA3AB"
        self.t["cinza_claro"] = "EEF1F3"
        self.t["series"] = [acento, self.t["tint"], self.t["cinza"],
                            self.t["linha"]]
        self.secoes = {s["id"]: s["titulo"]
                       for s in spec.get("secoes", [])}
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
        forma = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, LARG, ALT)
        forma.fill.solid()
        forma.fill.fore_color.rgb = cor(fundo)
        forma.line.fill.background()
        forma.shadow.inherit = False
        self.pagina += 1
        return s

    def texto(self, slide, x, y, larg, alt, conteudo, tamanho=13,
              negrito=False, cor_hex=None, alinhamento=PP_ALIGN.LEFT,
              ancora=MSO_ANCHOR.TOP, espacamento=1.25):
        caixa = slide.shapes.add_textbox(x, y, larg, alt)
        tf = caixa.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = ancora
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = 0
        linhas = conteudo if isinstance(conteudo, list) else [conteudo]
        for i, linha in enumerate(linhas):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = alinhamento
            p.line_spacing = espacamento
            if isinstance(linha, dict):
                trechos = linha.get("trechos", [])
                p.space_before = Pt(linha.get("antes", 0))
                p.space_after = Pt(linha.get("depois", 0))
                if linha.get("espacamento"):
                    p.line_spacing = linha["espacamento"]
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

    def retangulo(self, slide, x, y, larg, alt, preenchimento=None,
                  borda=None, espessura=0.75, arredondado=False):
        tipo = (MSO_SHAPE.ROUNDED_RECTANGLE if arredondado
                else MSO_SHAPE.RECTANGLE)
        forma = slide.shapes.add_shape(tipo, x, y, larg, alt)
        if arredondado:
            try:
                forma.adjustments[0] = 0.035
            except Exception:
                pass
        if preenchimento:
            forma.fill.solid()
            forma.fill.fore_color.rgb = cor(preenchimento)
        else:
            forma.fill.background()
        if borda:
            forma.line.color.rgb = cor(borda)
            forma.line.width = Pt(espessura)
        else:
            forma.line.fill.background()
        forma.shadow.inherit = False
        # Sem o estilo do tema, nenhum programa reaplica a sombra;
        # effectLst vazio fixa "sem efeito" no XML.
        estilo = forma._element.find(qn("p:style"))
        if estilo is not None:
            forma._element.remove(estilo)
        sp_pr = forma._element.spPr
        for antigo in sp_pr.findall(qn("a:effectLst")):
            sp_pr.remove(antigo)
        sp_pr.append(sp_pr.makeelement(qn("a:effectLst"), {}))
        return forma

    def regua(self, slide, x, y, larg, cor_hex=None, espessura=0.75):
        return self.retangulo(slide, x, y, larg, Pt(espessura),
                              preenchimento=cor_hex or self.t["linha"])

    def pilula(self, slide, x, y, texto, cor_texto=None, fundo=None,
               tamanho=9):
        larg = Inches(max(0.72, 0.105 * len(texto) + 0.34))
        forma = self.retangulo(slide, x, y, larg, Inches(0.30),
                               preenchimento=fundo or self.t["wash"],
                               arredondado=True)
        try:
            forma.adjustments[0] = 0.5
        except Exception:
            pass
        self.texto(slide, x + Inches(0.08), y + Inches(0.045),
                   larg - Inches(0.16), Inches(0.22), texto,
                   tamanho=tamanho, negrito=True,
                   cor_hex=cor_texto or self.t["destaque"],
                   alinhamento=PP_ALIGN.CENTER, espacamento=1.0)
        return larg

    def rodape(self, slide, slide_spec=None, claro=False):
        partes = []
        if slide_spec:
            nomes = []
            for fid in slide_spec.get("fontes", []):
                f = self.fontes.get(fid)
                if f:
                    rotulo = nome_fonte(f)
                    if f.get("periodo"):
                        rotulo += f" ({f['periodo']})"
                    nomes.append(rotulo)
            if nomes:
                partes.append("Fonte: " + "; ".join(nomes) + ".")
            ids = {n["id"] for n in self.numeros
                   if n.get("slide") == slide_spec.get("id")}
            if any(n.get("ilustrativo") for n in self.numeros
                   if n["id"] in ids):
                partes.append("Números ilustrativos, inventados para o exemplo.")
            if any(n.get("faltante") or n.get("valor") is None
                   for n in self.numeros if n["id"] in ids):
                partes.append("DADO NECESSÁRIO (?): veja a planilha de fontes.")
        cor_rodape = self.t["apoio"] if claro else self.t["suave"]
        if not claro:
            self.regua(slide, MARGEM, RODAPE_Y, LARG_UTIL)
        if partes:
            nota = " ".join(partes)
            self.texto(slide, MARGEM, RODAPE_Y + Inches(0.055),
                       LARG_UTIL - Inches(0.75), Inches(0.24), nota,
                       tamanho=7.5 if len(nota) > 155 else 8,
                       cor_hex=cor_rodape, espacamento=1.0)
        self.texto(slide, LARG - MARGEM - Inches(0.6),
                   RODAPE_Y + Inches(0.045), Inches(0.6), Inches(0.24),
                   str(self.pagina), tamanho=9, cor_hex=cor_rodape,
                   alinhamento=PP_ALIGN.RIGHT, espacamento=1.0)

    # ---------------------------------------------------------- slides
    def capa(self):
        m = self.spec["meta"]
        s = self.novo_slide(fundo=self.t["capa_fundo"])
        eyebrow = " · ".join(x for x in [m.get("cliente"),
                                         m.get("audiencia")] if x)
        if eyebrow:
            self.texto(s, MARGEM, Inches(0.62), LARG_UTIL, Inches(0.3),
                       eyebrow.upper(), tamanho=11, negrito=True,
                       cor_hex=self.t["apoio"], espacamento=1.0)
        self.regua(s, MARGEM, Inches(2.02), Inches(0.72),
                   cor_hex=self.t["destaque"], espessura=3)
        self.texto(s, MARGEM, Inches(2.28), Inches(11.4), Inches(1.9),
                   m["titulo"], tamanho=44, negrito=True,
                   cor_hex=self.t["capa_tinta"], espacamento=1.08)
        if m.get("subtitulo"):
            self.texto(s, MARGEM, Inches(4.48), Inches(9.8), Inches(0.75),
                       m["subtitulo"], tamanho=16,
                       cor_hex=self.t["apoio"], espacamento=1.25)
        rodape = " · ".join(x for x in [m.get("data"), m.get("autor")] if x)
        self.regua(s, MARGEM, RODAPE_Y, LARG_UTIL,
                   cor_hex=mistura(self.t["capa_tinta"], 28,
                                   self.t["capa_fundo"]))
        self.texto(s, MARGEM, RODAPE_Y + Inches(0.07), LARG_UTIL,
                   Inches(0.25), rodape, tamanho=10,
                   cor_hex=self.t["apoio"], espacamento=1.0)

    def sumario(self):
        s = self.novo_slide()
        self.texto(s, MARGEM, Inches(0.38), LARG_UTIL, Inches(0.25),
                   "RESUMO", tamanho=9, negrito=True,
                   cor_hex=self.t["destaque"], espacamento=1.0)
        pensamento = self.spec["pensamento_governante"]
        tamanho = 25 if len(pensamento) <= 165 else 23 if len(pensamento) <= 200 else 21
        self.texto(s, MARGEM, Inches(0.66), LARG_UTIL, Inches(1.18),
                   pensamento, tamanho=tamanho, negrito=True,
                   espacamento=1.12)
        itens = self.spec["sumario_executivo"][:6]
        colunas = 2 if len(itens) <= 4 else 3
        linhas = (len(itens) + colunas - 1) // colunas
        gutter = Inches(0.26)
        larg_card = (LARG_UTIL - gutter * (colunas - 1)) / colunas
        topo = Inches(2.28)
        alt_card = (Inches(6.62) - topo - gutter * (linhas - 1)) / linhas
        for i, item in enumerate(itens):
            col, lin = i % colunas, i // colunas
            x = MARGEM + col * (larg_card + gutter)
            y = topo + lin * (alt_card + gutter)
            # No máximo dois cartões ganham wash; os demais ficam neutros.
            fundo = self.t["wash"] if i < 2 else "FFFFFF"
            self.retangulo(s, x, y, larg_card, alt_card,
                           preenchimento=fundo, borda=self.t["linha"],
                           arredondado=True)
            self.pilula(s, x + Inches(0.24), y + Inches(0.22),
                        f"{i + 1:02d}", fundo="FFFFFF" if i < 2
                        else self.t["wash"])
            self.texto(s, x + Inches(0.24), y + Inches(0.72),
                       larg_card - Inches(0.48), alt_card - Inches(0.92),
                       item["texto"], tamanho=13.5 if colunas == 2 else 12,
                       espacamento=1.28)
        self.rodape(s)

    def divisor(self, numero, titulo):
        s = self.novo_slide(fundo=self.t["capa_fundo"])
        self.texto(s, MARGEM, Inches(4.18), LARG_UTIL, Inches(0.3),
                   f"PARTE {numero}", tamanho=11, negrito=True,
                   cor_hex=self.t["apoio"], espacamento=1.0)
        self.regua(s, MARGEM, Inches(4.58), Inches(0.72),
                   cor_hex=self.t["destaque"], espessura=3)
        self.texto(s, MARGEM, Inches(4.82), Inches(11.6), Inches(1.55),
                   titulo, tamanho=40, negrito=True,
                   cor_hex=self.t["capa_tinta"], espacamento=1.08)
        self.rodape(s, claro=True)

    def cabecalho(self, s, slide_spec, eyebrow=None):
        if eyebrow is None:
            eyebrow = slide_spec.get("eyebrow") or self.secoes.get(
                slide_spec.get("secao"), "")
        if eyebrow:
            self.texto(s, MARGEM, Inches(0.38), LARG_UTIL, Inches(0.24),
                       str(eyebrow).upper(), tamanho=9, negrito=True,
                       cor_hex=self.t["destaque"], espacamento=1.0)
        self.texto(s, MARGEM, Inches(0.60), LARG_UTIL, Inches(0.80),
                   slide_spec["titulo_acao"], tamanho=23, negrito=True,
                   espacamento=0.95)
        subtitulo = slide_spec.get("subtitulo") or slide_spec.get("unidade")
        if subtitulo:
            self.texto(s, MARGEM, Inches(1.47), LARG_UTIL, Inches(0.28),
                       subtitulo, tamanho=12.5, cor_hex=self.t["suave"],
                       espacamento=1.1)
        else:
            self.regua(s, MARGEM, Inches(1.42), LARG_UTIL)
        return CONTEUDO_Y

    def lateral(self, s, slide_spec, x, larg):
        lat = slide_spec.get("lateral")
        if not lat:
            return
        y, alt = CONTEUDO_Y, CONTEUDO_FIM - CONTEUDO_Y
        self.retangulo(s, x, y, larg, alt, preenchimento=self.t["wash"],
                       arredondado=True)
        self.retangulo(s, x, y, larg, Pt(3),
                       preenchimento=self.t["destaque"])
        linhas = []
        if lat.get("titulo"):
            linhas.append({"trechos": [{"texto": lat["titulo"].upper(),
                                        "negrito": True, "tamanho": 11,
                                        "cor": self.t["destaque"]}],
                           "depois": 12, "espacamento": 1.15})
        for b in lat.get("bullets", []):
            linhas.append({"trechos": [{"texto": "•  " + b,
                                        "tamanho": 11.5}],
                           "depois": 10, "espacamento": 1.28})
        self.texto(s, x + Inches(0.26), y + Inches(0.28),
                   larg - Inches(0.52), alt - Inches(0.52), linhas)

    def _grafico_sem_moldura(self, graf):
        """Remove borda/fundo do chart e da área de plotagem via XML."""
        espaco = graf._chartSpace
        for tag in ("c:spPr",):
            for el in espaco.findall(qn(tag)):
                espaco.remove(el)
        # O esquema pede <c:spPr> logo depois de <c:chart>, antes de
        # txPr e externalData.
        sp = espaco.makeelement(qn("c:spPr"), {})
        preenchimento = sp.makeelement(qn("a:noFill"), {})
        linha = sp.makeelement(qn("a:ln"), {})
        linha.append(linha.makeelement(qn("a:noFill"), {}))
        sp.append(preenchimento)
        sp.append(linha)
        espaco.find(qn("c:chart")).addnext(sp)
        area = espaco.find(".//" + qn("c:plotArea"))
        if area is not None:
            sp_area = area.makeelement(qn("c:spPr"), {})
            sp_area.append(sp_area.makeelement(qn("a:noFill"), {}))
            linha_area = sp_area.makeelement(qn("a:ln"), {})
            linha_area.append(linha_area.makeelement(qn("a:noFill"), {}))
            sp_area.append(linha_area)
            area.append(sp_area)

    def grafico(self, s, slide_spec, x, y, larg, alt):
        dados = slide_spec["dados"]
        cd = CategoryChartData()
        cd.categories = dados["categorias"]
        for serie in dados["series"]:
            cd.add_series(serie["nome"],
                          serie["valores"])
        eh_linha = slide_spec["tipo"] == "grafico_linha"
        tipo = (XL_CHART_TYPE.LINE_MARKERS if eh_linha
                else XL_CHART_TYPE.COLUMN_CLUSTERED)
        forma = s.shapes.add_chart(tipo, x, y, larg, alt, cd)
        graf = forma.chart
        graf.has_title = False
        # Rótulo direto dispensa legenda; ela só aparece com 3+ séries.
        graf.has_legend = len(dados["series"]) >= 3
        if graf.has_legend:
            graf.legend.position = XL_LEGEND_POSITION.BOTTOM
            graf.legend.include_in_layout = False
            graf.legend.font.size = Pt(9)
            graf.legend.font.name = FONTE
            graf.legend.font.color.rgb = cor(self.t["suave"])
        elif len(dados["series"]) == 2:
            # Nome da série junto ao gráfico, sem caixa de legenda.
            dx = x
            for i, meta in enumerate(dados["series"]):
                cor_serie = (self.t["destaque"] if meta.get("destaque")
                             else self.t["series"][i % len(self.t["series"])])
                self.retangulo(s, dx, y - Inches(0.30), Inches(0.22),
                               Pt(3), preenchimento=cor_serie)
                larg_nome = Inches(0.16 + 0.082 * len(meta["nome"]))
                self.texto(s, dx + Inches(0.30), y - Inches(0.39),
                           larg_nome, Inches(0.24), meta["nome"],
                           tamanho=9.5, negrito=bool(meta.get("destaque")),
                           cor_hex=self.t["tinta"], espacamento=1.0)
                dx += Inches(0.42) + larg_nome

        eixo_cat = graf.category_axis
        eixo_cat.has_major_gridlines = False
        eixo_cat.has_minor_gridlines = False
        eixo_cat.tick_labels.font.size = Pt(10)
        eixo_cat.tick_labels.font.name = FONTE
        eixo_cat.tick_labels.font.color.rgb = cor(self.t["suave"])
        eixo_cat.format.line.color.rgb = cor(self.t["cinza"])
        eixo_cat.format.line.width = Pt(0.75)

        eixo_val = graf.value_axis
        # Com cada ponto rotulado, grade e escala viram ruído.
        eixo_val.has_major_gridlines = False
        eixo_val.has_minor_gridlines = False
        eixo_val.visible = False
        eixo_val.tick_labels.font.size = Pt(9)
        eixo_val.tick_labels.font.name = FONTE
        eixo_val.tick_labels.font.color.rgb = cor(self.t["suave"])
        if dados.get("maximo"):
            eixo_val.maximum_scale = dados["maximo"]
        else:
            valores = [v for serie in dados["series"]
                       for v in serie["valores"] if v is not None]
            if valores and min(valores) >= 0:
                eixo_val.minimum_scale = 0
                # Folga para o rótulo acima da maior barra/ponto.
                eixo_val.maximum_scale = max(valores) * 1.14

        if not eh_linha:
            graf.plots[0].gap_width = {2: 115, 3: 92, 4: 76}.get(
                len(dados["categorias"]), 58)
            graf.plots[0].overlap = -10

        casas = dados.get("casas_decimais", 1)
        formato = '#,##0' + ('.' + '0' * casas if casas else '')
        maximo = max([v for serie in dados["series"]
                      for v in serie["valores"] if v is not None],
                     default=0)
        for i, serie in enumerate(graf.series):
            meta = dados["series"][i]
            if meta.get("destaque"):
                cor_serie = self.t["destaque"]
            elif len(dados["series"]) == 1:
                cor_serie = self.t["destaque"]
            else:
                cor_serie = self.t["series"][i % len(self.t["series"])]
                if cor_serie == self.t["destaque"]:
                    cor_serie = self.t["tint"]
            if eh_linha:
                serie.format.line.color.rgb = cor(cor_serie)
                serie.format.line.width = Pt(2.5 if meta.get("destaque")
                                             else 1.75)
                serie.smooth = False
                marcador = serie.marker
                marcador.style = XL_MARKER_STYLE.CIRCLE
                marcador.size = 5
                marcador.format.fill.solid()
                marcador.format.fill.fore_color.rgb = cor(cor_serie)
                marcador.format.line.color.rgb = cor("FFFFFF")
                marcador.format.line.width = Pt(1)
            else:
                serie.format.fill.solid()
                serie.format.fill.fore_color.rgb = cor(cor_serie)
                serie.format.line.fill.background()
            serie.has_data_labels = True
            rot = serie.data_labels
            rot.show_value = True
            rot.show_category_name = False
            rot.show_series_name = False
            rot.show_legend_key = False
            rot.show_leader_lines = False
            rot.font.size = Pt(11)
            rot.font.name = FONTE
            rot.font.bold = bool(meta.get("destaque")
                                 or len(dados["series"]) == 1)
            rot.font.color.rgb = cor(self.t["tinta"])
            rot.number_format = formato
            rot.number_format_is_linked = False
            rot.position = (XL_LABEL_POSITION.ABOVE if eh_linha
                            else XL_LABEL_POSITION.OUTSIDE_END)
            if not eh_linha:
                # Barra alta o bastante recebe o valor dentro, em branco;
                # barra baixa mantém o valor acima, em tinta.
                for ponto, valor in zip(serie.points, meta["valores"]):
                    if valor is None or not maximo:
                        continue
                    if valor >= maximo * 0.42:
                        rotulo = ponto.data_label
                        rotulo.position = XL_LABEL_POSITION.INSIDE_END
                        rotulo.font.size = Pt(11)
                        rotulo.font.name = FONTE
                        rotulo.font.bold = True
                        rotulo.font.color.rgb = cor("FFFFFF")
                        rotulo.number_format = formato
                        rotulo.number_format_is_linked = False
                        d_lbl = rotulo._dLbl
                        for antigo in d_lbl.findall(qn("c:numFmt")):
                            d_lbl.remove(antigo)
                        num_fmt = d_lbl.makeelement(
                            qn("c:numFmt"),
                            {"formatCode": formato, "sourceLinked": "0"})
                        # O esquema pede idx, layout e tx antes de numFmt;
                        # fora de ordem, o PowerPoint pede reparo.
                        pos = 0
                        for k, filho in enumerate(d_lbl):
                            if filho.tag in (qn("c:idx"), qn("c:layout"),
                                             qn("c:tx")):
                                pos = k + 1
                        d_lbl.insert(pos, num_fmt)
        self._grafico_sem_moldura(graf)
        return forma

    def _bordas_celula(self, celula, cor_hex, espessura=0.5):
        tc_pr = celula._tc.get_or_add_tcPr()
        # O esquema pede as bordas antes do preenchimento da célula.
        for pos, lado in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
            for antigo in tc_pr.findall(qn(lado)):
                tc_pr.remove(antigo)
            ln = tc_pr.makeelement(qn(lado), {"w": str(int(espessura * 12700)),
                                               "cap": "flat"})
            fill = ln.makeelement(qn("a:solidFill"), {})
            cor_el = fill.makeelement(qn("a:srgbClr"), {"val": cor_hex})
            fill.append(cor_el)
            ln.append(fill)
            tc_pr.insert(pos, ln)

    def conteudo(self, slide_spec):
        s = self.novo_slide()
        self.cabecalho(s, slide_spec)
        tem_lateral = bool(slide_spec.get("lateral"))
        larg_corpo = Inches(8.62) if tem_lateral else LARG_UTIL
        tipo = slide_spec["tipo"]
        if tipo in ("grafico_barras", "grafico_linha"):
            # Sem lateral, o gráfico respira no centro da grade.
            x = MARGEM if tem_lateral else MARGEM + Inches(0.55)
            larg = larg_corpo if tem_lateral else LARG_UTIL - Inches(1.1)
            duas_series = len(slide_spec["dados"]["series"]) == 2
            self.grafico(s, slide_spec, x,
                         Inches(2.10 if duas_series else 2.00), larg,
                         Inches(4.48 if duas_series else 4.62))
        elif tipo == "numero_grande":
            n = slide_spec["numero"]
            self.retangulo(s, MARGEM, Inches(2.02), Pt(4), Inches(2.55),
                           preenchimento=self.t["destaque"])
            x = MARGEM + Inches(0.42)
            larg = larg_corpo - Inches(0.42)
            self.texto(s, x, Inches(1.96), larg, Inches(1.05),
                       n["valor"], tamanho=54, negrito=True,
                       cor_hex=self.t["destaque"], espacamento=1.0)
            y = Inches(3.12)
            if n.get("delta"):
                larg_pilula = self.pilula(s, x, y, n["delta"])
                y += Inches(0.48)
            self.texto(s, x, y, min(larg, Inches(7.6)), Inches(0.62),
                       n["rotulo"], tamanho=13, negrito=True,
                       espacamento=1.22)
            if n.get("contexto"):
                self.texto(s, x, y + Inches(0.72),
                           min(larg, Inches(7.6)), Inches(1.25),
                           n["contexto"], tamanho=12.5,
                           cor_hex=self.t["suave"], espacamento=1.32)
        elif tipo == "tabela":
            tab = slide_spec["tabela"]
            linhas = [tab["cabecalhos"]] + tab["linhas"]
            alt_linha = min(0.62, 4.55 / max(1, len(linhas)))
            forma = s.shapes.add_table(len(linhas), len(tab["cabecalhos"]),
                                       MARGEM, Inches(1.88), larg_corpo,
                                       Inches(alt_linha * len(linhas)))
            tabela = forma.table
            # Sem banding/estilo padrão: só hairlines e wash alternado.
            tabela.first_row = False
            tabela.horz_banding = False
            larguras = tab.get("larguras")
            if larguras:
                total = sum(larguras)
                for j, w in enumerate(larguras):
                    tabela.columns[j].width = Emu(
                        int(larg_corpo * w / total))
            for i, linha in enumerate(linhas):
                tabela.rows[i].height = Inches(alt_linha)
                for j, celula in enumerate(linha):
                    c = tabela.cell(i, j)
                    c.text = str(celula).upper() if i == 0 else str(celula)
                    c.vertical_anchor = MSO_ANCHOR.MIDDLE
                    c.margin_left = Inches(0.14)
                    c.margin_right = Inches(0.10)
                    c.margin_top = Inches(0.03)
                    c.margin_bottom = Inches(0.03)
                    for par in c.text_frame.paragraphs:
                        par.alignment = (PP_ALIGN.LEFT if j == 0
                                         else PP_ALIGN.RIGHT)
                        par.line_spacing = 1.12
                        for r in par.runs:
                            r.font.name = FONTE
                            r.font.size = Pt(10 if i == 0 else 12)
                            r.font.bold = (i == 0)
                            r.font.color.rgb = cor(
                                self.t["suave"] if i == 0
                                else self.t["tinta"])
                    c.fill.solid()
                    c.fill.fore_color.rgb = cor(
                        "FFFFFF" if i == 0
                        else (self.t["wash"] if i % 2 == 0
                              else "FFFFFF"))
                    self._bordas_celula(c, self.t["linha"])
            self.regua(s, MARGEM, Inches(1.88 + alt_linha), larg_corpo,
                       cor_hex=self.t["cinza"], espessura=1)
        elif tipo == "bullets":
            bullets = slide_spec.get("bullets", [])
            y = 1.86
            alt_item = min(0.94, 4.72 / max(1, len(bullets)))
            for i, b in enumerate(bullets, 1):
                self.pilula(s, MARGEM, Inches(y + 0.03), f"{i:02d}")
                self.texto(s, MARGEM + Inches(0.92), Inches(y),
                           larg_corpo - Inches(0.92),
                           Inches(alt_item - 0.16), b, tamanho=13,
                           espacamento=1.28)
                y += alt_item
                if i < len(bullets):
                    self.regua(s, MARGEM, Inches(y - 0.10), larg_corpo)
        if tem_lateral:
            self.lateral(s, slide_spec, MARGEM + Inches(8.98),
                         LARG_UTIL - Inches(8.98))
        self.rodape(s, slide_spec)

    def proximos_passos(self):
        passos = self.spec.get("proximos_passos", [])
        if not passos:
            return
        s = self.novo_slide()
        self.cabecalho(s, {"titulo_acao": "Próximos passos"},
                       eyebrow="Decisão e responsáveis")
        y = 1.86
        alt_item = min(1.02, 4.72 / max(1, len(passos)))
        for i, p in enumerate(passos, 1):
            self.pilula(s, MARGEM, Inches(y + 0.03), f"{i:02d}")
            self.texto(s, MARGEM + Inches(0.92), Inches(y), Inches(6.7),
                       Inches(alt_item - 0.16), p["acao"], tamanho=13.5,
                       espacamento=1.26)
            self.texto(s, Inches(8.55), Inches(y + 0.02), Inches(2.15),
                       Inches(0.55), p.get("responsavel", ""), tamanho=11.5,
                       cor_hex=self.t["suave"], espacamento=1.2)
            if p.get("prazo"):
                texto_prazo = p["prazo"]
                larg_p = Inches(max(0.9, 0.105 * len(texto_prazo) + 0.34))
                self.pilula(s, LARG - MARGEM - larg_p, Inches(y),
                            texto_prazo)
            y += alt_item
            if i < len(passos):
                self.regua(s, MARGEM, Inches(y - 0.12), LARG_UTIL)
        self.rodape(s)

    def apendice_fontes(self):
        if not self.spec.get("fontes"):
            return
        s = self.novo_slide()
        self.cabecalho(s, {"titulo_acao": "Fontes"},
                       eyebrow="De onde veio cada número")
        fontes = self.spec["fontes"]
        meio = (len(fontes) + 1) // 2
        colunas = [fontes[:meio], fontes[meio:]]
        larg_col = (LARG_UTIL - Inches(0.42)) / 2
        for col, grupo in enumerate(colunas):
            x = MARGEM + col * (larg_col + Inches(0.42))
            linhas = []
            for f in grupo:
                trecho = nome_fonte(f)
                if f.get("periodo"):
                    trecho += f", {f['periodo']}"
                if f.get("url"):
                    trecho += f". {f['url']}"
                if f.get("acesso"):
                    trecho += f" (acesso em {f['acesso']})"
                linhas.append({"trechos": [{"texto": "•  " + trecho,
                                            "tamanho": 11}],
                               "depois": 9, "espacamento": 1.22})
            self.texto(s, x, Inches(1.86), larg_col, Inches(4.72), linhas)
        self.rodape(s)

    def montar(self):
        if so_um_slide(self.spec):
            # Pedido de um slide só: sem capa, resumo nem apêndice.
            for slide_spec in self.spec["slides"]:
                self.conteudo(slide_spec)
            return self.prs
        self.capa()
        self.sumario()
        secoes = {s["id"]: (i + 1, s["titulo"])
                  for i, s in enumerate(self.spec.get("secoes", []))}
        atual = None
        for slide_spec in self.spec["slides"]:
            sec = slide_spec.get("secao")
            if (usa_divisores(self.spec) and sec and sec != atual
                    and sec in secoes):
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
    pagina = 0 if so_um_slide(spec) else 2
    atual = None
    for sl in slides:
        if (usa_divisores(spec) and sl.get("secao")
                and sl["secao"] != atual):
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
                       nome_fonte(f) if f else "", f.get("periodo", ""),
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
