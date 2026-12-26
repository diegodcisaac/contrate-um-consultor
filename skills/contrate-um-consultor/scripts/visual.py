"""Sistema visual do contrate-um-consultor.

A ideia: o slide é o gráfico. A cor ocupa a tela na proporção exata do dado,
o número aparece no maior corpo que cabe e o resto vai para as notas de quem
apresenta. Duas cores e uma tinta por tema. Duas fontes que já vêm no Windows,
no Mac e no Office: Arial Black e Arial.

A história também tem um desenho: a capa abre com uma interrogação enorme e a
página seguinte fica só com o ponto, no mesmo lugar. É a pergunta e a resposta.

Toda forma que mede é um gráfico nativo do PowerPoint, editável pelos dados. O
número escrito sobre ela é texto: quem mudar o dado muda o número junto.
"""
import math
import re

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_MARKER_STYLE,
                             XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ---------------------------------------------------------------- temas
# campo: o fundo. figura: o dado e a decisão. tinta: o texto e a comparação.
# A tinta tem contraste de texto (4,5:1 ou mais) sobre campo e sobre figura.
TEMAS = {
    "limao": {"campo": "DDFB6E", "figura": "00A859", "tinta": "04190D"},
    "coral": {"campo": "FFC9E3", "figura": "FF4326", "tinta": "1C0410"},
    "sol": {"campo": "FFE03A", "figura": "7D7BFF", "tinta": "0D0A2B"},
    "papel": {"campo": "FFFFFF", "figura": "FF4A2E", "tinta": "111111"},
}
# Nomes de versões anteriores continuam funcionando.
APELIDOS = {"verde_mata": "limao", "azul_noturno": "sol", "grafite": "papel"}
TEMA_PADRAO = "coral"

DISPLAY, TEXTO = "Arial Black", "Arial"
L, A = 13.333, 7.5            # tela, em polegadas
M = 0.6                       # margem
TOPO = 0.52                   # onde começa o título
ZONA = 2.5                    # onde começam os gráficos de tela cheia
ENTRELINHA = 0.96             # distância entre linhas da Arial Black
APERTO = -0.035               # aproximação das letras na Arial Black

# Larguras das letras, em milésimos do corpo. Servem para saber, antes de
# abrir o arquivo, quantas linhas um texto ocupa e o maior corpo que cabe.
_BLACK, _BOLD = {}, {}


def _registra(tabela, **grupos):
    for largura, letras in grupos.items():
        for letra in letras:
            tabela[letra] = int(largura[1:])


_registra(_BLACK, _333=" !',.:;`il-j", _389="()[]If", _500='"^', _278="/",
          _667="0123456789FJLabcdeghknopqux$", _611="?svy", _444="rt",
          _1000="%mW", _889="&", _944="Mw", _722="EPSTZ", _833="GHKNOQU",
          _778="ABCDRVXY", _556="*z", _660="+=<>#")
_registra(_BOLD, _278=" ,.il/jI", _333="!-:;()[]ft", _389="r", _556="0123456789$aceksvxyJ",
          _611="bdghnopquFLTZ?", _889="%m", _722="&ABCDHKNRU", _778="GOQw",
          _667="EPSVXY", _833="M", _944="W", _238="'", _500="z", _584="+=<>")
_SEM_ACENTO = str.maketrans("áàâãéêíóôõúüçÁÀÂÃÉÊÍÓÔÕÚÇ",
                            "aaaaeeiooouucAAAAEEIOOOUC")


def largura(texto, corpo, fonte=TEXTO, aperto=0.0):
    """Largura do texto em polegadas."""
    tabela, padrao = (_BLACK, 700) if fonte == DISPLAY else (_BOLD, 600)
    limpo = texto.translate(_SEM_ACENTO)
    soma = sum(tabela.get(c, padrao) for c in limpo) / 1000
    return (soma + aperto * len(limpo)) * corpo / 72


def linhas(texto, corpo, larg, fonte=TEXTO, aperto=0.0):
    """Quebra o texto como o PowerPoint quebraria na largura dada."""
    prontas, atual, larg = [], "", larg * 0.985
    for palavra in texto.split():
        teste = f"{atual} {palavra}".strip()
        if atual and largura(teste, corpo, fonte, aperto) > larg:
            prontas.append(atual)
            atual = palavra
        else:
            atual = teste
    return prontas + [atual] if atual else prontas


def equilibra(texto, corpo, larg, fonte=TEXTO, aperto=0.0):
    """Menor largura com o mesmo número de linhas: evita palavra solta."""
    quantas = len(linhas(texto, corpo, larg, fonte, aperto))
    if quantas < 2:
        return larg
    menor, maior = larg / quantas * 0.8, larg
    for _ in range(18):
        meio = (menor + maior) / 2
        quebra = linhas(texto, corpo, meio, fonte, aperto)
        cabe = (len(quebra) <= quantas and
                all(largura(q, corpo, fonte, aperto) <= meio for q in quebra))
        menor, maior = (menor, meio) if cabe else (meio, maior)
    alvo = linhas(texto, corpo, maior, fonte, aperto)
    for folga in (1.06, 1.045, 1.03, 1.015):   # a letra real varia um pouco
        if all(linhas(texto, corpo, maior * g, fonte, aperto) == alvo
               for g in (folga, folga + 0.035)):
            return min(larg, maior * folga)
    return min(larg, maior)


def maior_corpo(texto, larg, alt, maximo, minimo, entrelinha=1.0,
                fonte=DISPLAY, aperto=APERTO):
    """Maior corpo em que o texto cabe na caixa, sem partir palavra."""
    corpo, larg = maximo, larg * 0.97     # folga para o desenho da letra
    while corpo > minimo:
        quebra = linhas(texto, corpo, larg, fonte, aperto)
        if (len(quebra) * corpo * entrelinha / 72 <= alt and
                all(largura(q, corpo, fonte, aperto) <= larg for q in quebra)):
            return corpo
        corpo -= 2
    return minimo


def corpo_manchete(texto, larg, alt, maximo, minimo):
    """Maior corpo na Arial Black. Aceita até 18% a menos quando isso tira
    uma linha: a frase fica mais inteira."""
    corpo = maior_corpo(texto, larg, alt, maximo, minimo, 0.99)
    util = larg * 0.97
    quantas = len(linhas(texto, corpo, util, DISPLAY, APERTO))
    for menor in range(corpo, max(minimo, int(corpo * 0.82)) - 1, -1):
        if len(linhas(texto, menor, util, DISPLAY, APERTO)) < quantas:
            return menor
    return corpo


def corpo_nomes(nomes, larg, alt, maximo, minimo=9):
    """Um corpo só para todos os nomes, sem partir palavra."""
    return min(maior_corpo(n, larg, alt, maximo, minimo, 1.2, TEXTO, 0)
               for n in nomes)


def cor(hexstr):
    return RGBColor.from_string(hexstr)


def mistura(a, b, parte):
    """Cor entre a e b. parte=0 devolve a; parte=1 devolve b."""
    return "".join(f"{round(int(a[i:i+2], 16) * (1-parte) + int(b[i:i+2], 16) * parte):02X}"
                   for i in (0, 2, 4))


def nome_fonte(fonte):
    """Nome da fonte com quem a citou, quando o original não foi aberto."""
    nome = fonte["nome"]
    if fonte.get("via"):
        nome += f", via {fonte['via']}"
    return nome


def fmt_num(valor, casas=1):
    """1234.5 vira 1.234,5."""
    if valor is None:
        return "?"
    casas = 0 if isinstance(valor, int) else casas
    return f"{valor:,.{casas}f}".translate(str.maketrans(",.", ".,"))


def porcentagens(texto):
    """'67,5%' -> [67.5]; '69% a 79%' -> [69.0, 79.0]. Só vale quando o texto
    é a porcentagem: '+12%' e 'R$ 48 mi' não são partes de um todo."""
    lido = re.fullmatch(r"\s*(\d+(?:[.,]\d+)?)\s*%?(?:\s*(?:a|e|até)\s*"
                        r"(\d+(?:[.,]\d+)?)\s*%)?\s*", texto or "")
    if not lido or "%" not in texto:
        return []
    return [float(n.replace(".", "").replace(",", "."))
            for n in lido.groups() if n]


class Deck:
    def __init__(self, spec, tema):
        self.spec = spec
        self.t = dict(TEMAS[APELIDOS.get(tema, tema)])
        self.t["meio"] = mistura(self.t["figura"], self.t["campo"], 0.5)
        self.secoes = {s["id"]: s["titulo"] for s in spec.get("secoes", [])}
        self.fontes = {f["id"]: f for f in spec.get("fontes", [])}
        self.numeros = spec.get("numeros", [])
        self.pagina_de = {}
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(L), Inches(A)
        self.prs.core_properties.title = spec["meta"].get("titulo", "")
        self.prs.core_properties.author = spec["meta"].get("autor", "")
        self.prs.core_properties.comments = ""
        self._tema_do_arquivo()
        mestre = self.prs.slide_master
        for grupo in (mestre, *mestre.slide_layouts):
            for f in grupo.placeholders:  # o modelo de fábrica é 4:3
                if f._element.spPr.find(qn("a:xfrm")) is not None:
                    f.left = round(f.left * L / 10)
                    f.width = round(f.width * L / 10)

    def _tema_do_arquivo(self):
        """Cores e fontes do tema do PowerPoint: o que a pessoa acrescentar
        depois já nasce no mesmo desenho."""
        parte = self.prs.slide_master.part.part_related_by(RT.THEME)
        xml = parte.blob.decode("utf-8")
        t = self.t
        for nome, hexa in (("dk1", t["tinta"]), ("lt1", t["campo"]),
                           ("dk2", t["tinta"]), ("lt2", "FFFFFF"),
                           ("accent1", t["figura"]), ("accent2", t["tinta"]),
                           ("accent3", t["meio"]), ("hlink", t["tinta"]),
                           ("folHlink", t["tinta"])):
            xml = re.sub(rf"(<a:{nome}>).*?(</a:{nome}>)",
                         rf'\g<1><a:srgbClr val="{hexa}"/>\g<2>', xml,
                         flags=re.S)
        for grupo, fonte in (("majorFont", DISPLAY), ("minorFont", TEXTO)):
            xml = re.sub(rf'(<a:{grupo}>\s*<a:latin typeface=")[^"]*',
                         rf"\g<1>{fonte}", xml)
        parte._blob = xml.encode("utf-8")

    # ------------------------------------------------------- primitivas
    def novo(self, fundo):
        self.s = self.prs.slides.add_slide(self.prs.slide_layouts[5])
        self.fundo = fundo
        pintura = self.s.background.fill
        pintura.solid()
        pintura.fore_color.rgb = cor(fundo)
        self.titulo_usado = False
        return self.s

    def sobre(self, fundo):
        """Cor do texto sobre um fundo."""
        return self.t["campo"] if fundo == self.t["tinta"] else self.t["tinta"]

    @property
    def pagina(self):
        return len(self.prs.slides)

    def texto(self, x, y, larg, alt, trechos, corpo, tinta=None, fonte=TEXTO,
              negrito=False, alinha="esq", ancora="topo", entrelinha=1.0,
              aperto=None, titulo=False, link=None, descricao=None):
        """Caixa de texto. `titulo=True` usa o título de verdade do slide,
        que aparece no modo de estrutura e nos leitores de tela."""
        if titulo and not self.titulo_usado:
            caixa, self.titulo_usado = self.s.shapes.title, True
            caixa.left, caixa.top = Inches(x), Inches(y)
            caixa.width, caixa.height = Inches(larg), Inches(alt)
            self.s.shapes._spTree.append(caixa._element)   # acima do gráfico
        else:
            caixa = self.s.shapes.add_textbox(Inches(x), Inches(y),
                                              Inches(larg), Inches(alt))
        quadro = caixa.text_frame
        quadro.word_wrap = True
        quadro.margin_left = quadro.margin_right = 0
        quadro.margin_top = quadro.margin_bottom = 0
        quadro.vertical_anchor = {"topo": MSO_ANCHOR.TOP,
                                  "meio": MSO_ANCHOR.MIDDLE,
                                  "base": MSO_ANCHOR.BOTTOM}[ancora]
        if aperto is None:
            aperto = APERTO if fonte == DISPLAY else 0
        paragrafos = trechos if isinstance(trechos, list) else [trechos]
        for i, conteudo in enumerate(paragrafos):
            p = quadro.paragraphs[0] if i == 0 else quadro.add_paragraph()
            # A Arial Black tem linha alta (1,41 do corpo). Em pontos exatos,
            # o PowerPoint e o LibreOffice dão a mesma distância.
            p.line_spacing = (Pt(round(corpo * ENTRELINHA)) if fonte == DISPLAY
                              else entrelinha)
            p.space_before = p.space_after = Pt(0)
            p.alignment = {"esq": PP_ALIGN.LEFT, "dir": PP_ALIGN.RIGHT,
                           "centro": PP_ALIGN.CENTER}[alinha]
            r = p.add_run()
            r.text = conteudo
            r.font.name = fonte
            r.font.size = Pt(corpo)
            r.font.bold = negrito
            r.font.color.rgb = cor(tinta or self.sobre(self.fundo))
            pr = r._r.get_or_add_rPr()
            pr.set("lang", "pt-BR")
            if aperto:
                pr.set("spc", str(round(aperto * corpo * 100)))
            if link and i == len(paragrafos) - 1:
                r.hyperlink.address = link
        return caixa

    def forma(self, tipo, x, y, larg, alt, preenche, descricao=""):
        f = self.s.shapes.add_shape(tipo, Inches(x), Inches(y),
                                    Inches(larg), Inches(alt))
        self._limpa(f, preenche, descricao)
        return f

    def _limpa(self, f, preenche, descricao=""):
        estilo = f._element.find(qn("p:style"))
        if estilo is not None:            # sem sombra nem borda do tema
            f._element.remove(estilo)
        f.fill.solid()
        f.fill.fore_color.rgb = cor(preenche)
        f.line.fill.background()
        f._element.nvSpPr.cNvPr.set("descr", descricao)

    @staticmethod
    def _decorativa(f):
        """Fio e filete: o leitor de tela passa direto."""
        dados = f._element.nvSpPr.cNvPr
        lista = dados.makeelement(qn("a:extLst"), {})
        ext = lista.makeelement(qn("a:ext"), {
            "uri": "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"})
        espaco = "http://schemas.microsoft.com/office/drawing/2017/decorative"
        ext.append(ext.makeelement(f"{{{espaco}}}decorative", {"val": "1"},
                                   nsmap={"adec": espaco}))
        lista.append(ext)
        dados.append(lista)
        return f

    def fio(self, x, y, larg, espessura=1.5):
        return self._decorativa(self.forma(
            MSO_SHAPE.RECTANGLE, x, y, larg, espessura / 72,
            self.sobre(self.fundo)))

    def numera(self):
        """Número de página no canto, em todas menos a capa."""
        for i, self.s in enumerate(self.prs.slides):
            if not i:
                continue
            fundo = str(self.s.background.fill.fore_color.rgb)
            caixa = self.texto(L - M - 1, 0.16, 1, 0.2, str(i + 1), 12,
                               self.sobre(fundo), alinha="dir")
            r = caixa._element.find(".//" + qn("a:r"))
            campo = r.makeelement(qn("a:fld"), {
                "id": "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}",
                "type": "slidenum"})
            campo.extend(list(r))
            r.getparent().replace(r, campo)

    def interroga(self, x, y, alt, preenche):
        """Interrogação desenhada: gancho em uma forma só, e o ponto."""
        raio = alt * 0.31
        traco = raio * 0.54
        dentro = raio - traco
        cx, cy = x + raio, y + raio
        fim = math.acos((traco / 2) / raio)
        base = y + 2 * raio + alt * 0.095
        arco = [(cx + raio * math.cos(a), cy + raio * math.sin(a))
                for a in (math.pi + (math.pi + fim) * i / 80
                          for i in range(81))]
        volta = [(cx + dentro * math.cos(a), cy + dentro * math.sin(a))
                 for a in (math.pi / 2 - 1.5 * math.pi * i / 80
                           for i in range(81))]
        pontos = (arco + [(cx + traco / 2, base), (cx - traco / 2, base),
                          (cx - traco / 2, cy + dentro)] + volta)
        escala = 914400
        traca = self.s.shapes.build_freeform(
            round(pontos[0][0] * escala), round(pontos[0][1] * escala), 1.0)
        traca.add_line_segments([(round(a * escala), round(b * escala))
                                 for a, b in pontos[1:]], close=True)
        self._limpa(traca.convert_to_shape(), preenche,
                    "Ponto de interrogação: a pergunta ainda aberta")
        self.ponto(x, y, alt, preenche)

    def ponto(self, x, y, alt, preenche):
        """O ponto da interrogação, sozinho e no mesmo lugar."""
        d = alt * 0.21
        self.forma(MSO_SHAPE.OVAL, x + alt * 0.31 - d / 2, y + alt - d, d, d,
                   preenche, "Ponto final: a pergunta respondida")

    # -------------------------------------------------- textos de apoio
    def fonte_curta(self, sl):
        nomes = []
        for fid in sl.get("fontes", []):
            f = self.fontes.get(fid)
            if f:
                quando = f.get("periodo", "")
                dito = f"{sl.get('unidade', '')} {nome_fonte(f)}"
                nomes.append(nome_fonte(f) + (
                    f" ({quando})" if quando and quando not in dito else ""))
        partes = []
        if nomes:
            partes.append(("Fontes: " if len(nomes) > 1 else "Fonte: ")
                          + "; ".join(nomes))
        if any(n.get("ilustrativo") for n in self.numeros
               if n.get("slide") == sl["id"]):
            partes.append("Números inventados para o exemplo")
        return ". ".join(partes)

    def notas(self, sl):
        """O que sai da tela não se perde: vai para as notas do slide."""
        blocos = []
        n = sl.get("numero", {})
        for chave in ("rotulo", "delta", "contexto"):
            if n.get(chave):
                blocos.append(n[chave])
        lateral = sl.get("lateral") or {}
        if lateral.get("bullets"):
            blocos.append((lateral.get("titulo", "Leitura") + ":\n")
                          + "\n".join(f"- {b}" for b in lateral["bullets"]))
        fontes = [self.fontes[i] for i in
                  sl.get("fontes", []) + sl.get("fontes_notas", [])
                  if i in self.fontes]
        if fontes:
            blocos.append("De onde vem:\n" + "\n".join(
                f"- {nome_fonte(f)}, {f.get('periodo', '')}. {f.get('url', '')}"
                .rstrip() for f in fontes))
        if blocos:
            self.s.notes_slide.notes_text_frame.text = "\n\n".join(blocos)

    def _ressalva(self, sl):
        """A frase que muda a leitura. Sem página de lacunas, ou na história
        ainda sem dados, diz também o que falta."""
        falta = [n["rotulo"] for n in self.numeros
                 if n.get("slide") == sl["id"] and n.get("faltante")]
        if self.spec["meta"].get("modo") not in ("fantasma", "slide_unico"):
            falta = []
        return ". ".join(x for x in (
            sl.get("ressalva"),
            "Dado necessário (?): " + "; ".join(falta) if falta else "") if x)

    def cabecalho(self, sl, larg=10.6, corpo=30, maximo=2, fonte=TEXTO):
        """Título que conclui, a ressalva que muda a leitura e, em letra
        menor, o que se mede e a fonte."""
        titulo = sl["titulo_acao"]
        if larg <= 9:
            maximo = max(maximo, 3)
        grita = fonte == DISPLAY
        aperto = APERTO if grita else 0
        while (len(linhas(titulo, corpo, larg, fonte, aperto)) > maximo
               and corpo > 22):
            corpo -= 1
        alt = (len(linhas(titulo, corpo, larg, fonte, aperto)) * corpo
               * (0.99 if grita else 1.16) / 72)
        self.texto(M, TOPO - (0.1 if grita else 0),
                   equilibra(titulo, corpo, larg, fonte, aperto), alt, titulo,
                   corpo, fonte=fonte, negrito=not grita,
                   entrelinha=0.98, titulo=True)
        y = TOPO + alt
        medida = ". ".join(p.rstrip(".") for p in (sl.get("unidade"),
                                                   self.fonte_curta(sl)) if p)
        ressalva = self._ressalva(sl)
        for escrito, letra, vao in ((ressalva, 17, 0.1),
                                    (medida, 12, 0.11)):
            if escrito:
                alt = len(linhas(escrito, letra, larg)) * letra * 1.2 / 72
                self.texto(M, y + vao, equilibra(escrito, letra, larg), alt,
                           escrito, letra)
                y += vao + alt
        return y

    # ------------------------------------------------- gráficos nativos
    def _limpa_grafico(self, graf, cheio=True):
        """Tira eixos, grades e molduras; a área do dado ocupa a caixa toda."""
        graf.has_title = graf.has_legend = False
        espaco = graf._chartSpace
        for antigo in espaco.findall(qn("c:spPr")):
            espaco.remove(antigo)

        def vazio(pai):
            sp = pai.makeelement(qn("c:spPr"), {})
            sp.append(sp.makeelement(qn("a:noFill"), {}))
            ln = sp.makeelement(qn("a:ln"), {})
            ln.append(ln.makeelement(qn("a:noFill"), {}))
            sp.append(ln)
            return sp
        espaco.find(qn("c:chart")).addnext(vazio(espaco))
        area = espaco.find(".//" + qn("c:plotArea"))
        area.append(vazio(area))
        if cheio:
            leiaute = area.find(qn("c:layout"))
            if leiaute is None:
                leiaute = area.makeelement(qn("c:layout"), {})
                area.insert(0, leiaute)
            for filho in list(leiaute):
                leiaute.remove(filho)
            manual = leiaute.makeelement(qn("c:manualLayout"), {})
            for tag, val in (("layoutTarget", "inner"), ("xMode", "edge"),
                             ("yMode", "edge"), ("x", "0"), ("y", "0"),
                             ("w", "1"), ("h", "1")):
                manual.append(manual.makeelement(qn(f"c:{tag}"), {"val": val}))
            leiaute.append(manual)
        for eixo in (graf.category_axis, graf.value_axis):
            eixo.has_major_gridlines = eixo.has_minor_gridlines = False
            eixo.major_tick_mark = eixo.minor_tick_mark = XL_TICK_MARK.NONE
            eixo.tick_label_position = XL_TICK_LABEL_POSITION.NONE
            eixo.format.line.fill.background()

    def _grafico(self, tipo, x, y, larg, alt, categorias, series, descricao):
        dados = CategoryChartData()
        dados.categories = categorias
        for nome, valores in series:
            dados.add_series(nome, valores)
        quadro = self.s.shapes.add_chart(tipo, Inches(x), Inches(y),
                                         Inches(larg), Inches(alt), dados)
        quadro._element.nvGraphicFramePr.cNvPr.set("descr", descricao)
        return quadro.chart

    @staticmethod
    def _pinta(alvo, preenche):
        alvo.format.fill.solid()
        alvo.format.fill.fore_color.rgb = cor(preenche)
        alvo.format.line.fill.background()

    def _numero(self, x, y, larg, corpo, escrito, tinta, alinha="esq"):
        """Número sobre o gráfico, em caixa de altura conhecida."""
        if alinha == "esq":
            larg = largura(escrito, corpo, DISPLAY, APERTO) * 1.07
        return self.texto(x, y, larg, corpo * 1.13 / 72,
                          escrito.replace(" ", "\u00a0"), corpo, tinta,
                          fonte=DISPLAY, alinha=alinha)

    @staticmethod
    def _escrito(dados, v):
        return (dados.get("prefixo", "")
                + fmt_num(v, dados.get("casas_decimais", 1))
                + dados.get("sufixo", ""))

    def faixas(self, y, alt, partes, descricao, em_pe=False):
        """Uma barra de margem a margem, cortada na proporção exata.
        partes: [(nome, valor, cor)]"""
        graf = self._grafico(XL_CHART_TYPE.COLUMN_STACKED_100 if em_pe
                             else XL_CHART_TYPE.BAR_STACKED_100, 0, y, L, alt,
                             [""], [(n, [v]) for n, v, _ in partes], descricao)
        self._limpa_grafico(graf)
        graf.plots[0].gap_width, graf.plots[0].overlap = 0, 100
        for serie, (_, _, c) in zip(graf.series, partes):
            self._pinta(serie, c)
        return graf

    # ---------------------------------------------------------- páginas
    def capa(self):
        m = self.spec["meta"]
        self.novo(self.t["campo"])
        titulo = m["titulo"].strip()
        pergunta = titulo.endswith("?")
        larg = 7.7 if pergunta else L - 2 * M
        frase = titulo.rstrip("?").rstrip() if pergunta else titulo
        corpo = corpo_manchete(frase, larg, 5.3, 100, 40)
        if pergunta:                      # o desenho faz a pontuação
            self.interroga(8.75, 0.55, 6.4, self.t["figura"])
        self.texto(M, 0.42, equilibra(frase, corpo, larg, DISPLAY, APERTO),
                   5.4, frase, corpo, fonte=DISPLAY,
                   titulo=True)
        pe = [x for x in (m.get("subtitulo"),
                          " · ".join(x for x in (m.get("cliente"),
                                                 m.get("data"),
                                                 m.get("autor")) if x)) if x]
        if pe:
            self.texto(M, 6.1, 7.9, 0.85, pe[:1], 20, negrito=True)
        if len(pe) > 1:
            self.texto(M, 6.62, 7.9, 0.4, pe[1], 12)

    def resposta(self):
        """A resposta logo na segunda página. A interrogação vira ponto."""
        frases = re.split(r"(?<=[.!?])\s+", self.spec["pensamento_governante"])
        curta, resto = frases[0].rstrip("."), " ".join(frases[1:]).rstrip(".")
        self.novo(self.t["figura"])
        pergunta = self.spec["meta"]["titulo"].strip().endswith("?")
        if pergunta:
            self.ponto(8.75, 0.55, 6.4, self.t["campo"])
        alt = 4.35 if resto else 6
        corpo = corpo_manchete(curta, L - 2 * M, alt, 88, 34)
        self.texto(M, 0.42, equilibra(curta, corpo, L - 2 * M, DISPLAY, APERTO),
                   alt, curta, corpo, fonte=DISPLAY,
                   titulo=True)
        if resto:
            menor = maior_corpo(resto, 7.9, 1.65, 24, 15, 1.2, TEXTO, 0)
            self.texto(M, 5.25, equilibra(resto, menor, 7.9), 1.7, resto,
                       menor, negrito=True, ancora="base", entrelinha=1.0)

    def resumo(self):
        itens = self.spec["sumario_executivo"][:6]
        self.novo(self.t["campo"])
        alt = (A - 2 * TOPO) / len(itens)
        corpo = min(maior_corpo(i["texto"], L - 2 * M, alt - 0.35, 32, 16,
                                1.16, TEXTO, 0) for i in itens)
        for k, item in enumerate(itens):
            y = TOPO + k * alt
            if k == len(itens) - 1 and k:  # a recomendação fecha em cor cheia
                self._decorativa(self.forma(MSO_SHAPE.RECTANGLE, 0, y, L,
                                            A - y, self.t["figura"]))
                y += 0.08
            else:
                self.fio(M, y, L - 2 * M)
            self.texto(M, y + 0.2, equilibra(item["texto"], corpo, L - 2 * M),
                       alt - 0.3, item["texto"], corpo, negrito=True,
                       titulo=(k == 0))

    def divisor(self, titulo):
        self.novo(self.t["figura"])
        corpo = maior_corpo(titulo, L - 2 * M, 5.8, 130, 44, 0.99)
        self.texto(M, 0.4, equilibra(titulo, corpo, L - 2 * M, DISPLAY, APERTO),
                   6, titulo, corpo, fonte=DISPLAY, titulo=True)

    def numero_grande(self, sl):
        """A tela é o todo. A cor ocupa exatamente a parte que o número diz."""
        n = sl["numero"]
        valor = n["valor"]
        lidas = porcentagens(valor)
        if n.get("parte") is not None:
            lidas = [float(n["parte"])]
        lidas = [p for p in lidas if 0 <= p <= 100]
        f, c = self.t["figura"], self.t["campo"]
        self.novo(c if lidas else f)
        if lidas and lidas[0] < 50:
            return self._parte_pequena(sl, lidas[0], lidas[-1])
        larg = L
        if lidas:
            p, topo = lidas[0], lidas[-1]
            partes = [("Parte do todo", p, f)]
            if topo > p:
                partes.append(("Até", round(topo - p, 4), self.t["meio"]))
            partes.append(("Resto", round(100 - topo, 4), c))
            self.faixas(0, A, partes, f"{valor} {n.get('rotulo', '')}: a cor "
                        "ocupa essa parte da tela")
            larg = L * p / 100
            if topo > p:
                ate = f"até {fmt_num(topo, 1 if topo % 1 else 0)}%"
                x = larg + 0.12
                self.texto(x, A - 0.75, max(L * (topo - p) / 100 - 0.15, 0.95),
                           0.35, ate, 18, negrito=True)
        util = max(larg - M - 0.35, 6.2)
        fim = self.cabecalho(sl, larg=min(util, 10.6))
        corpo = min(300, 72 * util * 0.98 / largura(valor, 72, DISPLAY, -0.05),
                    (A - 0.55 - fim) * 72 / 0.95)
        self.texto(M, A - 0.35 - corpo * 1.2 / 72,
                   largura(valor, corpo, DISPLAY, -0.05) * 1.07,
                   corpo * 1.2 / 72, valor.replace(" ", "\u00a0"), int(corpo),
                   fonte=DISPLAY, ancora="base", aperto=-0.05)

    def _parte_pequena(self, sl, parte, topo):
        """Menos da metade: a faixa fica no chão e o número dentro dela."""
        n = sl["numero"]
        valor, alt = n["valor"], A * parte / 100
        faixas = [("Parte do todo", parte, self.t["figura"])]
        if topo > parte:
            faixas.append(("Até", round(topo - parte, 4), self.t["meio"]))
        faixas.append(("Resto", round(100 - topo, 4), self.t["campo"]))
        self.faixas(0, A, faixas, f"{valor} {n.get('rotulo', '')}: a cor "
                    f"ocupa {fmt_num(parte, 1 if parte % 1 else 0)}% da "
                    "altura da tela", em_pe=True)
        fim = self.cabecalho(sl, larg=L - 2 * M, corpo=54, maximo=4,
                             fonte=DISPLAY)
        dentro = alt > 0.9
        cabe = int(72 * (L - 2 * M) * 0.97
                   / largura(valor, 72, DISPLAY, APERTO))
        corpo = min(200, cabe, int(alt * 72 * 0.78)) if dentro else min(
            260, cabe, max(40, int((A - alt - fim - 0.4) * 72 / 1.13)))
        meio = A - alt / 2 if dentro else A - alt - 0.15 - corpo * 0.4 / 72
        ocupa = largura(valor, corpo, DISPLAY, APERTO)
        self._numero(M, meio - corpo * 0.46 / 72, ocupa + 0.1, corpo, valor,
                     self.t["tinta"])
        rotulo, x = n.get("parte_rotulo"), M + ocupa + 0.45
        if rotulo and L - M - x > 2:
            letra = maior_corpo(rotulo, L - M - x, max(alt - 0.3, 0.9), 28, 14,
                                1.16, TEXTO, 0)
            caixa = max(alt, 0.9)
            self.texto(x, meio - caixa / 2, equilibra(rotulo, letra, L - M - x),
                       caixa, rotulo, letra,
                       negrito=True, ancora="meio")

    def _cores(self, dados, quantos):
        """Figura é o assunto; tinta é a comparação."""
        compara = set(dados.get("comparacao", []))
        return [self.t["tinta"] if i in compara else self.t["figura"]
                for i in range(quantos)]

    def partes(self, sl):
        """Partes de um todo: uma faixa de margem a margem."""
        dados = sl["dados"]
        nomes, valores = dados["categorias"], dados["series"][0]["valores"]
        self.novo(self.t["campo"])
        paleta = [self.t["figura"], self.t["tinta"], self.t["meio"]]
        cores = [paleta[i % 3] for i in range(len(nomes))]
        y = max(ZONA, self.cabecalho(sl) + 0.3)
        self.faixas(y, A - y, list(zip(nomes, valores, cores)),
                    "; ".join(f"{n}: {self._escrito(dados, v)}"
                              for n, v in zip(nomes, valores)))
        total, x = sum(valores), 0
        for i, (nome, v, c) in enumerate(zip(nomes, valores, cores)):
            larg = L * v / total
            recuo = M if i == 0 else 0.3
            util = max(larg - recuo - (0.45 if larg > 5 else 0.3), 0.3)
            escrito = self._escrito(dados, v)
            corpo = max(10, min(150, int(72 * util / largura(
                escrito, 72, DISPLAY, APERTO))))
            self._numero(x + recuo, y + 0.3, util + 0.1, corpo, escrito,
                         self.sobre(c))
            menor = corpo_nomes([nome], util, 1.05, 20 if larg > 2.6 else 16)
            self.texto(x + recuo, A - 1.45, util, 1.05, nome, menor,
                       self.sobre(c), negrito=True, ancora="base")
            x += larg

    def colunas(self, sl):
        """Colunas de tela cheia, sempre a partir do zero."""
        dados = sl["dados"]
        nomes, series = dados["categorias"], dados["series"]
        lidos = [v for s in series for v in s["valores"] if v is not None]
        if (len(series) > 1 or len(nomes) > 7 or min(lidos, default=0) < 0
                or corpo_nomes(nomes, L / len(nomes) - M - 0.1, 1, 16) < 12):
            return self.colunas_agrupadas(sl)
        valores = series[0]["valores"]
        self.novo(self.t["campo"])
        y = max(ZONA, self.cabecalho(sl) + 0.3)
        zona = A - y
        graf = self._grafico(
            XL_CHART_TYPE.COLUMN_CLUSTERED, 0, y, L, zona, nomes,
            [(series[0]["nome"], valores)],
            "; ".join(f"{n}: {self._escrito(dados, v)}"
                      for n, v in zip(nomes, valores)))
        self._limpa_grafico(graf)
        graf.plots[0].gap_width = 0
        existentes = [v for v in valores if v is not None]
        maximo = dados.get("maximo") or max(existentes, default=1) or 1
        graf.value_axis.minimum_scale = 0
        graf.value_axis.maximum_scale = maximo
        if dados.get("maximo"):           # o 100 à vista, em tom claro
            fundo = self._decorativa(self.forma(
                MSO_SHAPE.RECTANGLE, 0, y, L, zona,
                mistura(self.t["campo"], self.t["tinta"], 0.09)))
            graf_el = self.s.shapes[-2]._element
            graf_el.addprevious(fundo._element)
            self.texto(M, y + 0.14, 4, 0.3,
                       self._escrito({**dados, "casas_decimais": 0}, maximo),
                       16, negrito=True)
        larg = L / len(nomes)
        cores = self._cores(dados, len(nomes))
        recuo = 0.3 if len(nomes) > 2 else 0.45
        corpo = min([140] + [int(72 * (larg - M - 0.35) / largura(
            self._escrito(dados, v), 72, DISPLAY, APERTO))
            for v in existentes])
        alt_num = corpo * 1.13 / 72
        for i, (nome, v) in enumerate(zip(nomes, valores)):
            x = i * larg
            recuo_i = M if i == 0 else recuo
            util = larg - recuo_i - 0.2
            menor = corpo_nomes([n for n in nomes], larg - M - 0.1, 1,
                                20 if larg > 3 else 16)
            alt_nome = len(linhas(nome, menor, util)) * menor * 1.2 / 72
            if v is None:                 # dado que falta fica à vista
                self._numero(x + recuo_i, A - 3.2, util, 130, "?",
                             self.t["tinta"])
                self.texto(x + recuo_i, A - 0.35 - alt_nome, util, alt_nome,
                           nome, menor, self.t["tinta"], negrito=True)
                continue
            self._pinta(graf.series[0].points[i], cores[i])
            alt = zona * v / maximo
            dentro = alt > alt_num + alt_nome + 0.6
            nome_dentro = alt > alt_nome + 0.45
            topo = A - alt + 0.25 if dentro else (
                A - alt - alt_num - (0.05 if nome_dentro else alt_nome + 0.2))
            self._numero(x + recuo_i, topo, util, corpo,
                         self._escrito(dados, v),
                         self.sobre(cores[i]) if dentro else self.t["tinta"])
            self.texto(x + recuo_i,
                       A - 0.35 - alt_nome if nome_dentro
                       else A - alt - alt_nome - 0.12, util, alt_nome, nome,
                       menor, self.sobre(cores[i]) if nome_dentro
                       else self.t["tinta"], negrito=True, ancora="base")
            if i:                         # filete para separar vizinhas
                self._decorativa(self.forma(
                    MSO_SHAPE.RECTANGLE, x - 0.015, y, 0.03, zona,
                    self.t["campo"]))

    def _legenda(self, series, cores, y):
        x = M
        for s, c in zip(series, cores):
            self.forma(MSO_SHAPE.OVAL, x, y + 0.05, 0.2, 0.2, c)
            larg = largura(s["nome"], 16) + 0.15
            self.texto(x + 0.32, y, larg, 0.32, s["nome"], 16, negrito=True)
            x += larg + 0.75

    def colunas_agrupadas(self, sl):
        dados = sl["dados"]
        series, casas = dados["series"], dados.get("casas_decimais", 1)
        sufixo = dados.get("sufixo", "")
        self.novo(self.t["campo"])
        y = max(ZONA, self.cabecalho(sl) + 0.25)
        ordem = [self.t["figura"], self.t["tinta"], self.t["meio"]]
        cores = [ordem[i % 3] for i in range(len(series))]
        if len(series) > 1:
            self._legenda(series, cores, y)
        graf = self._grafico(XL_CHART_TYPE.COLUMN_CLUSTERED, M, y + 0.5,
                             L - 2 * M, A - y - 1.15, dados["categorias"],
                             [(s["nome"], s["valores"]) for s in series],
                             sl["titulo_acao"])
        self._limpa_grafico(graf)
        graf.plots[0].gap_width, graf.plots[0].overlap = 30, 0
        todos = [v for s in series for v in s["valores"] if v is not None]
        n = len(dados["categorias"])
        cada = (L - 2 * M) / n / (len(series) + 0.3)
        corpo = max(11, min(32, *[int(72 * (cada - 0.1) / largura(
            fmt_num(v, casas) + sufixo, 72, DISPLAY, APERTO)) for v in todos]))
        zona, base = A - y - 1.15, A - 0.65
        teto, piso = max(0, *todos) * 1.18, min(0, *todos)
        if not teto and not piso:
            teto = 1
        if piso:                          # espaço para o número embaixo
            livre = corpo * 1.3 / 72 / zona
            piso = (piso - livre * teto) / (1 - livre)
        graf.value_axis.minimum_scale = piso
        graf.value_axis.maximum_scale = teto
        for k, (s, serie, c) in enumerate(zip(series, graf.series, cores)):
            self._pinta(serie, c)
            serie.invert_if_negative = False
            for i, v in enumerate(s["valores"]):
                if v is not None:
                    x = M + (L - 2 * M) / n * i + cada * (k + 0.15)
                    ponta = base - zona * (v - piso) / (teto - piso)
                    ponta += 0.03 if v < 0 else -corpo * 1.3 / 72
                    self._numero(x, ponta, cada, corpo,
                                 fmt_num(v, casas) + sufixo, self.t["tinta"],
                                 "centro")
        passo = (L - 2 * M) / n
        letra = corpo_nomes(dados["categorias"], passo - 0.1, 0.45, 14)
        for i, nome in enumerate(dados["categorias"]):
            self.texto(M + i * passo + 0.05, A - 0.6, passo - 0.1, 0.5, nome,
                       letra, negrito=True, alinha="centro")

    def linha(self, sl):
        """Linha grossa, nome na ponta, valor no começo e no fim."""
        dados = sl["dados"]
        series, casas = dados["series"], dados.get("casas_decimais", 1)
        sufixo = dados.get("sufixo", "")
        self.novo(self.t["campo"])
        y = max(ZONA, self.cabecalho(sl) + 0.25)
        ordem = [self.t["figura"], self.t["tinta"], self.t["meio"]]
        cores = [ordem[i % 3] for i in range(len(series))]
        if len(series) > 1:
            self._legenda(series, cores, y)
            y += 0.4
        fim_de = [[v for v in s["valores"] if v is not None][-1:]
                  for s in series]
        vaga = max(largura(fmt_num(v[0], casas) + sufixo, 44, DISPLAY, APERTO)
                   for v in fim_de if v) * 1.07 + 0.35
        tela = L - 0.2 - vaga
        graf = self._grafico(XL_CHART_TYPE.LINE_MARKERS, 0.2, y, tela,
                             A - y - 0.6, dados["categorias"],
                             [(s["nome"], s["valores"]) for s in series],
                             sl["titulo_acao"])
        self._limpa_grafico(graf)
        todos = [v for s in series for v in s["valores"] if v is not None]
        folga = (max(0, *todos) - min(0, *todos)) * 0.24 or 1
        piso, teto = min(0, *todos), max(0, *todos) + folga
        graf.value_axis.minimum_scale = piso
        graf.value_axis.maximum_scale = teto
        zona, passo = A - y - 0.6, tela / len(dados["categorias"])
        pontas = []
        for s, serie, c in zip(series, graf.series, cores):
            serie.smooth = False
            serie.format.line.color.rgb = cor(c)
            serie.format.line.width = Pt(9)
            serie.marker.style = XL_MARKER_STYLE.CIRCLE
            serie.marker.size = 18
            serie.marker.format.fill.solid()
            serie.marker.format.fill.fore_color.rgb = cor(c)
            serie.marker.format.line.fill.background()
            presentes = [i for i, v in enumerate(s["valores"])
                         if v is not None]
            if not presentes:
                continue
            i, f = presentes[0], presentes[-1]
            comeco = s["valores"][i]
            embaixo = any(o["valores"][i] is not None
                          and o["valores"][i] > comeco for o in series)
            onde = y + zona * (teto - comeco) / (teto - piso)
            onde = min(onde + (0.2 if embaixo else -26 * 1.13 / 72 - 0.2),
                       A - 1.05)          # não cobre o ano
            self._numero(0.2 + (i + 0.5) * passo - 1, onde, 2, 26,
                fmt_num(comeco, casas) + sufixo, self.t["tinta"], "centro")
            pontas.append([y + zona * (teto - s["valores"][f]) / (teto - piso),
                           0.2 + (f + 0.5) * passo + 0.25,
                           fmt_num(s["valores"][f], casas) + sufixo])
        abaixo = 0                        # números do fim não se sobrepõem
        for onde, x, escrito in sorted(pontas):
            topo = max(onde - 0.36, abaixo)
            abaixo = topo + 0.66
            self._numero(x, topo, L - x, 44, escrito, self.t["tinta"])
        for i, nome in enumerate(dados["categorias"]):
            self.texto(0.2 + i * passo, A - 0.55, passo, 0.3, nome, 14,
                       negrito=True, alinha="centro")

    def lista(self, sl):
        """Passos ou condições: poucos, grandes, em cor cheia."""
        itens = sl.get("bullets", [])
        self.novo(self.t["figura"])
        titulo = sl["titulo_acao"]
        corpo = maior_corpo(titulo, L - 2 * M, 1.4, 44, 24, 0.99)
        altura = len(linhas(titulo, corpo, L - 2 * M, DISPLAY, APERTO))
        self.texto(M, 0.42, equilibra(titulo, corpo, L - 2 * M, DISPLAY,
                                      APERTO), altura * corpo * 0.99 / 72,
                   titulo, corpo, fonte=DISPLAY, titulo=True)
        y0 = 0.42 + altura * corpo * 0.99 / 72 + 0.45
        for escrito, menor in ((self._ressalva(sl), 17),
                               (self.fonte_curta(sl), 12)):
            if escrito:
                alt = len(linhas(escrito, menor, 11)) * menor * 1.2 / 72
                self.texto(M, y0 - 0.25, 11, alt, escrito, menor)
                y0 += alt + 0.1
        y0 = max(2.55, y0)
        alt = (A - 0.35 - y0) / max(1, len(itens))
        larg = L - 2 * M - 1.5
        letra = min([maior_corpo(b, larg, alt - 0.3, 28, 14, 1.16, TEXTO, 0)
                     for b in itens] or [24])
        numero = min(66, int(alt * 72 * 0.62))
        for i, b in enumerate(itens):
            y = y0 + i * alt
            self.fio(M, y, L - 2 * M)
            self.texto(M, y, 1.4, alt, str(i + 1), numero, fonte=DISPLAY,
                       ancora="meio")
            self.texto(M + 1.5, y, equilibra(b, letra, larg), alt, b, letra,
                       negrito=True,
                       ancora="meio")

    def declaracao(self, sl):
        """Uma frase sozinha, no escuro. É a pausa da apresentação."""
        self.novo(self.t["tinta"])
        y = TOPO
        if sl.get("chamada"):
            self.texto(M, y, L - 2 * M, 0.45, sl["chamada"], 24,
                       self.t["figura"], negrito=True)
            y += 0.7
        frase, apoio = sl["titulo_acao"], sl.get("apoio")
        alt = 5.6 - y if apoio else A - 0.7 - y
        corpo = corpo_manchete(frase, L - 2 * M, alt, 80, 32)
        self.texto(M, y, equilibra(frase, corpo, L - 2 * M, DISPLAY, APERTO),
                   alt, frase, corpo, fonte=DISPLAY,
                   titulo=True)
        fonte = self.fonte_curta(sl)
        if apoio:
            base = 6.55 if fonte else 6.95
            self.texto(M, base - 1.15, equilibra(apoio, 24, 10.5), 1.15, apoio,
                       24, negrito=True, ancora="base")
        if fonte:
            self.texto(M, 6.75, 10.5, 0.25, fonte, 12)

    def tabela(self, sl):
        tab = sl["tabela"]
        self.novo(self.t["campo"])
        y = max(ZONA, self.cabecalho(sl) + 0.35)
        larguras = tab.get("larguras") or [1] * len(tab["cabecalhos"])
        larg = [(L - 2 * M) * w / sum(larguras) for w in larguras]
        todas = [tab["cabecalhos"]] + tab["linhas"]
        alt = min(0.95, (A - 0.5 - y) / len(todas))
        quadro = self.s.shapes.add_table(
            len(todas), len(larg), Inches(M), Inches(y), Inches(L - 2 * M),
            Inches(alt * len(todas)))
        t = quadro.table
        for marca in ("first_row", "horz_banding"):
            setattr(t, marca, False)
        for j, w in enumerate(larg):
            t.columns[j].width = Inches(w)
        corpo = 20 if len(todas) <= 5 else 17 if len(todas) <= 7 else 14
        for i, linha in enumerate(todas):
            t.rows[i].height = Inches(alt)
            for j, conteudo in enumerate(linha):
                c = t.cell(i, j)
                c.text = str(conteudo)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                c.margin_left, c.margin_right = Inches(0.02), Inches(0.2)
                c.margin_top = c.margin_bottom = Inches(0.03)
                c.fill.background()
                for p in c.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.name = TEXTO
                        r.font.size = Pt(corpo if i else 14)
                        r.font.bold = i == 0 or j == 0
                        r.font.color.rgb = cor(self.t["tinta"])
                self._fio_celula(c, self.t["tinta"])

    @staticmethod
    def _fio_celula(celula, hexstr):
        pr = celula._tc.get_or_add_tcPr()
        for pos, lado in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
            ln = pr.makeelement(qn(lado), {"w": "19050" if lado == "a:lnB"
                                           else "0"})
            if lado == "a:lnB":
                solido = ln.makeelement(qn("a:solidFill"), {})
                solido.append(solido.makeelement(qn("a:srgbClr"),
                                                 {"val": hexstr}))
                ln.append(solido)
            else:
                ln.append(ln.makeelement(qn("a:noFill"), {}))
            pr.insert(pos, ln)

    def lacunas(self):
        """Todo dado que falta, numa página só, com a interrogação da capa."""
        faltam = [n["rotulo"] for n in self.numeros
                  if n.get("faltante") or (n.get("valor") is None
                                           and not n.get("formula"))]
        if not faltam or self.spec["meta"].get("lacunas") is False:
            return
        self.novo(self.t["campo"])
        self.interroga(8.75, 0.55, 6.4, self.t["figura"])
        titulo = self.spec["meta"].get("lacunas_titulo", "Ainda falta saber")
        corpo = maior_corpo(titulo, 7.6, 2.1, 66, 34, 0.99)
        altura = len(linhas(titulo, corpo, 7.6, DISPLAY, APERTO)) * corpo * 0.99 / 72
        self.texto(M, 0.42, equilibra(titulo, corpo, 7.6, DISPLAY, APERTO),
                   altura, titulo, corpo, fonte=DISPLAY,
                   titulo=True)
        y0 = max(2.6, 0.42 + altura + 0.45)
        mostra = faltam[:6] if len(faltam) <= 6 else faltam[:5] + [
            f"E mais {len(faltam) - 5}, na planilha de fontes"]
        alt = min(1.5, (A - 0.5 - y0) / len(mostra))
        letra = min(maior_corpo(f, 7.5, alt - 0.3, 24, 13, 1.16, TEXTO, 0)
                    for f in mostra)
        for i, f in enumerate(mostra):
            self.fio(M, y0 + i * alt, 7.5)
            self.texto(M, y0 + i * alt + 0.17, equilibra(f, letra, 7.5),
                       alt - 0.25, f, letra,
                       negrito=True)
        self.s.notes_slide.notes_text_frame.text = (
            "Dados que a apresentação não tem. A lista completa está na "
            "planilha de fontes.\n" + "\n".join(f"- {f}" for f in faltam))

    def proximos_passos(self):
        """O primeiro passo é o pedido: ocupa a tela. Os outros vêm depois."""
        passos = self.spec.get("proximos_passos", [])
        if not passos:
            return
        self.novo(self.t["figura"])
        self.s.notes_slide.notes_text_frame.text = "\n".join(
            f"- {p['acao']}: {p.get('responsavel', '')}, {p.get('prazo', '')}"
            .rstrip(" ,:") for p in passos)
        agora, depois = passos[0], passos[1:5]
        alt = 3.5 if depois else 5.6
        corpo = corpo_manchete(agora["acao"], L - 2 * M, alt, 80, 32)
        self.texto(M, 0.42, equilibra(agora["acao"], corpo, L - 2 * M,
                                      DISPLAY, APERTO), alt, agora["acao"],
                   corpo, fonte=DISPLAY, titulo=True)
        quem = ", ".join(x for x in (agora.get("responsavel"),
                                     agora.get("prazo")) if x)
        usado = len(linhas(agora["acao"], corpo, L - 2 * M, DISPLAY, APERTO))
        self.texto(M, 0.42 + usado * corpo * 0.99 / 72 + 0.12, 8, 0.45, quem,
                   24, negrito=True)
        if not depois:
            return
        vao = 0.4
        larg = (L - 2 * M - vao * (len(depois) - 1)) / len(depois)
        y = 4.95
        for i, p in enumerate(depois):
            x = M + i * (larg + vao)
            self.fio(x, y, larg)
            self.texto(x, y + 0.14, larg, 0.45, p.get("prazo", ""), 24,
                       fonte=DISPLAY)
            letra = 18 if len(depois) < 4 else 15
            self.texto(x, y + 0.68, equilibra(p["acao"], letra, larg), 0.9,
                       p["acao"], letra, negrito=True)
            self.texto(x, A - 0.62, larg, 0.3, p.get("responsavel", ""), 14)

    def apendice_fontes(self):
        fontes = self.spec.get("fontes", [])
        for inicio in range(0, len(fontes), 9):
            grupo = fontes[inicio:inicio + 9]
            self.novo(self.t["campo"])
            self.texto(M, 0.42, 9, 0.9, "Fontes", 44, fonte=DISPLAY, titulo=True)
            colunas = 3 if len(grupo) > 4 else 2
            por_coluna = math.ceil(len(grupo) / colunas)
            vao = 0.45
            larg = (L - 2 * M - vao * (colunas - 1)) / colunas
            alt = 4.9 / por_coluna
            for i, f in enumerate(grupo):
                x = M + (i // por_coluna) * (larg + vao)
                y = 1.95 + (i % por_coluna) * alt
                self.fio(x, y, larg)
                n = len(linhas(nome_fonte(f), 15, larg))
                self.texto(x, y + 0.13, larg, n * 0.25, nome_fonte(f), 15,
                           negrito=True)
                lido = f"lido em {f['acesso']}" if f.get("acesso") else ""
                resto = [", ".join(t for t in (f.get("periodo"), lido) if t)]
                site = re.sub(r"^https?://(www\.)?", "",
                              f.get("url", "")).split("/")[0]
                na_tela = {i for sl in self.spec["slides"]
                           for i in sl.get("fontes", [])}
                if f["id"] not in na_tela:
                    resto[0] = (resto[0] + ", só nas notas").lstrip(", ")
                if site:
                    resto.append(site)
                if resto:
                    self.texto(x, y + 0.2 + n * 0.25, larg, 0.5, resto, 12,
                               link=f.get("url") or None)

    # ---------------------------------------------------------- montagem
    def conteudo(self, sl):
        tipo = sl["tipo"]
        valores = [v for s in sl.get("dados", {}).get("series", [])
                   for v in s["valores"]]
        if valores and not any(v is not None for v in valores):
            if len(sl["dados"]["series"]) > 1 or len(valores) > 7:
                self.numero_grande({**sl, "numero": {"valor": "?"}})
            else:                         # um "?" por categoria
                self.colunas(sl)
        elif tipo == "grafico_barras" and sl["dados"].get("partes"):
            self.partes(sl)
        else:
            {"grafico_barras": self.colunas, "grafico_linha": self.linha,
             "numero_grande": self.numero_grande, "tabela": self.tabela,
             "bullets": self.lista, "declaracao": self.declaracao}[tipo](sl)
        self.notas(sl)
        self.pagina_de[sl["id"]] = self.pagina

    def montar(self):
        meta = self.spec["meta"]
        if meta.get("modo") == "slide_unico":
            self.conteudo(self.spec["slides"][0])
            return self.prs
        self.capa()
        self.resposta()
        self.resumo()
        divide = meta.get("divisores")
        if divide is None:
            divide = len(self.spec["slides"]) >= 10
        atual = None
        for sl in self.spec["slides"]:
            if divide and sl.get("secao") and sl["secao"] != atual:
                atual = sl["secao"]
                self.divisor(self.secoes[atual])
            self.conteudo(sl)
        self.lacunas()
        self.proximos_passos()
        self.apendice_fontes()
        self.numera()
        return self.prs
