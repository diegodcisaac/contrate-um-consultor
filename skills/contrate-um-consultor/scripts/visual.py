"""Sistema visual do contrate-um-consultor: temas, medidas e composições.

O módulo desenha; quem decide o conteúdo é o storyline.json. Cada composição
existe para uma relação entre dados (ranking, antes e depois, parte do todo,
incerteza, escolha). O catálogo está em references/composicoes.md.

Medidas em polegadas. Página de 13,333 x 7,5. Código original.
"""
import math
import re
import unicodedata

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_LABEL_POSITION,
                             XL_MARKER_STYLE, XL_TICK_LABEL_POSITION,
                             XL_TICK_MARK)
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ------------------------------------------------------------------ temas
# Uma família escura (fundos, texto e tons de contexto) e uma cor de
# conclusão. A cor de conclusão tem três valores: preenchimento em fundo
# claro, preenchimento em fundo escuro e texto em fundo claro. "sobre" é a
# letra que vai em cima dela. Todo texto tem contraste mínimo de 4,5:1.
TEMAS = {
    "azul_noturno": {"escuro": "0A2342", "destaque": "00A08F",
                     "destaque_escuro": "2FE3C6", "destaque_texto": "00776B",
                     "sobre": "0A2342"},
    "grafite": {"escuro": "16171B", "destaque": "DB2B26",
                "destaque_escuro": "FF5A4F", "destaque_texto": "C4211D",
                "sobre": "FFFFFF"},
    "verde_mata": {"escuro": "0C3B2A", "destaque": "F26A1B",
                   "destaque_escuro": "FF9345", "destaque_texto": "B84600",
                   "sobre": "062217"},
}
FONTE = "Arial"

PAG_L, PAG_A = 13.333, 7.5
M = 0.6                       # margem lateral
UTIL = PAG_L - 2 * M
COL_NOTA = 3.35               # coluna de leitura à direita
X_NOTA = PAG_L - M - COL_NOTA
CORPO_L = X_NOTA - M - 0.5    # largura do exhibit quando há leitura ao lado
TOPO, BASE = 2.55, 6.68       # corpo do slide
RODAPE = 7.0

GRAUS = {"fato": "Fato", "inferencia": "Inferência", "aposta": "Aposta",
         "falta": "Falta saber"}

# ------------------------------------------------------- medida de texto
# Larguras da Arial em milésimos do corpo. Servem para escolher o tamanho
# da letra e avisar quando um texto não cabe, sem depender de fonte
# instalada na máquina.
_N = {191: "'", 222: "ijl", 260: "|", 278: " !,/.:;I[]ft", 333: "()-r·",
      355: '"', 389: "*", 500: "Jcksvxyz", 549: "÷",
      556: "#$0123456789?L_abdeghnopqu–", 584: "+<=>×", 611: "FTZ",
      667: "&ABEKPSVXY", 722: "CDHNRUw", 778: "GOQ", 833: "Mm", 889: "%",
      944: "W", 1015: "@"}
_B = {238: "'", 278: " ,./Iijl", 280: "|", 333: "!()-:;[]ft·", 389: "*r",
      474: '"', 500: "z", 549: "÷", 556: "#$0123456789J_aceksvxy–",
      584: "+<=>×", 611: "?FLTZbdghnopqu", 667: "EPSVXY",
      722: "&ABCDHKNRU", 778: "GOQw", 833: "M", 889: "%m", 944: "W",
      975: "@"}
_LARG = [{c: w for w, cs in t.items() for c in cs} for t in (_N, _B)]


def largura(texto, pt, negrito=False, aperto=0.0):
    """Largura estimada de uma linha, em polegadas. aperto em pontos."""
    tab = _LARG[1 if negrito else 0]
    total = 0
    for c in texto.replace("\u00a0", " "):
        base = unicodedata.normalize("NFD", c)[0]
        total += tab.get(base, 600)
    return total / 1000 * pt / 72 + len(texto) * aperto / 72


def _limpo(texto):
    return texto.replace("**", "")


def gruda(texto):
    """Número e unidade não se separam na quebra de linha."""
    texto = re.sub(r"(R\$|US\$|p\.) (?=[\d?])", "\\1\u00a0", texto)
    return re.sub(r"(\d) (?=(?:mil|milhão|milhões|bilhão|bilhões|trilhão|"
                  r"trilhões|bi|mi|p\.p\.|vezes|pontos?|dias|meses)\b)",
                  "\\1\u00a0", texto)


def linhas_de(texto, larg, pt, negrito=False, aperto=0.0):
    """Quantas linhas o texto ocupa numa caixa com essa largura."""
    total = 0
    for par in gruda(_limpo(texto)).split("\n"):
        atual, n = 0.0, 1
        esp = largura(" ", pt, negrito, aperto)
        for palavra in par.split(" "):
            w = largura(palavra, pt, negrito, aperto)
            if w > larg:             # palavra maior que a caixa quebra no meio
                n += int(w / larg)
            if atual and atual + esp + w > larg * 0.985:
                n, atual = n + 1, w
            else:
                atual = atual + (esp if atual else 0) + w
        total += n
    return total


def altura(texto, larg, pt, negrito=False, entrelinha=1.0, aperto=0.0):
    return linhas_de(texto, larg, pt, negrito, aperto) \
        * pt * 1.17 * entrelinha / 72


def cabe(texto, larg, alt, maximo, minimo, negrito=False, entrelinha=1.0,
         max_linhas=None, aperto=0.0):
    """Maior corpo de letra que cabe na caixa, entre maximo e minimo."""
    pt = maximo
    while pt > minimo:
        n = linhas_de(texto, larg, pt, negrito, aperto)
        maior = max(largura(p, pt, negrito, aperto)
                    for p in re.split(r"[ \n]", gruda(_limpo(texto))))
        if (altura(texto, larg, pt, negrito, entrelinha, aperto) <= alt
                and (not max_linhas or n <= max_linhas) and maior <= larg):
            return pt
        pt -= 0.5 if pt <= 30 else 2
    return minimo


def equilibra(texto, larg, pt, negrito=True, aperto=0.0):
    """Largura que evita uma palavra sozinha na segunda linha."""
    if linhas_de(texto, larg, pt, negrito, aperto) != 2:
        return larg
    total = largura(_limpo(texto), pt, negrito, aperto)
    if total - larg > larg * 0.42:
        return larg
    alvo = total * 0.52
    while alvo < larg and linhas_de(texto, alvo, pt, negrito, aperto) > 2:
        alvo += 0.05
    return min(alvo + 0.12, larg)


# ------------------------------------------------------------------ cores
def rgb(h):
    return RGBColor.from_string(h)


def mistura(frente, percentual, fundo="FFFFFF"):
    canais = []
    for i in (0, 2, 4):
        f, b = int(frente[i:i + 2], 16), int(fundo[i:i + 2], 16)
        canais.append(round(b + (f - b) * percentual / 100))
    return "".join(f"{c:02X}" for c in canais)


def br(valor, casas=1):
    if valor is None:
        return "?"
    s = f"{valor:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


class Visual:
    def __init__(self, spec, tema):
        self.spec = spec
        t = TEMAS[tema]
        e = t["escuro"]
        self.fonte = (spec["meta"].get("fonte") or FONTE)
        self.claro = {
            "nome": "claro", "fundo": "FFFFFF", "tinta": e,
            "suave": mistura(e, 69), "linha": mistura(e, 16),
            "contexto": mistura(e, 28), "contexto2": mistura(e, 42),
            "palido": mistura(e, 7), "destaque": t["destaque"],
            "destaque_texto": t["destaque_texto"],
            "sobre_destaque": t["sobre"],
        }
        d = t["destaque_escuro"]
        self.escuro = {
            "nome": "escuro", "fundo": e, "tinta": "FFFFFF",
            "suave": mistura("FFFFFF", 70, e),
            "linha": mistura("FFFFFF", 24, e),
            "contexto": mistura("FFFFFF", 26, e),
            "contexto2": mistura("FFFFFF", 48, e),
            "palido": mistura("FFFFFF", 7, e), "destaque": d,
            "destaque_texto": d, "sobre_destaque": e,
        }
        self.p = self.claro
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = (Inches(PAG_L),
                                                       Inches(PAG_A))
        for rel in self.prs.slide_master.part.rels.values():
            if rel.reltype.endswith("/theme"):
                # link usa a cor de texto do tema, e o tema padrão é azul
                rel.target_part._blob = re.sub(
                    rb"(<a:(?:hlink|folHlink)>\s*<a:srgbClr val=\")[0-9A-F]{6}",
                    lambda m: m.group(1) + t["destaque_texto"].encode(),
                    rel.target_part.blob)
        self.pagina = 0
        self.avisos = []
        self.onde = ""

    # -------------------------------------------------------- primitivas
    def novo(self, tom="claro"):
        self.p = self.escuro if tom == "escuro" else self.claro
        s = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        f = s.background.fill
        f.solid()
        f.fore_color.rgb = rgb(self.p["fundo"])
        self.pagina += 1
        return s

    def txt(self, s, x, y, w, h, conteudo, pt=13, negrito=False, cor=None,
            alinha="e", ancora="t", entrelinha=1.0, aperto=0.0, link=None,
            confere=True, nome=None, apos=None):
        """Caixa de texto. **negrito** funciona dentro da frase."""
        cx = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if nome:
            cx.name = nome
        tf = cx.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = 0
        tf.margin_bottom = 0
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE,
                              "b": MSO_ANCHOR.BOTTOM}[ancora]
        cor = cor or self.p["tinta"]
        conteudo = gruda(str(conteudo))
        for i, par in enumerate(conteudo.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = {"e": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER,
                           "d": PP_ALIGN.RIGHT}[alinha]
            p.line_spacing = entrelinha
            for j, parte in enumerate(re.split(r"\*\*", par)):
                if not parte:
                    continue
                r = p.add_run()
                r.text = parte
                r.font.name = self.fonte
                r.font.size = Pt(pt)
                r.font.bold = negrito or j % 2 == 1
                r.font.color.rgb = rgb(cor)
                if aperto:
                    r._r.get_or_add_rPr().set("spc", str(int(aperto * 100)))
                if link:
                    r.hyperlink.address = link
                    # o tema pinta link de azul; a cor da frase vence
                    r.font.color.rgb = rgb(cor)
        if apos:                     # crédito no mesmo fluxo do texto
            extra, pt_e, cor_e = apos
            p = tf.add_paragraph()
            p.space_before = Pt(5)
            r = p.add_run()
            r.text = extra
            r.font.name, r.font.size = self.fonte, Pt(pt_e)
            r.font.color.rgb = rgb(cor_e)
        if confere:
            real = altura(conteudo, w, pt, negrito, entrelinha, aperto)
            if real > h + 0.06:
                self.avisos.append(
                    f"{self.onde}: texto passa da caixa em "
                    f"{real - h:.2f} pol: \"{_limpo(str(conteudo))[:60]}\"")
        return cx

    def forma(self, s, x, y, w, h, cor=None, borda=None, esp=1.0,
              tipo=MSO_SHAPE.RECTANGLE, nome=None):
        f = s.shapes.add_shape(tipo, Inches(x), Inches(y), Inches(w),
                               Inches(h))
        if nome:
            f.name = nome
        if cor:
            f.fill.solid()
            f.fill.fore_color.rgb = rgb(cor)
        else:
            f.fill.background()
        if borda:
            f.line.color.rgb = rgb(borda)
            f.line.width = Pt(esp)
        else:
            f.line.fill.background()
        for ref in f._element.iter(qn("a:effectRef")):
            ref.set("idx", "0")
        return f

    def linha(self, s, x1, y1, x2, y2, cor=None, esp=0.75, traco=None):
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1),
                                   Inches(y1), Inches(x2), Inches(y2))
        c.line.color.rgb = rgb(cor or self.p["linha"])
        c.line.width = Pt(esp)
        for ref in c._element.iter(qn("a:effectRef")):
            ref.set("idx", "0")
        if traco:
            ln = c.line._get_or_add_ln()
            d = ln.makeelement(qn("a:prstDash"), {"val": traco})
            ln.append(d)
        return c

    def poligono(self, s, pontos, cor, nome=None):
        fb = s.shapes.build_freeform(Inches(pontos[0][0]),
                                     Inches(pontos[0][1]), scale=1.0)
        fb.add_line_segments([(Inches(a), Inches(b)) for a, b in pontos[1:]],
                             close=True)
        f = fb.convert_to_shape()
        f.fill.solid()
        f.fill.fore_color.rgb = rgb(cor)
        f.line.fill.background()
        for ref in f._element.iter(qn("a:effectRef")):
            ref.set("idx", "0")
        if nome:
            f.name = nome
        return f

    def quadrados(self, s, x, y, passo, celulas, cor, folga=0.22, nome=None,
                  parcial=None):
        """Várias células quadradas numa forma só (editável como forma)."""
        if not celulas:
            return None
        parcial = parcial or {}
        cols = max(c for c, _ in celulas) + 1
        lins = max(l for _, l in celulas) + 1
        u = 1000
        lado = int(u * (1 - folga))
        rec = int(u * folga / 2)
        caminho = []
        for c, l in celulas:
            a, b = c * u + rec, l * u + rec
            # (início, fim) da fração do quadrado, na vertical, de baixo
            i0, i1 = parcial.get((c, l), (0, 1))
            t0, t1 = b + int(lado * (1 - i1)), b + int(lado * (1 - i0))
            pts = [(a, t0), (a + lado, t0), (a + lado, t1), (a, t1)]
            caminho.append(
                f'<a:moveTo><a:pt x="{pts[0][0]}" y="{pts[0][1]}"/></a:moveTo>'
                + "".join(f'<a:lnTo><a:pt x="{px}" y="{py}"/></a:lnTo>'
                          for px, py in pts[1:]) + "<a:close/>")
        f = self.forma(s, x, y, cols * passo, lins * passo, cor, nome=nome)
        geo = f._element.spPr.find(qn("a:prstGeom"))
        novo = parse_xml(
            '<a:custGeom xmlns:a="http://schemas.openxmlformats.org/'
            'drawingml/2006/main"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
            '<a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
            f'<a:path w="{cols * u}" h="{lins * u}">{"".join(caminho)}'
            "</a:path></a:pathLst></a:custGeom>")
        geo.addprevious(novo)
        f._element.spPr.remove(geo)
        return f

    def marca_grau(self, s, x, y, grau, lado=0.15):
        """O quadrado diz o que a frase é: cheio = fato, meio = inferência,
        vazado = aposta, com interrogação = falta saber."""
        c = self.p["destaque_texto"]
        if grau == "fato":
            self.forma(s, x, y, lado, lado, c)
        elif grau == "inferencia":
            self.forma(s, x, y, lado, lado, None, c, 1)
            self.forma(s, x, y, lado / 2, lado, c)
        elif grau == "aposta":
            self.forma(s, x, y, lado, lado, None, c, 1.25)
        elif grau == "falta":
            self.txt(s, x - 0.03, y - 0.055, lado + 0.1, 0.22, "?", 13, True,
                     c, confere=False)

    # --------------------------------------------------- moldura do slide
    def trilha(self, s, secao):
        """Diz em que parte da história o leitor está."""
        x, y = M, 0.40
        secs = self.spec.get("secoes", [])
        for sec in secs:
            nome = sec.get("curto") or sec["titulo"]
            if len(secs) > 1 and not sec.get("curto"):
                nome = nome if len(nome) <= 24 else nome[:22].rstrip() + "…"
            ativo = sec["id"] == secao
            if ativo:
                self.forma(s, x, y + 0.03, 0.11, 0.11, self.p["destaque"])
                x += 0.19
            w = largura(nome, 10.5, ativo) + 0.08
            self.txt(s, x, y - .015, w + 0.1, 0.22, nome, 10.5, ativo,
                     self.p["tinta"] if ativo else self.p["suave"])
            x += w + 0.27

    def moldura(self, s, sl, secao=None, larg=11.3):
        self.trilha(s, secao if secao is not None else sl.get("secao"))
        titulo = sl["titulo_acao"]
        pt = cabe(titulo, larg, 1.02, 28, 22, True, 0.96, 2, -0.45)
        larg = equilibra(titulo, larg, pt, True, -0.45)
        self.txt(s, M, 0.80, larg, 1.02, titulo, pt, True, entrelinha=0.96,
                 aperto=-0.45, nome="Título")
        fim = 0.80 + altura(titulo, larg, pt, True, 0.96, -0.45)
        un = sl.get("subtitulo") or sl.get("unidade")
        if un:
            if "**" not in un and "," in un:
                a, b = un.split(",", 1)
                un = f"**{a}**,{b}"
            self.txt(s, M, fim + 0.10, UTIL, 0.26, un, 12, False,
                     self.p["suave"], nome="Unidade")

    def rodape(self, s, sl=None, cor=None):
        cor = cor or self.p["suave"]
        partes = []
        if sl:
            nomes = []
            for fid in sl.get("fontes", []):
                f = self.fontes.get(fid)
                if f:
                    nomes.append(f["nome"] + (f" ({f['periodo']})"
                                              if f.get("periodo") else ""))
            if nomes:
                partes.append("Fonte: " + "; ".join(nomes) + ".")
            do_slide = [n for n in self.numeros
                        if n.get("slide") == sl.get("id")]
            if self.eixo_cortado(sl):
                partes.append("O eixo não começa em zero.")
            if any(n.get("ilustrativo") for n in do_slide):
                partes.append("Números ilustrativos, caso fictício.")
        nota = " ".join(partes)
        if nota:
            pt = cabe(nota, 11.0, 0.32, 9, 7.5, max_linhas=2)
            self.txt(s, M, RODAPE - 0.02, 11.0, 0.32, nota, pt, cor=cor,
                     nome="Fonte")
        self.txt(s, PAG_L - M - 0.8, RODAPE - 0.02, 0.8, 0.2,
                 str(self.pagina), 9, True, cor, "d")

    @staticmethod
    def eixo_cortado(sl):
        """Linha, inclinação e intervalo ampliam a diferença: o slide avisa."""
        d = sl.get("dados") or {}
        if sl.get("tipo") not in ("linha", "grafico_linha", "inclinacao",
                                  "intervalo"):
            return False
        return d.get("minimo") != 0

    def leitura(self, s, sl, x=X_NOTA, y=TOPO, w=COL_NOTA, h=BASE - TOPO,
                colunas=1):
        """Leitura do exhibit, com o grau de certeza de cada frase."""
        notas = self.notas(sl)
        if not notas:
            return
        rec = 0.24
        if colunas == 1:
            larg = w - rec
        else:
            colunas = min(colunas, len(notas))
            vao = 0.45
            larg = (w - vao * (colunas - 1)) / colunas - rec
        textos = []
        for n in notas:
            g = n.get("grau")
            pre = "" if g in (None, "fato") else f"**{GRAUS[g]}.** "
            textos.append(pre + n["texto"])

        def total(pt):
            hs = [altura(t, larg, pt, False, 1.10) for t in textos]
            return sum(hs) + 0.21 * (len(hs) - 1) if colunas == 1 else max(hs)
        pt = 13.0
        while pt > 11 and total(pt) > h:
            pt -= 0.5
        cy = y
        for i, (n, t) in enumerate(zip(notas, textos)):
            cx = x if colunas == 1 else x + i * (larg + rec + 0.45)
            alt = altura(t, larg, pt, False, 1.10)
            self.marca_grau(s, cx, cy + pt * 0.0033, n.get("grau") or "fato")
            self.txt(s, cx + rec, cy, larg, max(alt, 0.2), t, pt,
                     entrelinha=1.10, nome="Leitura")
            if colunas == 1:
                cy += alt + 0.21
        if total(pt) > h + 0.06:
            self.avisos.append(f"{self.onde}: leitura passa da área em "
                               f"{total(pt) - h:.2f} pol")

    def notas(self, sl):
        if sl.get("leitura"):
            return sl["leitura"]
        lat = sl.get("lateral")
        if not lat:
            return []
        notas = []
        for b in lat.get("bullets", []):
            g = "fato"
            for chave, marca in (("inferencia", "inferência"),
                                 ("aposta", "aposta"),
                                 ("aposta", "hipótese"),
                                 ("falta", "dado necessário")):
                if b.lower().startswith(marca):
                    g = chave
                    b = re.sub(r"^[^:.]*[:.]\s*", "", b)
                    b = b[:1].upper() + b[1:]
                    break
            notas.append({"grau": g, "texto": b})
        return notas

    def area(self, sl):
        """Exhibit à esquerda e leitura à direita, ou leitura embaixo."""
        notas = self.notas(sl)
        if not notas:
            return (M, TOPO, UTIL, BASE - TOPO), None
        if sl.get("leitura_posicao") == "abaixo":
            n = len(notas)
            larg = (UTIL - 0.45 * (n - 1)) / n - 0.24
            alt = max(altura(("" if x.get("grau") in (None, "fato") else
                              GRAUS[x["grau"]] + ". ") + x["texto"], larg,
                             12.5, False, 1.1) for x in notas)
            alt = min(alt, 1.5)
            return ((M, TOPO, UTIL, BASE - TOPO - alt - 0.40),
                    dict(x=M, y=BASE - alt, w=UTIL, h=alt + 0.02, colunas=n))
        return (M, TOPO, CORPO_L, BASE - TOPO), {}

    # --------------------------------------------------- gráficos nativos
    def _limpa_grafico(self, graf, area=None):
        """Sem moldura, sem grade; área de plotagem em posição exata."""
        esp = graf._chartSpace
        ns = ('xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/'
              'chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/'
              '2006/main"')
        vazio = ("<a:noFill/><a:ln><a:noFill/></a:ln>")
        for el in esp.findall(qn("c:spPr")):
            esp.remove(el)
        sp = parse_xml(f"<c:spPr {ns}>{vazio}</c:spPr>")
        esp.find(qn("c:chart")).addnext(sp)
        plot = esp.find(".//" + qn("c:plotArea"))
        for el in plot.findall(qn("c:spPr")):
            plot.remove(el)
        plot.append(parse_xml(f"<c:spPr {ns}>{vazio}</c:spPr>"))
        if area:
            for el in plot.findall(qn("c:layout")):
                plot.remove(el)
            x, y, w, h = area
            plot.insert(0, parse_xml(
                f'<c:layout {ns}><c:manualLayout><c:layoutTarget val="inner"/>'
                f'<c:xMode val="edge"/><c:yMode val="edge"/>'
                f'<c:x val="{x:.5f}"/><c:y val="{y:.5f}"/>'
                f'<c:w val="{w:.5f}"/><c:h val="{h:.5f}"/>'
                f"</c:manualLayout></c:layout>"))

    def _formato(self, casas, prefixo="", sufixo=""):
        """Formato do Excel com idioma pt-BR (416), para sair vírgula."""
        f = "#,##0" + ("." + "0" * casas if casas else "")
        return "[$-416]" + (f'"{prefixo}"' if prefixo else "") + f \
            + (f'"{sufixo}"' if sufixo else "")

    def _rotulos(self, serie, formato, pt, cor, negrito=False,
                 pos=XL_LABEL_POSITION.OUTSIDE_END):
        serie.has_data_labels = True
        r = serie.data_labels
        r.show_value = True
        r.font.size, r.font.name, r.font.bold = Pt(pt), self.fonte, negrito
        r.font.color.rgb = rgb(cor)
        r.number_format, r.number_format_is_linked = formato, False
        r.position = pos

    def _rotulo_ponto(self, ponto, formato, pt, cor, negrito, pos,
                      nome_serie=False):
        """Rótulo nativo de um ponto só, ligado ao valor da planilha."""
        r = ponto.data_label
        r.position = pos
        r.font.size, r.font.name, r.font.bold = Pt(pt), self.fonte, negrito
        r.font.color.rgb = rgb(cor)
        d = r._dLbl
        for tag in ("c:numFmt",):
            for el in d.findall(qn(tag)):
                d.remove(el)
        nf = d.makeelement(qn("c:numFmt"), {"formatCode": formato,
                                            "sourceLinked": "0"})
        d.find(qn("c:idx")).addnext(nf)
        if nome_serie:
            d.find(qn("c:showSerName")).set("val", "1")
            sep = d.makeelement(qn("c:separator"), {})
            sep.text = "  "
            d.append(sep)

    def _eixo_cat(self, eixo, pt=12, cor=None):
        eixo.has_major_gridlines = False
        eixo.major_tick_mark = eixo.minor_tick_mark = XL_TICK_MARK.NONE
        eixo.tick_labels.font.size = Pt(pt)
        eixo.tick_labels.font.name = self.fonte
        eixo.tick_labels.font.color.rgb = rgb(cor or self.p["tinta"])
        eixo.format.line.fill.background()

    def ranking(self, s, sl, area):
        """Barras horizontais: a frase do título é a barra acesa."""
        x, y, w, h = area
        d = sl["dados"]
        cats, vals = d["categorias"], d["series"][0]["valores"]
        acesas = set(d.get("destaques", []))
        casas = d.get("casas_decimais", 1)
        pre, suf = d.get("prefixo", ""), d.get("sufixo", "")
        ref, chave = d.get("referencia"), d.get("chave")
        cats, vals = list(cats), list(vals)
        if ref:                      # a média entra na fila, em cor de texto
            i = next((k for k, v in enumerate(vals) if v <= ref["valor"]),
                     len(vals))
            cats.insert(i, ref["rotulo"])
            vals.insert(i, ref["valor"])
        n = len(cats)
        h = min(h, n * 0.74)
        faixa = h / n
        pt = 13 if n <= 8 else 12
        lab = min(max(largura(c, pt) for c in cats) + 0.25, 3.7)
        maior, menor = max(vals), min(min(vals), 0)
        rot = max(largura(pre + br(v, casas) + suf, pt + 1, True)
                  for v in vals) + 0.15
        extra = 2.3 if chave else 0
        util = w - lab - rot - extra
        folga = 0.75 if menor < 0 else 0     # espaço do rótulo negativo
        esc = (util - folga) / (maior - menor)
        piso = menor - folga / esc
        x0 = x + lab
        cd = CategoryChartData()
        cd.categories = cats
        cd.add_series(d["series"][0]["nome"], vals)
        gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x),
                                Inches(y), Inches(w), Inches(h), cd)
        g = gf.chart
        g.has_legend, g.has_title = False, False
        self._eixo_cat(g.category_axis, pt)
        g.category_axis.reverse_order = True
        g.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        va = g.value_axis
        va.has_major_gridlines = False
        va.minimum_scale, va.maximum_scale = piso, maior
        va.visible = False
        g.plots[0].gap_width = 42 if n > 3 else 60
        ser = g.series[0]
        ser.invert_if_negative = False
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb(self.p["contexto"])
        fmt = self._formato(casas, pre, suf)
        self._rotulos(ser, fmt, pt + 1, self.p["tinta"])
        for i, c in enumerate(cats):
            if c in acesas:
                pto = ser.points[i]
                pto.format.fill.solid()
                pto.format.fill.fore_color.rgb = rgb(self.p["destaque"])
                self._rotulo_ponto(pto, fmt, pt + 1,
                                   self.p["destaque_texto"], True,
                                   XL_LABEL_POSITION.OUTSIDE_END)
            elif ref and c == ref["rotulo"]:
                pto = ser.points[i]
                pto.format.fill.solid()
                pto.format.fill.fore_color.rgb = rgb(self.p["tinta"])
                self._rotulo_ponto(pto, fmt, pt + 1, self.p["tinta"], True,
                                   XL_LABEL_POSITION.OUTSIDE_END)
        self._limpa_grafico(g, (lab / w, 0, util / w, 1))
        if menor < 0:
            zero = x0 - piso * esc
            self.linha(s, zero, y, zero, y + h, self.p["contexto2"], 0.75)
        if chave:
            i0, i1 = cats.index(chave["de"]), cats.index(chave["ate"])
            xb = x0 + (max(vals[i0:i1 + 1]) - piso) * esc + rot + 0.08
            a, b = y + i0 * faixa + faixa * .16, y + (i1 + 1) * faixa \
                - faixa * .16
            c = self.p["destaque_texto"]
            self.linha(s, xb, a, xb, b, c, 1.5)
            self.linha(s, xb - .08, a, xb, a, c, 1.5)
            self.linha(s, xb - .08, b, xb, b, c, 1.5)
            wt = x + w - xb - 0.15
            pt2 = cabe(chave["texto"], wt, b - a, 13, 11, entrelinha=1.05)
            self.txt(s, xb + 0.15, a, wt, b - a, chave["texto"], pt2,
                     ancora="m", entrelinha=1.05)

    def colunas(self, s, sl, area):
        """Colunas no tempo ou poucas categorias; até duas séries."""
        x, y, w, h = area
        d = sl["dados"]
        cd = CategoryChartData()
        cd.categories = d["categorias"]
        for ser in d["series"]:
            cd.add_series(ser["nome"], [v if v is not None else 0
                                        for v in ser["valores"]])
        if len(d["series"]) > 1:
            cx = x
            for i, ser in enumerate(d["series"]):
                c = (self.p["destaque"] if ser.get("destaque") else
                     [self.p["contexto"], self.p["contexto2"]][i % 2])
                self.forma(s, cx, y + .03, .14, .14, c)
                self.txt(s, cx + .22, y, 3, .2, ser["nome"], 11,
                         bool(ser.get("destaque")))
                cx += .55 + largura(ser["nome"], 11, True)
            y, h = y + .4, h - .4
        gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x),
                                Inches(y), Inches(w), Inches(h), cd)
        g = gf.chart
        g.has_legend, g.has_title = False, False
        self._eixo_cat(g.category_axis, 12)
        g.category_axis.format.line.color.rgb = rgb(self.p["contexto2"])
        va = g.value_axis
        va.has_major_gridlines, va.visible = False, False
        vals = [v for ser in d["series"] for v in ser["valores"]
                if v is not None]
        va.minimum_scale = min(0, min(vals))
        va.maximum_scale = d.get("maximo") or max(vals) * 1.08
        g.plots[0].gap_width = {2: 70, 3: 60}.get(len(d["categorias"]), 45)
        g.plots[0].overlap = -6
        fmt = self._formato(d.get("casas_decimais", 1), d.get("prefixo", ""),
                            d.get("sufixo", ""))
        acesas = set(d.get("destaques", []))
        for i, ser in enumerate(g.series):
            meta = d["series"][i]
            unica = len(d["series"]) == 1
            aceso = meta.get("destaque") and not (unica and acesas)
            c = (self.p["destaque"] if aceso else
                 [self.p["contexto"], self.p["contexto2"]][i % 2])
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(c)
            self._rotulos(ser, fmt, 16, self.p["tinta"], bool(aceso))
            for k, cat in enumerate(d["categorias"]):
                if unica and cat in acesas:
                    pto = ser.points[k]
                    pto.format.fill.solid()
                    pto.format.fill.fore_color.rgb = rgb(self.p["destaque"])
                    self._rotulo_ponto(pto, fmt, 16,
                                       self.p["destaque_texto"], True,
                                       XL_LABEL_POSITION.OUTSIDE_END)
        self._limpa_grafico(g)

    def cascata(self, s, sl, area):
        """De um total a outro: o que entrou e o que saiu."""
        x, y, w, h = area
        d = sl["dados"]
        cats, vals, tipos = (d["categorias"], d["valores"], d["tipos"])
        base, tot, mais, menos, acum = [], [], [], [], 0
        for v, t in zip(vals, tipos):
            if t == "total":
                acum = v
                base.append(0), tot.append(v), mais.append(0), menos.append(0)
            elif v >= 0:
                base.append(acum), tot.append(0), mais.append(v)
                menos.append(0)
                acum += v
            else:
                acum += v
                base.append(acum), tot.append(0), mais.append(0)
                menos.append(-v)
        cd = CategoryChartData()
        cd.categories = cats
        for nome, col in (("Base", base), ("Total", tot), ("Aumento", mais),
                          ("Queda", menos)):
            cd.add_series(nome, col)
        gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(x),
                                Inches(y), Inches(w), Inches(h), cd)
        g = gf.chart
        g.has_legend, g.has_title = False, False
        self._eixo_cat(g.category_axis, 13)
        va = g.value_axis
        va.has_major_gridlines, va.visible = False, False
        va.minimum_scale, va.maximum_scale = 0, max(
            b + max(a, c) for a, b, c in zip(tot, base, mais)) * 1.02
        g.plots[0].gap_width = 26
        g.plots[0].overlap = 100
        nucleo = self._formato(d.get("casas_decimais", 1),
                               d.get("prefixo", ""), d.get("sufixo", ""))
        cores = [None, self.p["contexto"], self.p["destaque"],
                 self.p["contexto2"]]
        for ser, c, sinal in zip(g.series, cores, ["", "", "+", "-"]):
            if c is None:
                ser.format.fill.background()
                continue
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(c)
            fmt = nucleo.replace("]", f']"{sinal}"' if sinal else "]") \
                + ";;;"
            self._rotulos(ser, fmt, 24, self.p["sobre_destaque"]
                          if sinal == "+" else self.p["tinta"], True,
                          XL_LABEL_POSITION.CENTER if sinal
                          else XL_LABEL_POSITION.INSIDE_END)
            if not sinal and tipos[-1] == "total":
                # onde a conta chega pesa mais do que de onde ela saiu
                pto = ser.points[len(cats) - 1]
                pto.format.fill.solid()
                pto.format.fill.fore_color.rgb = rgb(self.p["tinta"])
                self._rotulo_ponto(pto, fmt, 24, self.p["fundo"], True,
                                   XL_LABEL_POSITION.INSIDE_END)
        self._limpa_grafico(g)

    def linhas(self, s, sl, area):
        """Trajetória. Com dois períodos vira gráfico de inclinação."""
        x, y, w, h = area
        d = sl["dados"]
        cats = d["categorias"]
        cd = CategoryChartData()
        cd.categories = cats
        for ser in d["series"]:
            cd.add_series(ser["nome"], ser["valores"])
        casas = d.get("casas_decimais", 1)
        fmt = self._formato(casas, d.get("prefixo", ""), d.get("sufixo", ""))
        vals = [v for ser in d["series"] for v in ser["valores"]
                if v is not None]
        amp = (max(vals) - min(vals)) or 1
        lo = d["minimo"] if d.get("minimo") is not None \
            else min(vals) - amp * .28
        hi = d.get("maximo") or max(vals) + amp * .28
        gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(x),
                                Inches(y), Inches(w), Inches(h), cd)
        g = gf.chart
        g.has_legend, g.has_title = False, False
        self._eixo_cat(g.category_axis, 13)
        va = g.value_axis
        va.has_major_gridlines, va.visible = False, False
        va.minimum_scale, va.maximum_scale = lo, hi
        cb = va._element.find(qn("c:crossBetween"))
        if cb is None:
            cb = va._element.makeelement(qn("c:crossBetween"), {})
            va._element.find(qn("c:crosses")).addnext(cb)
        cb.set("val", "midCat")
        # séries que terminam perto uma da outra: uma rotula por cima
        fins = sorted(((ser["valores"][-1], i) for i, ser in
                       enumerate(d["series"])), reverse=True)
        perto = {}
        for (va1, i1), (va2, i2) in zip(fins, fins[1:]):
            if va1 - va2 < (hi - lo) * .16:
                perto[i1], perto[i2] = "cima", "baixo"
        nome_l = max(largura(ser["nome"], 14, True) for ser in d["series"])
        val_l = max(largura(br(v, casas) + "MM", 20, True) for v in vals)
        esq, dir_ = val_l + .2, max(nome_l, val_l) + .35
        topo, pe = .1, .5
        iw, ih = w - esq - dir_, h - topo - pe
        for k in range(len(cats)):
            xx = x + esq + iw * k / max(1, len(cats) - 1)
            v = self.linha(s, xx, y + topo, xx, y + topo + ih,
                           self.p["linha"], 1)
            gf._element.addprevious(v._element)      # guia atrás da curva
        for i, ser in enumerate(g.series):
            meta = d["series"][i]
            on = bool(meta.get("destaque"))
            c = self.p["destaque"] if on else self.p["contexto2"]
            ser.smooth = False
            ser.format.line.color.rgb = rgb(c)
            ser.format.line.width = Pt(6 if on else 3)
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 15 if on else 10
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = rgb(c)
            ser.marker.format.line.fill.background()
            ct = self.p["destaque_texto"] if on else self.p["suave"]
            ult = len(cats) - 1
            self._rotulo_ponto(ser.points[0], fmt, 20, ct, on,
                               XL_LABEL_POSITION.LEFT)
            lado = perto.get(i)
            self._rotulo_ponto(
                ser.points[ult], fmt, 20, ct, on,
                {"cima": XL_LABEL_POSITION.ABOVE,
                 "baixo": XL_LABEL_POSITION.BELOW}.get(
                     lado, XL_LABEL_POSITION.RIGHT))
            v = meta["valores"][ult]
            yy = y + topo + ih * (1 - (v - lo) / (hi - lo))
            dy = {"cima": -.36, "baixo": .10}.get(lado, .19)
            self.txt(s, x + esq + iw + (.45 if lado else .24), yy + dy,
                     dir_, .26, meta["nome"], 13, on, ct)
        self._limpa_grafico(g, (esq / w, topo / h, iw / w, ih / h))

    def inclinacao(self, s, sl, area):
        """Dois momentos por série: a virada aparece no cruzamento."""
        x, y, w, h = area
        d = sl["dados"]
        a_, b_ = d["categorias"]
        casas = d.get("casas_decimais", 1)
        pre, suf = d.get("prefixo", ""), d.get("sufixo", "")
        sers = d["series"]
        vals = [v for z in sers for v in z["valores"]]
        amp = (max(vals) - min(vals)) or 1
        lo, hi = min(vals) - amp * .12, max(vals) + amp * .08
        dir_ = max(largura(z["nome"], 13, True) for z in sers) + .5
        dir_ = max(dir_, 1.6)
        esq = 1.35
        x1, x2 = x + esq, x + w - dir_
        yt, yb = y + .12, y + h - .5

        def py(v):
            return yb - (yb - yt) * (v - lo) / (hi - lo)
        for xx, t in ((x1, a_), (x2, b_)):
            self.linha(s, xx, yt - .1, xx, yb + .1, self.p["contexto"], 1)
            self.txt(s, xx - .8, yb + .18, 1.6, .28, t, 14, True, alinha="c")

        def separa(k, minimo):
            """Afasta rótulos que cairiam um sobre o outro."""
            ys = sorted((py(z["valores"][k]), i) for i, z in enumerate(sers))
            fora = {}
            ant = None
            for yy, i in ys:
                if ant is not None and yy - ant < minimo:
                    yy = ant + minimo
                fora[i] = ant = yy
            if len(ys) > 1:
                desvio = sum(fora[i] - yy for yy, i in ys) / len(ys)
                fora = {i: v - desvio for i, v in fora.items()}
            return fora
        e, f = separa(0, .44), separa(1, .78)
        for i, z in sorted(enumerate(sers),
                           key=lambda p: bool(p[1].get("destaque"))):
            on = bool(z.get("destaque"))
            c = self.p["destaque"] if on else self.p["contexto2"]
            ct = self.p["destaque_texto"] if on else self.p["suave"]
            v0, v1 = z["valores"]
            self.linha(s, x1, py(v0), x2, py(v1), c, 7 if on else 3.5)
            for xx, v in ((x1, v0), (x2, v1)):
                r = .26 if on else .19
                self.forma(s, xx - r / 2, py(v) - r / 2, r, r, c,
                           tipo=MSO_SHAPE.OVAL)
            self.txt(s, x1 - 1.35, e[i] - .2, 1.1, .4,
                     pre + br(v0, casas) + suf, 20, on, ct, "d", "m")
            self.txt(s, x2 + .26, f[i] - .32, dir_ - .2, .46,
                     pre + br(v1, casas) + suf, 26 if on else 20, True, ct,
                     ancora="m", aperto=-.5)
            self.txt(s, x2 + .27, f[i] + .16, dir_ - .2, .26, z["nome"], 13,
                     on, ct)

    def unidades(self, s, sl, area):
        """Quantidades contadas: cada quadrado vale o mesmo."""
        x, y, w, h = area
        d = sl["dados"]
        por, lins = d["por"], d["linhas"]
        qs = [int(round(l["valor"] / por)) for l in lins]
        vao = 1.0
        alt = h - 1.55
        minimo = [max(largura(l.get("mostra", ""), 38, True),
                      largura(l["rotulo"], 13, True)) + .1 for l in lins]
        melhor = None
        for fil in range(4, 31):
            cols = [math.ceil(q / fil) for q in qs]
            passo = min(alt / fil, (w - vao * (len(qs) - 1)) / sum(cols))
            for _ in range(8):       # bloco estreito ainda carrega o rótulo
                livre = w - vao * (len(qs) - 1) - sum(
                    max(0, m - c * passo) for m, c in zip(minimo, cols))
                passo = min(alt / fil, livre / sum(cols))
            if melhor is None or passo > melhor[0]:
                melhor = (passo, fil, cols)
        passo, fil, cols = melhor
        larg = [max(c * passo, m) for c, m in zip(cols, minimo)]
        if len(qs) > 1:              # a sobra vira respiro entre os blocos
            vao = min((w - sum(larg)) / (len(qs) - 1), 2.4)
        cx, chao = x, y + 1.15 + fil * passo
        for l, q, c in zip(lins, qs, cols):
            on = l.get("destaque")
            cor = self.p["destaque"] if on else self.p["contexto2"]
            cel = [(k // fil, fil - 1 - k % fil) for k in range(q)]
            topo = min(a for _, a in cel)
            self.quadrados(s, cx, chao - (fil - topo) * passo, passo,
                           [(a, b - topo) for a, b in cel], cor, .16,
                           f"{q} quadrados")
            lw = max(c * passo, minimo[lins.index(l)]) + .3
            self.txt(s, cx, y - .05, lw, .62, l.get("mostra") or
                     br(l["valor"], d.get("casas_decimais", 1)), 38, True,
                     self.p["destaque_texto"] if on else self.p["tinta"],
                     aperto=-1)
            self.txt(s, cx, y + .62, lw, .4, l["rotulo"], 13, True)
            cx += max(c * passo, minimo[lins.index(l)]) + vao
        self.txt(s, x, chao + .1, w, .24, d["legenda"], 11,
                 cor=self.p["suave"])

    def cem(self, s, sl, area):
        """Cem quadrados: quanto de cada cem é o que o título diz."""
        x, y, w, h = area
        d = sl["dados"]
        lado = min(h, w * .56)
        passo = lado / 10
        ordem = [(k // 10, 9 - k % 10) for k in range(100)]
        ini = 0.0
        lx = x + lado + .4
        ly = y - .04
        for i, p in enumerate(d["partes"]):
            fim = ini + p["valor"]
            on = p.get("destaque")
            cor = (self.p["destaque"] if on else p.get("apoio") and
                   self.p["contexto2"] or self.p["palido"])
            cel, frac = [], {}
            for k in range(int(ini + 1e-6), min(100, math.ceil(fim - 1e-6))):
                a, b = max(ini, k) - k, min(fim, k + 1) - k
                cel.append(ordem[k])
                if a > .005 or b < .995:
                    frac[ordem[k]] = (a, b)
            c0 = min(c for c, _ in cel)
            self.quadrados(s, x + c0 * passo, y, passo,
                           [(c - c0, l) for c, l in cel], cor, .12,
                           p["rotulo"], {(c - c0, l): v
                                         for (c, l), v in frac.items()})
            ini = fim
            pv = 46 if on else 24
            self.forma(s, lx, ly + pv * .0062, .17, .17, cor)
            self.txt(s, lx + .3, ly, x + w - lx - .3, pv * 1.17 / 72,
                     p.get("mostra") or br(p["valor"], 1), pv, True,
                     self.p["destaque_texto"] if on else self.p["tinta"],
                     aperto=-1.2 if on else -.4)
            ly += pv * 1.17 / 72 + .03
            self.txt(s, lx + .3, ly, x + w - lx - .3, .8, p["rotulo"], 13,
                     bool(on), entrelinha=1.08)
            ly += altura(p["rotulo"], x + w - lx - .3, 13, bool(on), 1.08) \
                + .26
        if d.get("legenda"):
            self.txt(s, lx + .3, y + lado - .26, x + w - lx - .3, .24,
                     d["legenda"], 11, cor=self.p["suave"])

    def pontos(self, s, sl, area):
        """Todos na mesma régua, inclusive o "?" de quem ainda não mediu."""
        x, y, w, h = area
        d = sl["dados"]
        lins = d["linhas"]
        casas = d.get("casas_decimais", 1)
        acesas = set(d.get("destaques", []))
        hi = d.get("maximo") or max(l["valor"] for l in lins) * 1.06
        f = d.get("faltante")
        yr = y + (max(1.95, h * .62) if f else h * .42)

        def px(v):
            return x + w * v / hi
        if f:                        # a chave cobre toda a faixa possível
            a, b = (px(v) for v in f["entre"])
            c = self.p["destaque_texto"]
            lr = largura(f["rotulo"], 17, True) + .1
            x0 = (a + b) / 2 - (lr + .75) / 2
            self.txt(s, x0, y - .2, .75, 1.0, "?", 72, True, c, ancora="m",
                     confere=False)
            self.txt(s, x0 + .72, y - .2, lr, 1.0, f["rotulo"], 17, True,
                     ancora="m")
            yb = yr - .98
            self.linha(s, a, yb, b, yb, c, 1.5)
            self.linha(s, a, yb, a, yb + .16, c, 1.5)
            self.linha(s, b, yb, b, yb + .16, c, 1.5)
        self.linha(s, x, yr, x + w, yr, self.p["contexto"], 5)
        self.linha(s, x, yr - .1, x, yr + .1, self.p["contexto2"], 1.5)
        self.txt(s, x, yr + .16, .4, .24, "0", 11, cor=self.p["suave"])
        for l in lins:
            on = l["rotulo"].replace("\n", " ") in acesas \
                or l["rotulo"] in acesas
            c = self.p["destaque"] if on else self.p["tinta"]
            r = .34 if on else .26
            xx = px(l["valor"])
            self.forma(s, xx - r / 2, yr - r / 2, r, r, c,
                       tipo=MSO_SHAPE.OVAL)
            ct = self.p["destaque_texto"] if on else self.p["tinta"]
            self.txt(s, xx - .7, yr - .66, 1.4, .4, br(l["valor"], casas),
                     20, True, ct, "c", aperto=-.4)
            self.txt(s, xx - .62, yr + .24, 1.24, .6, l["rotulo"], 11, on,
                     ct if on else self.p["suave"], "c", entrelinha=1.05)

    def base(self, s, sl, area):
        """De quem se fala: o total, quem respondeu e o grupo que importa,
        em áreas proporcionais."""
        x, y, w, h = area
        ns = sl["dados"]["niveis"]
        tot = ns[0]["valor"]
        tons = [self.p["palido"], self.p["contexto"], self.p["destaque"]]
        tons = tons[-len(ns):] if len(ns) <= 3 else \
            [mistura(self.p["tinta"], 7 + 11 * i, self.p["fundo"])
             for i in range(len(ns) - 1)] + [self.p["destaque"]]
        razao = [math.sqrt(n["valor"] / tot) for n in ns]
        # a sobra de cada nível aparece em cima e à direita, onde vai o texto
        cantos = [(w * r, h * r) for r in razao]
        for n, cor, (lw, lh) in zip(ns, tons, cantos):
            self.forma(s, x, y + h - lh, lw, lh, cor, nome=n["rotulo"])
        for i, (n, (lw, lh)) in enumerate(zip(ns, cantos)):
            ult = i == len(ns) - 1
            ct = self.p["sobre_destaque"] if ult else self.p["tinta"]
            yy = y + h - lh
            if ult:
                v = br(n["valor"], 0)
                pv = cabe(n.get("mostra") or v, lw - .6, 1.7, 110, 50, True,
                          1, 1, -4)
                self.txt(s, x + .28, yy + .22, lw - .4, pv * 1.05 / 72,
                         n.get("mostra") or v, pv, True, ct, aperto=-4,
                         entrelinha=.88, confere=False)
                self.txt(s, x + .3, yy + .32 + pv * 1.02 / 72, lw - .7, .8,
                         n["rotulo"], 16, True, ct, entrelinha=1.05)
            else:
                faixa = lh - cantos[i + 1][1]
                self.txt(s, x + .3, yy, lw - .4, faixa,
                         f"**{br(n['valor'], 0)}** {n['rotulo']}", 12.5,
                         cor=ct, ancora="m", confere=False)

    # ------------------------------------------- composições em formas
    def halteres(self, s, sl, area):
        """Antes e depois de cada item na mesma escala."""
        x, y, w, h = area
        d = sl["dados"]
        casas = d.get("casas_decimais", 1)
        suf = d.get("sufixo", "")
        lins = d["linhas"]
        acesas = set(d.get("destaques", []))
        n = len(lins)
        pt = 13
        lab = min(max(largura(l["rotulo"], pt, True) for l in lins) + .3, 3.2)
        dlt = 1.15
        ix, iw = x + lab + .5, w - lab - dlt - 1.05
        vmax = max(max(l["de"], l["para"]) for l in lins)
        vmin = 0 if d.get("zero", True) else min(min(l["de"], l["para"])
                                                 for l in lins)

        def px(v):
            return ix + iw * (v - vmin) / (vmax - vmin)
        cab = y
        self.forma(s, ix, cab + .04, .13, .13, None, self.p["contexto2"], 2,
                   MSO_SHAPE.OVAL)
        self.txt(s, ix + .2, cab, 2, .2, d["nomes"][0], 11,
                 cor=self.p["suave"])
        x2 = ix + .55 + largura(d["nomes"][0], 11)
        self.forma(s, x2, cab + .04, .13, .13, self.p["tinta"],
                   tipo=MSO_SHAPE.OVAL)
        self.txt(s, x2 + .2, cab, 2, .2, d["nomes"][1], 11, True)
        self.txt(s, x + w - dlt, cab, dlt, .2,
                 d.get("cabecalho_variacao", "Variação"), 11,
                 cor=self.p["suave"], alinha="d")
        y0 = y + .42
        fx = min((h - .42) / n, .62 if n > 4 else 1.05)
        g = 1.0 if n > 4 else 1.45
        for i, l in enumerate(lins):
            cy = y0 + fx * (i + .5)
            on = l["rotulo"] in acesas
            c = self.p["destaque"] if on else self.p["tinta"]
            ct = self.p["destaque_texto"] if on else self.p["tinta"]
            if on:
                self.forma(s, x - .12, cy - fx * .46, w + .24, fx * .92,
                           mistura(self.p["destaque"], 11, self.p["fundo"]))
            else:
                self.linha(s, x, cy + fx / 2, x + w, cy + fx / 2,
                           self.p["linha"], .5)
            self.txt(s, x, cy - .13 * g, lab, .26 * g, l["rotulo"], pt, on,
                     ancora="m")
            a, b = px(l["de"]), px(l["para"])
            if abs(a - b) > .02:
                self.linha(s, a, cy, b, cy, c if on else self.p["contexto2"],
                           4 * g)
            r = .19 * g
            self.forma(s, a - r / 2, cy - r / 2, r, r, self.p["fundo"],
                       self.p["contexto2"], 2, MSO_SHAPE.OVAL)
            self.forma(s, b - r / 2, cy - r / 2, r, r, c,
                       tipo=MSO_SHAPE.OVAL)
            ea, eb = br(l["de"], casas), br(l["para"], casas)
            dir_b = b >= a
            fo = .15 * g
            self.txt(s, b + fo if dir_b else b - fo - .8, cy - .12 * g, .8,
                     .24 * g, eb, 12 * g, True, ct, "e" if dir_b else "d",
                     "m")
            if abs(a - b) > .02:
                self.txt(s, a - fo - .8 if dir_b else a + fo, cy - .12 * g,
                         .8, .24 * g, ea, 12 * g, False, self.p["suave"],
                         "d" if dir_b else "e", "m")
            dv = round(l["para"] - l["de"], 6)
            sinal = "+" if dv > 0 else "-" if dv < 0 else ""
            self.txt(s, x + w - dlt, cy - .13 * g, dlt, .26 * g,
                     f"{sinal}{br(abs(dv), casas)}{suf}", 13 * g ** .5, on or dv != 0,
                     ct if on else self.p["tinta"], "d", "m")

    def composicao(self, s, sl, area):
        """Partes de um todo em escala; com duas linhas, compara ou amplia
        a parte acesa (ligacao: compara | lupa)."""
        x, y, w, h = area
        d = sl["dados"]
        casas = d.get("casas_decimais", 1)
        suf = d.get("sufixo", "%")
        lins = d["linhas"]
        lig = d.get("ligacao")
        n = len(lins)
        tit = .34 if any(l.get("rotulo") for l in lins) else 0
        vao = {1: 0, 2: .85 if lig else .4}.get(n, .4)
        alt = min((h - tit * n - vao * (n - 1)) / n, 2.5 if n == 1 else 1.5)
        det = .0
        if n == 1 and any(p.get("detalhe") for p in lins[0]["partes"]):
            det = .62
            alt = min(alt, h - tit - det)
        cy = y
        ant = None
        for li, l in enumerate(lins):
            tot = sum(p["valor"] for p in l["partes"])
            if l.get("rotulo"):
                self.txt(s, x, cy, w, .26, l["rotulo"], 13, False,
                         self.p["tinta"])
                cy += tit
            cx = x
            aceso = None
            k = 0
            for p in l["partes"]:
                pw = w * p["valor"] / tot
                on = p.get("destaque")
                if on:
                    c, ct = self.p["destaque"], self.p["sobre_destaque"]
                else:
                    c = [self.p["contexto"], mistura(
                        self.p["contexto"], 55, self.p["fundo"])][k % 2]
                    ct = self.p["tinta"]
                    k += 1
                self.forma(s, cx, cy, max(pw - .03, .02), alt, c,
                           nome=p["rotulo"])
                val = p.get("mostra") or br(p["valor"], casas) + suf
                pv = cabe(val, max(pw - .35, .1), alt * .5,
                          (92 if on else 60) if n == 1 else 34, 13, True, 1, 1,
                          -.5)
                if largura(val, pv, True) < pw - .25:
                    hv = pv * 1.17 / 72
                    self.txt(s, cx + .17, cy + .14, pw - .3, hv, val, pv,
                             True, ct, aperto=-.5 if pv < 50 else -2)
                    r = p["rotulo"]
                    if largura(max(r.split(), key=len), 12) < pw - .3:
                        self.txt(s, cx + .18, cy + .18 + hv, pw - .33,
                                 alt - hv - .25, r, 12, bool(on), ct,
                                 entrelinha=1.05)
                else:
                    self.txt(s, cx + pw + .02, cy + .1, 2.5, .5, val, 24,
                             True, self.p["destaque_texto"], confere=False)
                if p.get("detalhe") and n == 1:
                    self.txt(s, cx, cy + alt + .12, max(pw - .15, 1.2), .5,
                             p["detalhe"], 12, cor=self.p["suave"],
                             entrelinha=1.05)
                if on:
                    aceso = (cx, cx + pw - .03)
                cx += pw
            if lig and ant and li:
                a0, a1 = ant[:2]
                yb = ant[2]
                b0, b1 = (x, x + w - .03) if lig == "lupa" else (aceso or
                                                                  (x, x))
                topo_b = cy - (tit if l.get("rotulo") else 0) - .06
                self.poligono(s, [(a0, yb), (a1, yb), (b1, topo_b),
                                  (b0, topo_b)],
                              mistura(self.p["destaque"], 16,
                                      self.p["fundo"]))
            if aceso:
                ant = (*aceso, cy + alt)
            cy += alt + vao

    def intervalo(self, s, sl, area):
        """Estimativas com margem de erro: mostra quando há empate."""
        x, y, w, h = area
        d = sl["dados"]
        lins, m = d["linhas"], d["margem"]
        casas, suf = d.get("casas_decimais", 1), d.get("sufixo", "%")
        acesas = set(d.get("destaques", []))
        n = len(lins)
        lab = min(max(largura(l["rotulo"], 14, True) for l in lins) + .3, 3.4)
        ix, iw = x + lab, w - lab - .2
        lo = d.get("minimo", min(l["valor"] for l in lins) - m * 1.6)
        hi = d.get("maximo", max(l["valor"] for l in lins) + m * 1.6)

        def px(v):
            return ix + iw * (v - lo) / (hi - lo)
        fx = min((h - .55) / n, .95)
        empate = set(d.get("empate") or acesas)
        if len(empate) > 1:
            vs = [l["valor"] for l in lins if l["rotulo"] in empate]
            a, b = max(vs) - m, min(vs) + m
            if b > a:
                self.forma(s, px(a), y, px(b) - px(a), fx * n + .08,
                           mistura(self.p["destaque"], 14, self.p["fundo"]),
                           nome="Zona de empate")
        for i, l in enumerate(lins):
            cy = y + fx * (i + .5)
            on = l["rotulo"] in acesas
            c = self.p["destaque"] if on else self.p["contexto2"]
            self.txt(s, x, cy - .25, lab - .15, .5, l["rotulo"], 14, on,
                     ancora="m")
            self.forma(s, px(l["valor"] - m), cy - .045,
                       px(l["valor"] + m) - px(l["valor"] - m), .09, c,
                       nome="Margem de erro")
            self.forma(s, px(l["valor"]) - .13, cy - .13, .26, .26, c,
                       tipo=MSO_SHAPE.OVAL)
            self.txt(s, px(l["valor"]) - .8, cy - .43, 1.6, .26,
                     br(l["valor"], casas) + suf, 15, True,
                     self.p["destaque_texto"] if on else self.p["suave"],
                     "c")
        yy = y + fx * n + .12
        self.linha(s, ix, yy, ix + iw, yy, self.p["contexto2"])
        passo = 1 if hi - lo <= 8 else 2 if hi - lo <= 16 else 5
        v = math.ceil(lo / passo) * passo
        while v <= hi:
            self.linha(s, px(v), yy, px(v), yy + .06, self.p["contexto2"])
            self.txt(s, px(v) - .4, yy + .09, .8, .2, br(v, 0) + suf, 10,
                     cor=self.p["suave"], alinha="c")
            v += passo

    def numero(self, s, sl):
        """Um número que carrega o argumento, com a régua que o dimensiona."""
        n = sl["numero"]
        notas = self.notas(sl)
        larg = 7.4 if notas else UTIL
        pv = cabe(n["valor"], larg, 2.1, 170, 80, True, 1, 1, -5)
        hv = pv * 1.0 / 72
        y = 2.30
        self.txt(s, M - pv * .0005, y, larg + .8, hv, n["valor"], pv, True,
                 self.p["destaque"], entrelinha=.86, aperto=-pv * .028,
                 confere=False, nome="Número")
        y += hv + .06
        r = n.get("regua")
        self.txt(s, M, y, larg - .4, .62, n["rotulo"], 16, True,
                 entrelinha=1.05)
        y += altura(n["rotulo"], larg - .4, 16, True, 1.05) + .1
        if n.get("contexto"):
            self.txt(s, M, y, larg - .4, .85, n["contexto"], 12.5,
                     cor=self.p["suave"], entrelinha=1.12)
        if r:
            self.regua(s, r, M, 5.86 if r.get("marca") else 5.72, UTIL if not notas else larg, .46)
        if notas:
            self.leitura(s, sl, x=X_NOTA - .5, w=COL_NOTA + .5, y=2.62,
                         h=BASE - 2.62)

    def regua(self, s, r, x, y, w, h):
        """Barra em escala, com a parte acesa e uma marca opcional."""
        tot = r["total"]
        cx = x
        for p in r["partes"]:
            pw = w * p["valor"] / tot
            c = self.p["destaque"] if p.get("destaque") else \
                self.p["contexto"]
            self.forma(s, cx, y, max(pw - .02, .02), h, c, nome=p["rotulo"])
            ancor = cx
            lw = max(pw - .1, 1.5)
            if p is r["partes"][-1] and pw < largura(p["rotulo"], 11) + .2:
                p = dict(p, alinha="d")
                lw = largura(p["rotulo"], 11) + .3
            if p.get("alinha") == "d":
                ancor = cx + pw - lw - .02
            self.txt(s, ancor, y + h + .08, lw, .42, p["rotulo"], 11,
                     bool(p.get("destaque")),
                     self.p["tinta"] if p.get("destaque") else
                     self.p["suave"], "d" if p.get("alinha") == "d" else "e",
                     entrelinha=1.0)
            cx += pw
        m = r.get("marca")
        if m:
            xm = x + w * m["valor"] / tot
            self.linha(s, xm, y - .14, xm, y + h, self.p["tinta"], 2)
            self.txt(s, xm - 1.5, y - .38, 3, .22, m["rotulo"], 11,
                     cor=self.p["tinta"], alinha="c")

    def contraste(self, s, sl):
        """Dois números lado a lado: a tensão entre eles é a mensagem."""
        meio, y0, y1 = PAG_L / 2, 2.55, 6.80
        a, b = sl["lados"]
        d = self.claro["tinta"]
        dd = self.escuro["destaque"]
        blocos = [(0, meio, mistura(d, 9), d, d, mistura(d, 72), a),
                  (meio, PAG_L, d, "FFFFFF", dd, mistura("FFFFFF", 74, d), b)]
        for x0, x1, fundo, cor, cnum, csua, lado in blocos:
            self.forma(s, x0, y0, x1 - x0, y1 - y0, fundo)
            tx = M if x0 == 0 else x0 + .5
            tw = x1 - tx - (.5 if x0 == 0 else M)
            pv = cabe(lado["valor"], tw, 1.75, 138, 60, True, 1, 1, -4)
            hv = pv * 1.02 / 72
            self.txt(s, tx - pv * .0005, y0 + .28, tw + .5, hv,
                     lado["valor"], pv, True, cnum, entrelinha=.88,
                     aperto=-pv * .02, confere=False)
            yy = y0 + 2.12
            self.txt(s, tx, yy, tw, .85, lado["rotulo"], 17, True, cor,
                     entrelinha=1.05)
            yy += altura(lado["rotulo"], tw, 17, True, 1.05) + .12
            if lado.get("texto"):
                self.txt(s, tx, yy, tw, y1 - yy - .15, lado["texto"], 12.5,
                         cor=csua, entrelinha=1.12)

    def equacao(self, s, sl, area):
        """A conta aberta em uma linha e o resultado de margem a margem."""
        x, y, w, h = area
        ts = [t for t in sl["termos"] if not t.get("resultado")]
        res = next(t for t in sl["termos"] if t.get("resultado"))
        cx = x
        pv = 34
        while pv > 20 and sum(largura(gruda(t["valor"]), pv, True, -.8)
                              + .55 for t in ts) > w * .8:
            pv -= 1
        for t in ts:
            if t.get("op"):
                self.txt(s, cx, y, .5, .6, t["op"], pv, True,
                         self.p["suave"], "c", "m", confere=False)
                cx += .72
            lw = largura(gruda(t["valor"]), pv, True, -.8) + .1
            lr = max(lw, min(largura(t["rotulo"], 12.5) + .1, 3.4))
            self.txt(s, cx, y, lw + .2, .6, t["valor"], pv, True,
                     aperto=-.8, ancora="m")
            self.txt(s, cx, y + .62, lr, .45, t["rotulo"], 12.5,
                     cor=self.p["suave"], entrelinha=1.05)
            cx += lr + .3
        yb, hb = y + 1.28, 1.72
        self.forma(s, 0, yb, PAG_L, hb, self.p["destaque"],
                   nome="Resultado")
        ct = self.p["sobre_destaque"]
        self.txt(s, x - .02, yb, .8, hb, "=", 60, True, ct, ancora="m",
                 confere=False)
        pr = cabe(res["valor"], w * .56, 1.5, 104, 50, True, 1, 1, -3)
        lr = largura(gruda(res["valor"]), pr, True, -3)
        self.txt(s, x + .85, yb, lr + .4, hb, res["valor"], pr, True, ct,
                 aperto=-3, ancora="m", confere=False)
        rx = x + .85 + lr + .45
        self.txt(s, rx, yb, x + w - rx, hb, res["rotulo"], 17, True, ct,
                 entrelinha=1.08, ancora="m")
        return yb + hb

    def placar(self, s, sl, area):
        """Fatos paralelos na mesma escala de 0 a 100."""
        x, y, w, h = area
        its = sl["itens"]
        n = len(its)
        vao = .6
        tem = any(i.get("destaque") for i in its)
        pesos = [2.1 if i.get("destaque") else 1 for i in its]
        un = (w - vao * (n - 1)) / sum(pesos)
        menor = min(cabe(i["valor"], un, 1.1, 44 if tem else 72, 30, True, 1,
                         1, -1.5) for i in its if not (tem and
                                                       i.get("destaque")))
        cx = x - vao
        cw = 0
        for i, peso in zip(its, pesos):
            cx += cw + vao
            cw = un * peso
            on = i.get("destaque")
            pv = cabe(i["valor"], cw, 1.7, 112, 40, True, 1, 1, -3) \
                if on else menor
            self.txt(s, cx - pv * .0005, y - .35, cw + .2, 1.45 + pv * .0012,
                     i["valor"], pv, True,
                     self.p["destaque_texto"] if on else self.p["tinta"],
                     aperto=-3 if on else -1.5, ancora="b", confere=False,
                     entrelinha=.9)
            if i.get("faixa"):
                a, b = i["faixa"]
                by = y + 1.24
                self.forma(s, cx, by, cw, .2, self.p["palido"])
                self.forma(s, cx + cw * a / 100, by, cw * (b - a) / 100, .2,
                           self.p["destaque"] if on else self.p["contexto2"])
                if i.get("aberta"):
                    # "mais de X%": a parte além de X fica hachurada
                    self.linha(s, cx + cw * b / 100, by - .07,
                               cx + cw * b / 100, by + .27, self.p["tinta"],
                               1.5)
            yy = y + 1.62
            pr = 19 if on else 14
            self.txt(s, cx, yy, cw, 1.1, i["rotulo"], pr, True,
                     entrelinha=1.05)
            yy += altura(i["rotulo"], cw, pr, True, 1.05) + .1
            if i.get("texto"):
                self.txt(s, cx, yy, cw, y + h - yy, i["texto"], 12,
                         cor=self.p["suave"], entrelinha=1.12)

    def frentes(self, s, sl, area):
        """O que fazer: ação, evidência que a sustenta e como se mede."""
        x, y, w, h = area
        its = sl["itens"]
        cab = sl.get("cabecalhos", ["Evidência", "O que fazer",
                                    "Como se mede"])
        cols = [(x, 2.75), (x + 3.1, 5.2), (x + 8.75, w - 8.75)]
        for (cx, cw), t in zip(cols, cab):
            self.txt(s, cx, y, cw, .22, t, 11, cor=self.p["suave"])
        y0 = y + .33
        fx = (h - .33) / len(its)
        for i, it in enumerate(its):
            cy = y0 + i * fx
            self.linha(s, x, cy, x + w, cy, self.p["tinta"]
                       if i == 0 else self.p["linha"], 1)
            on = it.get("destaque")
            a = it["evidencia"]
            pv = cabe(a["valor"], cols[0][1], .62, 38, 22, True, 1, 1, -1)
            self.txt(s, x, cy + .14, cols[0][1], .62, a["valor"], pv, True,
                     self.p["destaque_texto"] if on else self.p["tinta"],
                     aperto=-1)
            self.txt(s, x, cy + .17 + pv * 1.17 / 72, cols[0][1],
                     fx - .75, a["rotulo"], 11, cor=self.p["suave"],
                     entrelinha=1.05)
            self.txt(s, cols[1][0], cy + .19, cols[1][1], .28, it["acao"],
                     16, True)
            self.txt(s, cols[1][0], cy + .55, cols[1][1], fx - .6,
                     it["texto"], 12.5, entrelinha=1.12)
            self.txt(s, cols[2][0], cy + .22, cols[2][1], fx - .3,
                     it["medida"], 12.5, entrelinha=1.12)

    def opcoes(self, s, sl, area):
        """Alternativas nos mesmos critérios, com veredito."""
        x, y, w, h = area
        crit, its = sl["criterios"], sl["opcoes"]
        l0 = 2.75
        cw = (w - l0) / len(crit)
        for j, c in enumerate(crit):
            self.txt(s, x + l0 + j * cw, y, cw - .2, .22, c, 11,
                     cor=self.p["suave"])
        y0 = y + .33
        alts = []
        for it in its:
            m = max([altura(t, cw - .3, 12.5, False, 1.1)
                     for t in it["celulas"]]
                    + [altura(it["nome"], l0 - .3, 16, True, 1.0) + .5])
            alts.append(m + .34)
        sobra = (h - .33 - sum(alts)) / len(its)
        alts = [a + max(0, min(sobra, .35)) for a in alts]
        cy = y0
        for it, fx in zip(its, alts):
            on = it.get("escolhida")
            if on:
                self.forma(s, 0, cy, PAG_L, fx, self.p["tinta"])
            else:
                self.linha(s, x, cy + fx, x + w, cy + fx)
            ct = "FFFFFF" if on else self.p["tinta"]
            cs = self.escuro["destaque"] if on else self.p["suave"]
            self.txt(s, x, cy + .17, l0 - .3, fx - .5, it["nome"], 16, True,
                     ct, entrelinha=1.0)
            self.txt(s, x, cy + .2 + altura(it["nome"], l0 - .3, 16, True),
                     l0 - .2, .24, it["veredito"], 12, True, cs)
            for j, t in enumerate(it["celulas"]):
                self.txt(s, x + l0 + j * cw, cy + .2, cw - .3, fx - .25, t,
                         12.5, cor=ct, entrelinha=1.1)
            cy += fx

    def gatilhos(self, s, sl, area):
        """Plano como linha de estações: em cada uma, o que faz passar e o
        que faz parar."""
        x, y, w, h = area
        ets = sl["etapas"]
        n = len(ets)
        cw = (w + .35) / n
        yl = y + .62
        self.linha(s, x, yl, x + cw * (n - 1) + .1, yl, self.p["contexto2"],
                   3)
        for i, e in enumerate(ets):
            cx = x + i * cw
            on = e.get("destaque")
            c = self.p["destaque"] if on else self.p["tinta"]
            self.txt(s, cx, y, cw - .3, .4, e["quando"], 19, True,
                     self.p["destaque_texto"] if on else self.p["tinta"],
                     aperto=-.3)
            self.forma(s, cx, yl - .12, .24, .24, c)
            self.txt(s, cx, yl + .30, cw - .4, .55, e["nome"], 15, True,
                     entrelinha=1.03)
            yy = yl + .36 + altura(e["nome"], cw - .4, 15, True, 1.03)
            self.txt(s, cx, yy, cw - .4, 1.1, e["texto"], 12.5,
                     entrelinha=1.12)
        alt_t = max(altura(e["nome"], cw - .4, 15, True, 1.03)
                    + altura(e["texto"], cw - .4, 12.5, False, 1.12)
                    for e in ets)
        yb = max(yl + .36 + alt_t + .22, y + 2.1)
        for i, e in enumerate(ets):
            cx = x + i * cw
            aw = cw - .35
            hb = min((y + h - yb - .1) / 2, .95)
            for k, (rot, chave) in enumerate((("Passa se", "passa"),
                                              ("Para se", "para"))):
                if not e.get(chave):
                    continue
                by = yb + k * (hb + .1)
                cheio = k == 0
                self.forma(s, cx, by, aw, hb, self.p["palido"] if cheio
                           else None, None if cheio else self.p["linha"], 1)
                self.txt(s, cx + .16, by + .12, aw - .3, .2, rot, 11, True,
                         self.p["destaque_texto"] if cheio
                         else self.p["suave"])
                self.txt(s, cx + .16, by + .34, aw - .3, hb - .4, e[chave],
                         12, entrelinha=1.08)

    def tabela(self, s, sl, area):
        """Tabela nativa: só para o que o leitor consulta em palavras."""
        x, y, w, h = area
        t = sl["tabela"]
        linhas = [t["cabecalhos"]] + t["linhas"]
        nl, nc = len(linhas), len(t["cabecalhos"])
        alt = min(.72, h / nl)
        gf = s.shapes.add_table(nl, nc, Inches(x), Inches(y), Inches(w),
                                Inches(alt * nl))
        tb = gf.table
        tb.first_row = tb.horz_banding = False
        lg = t.get("larguras") or [1] * nc
        for j, v in enumerate(lg):
            tb.columns[j].width = Emu(int(Inches(w) * v / sum(lg)))
        esc = t.get("destaque_linha")
        for i, l in enumerate(linhas):
            tb.rows[i].height = Inches(alt)
            on = esc is not None and i == esc + 1
            for j, v in enumerate(l):
                c = tb.cell(i, j)
                c.text = str(v)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                c.margin_left = Inches(.0 if j == 0 and not on else .12)
                c.margin_right = Inches(.12)
                c.margin_top = c.margin_bottom = Inches(.03)
                num = bool(re.match(r"^[R$US \-+]*[\d?.,]+ ?%?$",
                                    str(linhas[1][j])))
                for p in c.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.RIGHT if (j and num) \
                        else PP_ALIGN.LEFT
                    for r in p.runs:
                        r.font.name = self.fonte
                        r.font.size = Pt(11 if i == 0 else 13)
                        r.font.bold = on or (i > 0 and j == 0)
                        r.font.color.rgb = rgb(
                            "FFFFFF" if on else self.p["suave"] if i == 0
                            else self.p["tinta"])
                if on:
                    c.fill.solid()
                    c.fill.fore_color.rgb = rgb(self.p["tinta"])
                else:
                    c.fill.background()
                pr = c._tc.get_or_add_tcPr()
                for lado in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                    for el in pr.findall(qn(lado)):
                        pr.remove(el)
                pos = 0
                for lado in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                    ns = ('xmlns:a="http://schemas.openxmlformats.org/'
                          'drawingml/2006/main"')
                    if lado == "a:lnB":
                        cor = self.p["tinta"] if i == 0 else self.p["linha"]
                        el = parse_xml(f'<{lado} {ns} w="9525"><a:solidFill>'
                                       f'<a:srgbClr val="{cor}"/>'
                                       f"</a:solidFill></{lado}>")
                    else:
                        el = parse_xml(f'<{lado} {ns} w="0"><a:noFill/>'
                                       f"</{lado}>")
                    pr.insert(pos, el)
                    pos += 1

    def argumento(self, s, sl, area):
        """Argumento sem dado: frases que se sustentam sozinhas."""
        x, y, w, h = area
        its = sl.get("bullets", [])
        pt = 16
        while pt > 12 and sum(altura(b, w - .5, pt, False, 1.1) + .30
                              for b in its) > h:
            pt -= .5
        cy = y
        for i, b in enumerate(its):
            alt = altura(b, w - .5, pt, False, 1.1)
            self.forma(s, x, cy + .05, .15, .15, self.p["destaque"]
                       if i == 0 else self.p["contexto2"])
            self.txt(s, x + .4, cy, w - .4, alt, b, pt, entrelinha=1.1)
            cy += alt + .30

    # --------------------------------------------------- páginas do deck
    def capa(self):
        """A capa já prova: mil quadrados, os acesos são o dado do deck."""
        m = self.spec["meta"]
        cp = m.get("capa_dado")
        s = self.novo("escuro")
        self.onde = "capa"
        if not cp:
            pt = cabe(m["titulo"], 10.5, 3.2, 72, 40, True, .92, 3, -2)
            self.txt(s, M, 2.1, 10.5, 3.2, m["titulo"], pt, True,
                     entrelinha=.92, aperto=-2)
            self.forma(s, M, .62, .34, .34, self.p["destaque"])
            y = 2.2 + altura(m["titulo"], 10.5, pt, True, .92, -2) + .15
            if m.get("subtitulo"):
                self.txt(s, M, y, 9, .6, m["subtitulo"], 18,
                         cor=self.p["suave"])
        else:
            cols, lins = 50, 20
            passo = PAG_L / cols
            y0 = PAG_A - lins * passo
            on = int(round(cp["acesos"]))
            ordem = self.arranjo(cp.get("arranjo", "mare"), cols, lins, on)
            self.quadrados(s, 0, y0, passo, ordem,
                           mistura("FFFFFF", 13, self.p["fundo"]),
                           nome="Mil quadrados")
            acesas = ordem[:on]
            # a forma acesa cobre as mesmas posições
            topo_l = min(l for _, l in acesas)
            c0 = min(c for c, _ in acesas)
            self.quadrados(s, c0 * passo, y0 + topo_l * passo, passo,
                           [(c - c0, l - topo_l) for c, l in acesas],
                           self.p["destaque"], nome=f"{on} de 1.000")
            pt = cabe(m["titulo"], 7.1, 1.15, 40, 26, True, .95, 2, -.8)
            self.txt(s, M, .38, equilibra(m["titulo"], 7.1, pt, True, -.8),
                     1.15, m["titulo"], pt, True,
                     entrelinha=.95, aperto=-.8, nome="Título")
            sub = " · ".join(x for x in [m.get("subtitulo"), m.get("data"),
                                         m.get("autor")] if x)
            self.txt(s, M, 1.66, 7.6, .24, sub, 11, cor=self.p["suave"])
            xd = 8.35
            pv = cabe(cp["valor"], 2.2, .9, 54, 30, True, 1, 1, -1.8)
            lv = largura(cp["valor"], pv, True, -1.8) + .28
            self.txt(s, xd, .30, lv + .2, .9, cp["valor"], pv, True,
                     self.p["destaque"], aperto=-1.8, confere=False)
            tw = PAG_L - M - xd - lv
            self.txt(s, xd + lv, .45, tw, 1.5, cp["legenda"], 11.5,
                     cor=self.p["tinta"], entrelinha=1.08,
                     apos=(cp["fonte"], 9, self.p["suave"])
                     if cp.get("fonte") else None)

    @staticmethod
    def arranjo(tipo, cols, lins, n):
        """Ordem de acender. mare: massa que avança. espalhado: poucos no
        meio de muitos. miolo: um bloco pequeno cercado do resto."""
        cel = [(c, l) for c in range(cols) for l in range(lins)]
        if tipo == "miolo":
            lar = max(1, round(math.sqrt(n * 1.8)))
            c0, l0 = cols // 2 - lar // 2, lins // 2 - 1
            bloco = [(c0 + k % lar, l0 + k // lar) for k in range(n)]
            return bloco + [c for c in cel if c not in set(bloco)]
        if tipo == "espalhado":
            # proporção áurea nas duas direções: disperso e sempre igual
            vistos, ordem, k = set(), [], 0
            while len(ordem) < len(cel):
                k += 1
                p = (int((k * .7548776662) % 1 * cols),
                     int((k * .5698402910) % 1 * lins))
                if p not in vistos:
                    vistos.add(p)
                    ordem.append(p)
                if k > 40000:
                    ordem += [c for c in cel if c not in vistos]
            return ordem
        return [(c, lins - 1 - l) for c in range(cols) for l in range(lins)]

    def sumario(self, paginas):
        s = self.novo()
        self.onde = "sumário"
        e = self.escuro
        xl = 4.75
        self.forma(s, 0, 0, xl, PAG_A, e["fundo"])
        pg = self.spec["pensamento_governante"]
        self.forma(s, M, .62, .2, .2, e["destaque"])
        self.txt(s, M + .32, .60, 3, .24, "A resposta", 13, True,
                 e["destaque"])
        pt = cabe(pg, xl - M - .55, 5.6, 32, 17, True, 1.02, None, -.6)
        self.txt(s, M, 1.12, xl - M - .5, 5.7, pg, pt, True, "FFFFFF",
                 entrelinha=1.02, aperto=-.6)
        its = self.spec["sumario_executivo"]
        n = len(its)
        x0 = xl + .55
        w = PAG_L - M - x0
        top, bot = .62, 6.75
        fx = (bot - top) / n
        tem = any(i.get("numero") for i in its)
        cn = 2.35 if tem else 0
        for k, it in enumerate(its):
            y = top + k * fx
            if k:
                self.linha(s, x0, y - .12, x0 + w, y - .12)
            num = it.get("numero")
            ult = k == n - 1
            if num:
                pv = cabe(num["valor"], cn - .3, .7, 40, 22, True, 1, 1,
                          -1.2)
                self.txt(s, x0, y, cn - .1, .7, num["valor"], pv, True,
                         self.p["destaque_texto"] if ult
                         else self.p["tinta"], aperto=-1.2)
                self.txt(s, x0, y + pv * 1.17 / 72 + .04, cn - .35, .55,
                         num["rotulo"], 10.5, cor=self.p["suave"],
                         entrelinha=1.05)
            tw = w - cn - .75
            pt = cabe(it["texto"], tw, fx - .3, 14.5, 11.5, False, 1.12)
            self.txt(s, x0 + cn, y + .07, tw, fx - .3, it["texto"], pt,
                     ult, entrelinha=1.12)
            pgs = paginas.get(it.get("secao"))
            if pgs:
                ref = f"p. {pgs[0]}" + (f"–{pgs[-1]}" if len(pgs) > 1
                                        else "")
                self.txt(s, PAG_L - M - .7, y + .09, .7, .2, ref, 10,
                         cor=self.p["suave"], alinha="d")
        lx = x0
        for g, t in (("fato", "Fato com fonte"), ("inferencia", "Inferência"),
                     ("aposta", "Aposta"), ("falta", "Falta saber")):
            self.marca_grau(s, lx, RODAPE - .01, g)
            self.txt(s, lx + .24, RODAPE - .03, 1.6, .2, t, 10.5,
                     cor=self.p["suave"])
            lx += .24 + largura(t, 10.5) + .32
        self.txt(s, PAG_L - M - .8, RODAPE - .02, .8, .2, str(self.pagina),
                 9, True, self.p["suave"], "d")

    def divisor(self, numero, titulo, slides):
        """Abertura de capítulo: número monumental e o que vem nele."""
        s = self.novo("escuro")
        self.onde = f"divisor {numero}"
        self.txt(s, -.35, 2.05, 7, 6.4, str(numero), 520, True,
                 mistura("FFFFFF", 11, self.p["fundo"]), aperto=-20,
                 confere=False)
        x = 5.2
        w = PAG_L - M - x
        pt = cabe(titulo, w, 2.4, 44, 28, True, .97, 3, -1)
        self.txt(s, x, .62, w, 2.4, titulo, pt, True, entrelinha=.97,
                 aperto=-1)
        y = max(.9 + altura(titulo, w, pt, True, .97, -1), 3.3)
        for pag, t in slides:
            self.linha(s, x, y, x + w, y)
            alt = altura(t, w - 1, 13, False, 1.08)
            self.txt(s, x, y + .13, w - 1, alt, t, 13, entrelinha=1.08,
                     cor=self.p["suave"])
            self.txt(s, x + w - .6, y + .13, .6, .2, str(pag), 13, True,
                     self.p["destaque"], "d")
            y += alt + .30
        self.rodape(s)

    def declaracao(self, s, sl):
        """Uma frase só, no meio do deck, quando ela vale a pausa."""
        t = sl["titulo_acao"]
        pt = cabe(t, 11.2, 4.2, 60, 34, True, .98, 5, -1.4)
        self.trilha(s, sl.get("secao"))
        self.txt(s, M, 1.5, 11.2, 4.2, t, pt, True, entrelinha=.98,
                 aperto=-1.4, ancora="m")
        if sl.get("apoio"):
            self.txt(s, M, 6.0, 8.5, .6, sl["apoio"], 14,
                     cor=self.p["suave"], entrelinha=1.1)

    def lacunas(self):
        """O que o deck não sabe. Sai sozinha do registro de números."""
        falt = [n for n in self.numeros if n.get("faltante")]
        if not falt:
            return
        s = self.novo("escuro")
        self.onde = "lacunas"
        self.txt(s, .05, .46, 4.8, 7.4, "?", 520, True, self.p["destaque"],
                 confere=False, aperto=-10)
        x = 5.0
        w = PAG_L - M - x
        n = len(falt)
        padrao = ("Falta 1 número, e ele pode mudar a decisão" if n == 1 else
                  f"Faltam {n} números, e eles podem mudar a decisão")
        t = self.spec["meta"].get("titulo_lacunas") or padrao
        pt = cabe(t, w, 1.1, 30, 22, True, .97, 2, -.6)
        self.txt(s, x, .62, equilibra(t, w, pt, True, -.6), 1.1, t, pt, True,
                 entrelinha=.97, aperto=-.6)
        y = 1.0 + altura(t, w, pt, True, .97, -.6)
        self.txt(s, x, y, 5.6, .22, "O dado que falta", 11,
                 cor=self.p["suave"])
        self.txt(s, x + 5.75, y, w - 5.75, .22, "Quem fecha", 11,
                 cor=self.p["suave"])
        y += .32
        fx = min((6.7 - y) / n, 1.35)
        for f in falt:
            self.linha(s, x, y, x + w, y)
            rot = f["rotulo"].lstrip("? ").strip()
            rot = rot[:1].upper() + rot[1:]
            if ":" in rot:
                a, b = rot.split(":", 1)
                rot = f"**{a}**\n{b.strip()[:1].upper()}{b.strip()[1:]}"
            pt = cabe(rot, 5.5, fx - .24, 13.5, 11, False, 1.08)
            self.txt(s, x, y + .13, 5.5, fx - .18, rot, pt, entrelinha=1.08)
            self.txt(s, x + 5.75, y + .13, w - 5.75, fx - .18,
                     f.get("quem", "A definir"), 13, True,
                     self.p["destaque"], entrelinha=1.05)
            y += fx
        self.rodape(s)

    def proximos_passos(self):
        """O fecho é a decisão pedida, em corpo de capa. O resto é prazo."""
        ps = self.spec.get("proximos_passos", [])
        if not ps:
            return
        s = self.novo()
        self.onde = "próximos passos"
        e, d = self.escuro, ps[0]
        alto = 4.35 if len(ps) > 1 else PAG_A
        self.forma(s, 0, 0, PAG_L, alto, e["fundo"])
        self.forma(s, M, .62, .2, .2, e["destaque"])
        quem = " · ".join(v for v in (d.get("responsavel"), d.get("prazo"))
                          if v)
        self.txt(s, M + .32, .60, 9, .24, "A decisão pedida hoje", 13, True,
                 e["destaque"])
        larg = UTIL - .4
        pt = cabe(d["acao"], larg, 2.3, 56, 30, True, .98, 3, -1.4)
        larg = equilibra(d["acao"], larg, pt, True, -1.4)
        self.txt(s, M, 1.12, larg, 2.35, d["acao"], pt, True, "FFFFFF",
                 entrelinha=.98, aperto=-1.4, nome="Decisão")
        self.txt(s, M, alto - .62, 9, .26, quem, 14, cor=e["suave"])
        resto = ps[1:]
        if resto:
            vao = .5
            cw = (UTIL - vao * (len(resto) - 1)) / len(resto)
            for i, p in enumerate(resto):
                x = M + i * (cw + vao)
                y = alto + .42
                self.linha(s, x, y, x + cw, y, self.p["tinta"], 1.25)
                self.txt(s, x, y + .14, cw, .4, p.get("prazo", ""), 20, True,
                         aperto=-.4)
                pt = cabe(p["acao"], cw - .1, 1.0, 14, 11.5, False, 1.1)
                self.txt(s, x, y + .60, cw - .1, 1.02, p["acao"], pt,
                         entrelinha=1.1)
                self.txt(s, x, y + .76 + altura(p["acao"], cw - .1, pt, False,
                                                1.1), cw, .24,
                         p.get("responsavel", ""), 12, True,
                         self.p["destaque_texto"])
        self.rodape(s)

    def apendice_fontes(self):
        fs = self.spec.get("fontes", [])
        if not fs:
            return
        s = self.novo()
        self.onde = "fontes"
        n = sum(1 for x in self.numeros if x.get("fonte_id"))
        self.moldura(s, {"titulo_acao": f"Fontes: {n} números, "
                         f"{len(fs)} documento"
                         + ("s consultados" if len(fs) > 1
                            else " consultado"),
                         "subtitulo": "Link, trecho lido e data de acesso de "
                         "cada número estão na planilha que acompanha o "
                         "deck"}, secao="")
        cols = 3 if len(fs) > 6 else 2
        por = math.ceil(len(fs) / cols)
        vao = .45
        cw = (UTIL - vao * (cols - 1)) / cols
        for c in range(cols):
            y = 2.15
            for f in fs[c * por:(c + 1) * por]:
                x = M + c * (cw + vao)
                self.linha(s, x, y, x + cw, y)
                alt = altura(f["nome"], cw, 10.5, True, 1.05)
                self.txt(s, x, y + .1, cw, alt, f["nome"], 10.5, True,
                         entrelinha=1.05)
                dom = re.sub(r"^https?://(www\.)?", "", f.get("url", ""))
                dom = dom.split("/")[0]
                y += .13 + alt
                self.txt(s, x, y, cw, .2, f"Período: {f.get('periodo', '')}",
                         9.5, cor=self.p["suave"])
                self.txt(s, x, y + .18, cw, .2, dom + (
                    f" (lido em {f['acesso']})" if f.get("acesso") else ""),
                    9.5, cor=self.p["destaque_texto"], link=f.get("url"))
                y += .55
        self.rodape(s)
