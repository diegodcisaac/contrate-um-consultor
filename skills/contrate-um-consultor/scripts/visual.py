"""Sistema visual do contrate-um-consultor.

A ideia: espaço no lugar de peso. O título começa sempre no mesmo eixo, o
texto de apoio recua em cinza e a cor marca só o que sustenta o título. Quando
há empate, ou quando não há dado, não há cor.

A tela é medida em pontos de 1280 x 720, com margem de 72 e doze colunas. São
cinco tamanhos de letra, e eles não encolhem para caber: se o conteúdo passar
do espaço, o render.py avisa e o slide se divide em dois.

A letra é a Inter, que vai dentro do arquivo. Onde ela não abrir, entra a
Arial. As cores são as do tema do PowerPoint: trocar a cor do tema troca a
apresentação inteira.

Barras, partes, linhas e a capa são gráficos nativos, editáveis pelos dados. O
número escrito ao lado é texto: quem mudar o dado muda o número junto.
"""
import datetime
import math
import re
import struct
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_MARKER_STYLE,
                             XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.enum.dml import MSO_THEME_COLOR as TC
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

# ---------------------------------------------------------------- temas
# fundo; tinta: o que se lê primeiro; apoio: o segundo plano; linha: fios;
# massa: o dado que só acompanha; cor: o que sustenta o título.
# Tinta, apoio e cor têm contraste de texto (4,5:1 ou mais) sobre o fundo.
TEMAS = {
    "claro": {"fundo": "F5F6F6", "tinta": "1A1D1F", "apoio": "5E656A",
              "linha": "D5D9DB", "massa": "C3C9CC", "cor": "00796B"},
    "terra": {"fundo": "F6F5F3", "tinta": "1F1C1A", "apoio": "66605B",
              "linha": "DBD7D3", "massa": "CBC6C1", "cor": "AD4A24"},
    "papel": {"fundo": "FFFFFF", "tinta": "16191C", "apoio": "5C6369",
              "linha": "DCE0E3", "massa": "C8CED2", "cor": "1F5FBF"},
    "escuro": {"fundo": "15191B", "tinta": "F2F4F4", "apoio": "A0A8AC",
               "linha": "343B3E", "massa": "4C5559", "cor": "8DB9EE"},
}
# Nomes de versões anteriores continuam funcionando.
APELIDOS = {"verde_mata": "claro", "limao": "claro", "azul_noturno": "escuro",
            "sol": "escuro", "coral": "terra", "grafite": "papel"}
TEMA_PADRAO = "claro"
TINTAS = {"fundo": TC.BACKGROUND_1, "tinta": TC.TEXT_1, "apoio": TC.TEXT_2,
          "linha": TC.BACKGROUND_2, "massa": TC.ACCENT_2, "cor": TC.ACCENT_1}

# ----------------------------------------------------------------- grade
L, H = 1280, 720
M, CALHA = 72, 24
COL = (L - 2 * M - 11 * CALHA) / 12
R = L - M


def col(n):
    """Onde começa a coluna n, de 1 a 12."""
    return M + (n - 1) * (COL + CALHA)


def vao(k):
    """Largura de k colunas."""
    return k * COL + (k - 1) * CALHA


A, B = col(1), col(4)         # a margem e o eixo do título
CHEIA = R - B                 # do eixo até a margem direita
PE = 652                      # onde fica a fonte do dado

# ----------------------------------------------------------------- letra
INTER, MEDIA, TITULO = "Inter", "Inter Medium", "Inter Display Medium"
ARQUIVOS = {INTER: "Inter-Regular.ttf", MEDIA: "Inter-Medium.ttf",
            TITULO: "InterDisplay-Medium.ttf"}
# papel: (tamanho na tela, entrelinha, distância entre letras, fonte)
PAPEIS = {
    "numero": (132, 1.0, -0.04, TITULO),
    "capa": (64, 1.1, -0.026, TITULO),
    "frase": (44, 1.18, -0.022, TITULO),
    "titulo": (32, 1.22, -0.016, TITULO),
    "texto": (20, 1.45, -0.004, INTER),
    "forte": (20, 1.45, -0.006, MEDIA),
    "nota": (16, 1.45, 0, INTER),
    "notaf": (16, 1.45, 0, MEDIA),
}
NATURAL = 1.21                # altura de linha da própria Inter


def _larguras(grupos):
    """Largura de cada letra, em centésimos do corpo: a maior entre a Inter e
    a Arial, para a quebra valer nas duas."""
    return {letra: w / 100 for w, letras in grupos.items() for letra in letras}


_TITULO = _larguras({
    22: "ijl",
    26: "'¦",
    28: " !,.:;I ÌÍÎÏìíîï",
    31: "[]|",
    33: "()`ft¡­´·¸¹",
    34: "/\\r",
    37: "“”",
    39: "²",
    40: "{}³",
    43: "\"-ª°º",
    47: "^",
    49: "*",
    50: "sz",
    52: "kx",
    53: "cvyçýÿ",
    54: "J",
    55: "¯",
    56: "17?L_aehnou¢¥§¨«¶»àáâãäåèéêëðñòóôõöùúûü–",
    57: "2",
    58: "5bdgpqµþ",
    59: "8£",
    60: "69",
    61: "#3F¿ßø",
    62: "TZ",
    63: "$04",
    64: "+<=>~¬±×÷",
    67: "&ABEKPSVXYÀÁÂÃÄÅÈÉÊËÝÞ",
    71: "¤",
    72: "CDHNRUÇÑÙÚÛÜ",
    73: "Ð",
    74: "®",
    77: "w",
    78: "GOQÒÓÔÕÖØ",
    83: "¼½¾",
    85: "m",
    87: "M",
    89: "%©æ",
    96: "W",
    100: "Æ…",
    102: "@",
})
_TEXTO = _larguras({
    25: "ijl",
    28: " I ÌÍÎÏìíîï",
    29: "¦",
    30: "!,.:",
    31: "'",
    32: ";",
    33: "¡­·¸¹",
    34: "`t´",
    35: "|",
    37: "()/[\\]",
    38: "f",
    39: "r",
    44: "{}",
    45: "²³",
    46: "-ª°º",
    47: "“”",
    48: "^",
    49: "\"",
    52: "*",
    54: "s",
    55: "¯",
    56: "1?_kxz¥–",
    57: "7Lav§àáâãäå",
    58: "Jcy¢çýÿ",
    59: "eèéêëð",
    60: "hnou¨µ¶ñòóôõöùúûü",
    61: "F«»¿ø",
    62: "25bdgpq£þ",
    63: "3689ß",
    64: "#Z",
    65: "$0T",
    66: "4",
    67: "&+<=>BEPS~¬±ÈÉÊË×Þ÷",
    69: "K",
    70: "XYÝ",
    71: "AVÀÁÂÃÄÅ",
    72: "DR",
    73: "CÇ",
    74: "HU¤®ÐÙÚÛÜ",
    76: "NÑ",
    78: "GOQÒÓÔÕÖØ",
    83: "w¼",
    86: "½",
    89: "m¾",
    91: "M©",
    92: "æ",
    99: "%",
    100: "WÆ…",
    102: "@",
})

def largura(texto, papel):
    """Largura do texto na tela, em pontos da grade."""
    tam, _, ls, fonte = PAPEIS[papel]
    tabela = _TITULO if fonte == TITULO else _TEXTO
    return sum(tabela.get(c, 0.7) + ls for c in texto) * tam


def linhas(texto, papel, larg):
    """Quebra o texto como o PowerPoint quebraria na largura dada."""
    prontas = []
    for bloco in str(texto).split("\n"):
        atual = ""
        for palavra in bloco.split(" "):
            teste = f"{atual} {palavra}" if atual else palavra
            if atual and largura(teste, papel) > larg:
                prontas.append(atual)
                atual = palavra
            else:
                atual = teste
        prontas.append(atual)
    return prontas


def altura(texto, papel, larg):
    tam, entre, _, _ = PAPEIS[papel]
    return len(linhas(texto, papel, larg)) * tam * entre


def quebra(texto, papel, larg):
    """Põe as quebras de linha à mão, com as linhas parelhas: a frase não
    termina com uma palavra solta e não muda de forma quando troca a letra."""
    texto = " ".join(str(texto).split())
    quantas = len(linhas(texto, papel, larg))
    if quantas < 2:
        return texto
    menor, maior = larg / quantas * 0.8, larg
    for _ in range(18):
        meio = (menor + maior) / 2
        cabe = linhas(texto, papel, meio)
        if (len(cabe) <= quantas
                and all(largura(c, papel) <= meio for c in cabe)):
            maior = meio
        else:
            menor = meio
    # um pouco mais largo que o mínimo: a primeira linha manda
    folga = min(larg, maior * 1.04)
    pronta = linhas(texto, papel, folga)
    return "\n".join(pronta if len(pronta) == quantas
                     else linhas(texto, papel, maior))


def nome_fonte(fonte):
    """Nome da fonte com quem a citou, quando o original não foi aberto."""
    nome = fonte.get("curto") or fonte["nome"]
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


MESES = "jan fev mar abr mai jun jul ago set out nov dez".split()
POR_EXTENSO = ("janeiro fevereiro março abril maio junho julho agosto setembro "
               "outubro novembro dezembro").split()


def mes(prazo):
    """'jan/2027' vira um número de meses; None se não for um mês."""
    lido = re.fullmatch(r"\s*([a-zç]{3})[a-zç]*[/ ](?:de )?(\d{4})\s*",
                        (prazo or "").lower())
    if not lido or lido[1] not in MESES:
        return None
    return int(lido[2]) * 12 + MESES.index(lido[1])


def junta(*partes):
    """Frases em sequência, com um ponto só entre elas."""
    return ". ".join(p.strip().rstrip(".") for p in partes if p and p.strip())


def eot(ttf):
    """Embrulha uma fonte TrueType no formato que o PowerPoint guarda dentro
    do arquivo (Embedded OpenType, versão 2.1, sem compressão)."""
    tabelas = {}
    for i in range(struct.unpack(">H", ttf[4:6])[0]):
        nome, _, onde, tam = struct.unpack(">4sLLL", ttf[12 + 16 * i:28 + 16 * i])
        tabelas[nome] = ttf[onde:onde + tam]
    os2, name = tabelas[b"OS/2"], tabelas[b"name"]
    _, quantos, base = struct.unpack(">HHH", name[:6])
    textos = {}
    for i in range(quantos):
        plat, _, lingua, ident, tam, onde = struct.unpack(
            ">6H", name[6 + 12 * i:18 + 12 * i])
        if plat == 3 and lingua == 0x409:
            textos[ident] = name[base + onde:base + onde + tam].decode(
                "utf-16-be").encode("utf-16-le")
    peso, _, tipo = struct.unpack(">HHH", os2[4:10])
    corpo = struct.pack("<LL", 0x00020001, 0) + os2[32:42] + struct.pack(
        "<BBLHH", 1, 0, peso, tipo, 0x504C)
    corpo += struct.pack("<4L", *struct.unpack(">4L", os2[42:58]))
    corpo += struct.pack("<2L", *struct.unpack(">2L", os2[78:86]))
    corpo += struct.pack("<L", struct.unpack(">L", tabelas[b"head"][8:12])[0])
    corpo += bytes(16) + bytes(2)
    for ident in (1, 2, 5, 4):
        t = textos.get(ident, b"")
        corpo += struct.pack("<H", len(t)) + t + bytes(2)
    corpo += struct.pack("<H", 0)          # sem endereço de origem
    return struct.pack("<LL", 8 + len(corpo) + len(ttf), len(ttf)) + corpo + ttf


class Deck:
    def __init__(self, spec, tema, letra="inter", base="."):
        self.spec = spec
        self.base = Path(base)
        self.arial = letra == "arial"
        self.t = dict(TEMAS[APELIDOS.get(tema, tema)])
        if spec["meta"].get("cor"):
            self.t["cor"] = spec["meta"]["cor"].lstrip("#").upper()
        self.secoes = {s["id"]: s["titulo"] for s in spec.get("secoes", [])}
        self.fontes = {f["id"]: f for f in spec.get("fontes", [])}
        self.numeros = spec.get("numeros", [])
        self.pagina_de, self.apertos, self.primeira = {}, [], {}
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Pt(960), Pt(540)
        nucleo = self.prs.core_properties
        nucleo.title = spec["meta"].get("titulo", "")
        nucleo.author = spec["meta"].get("autor", "")
        nucleo.comments = ""
        self._tema_do_arquivo()
        mestre = self.prs.slide_master
        for grupo in (mestre, *mestre.slide_layouts):
            for f in grupo.placeholders:   # o modelo de fábrica é 4:3
                if f._element.spPr.find(qn("a:xfrm")) is not None:
                    f.left = round(f.left * 4 / 3)
                    f.width = round(f.width * 4 / 3)
        if not self.arial:
            self._embute()

    # -------------------------------------------------- tema e letra
    def _tema_do_arquivo(self):
        """Cores e fontes do tema: o que a pessoa acrescentar depois já nasce
        no mesmo desenho, e trocar a cor do tema troca tudo."""
        parte = self.prs.slide_master.part.part_related_by(RT.THEME)
        xml = parte.blob.decode("utf-8")
        t = self.t
        for nome, hexa in (("dk1", t["tinta"]), ("lt1", t["fundo"]),
                           ("dk2", t["apoio"]), ("lt2", t["linha"]),
                           ("accent1", t["cor"]), ("accent2", t["massa"]),
                           ("accent3", t["apoio"]), ("accent4", t["tinta"]),
                           ("accent5", t["linha"]), ("accent6", t["cor"]),
                           ("hlink", t["tinta"]), ("folHlink", t["tinta"])):
            xml = re.sub(rf"(<a:{nome}>).*?(</a:{nome}>)",
                         rf'\g<1><a:srgbClr val="{hexa}"/>\g<2>', xml,
                         flags=re.S)
        for grupo, fonte in (("majorFont", TITULO), ("minorFont", INTER)):
            xml = re.sub(rf'(<a:{grupo}>\s*<a:latin typeface=")[^"]*',
                         rf"\g<1>{'Arial' if self.arial else fonte}", xml)
        parte._blob = xml.encode("utf-8")

    def _embute(self):
        """Guarda a Inter dentro do arquivo."""
        pasta = Path(__file__).resolve().parent.parent / "fontes"
        if not all((pasta / a).exists() for a in ARQUIVOS.values()):
            return
        raiz = self.prs.part._element
        lista = raiz.makeelement(qn("p:embeddedFontLst"), {})
        for i, (nome, arquivo) in enumerate(ARQUIVOS.items(), 1):
            parte = Part(PackURI(f"/ppt/fonts/font{i}.fntdata"),
                         "application/x-fontdata", self.prs.part.package,
                         eot((pasta / arquivo).read_bytes()))
            rid = self.prs.part.relate_to(parte, RT.FONT)
            item = lista.makeelement(qn("p:embeddedFont"), {})
            item.append(item.makeelement(qn("p:font"), {"typeface": nome}))
            item.append(item.makeelement(qn("p:regular"), {qn("r:id"): rid}))
            lista.append(item)
        raiz.find(qn("p:notesSz")).addnext(lista)
        raiz.set("embedTrueTypeFonts", "1")
        raiz.set("saveSubsetFonts", "1")

    # ------------------------------------------------------- primitivas
    def novo(self):
        self.s = self.prs.slides.add_slide(self.prs.slide_layouts[5])
        self.titulo_usado = False
        return self.s

    @property
    def pagina(self):
        return len(self.prs.slides)

    def aperto(self, sl, o_que):
        """O que não coube. O render.py mostra e sai com erro."""
        onde = sl if isinstance(sl, str) else sl["id"]
        self.apertos.append(f"{onde}: {o_que}")

    def txt(self, x, y, larg, trechos, papel="texto", tinta="tinta",
            alinha="esq", ancora="topo", titulo=False, link=None, alt=None):
        """Caixa de texto em pontos da grade. `trechos` é um texto ou uma
        lista de (texto, tinta). `titulo=True` usa o título de verdade do
        slide, que aparece no modo de estrutura e nos leitores de tela.
        Devolve onde o texto termina."""
        tam, entre, ls, fonte = PAPEIS[papel]
        if not isinstance(trechos, list):
            trechos = [(trechos, tinta)]
        inteiro = "\n".join(str(t) for t, _ in trechos)
        ocupa = altura(inteiro, papel, larg)
        if titulo and not self.titulo_usado:
            caixa, self.titulo_usado = self.s.shapes.title, True
        else:
            caixa = self.s.shapes.add_textbox(0, 0, 0, 0)
        # o programa põe a folga da linha toda em cima. Metade volta, para a
        # letra ficar no meio da linha, como no desenho
        sobe = (entre - NATURAL) * tam / 2
        caixa.left, caixa.top, caixa.width, caixa.height = (
            Pt(v * 0.75) for v in (x, y - sobe, larg, alt or ocupa))
        if link:                          # na caixa, e não no texto: sem
            caixa.click_action.hyperlink.address = link      # sublinhado
        quadro = caixa.text_frame
        quadro.word_wrap = True
        quadro.auto_size = None
        quadro.margin_left = quadro.margin_right = 0
        quadro.margin_top = quadro.margin_bottom = 0
        quadro.vertical_anchor = {"topo": MSO_ANCHOR.TOP,
                                  "meio": MSO_ANCHOR.MIDDLE,
                                  "base": MSO_ANCHOR.BOTTOM}[ancora]
        primeiro = True
        for conteudo, c in trechos:
            for pedaco in ([conteudo] if titulo else str(conteudo).split("\n")):
                p = (quadro.paragraphs[0] if primeiro
                     else quadro.add_paragraph())
                primeiro = False
                p.line_spacing = round(entre / NATURAL, 3)
                p.space_before = p.space_after = Pt(0)
                p.alignment = {"esq": PP_ALIGN.LEFT, "dir": PP_ALIGN.RIGHT,
                               "centro": PP_ALIGN.CENTER}[alinha]
                for k, parte in enumerate(str(pedaco).split("\n")):
                    if k:                 # quebra dentro do mesmo parágrafo
                        p.add_line_break()
                    # em número grande, cada sinal é um trecho: assim a
                    # vírgula não encosta no algarismo, em qualquer programa
                    solto = tam >= 32 and re.fullmatch(r"[\d.,%+−-]+", parte)
                    for trecho in (re.findall(r"[^.,]+|[.,]", parte)
                                   if solto else [parte]):
                        self._letra(p.add_run(), trecho, tam,
                                    0 if trecho in ".," and trecho else ls,
                                    fonte, c)
        return y + ocupa

    def _letra(self, r, texto, tam, ls, fonte, tinta):
        r.text = texto
        r.font.size = Pt(tam * 0.75)
        pr = r._r.get_or_add_rPr()
        pr.set("lang", "pt-BR")
        pr.set("b", "0")
        if ls:
            pr.set("spc", str(round(ls * tam * 75)))
        r.font.color.theme_color = TINTAS[tinta]
        r.font.name = "Arial" if self.arial else fonte
        if not self.arial:                # pista para a troca: sem serifa
            for marca, v in (("panose", "020B0604020202020204"),
                             ("pitchFamily", "34"), ("charset", "0")):
                pr.find(qn("a:latin")).set(marca, v)

    def ret(self, x, y, larg, alt, tinta="linha", descricao=None,
            tipo=MSO_SHAPE.RECTANGLE):
        f = self.s.shapes.add_shape(tipo, *(Pt(v * 0.75)
                                            for v in (x, y, larg, alt)))
        estilo = f._element.find(qn("p:style"))
        if estilo is not None:            # sem sombra nem borda do tema
            f._element.remove(estilo)
        f.fill.solid()
        f.fill.fore_color.theme_color = TINTAS[tinta]
        f.line.fill.background()
        if descricao:
            f._element.nvSpPr.cNvPr.set("descr", descricao)
        else:
            self._decorativa(f)
        return f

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

    def fio(self, x, y, larg, tinta="linha", e=1):
        return self.ret(x, y, larg, e, tinta)

    def quadro(self, sl, secao, titulo=None, fonte=None):
        """Seção, página, título no eixo e fonte no pé. Devolve onde o título
        termina e até onde o conteúdo pode ir."""
        self.novo()
        fim = 104
        if titulo:
            escrito = quebra(titulo, "titulo", CHEIA)
            if escrito.count("\n") > 2:
                self.aperto(sl, "título com mais de três linhas")
            fim = self.txt(B, 104, CHEIA + 20, escrito, "titulo", titulo=True)
        if secao:
            self.txt(A, 48, vao(6), secao, "nota", "apoio")
        self._pagina()
        limite = 640
        if fonte:
            fonte = quebra(fonte, "nota", CHEIA)
            n = fonte.count("\n") + 1
            topo = PE - (n - 1) * 23.2
            self.txt(B, topo, CHEIA, fonte, "nota", "apoio")
            limite = topo - 20
        return fim, limite

    def _pagina(self, direita=R):
        self.txt(direita - 100, 48, 100, str(self.pagina), "nota", "apoio", "dir")
        r = self.s.shapes[-1]._element.find(".//" + qn("a:r"))
        campo = r.makeelement(qn("a:fld"), {
            "id": "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}",
            "type": "slidenum"})
        campo.extend(list(r))
        r.getparent().replace(r, campo)

    # -------------------------------------------------- textos de apoio
    def secao(self, sl):
        return sl.get("chamada") or self.secoes.get(sl.get("secao"), "")

    def fonte_curta(self, sl):
        if sl.get("fonte_tela"):          # o detalhe fica nas notas
            return junta(sl.get("unidade"), sl["fonte_tela"])
        nomes = []
        for fid in sl.get("fontes", []):
            f = self.fontes.get(fid)
            if f:
                quando = f.get("periodo", "")
                dito = f"{sl.get('unidade', '')} {nome_fonte(f)}"
                nomes.append(nome_fonte(f) + (
                    f" ({quando})" if quando and quando not in dito else ""))
        inventado = any(n.get("ilustrativo") for n in self.numeros
                        if n.get("slide") == sl["id"])
        return junta(sl.get("unidade"), "; ".join(nomes),
                     "Números inventados para o exemplo" if inventado else "")

    def notas(self, sl):
        """O que sai da tela não se perde: vai para as notas do slide."""
        blocos = []
        n = sl.get("numero", {})
        for chave in ("delta", "contexto"):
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
        """A frase que muda a leitura. Na história ainda sem dados, diz também
        o que falta."""
        falta = [n["rotulo"] for n in self.numeros
                 if n.get("slide") == sl["id"] and n.get("faltante")]
        if self.spec["meta"].get("modo") not in ("fantasma", "slide_unico"):
            falta = []
        texto = junta(sl.get("ressalva"),
                      "Dado necessário (?): " + "; ".join(falta)
                      if falta else "")
        return texto + "." if texto else ""

    def _comentario(self, sl, y, limite, larg=vao(8)):
        """A leitura em cor e a ressalva em cinza, abaixo do dado."""
        for escrito, papel, tinta in ((sl.get("leitura"), "forte", "cor"),
                                      (self._ressalva(sl), "nota", "apoio")):
            if escrito:
                y = self.txt(B, y, larg, quebra(escrito, papel, larg), papel,
                             tinta) + 10
        if y - 10 > limite + 4:
            self.aperto(sl, "o texto abaixo do dado encosta na fonte")
        return y

    # ------------------------------------------------- gráficos nativos
    def _grafico(self, tipo, x, y, larg, alt, categorias, series, descricao,
                 dentro=(0, 0, 1, 1)):
        """Gráfico sem eixo, grade ou moldura. `dentro` é a área do dado, em
        fração da caixa."""
        dados = CategoryChartData()
        dados.categories = categorias
        for nome, valores in series:
            dados.add_series(nome, valores)
        quadro = self.s.shapes.add_chart(tipo, *(
            Pt(v * 0.75) for v in (x, y, larg, alt)), dados)
        quadro._element.nvGraphicFramePr.cNvPr.set("descr", descricao)
        graf = quadro.chart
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
        leiaute = area.find(qn("c:layout"))
        if leiaute is None:
            leiaute = area.makeelement(qn("c:layout"), {})
            area.insert(0, leiaute)
        for filho in list(leiaute):
            leiaute.remove(filho)
        manual = leiaute.makeelement(qn("c:manualLayout"), {})
        for tag, val in (("layoutTarget", "inner"), ("xMode", "edge"),
                         ("yMode", "edge"), *zip("xywh", dentro)):
            manual.append(manual.makeelement(qn(f"c:{tag}"),
                                             {"val": str(val)}))
        leiaute.append(manual)
        for eixo in (graf.category_axis, graf.value_axis):
            eixo.has_major_gridlines = eixo.has_minor_gridlines = False
            eixo.major_tick_mark = eixo.minor_tick_mark = XL_TICK_MARK.NONE
            eixo.tick_label_position = XL_TICK_LABEL_POSITION.NONE
            eixo.format.line.fill.background()
        return graf

    @staticmethod
    def _pinta(alvo, tinta):
        alvo.format.fill.solid()
        alvo.format.fill.fore_color.theme_color = TINTAS[tinta.split()[0]]
        if " " in tinta:                  # a mesma cor, mais perto do fundo
            alvo.format.fill.fore_color.brightness = (
                0.55 if tinta == "cor clara" else -0.4)
        alvo.format.line.fill.background()

    @staticmethod
    def _escrito(dados, v):
        return (dados.get("prefixo", "")
                + fmt_num(v, dados.get("casas_decimais", 1))
                + dados.get("sufixo", "")).replace(" ", "\u00a0")

    def _proporcao(self, y, partes, descricao, alt=6, x=B, larg=CHEIA):
        """Uma barra fina cortada na proporção exata, com um respiro entre as
        partes. partes: [(nome, valor, tinta)]"""
        caixa = alt * 3
        graf = self._grafico(XL_CHART_TYPE.BAR_STACKED_100, x,
                             y + alt / 2 - caixa / 2, larg, caixa, [""],
                             [(n, [v]) for n, v, _ in partes], descricao)
        graf.plots[0].gap_width, graf.plots[0].overlap = 200, 100
        for serie, (_, _, c) in zip(graf.series, partes):
            self._pinta(serie, c)
        corte, total = 0, sum(v for _, v, _ in partes)
        for _, v, _ in partes[:-1]:
            corte += v
            self.ret(x + larg * corte / total - 2, y - 1, 4, alt + 2, "fundo")

    # ---------------------------------------------------------- páginas
    def capa(self):
        """O título no eixo e, embaixo, cem traços. Os que têm cor são a
        parte de cem que o dado da capa diz."""
        m = self.spec["meta"]
        self.novo()
        titulo = quebra(m["titulo"], "capa", CHEIA)
        dado = m.get("capa") or {}
        numero = next((n for n in self.numeros
                       if n["id"] == dado.get("numero")), None)
        if numero and not 0 <= (numero.get("valor") or -1) <= 100:
            numero = None
        y = self.txt(B, 132 if numero else 236, CHEIA + 20, titulo, "capa",
                     titulo=True)
        if titulo.count("\n") > 2:
            self.aperto("capa", "título com mais de três linhas")
        if m.get("subtitulo"):
            y = self.txt(B, y + 14, CHEIA,
                         quebra(m["subtitulo"], "titulo", CHEIA), "titulo",
                         "apoio")
        for x, larg, escrito in ((A, vao(3), m.get("cliente")),
                                 (B, vao(6), ". ".join(filter(None, (
                                     m.get("data"), m.get("aviso")))))):
            if escrito:
                self.txt(x, 48, larg, escrito, "nota", "apoio")
        if m.get("autor"):
            self.txt(R - 300, 48, 300, m["autor"], "nota", "apoio", "dir")
        if not numero:
            return
        fonte = self.fontes.get(numero.get("fonte_id"))
        self._tracos(numero["valor"], dado.get("legenda", ""),
                     self.fonte_curta({"id": "", "fontes": [fonte["id"]]})
                     if fonte else "", max(y + 72, 400))
        if self.secoes:
            self.s.notes_slide.notes_text_frame.text = (
                f"O dado da capa: {fmt_num(numero['valor'])}%. "
                f"{numero['rotulo']}." + (
                    f" {nome_fonte(fonte)}, {fonte.get('periodo', '')}."
                    if fonte else ""))

    def _tracos(self, valor, legenda, fonte, topo):
        base, baixo = 588, 0.34
        cheio = [min(max(valor - i, 0), 1) for i in range(100)]
        cor = [round(c if c == 1 else c * (1 - baixo) + (baixo if c else 0), 4)
               for c in cheio]
        resto = [0 if c else baixo for c in cheio]
        graf = self._grafico(
            XL_CHART_TYPE.COLUMN_STACKED, A - 5, topo, R - A + 10, base - topo,
            [str(i + 1) for i in range(100)],
            [("Em cor", cor), ("Os outros", resto)],
            f"Cem traços, {fmt_num(valor)} em cor. {legenda}")
        graf.plots[0].gap_width, graf.plots[0].overlap = 290, 100
        graf.value_axis.minimum_scale = 0
        graf.value_axis.maximum_scale = 1
        for serie, c in zip(graf.series, ("cor", "massa")):
            self._pinta(serie, c)
        # o valor fica logo acima dos traços baixos, ou à esquerda deles
        escrito = f"{fmt_num(valor)}%"
        x = A + (R - A) * (math.ceil(valor) / 100) + 14
        if x + largura(escrito, "titulo") < R:
            self.txt(x, topo - 6, 200, escrito, "titulo", "cor")
        if len(linhas(legenda, "nota", CHEIA + 20)) > 1:
            self.aperto("capa", "legenda com mais de uma linha")
        self.txt(B, PE - 28, CHEIA + 20, legenda, "nota")
        if fonte:
            self.txt(B, PE - 4, CHEIA, fonte, "nota", "apoio")

    def resposta(self):
        """A recomendação em tinta cheia, a condição em cinza e o pedido."""
        frases = re.split(r"(?<=[.!?])\s+",
                          self.spec["pensamento_governante"].strip())
        curta, resto = frases[0].rstrip(".") + ".", " ".join(frases[1:])
        self.quadro("resposta", "Resposta")
        escrito = quebra(curta, "frase", CHEIA)
        y = self.txt(B, 148, CHEIA + 20, escrito, "frase", titulo=True)
        passos = self.spec.get("proximos_passos", [])
        limite = 566 if passos else 640
        if resto:
            resto = resto.rstrip(".") + "."
            papel = "frase" if y + altura(quebra(resto, "frase", CHEIA),
                                          "frase", 9e9) <= limite else "titulo"
            y = self.txt(B, y + (0 if papel == "frase" else 16), CHEIA + 20,
                         quebra(resto, papel, CHEIA), papel, "apoio")
        if y > limite:
            self.aperto("resposta", "frase longa demais")
        if passos:
            p = passos[0]
            prazo, quando = p.get("prazo", ""), mes(p.get("prazo"))
            if quando is not None:
                prazo = f"até {POR_EXTENSO[quando % 12]} de {quando // 12}"
            pedido = p["acao"] + (f", {prazo}" if prazo else "")
            self.fio(B, 590, CHEIA)
            self.txt(B, 610, vao(2), "Decisão de hoje", "nota", "apoio")
            self.txt(col(6), 610, vao(7), pedido, "nota")

    def resumo(self, onde):
        """Cada parte com a conclusão dela e a página onde começa. As páginas
        só se sabem no fim: `onde` guarda as caixas para preencher."""
        itens = self.spec["sumario_executivo"][:6]
        titulo = self.spec["meta"].get("resumo_titulo", "O caminho até a "
                                       "decisão")
        fim, _ = self.quadro("resumo", "Resumo", titulo)
        y0 = max(fim + 60, 208)
        passo = min(98, (664 - y0) / len(itens))
        for i, item in enumerate(itens):
            y = y0 + i * passo
            self.fio(A, y, R - A)
            nome = self.secoes.get(item.get("secao"), "")
            self.txt(A, y + 20, vao(3) - 8, quebra(nome, "texto", vao(3) - 8))
            fundo = self.txt(B, y + 20, vao(8),
                             quebra(item["texto"], "texto", vao(7)), "texto",
                             "apoio")
            if fundo > y + passo - 4:
                self.aperto("resumo", f"item {i + 1} longo demais")
            self.txt(R - 60, y + 20, 60, "0", "texto", "apoio", "dir")
            onde.append((self.s.shapes[-1], item.get("secao")))

    def divisor(self, titulo):
        self.quadro("divisor", "")
        self.txt(B, 236, CHEIA + 20, quebra(titulo, "frase", CHEIA), "frase",
                 titulo=True)

    def numero_grande(self, sl):
        """O número com espaço em volta. A linha mostra de que total ele é
        parte."""
        n = sl["numero"]
        fim, limite = self.quadro(sl, self.secao(sl), sl["titulo_acao"],
                                 self.fonte_curta(sl))
        valor = n["valor"].replace(" ", "\u00a0")
        papel = "numero" if largura(valor, "numero") <= CHEIA else "capa"
        y = max(238, fim + 52)
        self.txt(B - 5, y, CHEIA + 40, valor, papel)
        y += PAPEIS[papel][0] + 26
        if n.get("rotulo"):
            y = self.txt(B, y, vao(7), quebra(n["rotulo"], "texto", vao(6)))
        lidas = porcentagens(n["valor"])
        if n.get("parte") is not None:
            lidas = [float(n["parte"])]
        lidas = [p for p in lidas if 0 <= p <= 100]
        if lidas:
            p, topo = lidas[0], lidas[-1]
            partes = [("Parte do todo", p, "cor")]
            if topo > p:
                partes.append(("Até", round(topo - p, 4),
                               "cor funda" if self.t["fundo"] < "8" else
                               "cor clara"))
            partes.append(("O resto", round(100 - topo, 4), "massa"))
            y += 40
            if topo - p >= 8:             # os dois limites, sob a barra
                for v in (p, topo):
                    self.txt(B + CHEIA * v / 100 - 40, y + 16, 80,
                             fmt_num(v, 0 if v == int(v) else 1) + "%", "nota", "apoio", "centro")
            self._proporcao(y, partes, f"{n['valor']} {n.get('rotulo', '')}")
            if n.get("resto_rotulo"):
                self.txt(R - 400, y + 16, 400, n["resto_rotulo"], "nota",
                         "apoio", "dir")
            if n.get("resto_rotulo") or topo - p >= 8:
                y += 30
            y += 6
        self._comentario({**sl, "ressalva": junta(n.get("apoio"),
                                                  sl.get("ressalva"))},
                         y + 26, limite)

    def _destaques(self, dados, quantos):
        """O que ganha cor: o que está em `destaque`. Sem ele, nada."""
        marcas = dados.get("destaque") or []
        return ["cor" if i in marcas else "massa" for i in range(quantos)]

    def barras(self, sl):
        """Nome à esquerda, barra a partir do zero, valor na ponta."""
        dados = sl["dados"]
        nomes, series = dados["categorias"], dados["series"]
        k = len(series)
        fim, limite = self.quadro(sl, self.secao(sl), sl["titulo_acao"],
                                 self.fonte_curta(sl))
        tem = (39 if sl.get("leitura") else 0) + (
            altura(self._ressalva(sl), "nota", vao(8)) + 10
            if self._ressalva(sl) else 0)
        folga = 22 if tem else 0          # da última linha até o texto
        y0 = max(236, fim + 54)
        passo = min(104, (limite - y0 - tem - folga) / len(nomes))
        # com mais de uma série, o vão entre as barras é do tamanho delas
        grossa, salto = (18, 0) if k == 1 else (14, 28)
        larg_nome = vao(3) - 12
        detalhes = dados.get("detalhes") or [""] * len(nomes)
        ocupa = [altura(n, "texto", larg_nome) + (
            altura(d, "nota", larg_nome) if d else 0)
            for n, d in zip(nomes, detalhes)]
        if max(ocupa) + 10 > passo or passo < salto * k + 24:
            self.aperto(sl, "barras demais, ou nomes compridos demais")
        todos = [v for s in series for v in s["valores"] if v is not None]
        teto = dados.get("maximo") or max(0, *todos, 0) or 1
        piso = min(0, *todos, 0)
        rotulo = max((largura(self._escrito(dados, v), "forte")
                      for v in todos), default=60) + 30
        if k > 1:
            rotulo += max(largura(s["nome"], "nota") for s in series) + 10
        cheia = CHEIA - (0 if dados.get("maximo") else rotulo)
        esq = rotulo if piso < 0 else 0
        util = cheia - esq
        px = lambda v: B + esq + util * (v - piso) / (teto - piso)
        graf = self._grafico(
            XL_CHART_TYPE.BAR_CLUSTERED, B + esq, y0, util, passo * len(nomes),
            nomes, [(s["nome"], s["valores"]) for s in series],
            "; ".join(f"{n}: " + ", ".join(self._escrito(dados, s["valores"][i])
                                           for s in series)
                      for i, n in enumerate(nomes)))
        graf.plots[0].gap_width = min(500, round(
            100 * (passo - grossa - salto * (k - 1)) / grossa))
        graf.plots[0].overlap = 0 if k == 1 else -100
        graf.category_axis.reverse_order = True
        graf.value_axis.minimum_scale = piso
        graf.value_axis.maximum_scale = teto
        cores = self._destaques(dados, len(nomes))
        por_serie = (["cor", "massa", "apoio"] if dados.get("destaque") != []
                     else ["tinta", "massa", "apoio"])
        for j, (s, serie) in enumerate(zip(series, graf.series)):
            serie.invert_if_negative = False
            self._pinta(serie, por_serie[j % 3] if k > 1 else "massa")
            for i, v in enumerate(s["valores"]):
                meio = y0 + (i + 0.5) * passo + (j - (k - 1) / 2) * salto
                if v is None:             # dado que falta fica à vista
                    self.txt(B + esq, meio - 14.5, 60, "?", "forte")
                    continue
                if k == 1 and cores[i] == "cor":
                    self._pinta(serie.points[i], "cor")
                escrito = self._escrito(dados, v)
                if dados.get("maximo"):   # o 100 à vista, em um fio
                    self.fio(px(v), meio - 0.5, px(teto) - px(v), "massa")
                    self.txt(B, meio - 42, 200, escrito, "forte")
                    continue
                x = px(v) + 14 if v >= 0 else px(v) - 214
                papel = "forte" if k == 1 else "notaf"
                fim_x = self.txt(x, meio - PAPEIS[papel][0] * 0.725, 200,
                                 escrito, papel, "tinta",
                                 "esq" if v >= 0 else "dir")
                if k > 1 and i == 0 and v >= 0:
                    self.txt(x + largura(escrito, papel) + 10,
                             meio - 11.6, 260, s["nome"], "nota", "apoio")
        for i, (n, d) in enumerate(zip(nomes, detalhes)):
            y = y0 + (i + 0.5) * passo - (
                altura(n, "texto", larg_nome) / 2 if not d else 14.5)
            y = self.txt(A, y, larg_nome, n)
            if d:
                self.txt(A, y - 1, larg_nome, d, "nota", "apoio")
        if dados.get("maximo"):
            self.txt(R - 200, y0 + passo / 2 + 14, 200,
                     self._escrito({**dados, "casas_decimais": 0}, teto),
                     "nota", "apoio", "dir")
        self._comentario(sl, y0 + passo * len(nomes) + folga, limite)

    def partes(self, sl):
        """Partes de um todo: uma barra de margem a margem."""
        dados = sl["dados"]
        nomes, valores = dados["categorias"], dados["series"][0]["valores"]
        fim, limite = self.quadro(sl, self.secao(sl), sl["titulo_acao"],
                                 self.fonte_curta(sl))
        cores = self._destaques(dados, len(nomes))
        y, larg, total, x = max(300, fim + 100), R - A, sum(valores), A
        self._proporcao(y, list(zip(nomes, valores, cores)),
                        "; ".join(f"{n}: {self._escrito(dados, v)}"
                                  for n, v in zip(nomes, valores)),
                        alt=22, x=A, larg=larg)
        baixo = y + 46
        for nome, v in zip(nomes, valores):
            w = larg * v / total
            f = self.txt(x, y + 46, w, self._escrito(dados, v), "titulo")
            f = self.txt(x, f + 4, w - 20, nome, "texto", "apoio")
            baixo, x = max(baixo, f), x + w
        self._comentario(sl, baixo + 34, limite)

    def linha(self, sl):
        """A inclinação prova o título. Anos ficam na distância real."""
        dados = sl["dados"]
        cats, series = dados["categorias"], dados["series"]
        fim, limite = self.quadro(sl, self.secao(sl), sl["titulo_acao"],
                                 self.fonte_curta(sl))
        ressalva = self._ressalva(sl)
        if ressalva:
            texto = quebra(ressalva, "nota", vao(8))
            limite -= altura(texto, "nota", 9e9) + 8
            self.txt(B, limite + 4, CHEIA, texto, "nota", "apoio")
        anos = [int(c) for c in cats if re.fullmatch(r"\d{4}", str(c))]
        reais = len(anos) == len(cats) and len(cats) > 1
        ponta = max(largura(self._escrito(dados, v), "titulo")
                    for s in series for v in s["valores"][-1:]
                    if v is not None) if any(
                        s["valores"][-1] is not None for s in series) else 60
        if len(series) > 1:
            ponta = max(ponta, *(largura(s["nome"], "nota") for s in series))
        x0, x1 = A + 8, R - ponta - 30
        topo, chao = max(fim + 60, 240), limite - 52
        onde = [x0 + (x1 - x0) * ((a - anos[0]) / (anos[-1] - anos[0])
                                  if reais else i / max(1, len(cats) - 1))
                for i, a in enumerate(anos if reais else cats)]
        todos = [v for s in series for v in s["valores"] if v is not None]
        piso, teto = min(0, *todos), max(0, *todos) * 1.02 or 1
        py = lambda v: chao - (chao - topo) * (v - piso) / (teto - piso)
        # o trecho em cor é uma série por cima da outra
        corte = dados.get("destaque_desde")
        desenha, estilo = [], []
        for j, s in enumerate(series):
            v = s["valores"]
            if j == 0 and corte is not None:
                desenha += [(s["nome"], v[:corte + 1]
                             + [None] * (len(v) - corte - 1)),
                            (s["nome"] + ", em destaque",
                             [None] * corte + v[corte:])]
                estilo += ["massa", "cor"]
            else:
                desenha.append((s["nome"], v))
                estilo.append("cor" if j == 0 else "massa")
        folga = 14
        lw, lh = x1 - x0 + 2 * folga, chao - topo + 2 * folga
        self.fio(A, chao, x1 - A + 8)
        eixo = [datetime.date(a, 1, 1) for a in anos] if reais else cats
        graf = self._grafico(
            XL_CHART_TYPE.LINE_MARKERS, x0 - folga, topo - folga, lw, lh,
            eixo, desenha, sl["titulo_acao"],
            (round(folga / lw, 5), round(folga / lh, 5),
             round(1 - 2 * folga / lw, 5), round(1 - 2 * folga / lh, 5)))
        graf.value_axis.minimum_scale = piso
        graf.value_axis.maximum_scale = teto
        cruza = graf.value_axis._element.find(qn("c:crossBetween"))
        if cruza is not None:             # os pontos vão de ponta a ponta
            cruza.set("val", "midCat")
        for (nome, valores), serie, c in zip(desenha, graf.series, estilo):
            serie.smooth = False
            serie.format.line.color.theme_color = TINTAS[c]
            serie.format.line.width = Pt(2.25 if c == "cor" else 1.75)
            serie.marker.style = XL_MARKER_STYLE.CIRCLE
            serie.marker.size = 7 if c == "cor" else 6
            serie.marker.format.fill.solid()
            serie.marker.format.fill.fore_color.theme_color = TINTAS[c]
            serie.marker.format.line.fill.background()
        finais = []
        for j, s in enumerate(series):
            presentes = [i for i, v in enumerate(s["valores"])
                         if v is not None]
            if not presentes:
                continue
            poucos = len(presentes) <= 7 and len(series) == 1
            for i in presentes[:-1] if poucos else presentes[:1]:
                v = s["valores"][i]
                self.txt(onde[i] - (60 if i else 8), py(v) - 36,
                         120, self._escrito(dados, v), "nota", "apoio",
                         "centro" if i else "esq")
            i = presentes[-1]
            finais.append([py(s["valores"][i]), onde[i] + 22,
                           self._escrito(dados, s["valores"][i]), s["nome"]])
        abaixo = 0
        for y, x, escrito, nome in sorted(finais):
            y = max(y - 20, abaixo)
            f = self.txt(x, y, 200, escrito, "titulo")
            if len(series) > 1:
                f = self.txt(x, f - 2, 260, nome, "nota", "apoio")
            abaixo = f + 6
        salto = math.ceil(len(cats) / 12)
        for i, c in enumerate(cats):
            if i % salto == 0 or i == len(cats) - 1:
                self.txt(onde[i] - (60 if i else 8), chao + 12, 120, str(c),
                         "nota", "apoio", "centro" if i else "esq")
        for nota in dados.get("anotacoes", []):
            de, ate = nota["de"], nota["ate"]
            forte = corte is not None and de >= corte
            v = [series[0]["valores"][i] for i in (de, ate)]
            x = (onde[de] + onde[ate]) / 2
            w = largura(nota["texto"], "notaf") + 12
            self.txt(x + 30 if forte else x - w / 2,
                     (py(v[0]) + py(v[1])) / 2 + (26 if forte else 44), w,
                     nota["texto"], "notaf" if forte else "nota",
                     "cor" if forte else "apoio", "esq" if forte else "centro")

    def recomendacao(self, sl):
        """O que aprovar, em colunas. A cor marca a condição que decide."""
        itens = []
        for b in sl["bullets"]:
            if isinstance(b, dict):
                itens.append((b.get("titulo", ""), b["texto"]))
            else:
                lido = re.match(r"([^:.]{2,28}): (.+)", b)
                itens.append((lido[1], lido[2][0].upper() + lido[2][1:])
                             if lido else ("", b))
        nome = self.secao(sl)
        n = len(itens)
        w = (R - A - CALHA * (n - 1)) / n
        alto = max(altura(t, "texto", w - 10) for _, t in itens) + 60
        lado_a_lado = 2 <= n <= 4 and alto <= 250
        if lado_a_lado:
            itens = [(t, quebra(c, "texto", w - 10)) for t, c in itens]
        fonte = self.fonte_curta({**sl, "unidade": ""})
        _, limite = self.quadro(sl, nome, None, fonte)
        escrito = quebra(sl["titulo_acao"], "frase", CHEIA)
        if escrito.count("\n") > 2:
            self.aperto(sl, "título com mais de três linhas")
        fim = self.txt(B, 148, CHEIA + 20, escrito, "frase", titulo=True)
        y = max(404 if lado_a_lado else 300, fim + 56)
        marca = sl.get("destaque")
        if lado_a_lado:
            for i, (t, corpo) in enumerate(itens):
                x = A + i * (w + CALHA)
                self.fio(x, y, w, "cor" if i == marca else "linha",
                         2 if i == marca else 1)
                topo = self.txt(x, y + 22, w - 10, t, "forte") + 9 if t else (
                    y + 22)
                self.txt(x, topo, w - 10, corpo, "texto", "apoio")
            y += alto
        else:
            for i, (t, corpo) in enumerate(itens):
                self.fio(A, y, R - A, "cor" if i == marca else "linha",
                         2 if i == marca else 1)
                if t:
                    self.txt(A, y + 14, vao(3) - 8, t, "forte")
                y = self.txt(B, y + 14, CHEIA, corpo, "texto", "apoio") + 14
        self._comentario({**sl, "leitura": None}, y + 14, limite)
        if y > limite + 6:
            self.aperto(sl, "itens demais")

    def frase(self, sl):
        """Uma frase sozinha. É a pausa da apresentação."""
        fonte = self.fonte_curta(sl)
        _, limite = self.quadro(sl, self.secao(sl), None, fonte)
        escrito = quebra(sl["titulo_acao"], "frase", CHEIA)
        n = escrito.count("\n") + 1
        if n > 5:
            self.aperto(sl, "frase com mais de cinco linhas")
        y = self.txt(B, 236 if n < 4 else 184, CHEIA + 20, escrito, "frase",
                     titulo=True)
        if sl.get("apoio"):
            self.txt(B, y + 32, vao(8), quebra(sl["apoio"], "texto", vao(8)),
                     "texto", "apoio")

    def argumento(self, sl):
        """A conclusão em cima, os motivos embaixo em colunas curtas."""
        _, limite = self.quadro(sl, self.secao(sl), None, self.fonte_curta(sl))
        escrito = quebra(sl["titulo_acao"], "frase", CHEIA)
        y = self.txt(B, 148, CHEIA + 20, escrito, "frase", titulo=True) + 70
        partes = sl["paragrafos"]
        w = (CHEIA - 48 * (len(partes) - 1)) / len(partes)
        baixo = y
        for i, p in enumerate(partes):
            baixo = max(baixo, self.txt(B + i * (w + 48), y, w, p, "texto",
                                        "apoio"))
        if sl.get("fecho"):
            topo = max(540, baixo + 40)
            self.fio(B, topo, CHEIA)
            baixo = self.txt(B, topo + 20, CHEIA, sl["fecho"])
        if baixo > limite + 10 or len(partes) > 3:
            self.aperto(sl, "texto demais")

    def comparacao(self, sl):
        """As opções respondem às mesmas perguntas, na mesma linha."""
        c = sl["comparacao"]
        fim, limite = self.quadro(sl, self.secao(sl), sl["titulo_acao"],
                                 self.fonte_curta(sl))
        n = len(c["opcoes"])
        w = (CHEIA - CALHA * (n - 1)) / n
        xs = [B + i * (w + CALHA) for i in range(n)]
        y = max(236, fim + 54)
        for i, (x, nome) in enumerate(zip(xs, c["opcoes"])):
            marca = c.get("destaque") == i
            self.fio(x, y, w, "cor" if marca else "tinta", 2 if marca else 1)
            self.txt(x, y + 16, w - 10, nome, "forte")
        y += 68
        altos = [max(altura(q, "texto", vao(3) - 12),
                     *(altura(quebra(t, "texto", w - 16), "texto", 9e9)
                       for t in resp)) for q, *resp in c["linhas"]]
        sobra = (limite + 8 - y - sum(altos)) / len(altos)
        if sobra < 26:
            self.aperto(sl, "linhas demais na comparação")
        folga = min(48, max(sobra, 20))
        for (q, *resp), alto in zip(c["linhas"], altos):
            self.fio(A, y, R - A)
            self.txt(A, y + 20, vao(3) - 12, q, "texto", "apoio")
            for x, t in zip(xs, resp):
                self.txt(x, y + 20, w, quebra(t, "texto", w - 16))
            y += alto + folga

    def tabela(self, sl):
        """Tabela do próprio PowerPoint, com fio entre as linhas e nada mais."""
        tab = sl["tabela"]
        fim, limite = self.quadro(sl, self.secao(sl), sl["titulo_acao"],
                                 self.fonte_curta(sl))
        cab, corpo = tab["cabecalhos"], tab["linhas"]
        numerica = [j and all(re.match(r"^[+\-−]?(R\$ ?)?[\d?]", str(l[j]))
                              for l in corpo)
                    and max(len(str(l[j])) for l in corpo) <= 12
                    for j in range(len(cab))]
        pesos = tab.get("larguras") or [    # cada coluna pelo que ela traz
            min(480, 40 + max(largura(str(l[j]), "texto")
                              for l in [cab] + corpo))
            for j in range(len(cab))]
        larg = [(R - A) * p / sum(pesos) for p in pesos]
        quieta = set(tab.get("apoio", []))
        marca = tuple(tab.get("destaque") or ())
        papel = {j: "nota" if j in quieta and not numerica[j] else "forte"
                 if j == tab.get("forte") else "texto"
                 for j in range(len(cab))}
        y = max(214, fim + 32)
        altos = [38] + [max(altura(str(v), papel[j], larg[j] - 24)
                            for j, v in enumerate(l)) for l in corpo]
        folga = min(43, (limite - y - sum(altos)) / len(corpo))
        if folga < 16:
            self.aperto(sl, "linhas demais na tabela")
        altos = altos[:1] + [a + max(folga, 14) for a in altos[1:]]
        quadro = self.s.shapes.add_table(
            len(corpo) + 1, len(cab), *(Pt(v * 0.75) for v in (
                A, y, R - A, sum(altos))))
        quadro._element.nvGraphicFramePr.cNvPr.set("descr", sl["titulo_acao"])
        t = quadro.table
        t.horz_banding = False
        estilo = t._tbl.tblPr.find(qn("a:tableStyleId"))
        if estilo is not None:            # sem estilo e sem grade
            estilo.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
        for j, w in enumerate(larg):
            t.columns[j].width = Pt(w * 0.75)
        for i, linha in enumerate([cab] + corpo):
            t.rows[i].height = Pt(altos[i] * 0.75)
            for j, conteudo in enumerate(linha):
                c = t.cell(i, j)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                c.margin_left = 0 if not j else Pt(
                    27 if numerica[j - 1] and not numerica[j] else 9)
                c.margin_right = 0 if j == len(cab) - 1 and numerica[j] else (
                    Pt(9))
                c.margin_top = 0
                c.fill.background()
                qual = papel[j] if i else "nota"
                tam, entre, ls, fonte = PAPEIS[qual]
                c.margin_bottom = Pt((entre - NATURAL) * tam * 0.75)
                p = c.text_frame.paragraphs[0]
                p.line_spacing = round(entre / NATURAL, 3)
                p.alignment = PP_ALIGN.RIGHT if numerica[j] else PP_ALIGN.LEFT
                self._letra(p.add_run(), str(conteudo), tam, ls, fonte,
                            "apoio" if not i or j in quieta else
                            "cor" if (i - 1, j) == marca else "tinta")
                self._fio_celula(c, i < len(corpo))

    @staticmethod
    def _fio_celula(celula, embaixo):
        pr = celula._tc.get_or_add_tcPr()
        for pos, lado in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
            tem = lado == "a:lnB" and embaixo
            ln = pr.makeelement(qn(lado), {"w": "9525" if tem else "0"})
            if tem:
                solido = ln.makeelement(qn("a:solidFill"), {})
                solido.append(solido.makeelement(qn("a:schemeClr"),
                                                 {"val": "bg2"}))
                ln.append(solido)
            else:
                ln.append(ln.makeelement(qn("a:noFill"), {}))
            pr.insert(pos, ln)

    def foto(self, sl):
        """A foto sangra em uma faixa à esquerda do eixo e o texto não sai do
        lugar. Com `tamanho: meia`, ela ocupa a metade direita."""
        f = sl.get("foto") or {}
        self.novo()
        meia = f.get("tamanho") == "meia"
        x0, larg = (L / 2, L / 2) if meia else (0, B - 40)
        xt, cheia = (A, L / 2 - A - 40) if meia else (B, CHEIA)
        arquivo = f.get("imagem")
        caminho = self.base / arquivo if arquivo else None
        if caminho and caminho.exists():
            img = self.s.shapes.add_picture(str(caminho), 0, 0)
            w, h, quer = img.width, img.height, larg / H
            if w / h > quer:              # corta os lados, a partir do foco
                sobra, foco = 1 - quer * h / w, f.get("foco", 0.5)
                img.crop_left, img.crop_right = sobra * foco, sobra * (1 - foco)
            else:
                img.crop_top = img.crop_bottom = (1 - w / quer / h) / 2
            img.left, img.top = Pt(x0 * 0.75), 0
            img.width, img.height = Pt(larg * 0.75), Pt(H * 0.75)
            img._element.nvPicPr.cNvPr.set("descr", f.get("descricao", ""))
        else:                             # lugar guardado, com a medida
            self.ret(x0, 0, larg, H, "linha", "Lugar reservado para uma foto")
            self.txt(x0, H / 2 - 36, larg,
                     f"Lugar da foto\n{'1300 x 1450' if meia else '1000 x 2200'}"
                     " pixels ou mais", "nota", "apoio", "centro")
        self.txt(xt, 48, vao(4), self.secao(sl), "nota", "apoio")
        self._pagina(xt + cheia)
        escrito = quebra(sl["titulo_acao"], "frase", cheia)
        n = escrito.count("\n") + 1
        if n > 5:
            self.aperto(sl, "frase com mais de cinco linhas")
        y = self.txt(xt, 236 if n < 4 else 184, cheia + 20, escrito, "frase",
                     titulo=True)
        if sl.get("apoio"):
            corpo = min(cheia, vao(8))
            self.txt(xt, y + 32, corpo, quebra(sl["apoio"], "texto", corpo),
                     "texto", "apoio")
        pe = junta(self.fonte_curta(sl),
                   f"Foto: {f['credito']}" if f.get("credito") else "")
        if pe:
            pe = quebra(pe, "nota", cheia)
            self.txt(xt, PE - 23.2 * pe.count("\n"), cheia, pe, "nota",
                     "apoio")

    def lacunas(self):
        """Todo dado que falta, numa página só."""
        faltam = [n["rotulo"] for n in self.numeros
                  if n.get("faltante") or (n.get("valor") is None
                                           and not n.get("formula"))]
        if not faltam or self.spec["meta"].get("lacunas") is False:
            return
        titulo = self.spec["meta"].get("lacunas_titulo", "Ainda falta saber")
        fim, _ = self.quadro("lacunas", "Em aberto", titulo)
        mostra = faltam[:6] if len(faltam) <= 6 else faltam[:5] + [
            f"E mais {len(faltam) - 5}, na planilha de fontes"]
        y = max(236, fim + 60)
        papel = "titulo" if len(mostra) <= 3 else "texto"
        for f in mostra:
            self.fio(A, y, R - A)
            self.txt(A, y + 24, 60, "?", papel, "apoio")
            y = self.txt(B, y + 24, CHEIA, quebra(f, papel, vao(8)), papel) + 26
        self.fio(A, y, R - A)
        self.s.notes_slide.notes_text_frame.text = (
            "Dados que a apresentação não tem. A lista completa está na "
            "planilha de fontes.\n" + "\n".join(f"- {f}" for f in faltam))

    def proximos_passos(self):
        """Um calendário mostra o ritmo. Sem mês nos prazos, uma lista."""
        passos = self.spec.get("proximos_passos", [])
        if not passos:
            return
        mostra = passos[:6]
        titulo = self.spec["meta"].get(
            "passos_titulo", "O que fazer, quem faz e até quando")
        fim, _ = self.quadro("próximos passos", "Próximos passos", titulo)
        self.s.notes_slide.notes_text_frame.text = "\n".join(
            f"- {p['acao']}: {p.get('responsavel', '')}, {p.get('prazo', '')}"
            .rstrip(" ,:") for p in passos)
        prazos = [mes(p.get("prazo")) for p in mostra]
        calendario = None not in prazos and max(prazos) - min(prazos) < 12
        y = max(270, fim + 82)
        larg = vao(6) - 24
        mostra = [{**p, "acao": quebra(p["acao"], "texto", larg)}
                  for p in mostra]
        altos = [altura(p["acao"], "texto", larg) + 59 for p in mostra]
        aperta = min(1, (668 - y) / sum(altos))
        if aperta < 0.9:
            self.aperto("próximos passos", "passos demais ou longos demais")
        x0 = col(7)
        if calendario:
            ini = min(prazos)
            n = max(4, max(prazos) - ini + 1)
            passo = (R - x0) / n
            muda = len({(ini + i) // 12 for i in range(n)}) > 1
            for i in range(n):
                nome = MESES[(ini + i) % 12]
                if muda and (i == 0 or (ini + i) % 12 == 0):
                    nome += f" {(ini + i) // 12 % 100}"
                self.txt(x0 + passo * i - 10, y - 38, passo + 20, nome, "nota",
                         "apoio", "centro")
            if not muda:
                self.txt(A, y - 38, 100, str(ini // 12), "nota", "apoio")
        for i, (p, alto) in enumerate(zip(mostra, altos)):
            alto *= aperta
            self.fio(A, y, R - A)
            f = self.txt(A, y + 16 * aperta, larg, p["acao"])
            self.txt(A, f + 3, larg, p.get("responsavel", ""), "nota", "apoio")
            ultimo = i == len(mostra) - 1
            if calendario:
                cx = x0 + passo * (prazos[i] - ini + 0.5)
                self.ret(cx - 6, y + alto / 2 - 6, 12, 12,
                         "cor" if ultimo else "tinta",
                         f"{p['acao']}: {p['prazo']}", MSO_SHAPE.OVAL)
            else:
                self.txt(x0, y + 16 * aperta, R - x0, p.get("prazo", ""),
                         "forte" if ultimo else "texto",
                         "cor" if ultimo else "tinta")
            y += alto
        self.fio(A, y, R - A)

    def apendice_fontes(self):
        """Quem mediu, o que mediu e quando."""
        fontes = self.spec.get("fontes", [])
        for inicio in range(0, len(fontes), 8):
            self.quadro("fontes", "Fontes", "De onde vêm os números")
            y = 196
            for f in fontes[inicio:inicio + 8]:
                self.fio(A, y, R - A)
                mede = junta(f.get("mede"), "") or ""
                quando = f.get("periodo", "")
                meio = mede + (", " if mede and quando else "") + quando
                via = f"via {f['via']}" if f.get("via") else ""
                for x, larg, t, c, al in (
                        (A, vao(4), f.get("curto") or f["nome"],
                         "tinta", "esq"),
                        (col(5), vao(5), meio, "apoio", "esq"),
                        (R - vao(3), vao(3), via, "apoio", "dir")):
                    if t and largura(t, "nota") > larg:
                        self.aperto("fontes", f"'{t}' não cabe em uma linha")
                    if t:
                        self.txt(x, y + 13, larg, t, "nota", c, al,
                                 link=(f.get("url") or None)
                                 if x == A else None)
                y += 50
            self.fio(A, y, R - A)

    # ---------------------------------------------------------- montagem
    def conteudo(self, sl):
        tipo = sl["tipo"]
        valores = [v for s in sl.get("dados", {}).get("series", [])
                   for v in s["valores"]]
        if (valores and not any(v is not None for v in valores)
                and tipo == "grafico_linha"):
            self.numero_grande({**sl, "numero": {"valor": "?"}})
        elif tipo == "grafico_barras" and sl["dados"].get("partes"):
            self.partes(sl)
        else:
            {"grafico_barras": self.barras, "grafico_linha": self.linha,
             "numero_grande": self.numero_grande, "tabela": self.tabela,
             "bullets": self.recomendacao, "declaracao": self.frase,
             "texto": self.argumento, "comparacao": self.comparacao,
             "foto": self.foto}[tipo](sl)
        self.notas(sl)
        self.pagina_de[sl["id"]] = self.pagina
        self.primeira.setdefault(sl.get("secao"), self.pagina)

    def montar(self):
        meta = self.spec["meta"]
        if meta.get("modo") == "slide_unico":
            self.conteudo(self.spec["slides"][0])
            return self.prs
        paginas = []
        self.capa()
        self.resposta()
        self.resumo(paginas)
        divide = meta.get("divisores")
        if divide is None:
            divide = len(self.spec["slides"]) >= 15
        atual = None
        for sl in self.spec["slides"]:
            if divide and sl.get("secao") and sl["secao"] != atual:
                atual = sl["secao"]
                self.divisor(self.secoes[atual])
            self.conteudo(sl)
        for caixa, secao in paginas:
            caixa.text_frame.paragraphs[0].runs[0].text = str(
                self.primeira.get(secao, ""))
        self.lacunas()
        self.proximos_passos()
        self.apendice_fontes()
        return self.prs
