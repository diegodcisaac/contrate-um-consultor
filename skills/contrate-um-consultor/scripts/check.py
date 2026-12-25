#!/usr/bin/env python3
"""QA do storyline.json do contrate-um-consultor.

Uso: python check.py storyline.json
Sai com código 1 se houver qualquer FALHA. AVISOs pedem revisão humana.

Código original, escrito para esta skill.
"""
import json
import re
import sys
from pathlib import Path

ROTULOS_PROIBIDOS = [
    "análise", "visão geral", "contexto", "mercado", "resultados",
    "overview", "update", "status", "introdução", "conclusão",
]

TIPOS = {
    "ranking", "grafico_barras", "colunas", "cascata", "grafico_linha",
    "linha", "inclinacao", "halteres", "composicao", "intervalo", "base",
    "unidades", "cem", "pontos", "equacao", "placar", "frentes", "opcoes", "gatilhos",
    "tabela", "bullets", "numero_grande", "contraste", "declaracao",
}
PICOS = {"numero_grande", "contraste", "declaracao"}
GRAUS = {"fato", "inferencia", "aposta", "falta"}
NUM = re.compile(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+(?:,\d+)?")


def numeros_em(texto):
    """Números escritos à brasileira dentro de um texto."""
    return [float(x.replace(".", "").replace(",", "."))
            for x in NUM.findall(texto or "")]


def desenhados(sl):
    """Valores que viram marca no slide (barra, ponto, área, quadrado)."""
    d = sl.get("dados") or {}
    vals = []
    for s in d.get("series", []):
        vals += [v for v in s.get("valores", []) if v is not None]
    vals += [v for v in d.get("valores", []) if v is not None]
    for lin in d.get("linhas", []):
        for c in ("valor", "de", "para"):
            if lin.get(c) is not None:
                vals.append(lin[c])
        vals += [p["valor"] for p in lin.get("partes", [])]
    vals += [n["valor"] for n in d.get("niveis", [])]
    vals += [p["valor"] for p in d.get("partes", [])]
    if d.get("referencia"):
        vals.append(d["referencia"]["valor"])
    regua = (sl.get("numero") or {}).get("regua") or {}
    vals += [p["valor"] for p in regua.get("partes", [])]
    if regua.get("marca"):
        vals.append(regua["marca"]["valor"])
    return vals


def monumentais(sl):
    """Textos em corpo grande, onde um número errado mais custa."""
    textos = [(sl.get("numero") or {}).get("valor")]
    textos += [x.get("valor") for x in sl.get("lados", [])]
    textos += [x.get("valor") for x in sl.get("itens", [])]
    textos += [(x.get("evidencia") or {}).get("valor")
               for x in sl.get("itens", [])]
    textos += [x.get("valor") for x in sl.get("termos", [])]
    return [t for t in textos if t]


def perto(v, registro):
    return any(abs(abs(v) - abs(r)) <= max(0.051, abs(r) * 0.005)
               for r in registro)


def main():
    if len(sys.argv) < 2:
        print("uso: python check.py storyline.json")
        return 2
    spec = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    falhas, avisos = [], []

    def falha(msg):
        falhas.append(msg)

    def aviso(msg):
        avisos.append(msg)

    # estrutura básica
    for campo in ("meta", "pensamento_governante", "sumario_executivo",
                  "slides"):
        if not spec.get(campo):
            falha(f"campo obrigatório ausente ou vazio: {campo}")
    if falhas:
        return relatar(falhas, avisos)

    secoes = {s["id"] for s in spec.get("secoes", [])}
    fontes = {f["id"]: f for f in spec.get("fontes", [])}
    numeros = spec.get("numeros", [])
    ids_num = [n["id"] for n in numeros]
    if len(ids_num) != len(set(ids_num)):
        falha("ids de números duplicados")
    slides = spec["slides"]
    ids_slide = {s["id"] for s in slides}

    # sumário executivo ↔ seções
    itens = spec["sumario_executivo"]
    if not 3 <= len(itens) <= 5:
        aviso(f"sumário executivo com {len(itens)} itens "
              "(o ideal é de 3 a 5)")
    for i, item in enumerate(itens, 1):
        if item.get("secao") and item["secao"] not in secoes:
            falha(f"item {i} do sumário aponta para seção inexistente: "
                  f"{item['secao']}")
        if len(item["texto"].split()) > 40:
            aviso(f"item {i} do sumário está longo "
                  f"({len(item['texto'].split())} palavras)")

    # slides e títulos de ação
    for sl in slides:
        titulo = sl.get("titulo_acao", "")
        palavras = titulo.split()
        if not titulo:
            falha(f"slide {sl['id']}: sem título de ação")
            continue
        if len(palavras) > 25:
            falha(f"slide {sl['id']}: título com {len(palavras)} palavras "
                  "(máximo 25)")
        elif len(palavras) > 21:
            aviso(f"slide {sl['id']}: título com {len(palavras)} palavras "
                  "(ideal: até 21)")
        if len(palavras) < 5:
            aviso(f"slide {sl['id']}: título curto demais para entregar "
                  "uma implicação — é rótulo ou frase?")
        if titulo.rstrip().endswith("."):
            aviso(f"slide {sl['id']}: título termina com ponto final")
        if titulo.strip().lower() in ROTULOS_PROIBIDOS:
            falha(f"slide {sl['id']}: título é um rótulo, não uma frase")
        if sl.get("secao") and sl["secao"] not in secoes:
            falha(f"slide {sl['id']}: seção inexistente {sl['secao']}")
        if sl["tipo"] in ("grafico_barras", "grafico_linha", "ranking",
                          "colunas", "linha", "inclinacao"):
            dados = sl.get("dados", {})
            cats = dados.get("categorias", [])
            for serie in dados.get("series", []):
                if len(serie.get("valores", [])) != len(cats):
                    falha(f"slide {sl['id']}: série '{serie.get('nome')}' "
                          "com valores ≠ categorias")
            if not sl.get("unidade"):
                aviso(f"slide {sl['id']}: gráfico sem linha de unidade")
        for fid in sl.get("fontes", []):
            if fid not in fontes:
                falha(f"slide {sl['id']}: fonte inexistente {fid}")

    # desenho: o que aparece grande precisa estar no registro
    faltam_quem = 0
    for sl in slides:
        tipo = sl["tipo"]
        if tipo not in TIPOS:
            falha(f"slide {sl['id']}: tipo desconhecido {tipo}")
            continue
        reg = [n["valor"] for n in numeros
               if n.get("slide") == sl["id"] and n.get("valor") is not None]
        reg_tudo = [n["valor"] for n in numeros if n.get("valor") is not None]
        soltos = sorted({v for v in desenhados(sl) if not perto(v, reg)})
        if soltos and spec["meta"].get("modo") != "fantasma":
            falha(f"slide {sl['id']}: valor desenhado sem registro: "
                  + ", ".join(str(v) for v in soltos))
        for texto in monumentais(sl):
            fora = [v for v in numeros_em(texto) if not perto(v, reg_tudo)]
            if fora:
                aviso(f"slide {sl['id']}: \"{texto}\" em corpo grande e fora "
                      "do registro")
        for nota in sl.get("leitura", []):
            if nota.get("grau") not in GRAUS:
                falha(f"slide {sl['id']}: grau inválido na leitura: "
                      f"{nota.get('grau')} (use {', '.join(sorted(GRAUS))})")
            if len(nota["texto"].split()) > 34:
                aviso(f"slide {sl['id']}: frase da leitura com mais de "
                      "34 palavras")
        pede = any(x.get("grau") == "falta" for x in sl.get("leitura", []))
        if pede and not any(n.get("faltante") for n in numeros
                            if n.get("slide") == sl["id"]):
            falha(f"slide {sl['id']}: a leitura diz que falta um número, e "
                  "ele não está no registro como faltante (some da página "
                  "de lacunas)")
        if len(sl.get("leitura", [])) > 3:
            aviso(f"slide {sl['id']}: mais de 3 frases na leitura")
        d = sl.get("dados") or {}
        cats = d.get("categorias") or [x.get("rotulo")
                                       for x in d.get("linhas", [])]
        acesas = d.get("destaques", [])
        for nome in acesas:
            if nome not in [str(c).replace("\n", " ") for c in cats]:
                falha(f"slide {sl['id']}: destaque inexistente: {nome}")
        if len(cats) > 2 and len(acesas) > len(cats) / 2 \
                and tipo != "intervalo":
            aviso(f"slide {sl['id']}: cor de conclusão em mais da metade "
                  "das categorias deixa de destacar")
        if tipo == "ranking" and not acesas:
            aviso(f"slide {sl['id']}: ranking sem a barra do título acesa")
        if tipo == "cem" and abs(sum(p["valor"] for p in d.get("partes", []))
                                 - 100) > 0.6:
            falha(f"slide {sl['id']}: as partes não somam 100")
        if tipo == "composicao" and d.get("sufixo") == "%":
            for lin in d["linhas"]:
                soma = sum(p["valor"] for p in lin["partes"])
                if abs(soma - 100) > 0.6:
                    falha(f"slide {sl['id']}: partes somam {soma:.1f}%, "
                          "e a barra diz que é o todo")

    # ritmo do deck: página igual cansa e nada pesa mais que nada
    tipos = [sl["tipo"] for sl in slides]
    for i in range(2, len(tipos)):
        if tipos[i] == tipos[i - 1] == tipos[i - 2]:
            aviso(f"slides {i - 1} a {i + 1}: três {tipos[i]} seguidos")
    if len(slides) >= 8:
        for t in sorted(set(tipos)):
            if tipos.count(t) / len(tipos) > 0.3:
                aviso(f"{t} em {tipos.count(t)} de {len(tipos)} slides: "
                      "procure a relação que cada um mostra")
        if not PICOS & set(tipos):
            aviso("deck sem slide de pico (numero_grande, contraste ou "
                  "declaracao): escolha o número que carrega o argumento")
        lado = sum(1 for sl in slides if sl.get("leitura")
                   and sl.get("leitura_posicao") != "abaixo"
                   and sl["tipo"] != "equacao")
        if lado / len(slides) > 0.7:
            aviso(f"leitura à direita em {lado} de {len(slides)} slides: "
                  "varie com leitura_posicao abaixo ou um slide inteiro")

    # abertura
    if len(spec["pensamento_governante"].split()) > 28:
        aviso("pensamento governante com mais de 28 palavras: ele é lido em "
              "corpo grande e precisa caber numa respiração")
    for i, item in enumerate(itens, 1):
        if not item.get("numero"):
            aviso(f"item {i} do sumário sem número âncora")
    capa = spec["meta"].get("capa_dado")
    if capa:
        if not 1 <= capa.get("acesos", 0) <= 1000:
            falha("capa_dado.acesos precisa ficar entre 1 e 1000")
        for v in numeros_em(capa.get("valor", "")):
            if not perto(v, [n["valor"] for n in numeros
                             if n.get("valor") is not None]):
                falha(f"capa: {capa['valor']} não está no registro")
            if "%" in capa["valor"] and abs(capa["acesos"] / 10 - v) > 0.06:
                falha(f"capa: {capa['acesos']} quadrados não representam "
                      f"{capa['valor']}")
        if not capa.get("fonte"):
            falha("capa_dado sem fonte")
    else:
        aviso("capa sem dado: escolha em capa_dado o percentual que "
              "resume a tese")
    for n in numeros:
        if n.get("faltante") and not n.get("quem"):
            faltam_quem += 1
    if faltam_quem:
        aviso(f"{faltam_quem} número(s) faltante(s) sem 'quem' vai fechar")

    # números: todo número tem fonte, fórmula ou marca explícita
    modo = spec["meta"].get("modo", "criar")
    for n in numeros:
        if n.get("slide") not in ids_slide:
            falha(f"número {n['id']}: slide inexistente {n.get('slide')}")
        tem_fonte = bool(n.get("fonte_id"))
        tem_formula = bool(n.get("formula"))
        if tem_fonte and n["fonte_id"] not in fontes:
            falha(f"número {n['id']}: fonte inexistente {n['fonte_id']}")
        if tem_formula:
            for entrada in n.get("entradas", []):
                if entrada not in ids_num:
                    falha(f"número {n['id']}: entrada inexistente {entrada}")
            if "{" not in n["formula"]:
                aviso(f"número {n['id']}: fórmula sem referências "
                      "{id} — não vira fórmula viva na planilha")
            if n.get("estimativa") and not n.get("premissas"):
                falha(f"número {n['id']}: estimativa sem premissas")
        if n.get("valor") is None and not tem_formula:
            if modo == "fantasma":
                pass  # "?" é o ponto do deck fantasma
            elif n.get("faltante"):
                pass  # "?" explícito: dado necessário nomeado no rótulo
            elif n.get("ilustrativo"):
                aviso(f"número {n['id']}: sem valor (ilustrativo)")
            else:
                falha(f"número {n['id']}: sem valor e sem marca — "
                      "use fonte, fórmula ou '?' explícito")
        if (n.get("valor") is not None and not tem_fonte
                and not tem_formula and not n.get("ilustrativo")):
            falha(f"número {n['id']}: valor sem fonte, sem fórmula e sem "
                  "marca de ilustrativo — número inventado não entra")

    # fontes completas
    for f in spec.get("fontes", []):
        for campo in ("nome", "periodo"):
            if not f.get(campo):
                aviso(f"fonte {f['id']}: sem {campo}")
        if f.get("url") and not f.get("acesso"):
            aviso(f"fonte {f['id']}: URL sem data de acesso")

    # números citados nos títulos existem nos dados?
    for sl in slides:
        citados = re.findall(r"(?<![A-Za-zÀ-ÿ])\d+(?:[.,]\d+)?%?(?![A-Za-zÀ-ÿ])", sl["titulo_acao"])
        do_slide = [n for n in numeros if n.get("slide") == sl["id"]]
        if citados and not do_slide:
            aviso(f"slide {sl['id']}: título cita número mas o slide não "
                  "tem nenhum número registrado")

    return relatar(falhas, avisos)


def relatar(falhas, avisos):
    for a in avisos:
        print(f"AVISO  {a}")
    for f in falhas:
        print(f"FALHA  {f}")
    if falhas:
        print(f"\n{len(falhas)} falha(s), {len(avisos)} aviso(s). "
              "Corrija as falhas antes de renderizar.")
        return 1
    print(f"ok — nenhuma falha, {len(avisos)} aviso(s).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
