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

TIPOS = {"grafico_barras": "dados", "grafico_linha": "dados",
         "numero_grande": "numero", "tabela": "tabela", "bullets": "bullets",
         "declaracao": "titulo_acao", "texto": "paragrafos",
         "comparacao": "comparacao", "foto": "foto"}
ROTULOS_PROIBIDOS = [
    "análise", "visão geral", "contexto", "mercado", "resultados",
    "overview", "update", "status", "introdução", "conclusão",
]


# Fundo de cada tema em visual.py, para conferir o contraste de `meta.cor`.
FUNDOS = {"claro": "F5F6F6", "terra": "F6F5F3", "papel": "FFFFFF",
          "escuro": "15191B"}


def contraste(a, b):
    """Razão de contraste entre duas cores em hexadecimal (WCAG)."""
    def luz(c):
        canais = [int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        canais = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
                  for v in canais]
        return sum(p * v for p, v in zip((0.2126, 0.7152, 0.0722), canais))
    alto, baixo = sorted((luz(a), luz(b)), reverse=True)
    return (alto + 0.05) / (baixo + 0.05)


def formas_do_valor(valor):
    """Jeitos de escrever um número em português: 1234.5 vira 1.234,5."""
    formas = set()
    for casas in range(0, 4):
        if abs(round(valor, casas) - valor) < 1e-9:
            us = f"{abs(valor):,.{casas}f}"
            br = us.replace(",", "X").replace(".", ",").replace("X", ".")
            formas.update({br, br.replace(".", "")})
    return formas


def aparece(valor, texto):
    """O número está escrito no texto, sem ser pedaço de outro número?"""
    return any(re.search(r"(?<![\d.,])" + re.escape(f) + r"(?![.,]?\d)", texto)
               for f in formas_do_valor(valor))


def main():
    if len(sys.argv) < 2:
        print("uso: python check.py storyline.json")
        return 2
    caminho = Path(sys.argv[1])
    base = caminho.parent
    spec = json.loads(caminho.read_text(encoding="utf-8"))
    falhas, avisos = [], []

    def falha(msg):
        falhas.append(msg)

    def aviso(msg):
        avisos.append(msg)

    # estrutura básica
    um_slide = spec.get("meta", {}).get("modo") == "slide_unico"
    obrigatorios = ("meta", "slides") if um_slide else (
        "meta", "pensamento_governante", "sumario_executivo", "slides")
    for campo in obrigatorios:
        if not spec.get(campo):
            falha(f"campo obrigatório ausente ou vazio: {campo}")
    if not um_slide and not spec.get("meta", {}).get("titulo"):
        falha("meta sem titulo")
    if um_slide and len(spec.get("slides", [])) > 1:
        falha("modo slide_unico com mais de um slide")
    for sl in spec.get("slides", []):
        tipo = sl.get("tipo")
        if tipo not in TIPOS:
            falha(f"slide {sl.get('id')}: tipo desconhecido: {tipo}")
        elif not sl.get(TIPOS[tipo]) and tipo != "foto":
            falha(f"slide {sl.get('id')}: {tipo} sem '{TIPOS[tipo]}'")
    if falhas:
        return relatar(falhas, avisos)

    if len(spec.get("proximos_passos", [])) > 6:
        aviso("mais de seis próximos passos: do sétimo em diante, só nas "
              "notas")

    secoes = {s["id"] for s in spec.get("secoes", [])}
    fontes = {f["id"]: f for f in spec.get("fontes", [])}
    numeros = spec.get("numeros", [])
    ids_num = [n["id"] for n in numeros]
    if len(ids_num) != len(set(ids_num)):
        falha("ids de números duplicados")
    slides = spec["slides"]
    ids_slide = {s["id"] for s in slides}

    # sumário executivo ↔ seções
    itens = spec.get("sumario_executivo", [])
    if not um_slide and not 3 <= len(itens) <= 5:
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
                  "uma conclusão. É assunto ou frase?")
        if titulo.rstrip().endswith("."):
            aviso(f"slide {sl['id']}: título termina com ponto final")
        if titulo.strip().lower() in ROTULOS_PROIBIDOS:
            falha(f"slide {sl['id']}: título é um rótulo, não uma frase")
        if sl.get("secao") and sl["secao"] not in secoes:
            falha(f"slide {sl['id']}: seção inexistente {sl['secao']}")
        if sl["tipo"] in ("grafico_barras", "grafico_linha"):
            dados = sl.get("dados", {})
            cats = dados.get("categorias", [])
            for serie in dados.get("series", []):
                if len(serie.get("valores", [])) != len(cats):
                    falha(f"slide {sl['id']}: série '{serie.get('nome')}' "
                          "com valores ≠ categorias")
            if not sl.get("unidade"):
                aviso(f"slide {sl['id']}: gráfico sem linha de unidade")
        for fid in sl.get("fontes", []) + sl.get("fontes_notas", []):
            if fid not in fontes:
                falha(f"slide {sl['id']}: fonte inexistente {fid}")

    # tudo que é desenhado tem registro: a forma do slide vem do dado
    todos = [n["valor"] for n in numeros
             if isinstance(n.get("valor"), (int, float))]
    for sl in slides:
        registrados = [n["valor"] for n in numeros
                       if n.get("slide") == sl["id"]
                       and isinstance(n.get("valor"), (int, float))]
        desenhados = [v for serie in sl.get("dados", {}).get("series", [])
                      for v in serie.get("valores", []) if v is not None]
        if sl.get("numero", {}).get("parte") is not None:
            desenhados.append(sl["numero"]["parte"])
        else:
            desenhados += [float(p.replace(".", "").replace(",", "."))
                           for p in re.findall(r"(\d+(?:[.,]\d+)?)\s*%", str(
                               sl.get("numero", {}).get("valor", "")))]
        for v in desenhados:
            if not any(abs(abs(v) - abs(r)) < 1e-9 for r in registrados):
                falha(f"slide {sl['id']}: desenha {v} sem número registrado")
        if sl["tipo"] == "grafico_barras" and sl["dados"].get("partes"):
            valores = [v for v in sl["dados"]["series"][0]["valores"]]
            if None in valores or min(valores) < 0:
                falha(f"slide {sl['id']}: 'partes' pede todos os valores, "
                      "sem falta e sem negativo")
            elif (sl["dados"].get("sufixo") == "%"
                  and abs(sum(valores) - 100) > 1):
                falha(f"slide {sl['id']}: as partes somam {sum(valores):.1f}%"
                      ", e não 100%")
            elif min(valores) < 0.12 * sum(valores):
                falha(f"slide {sl['id']}: há parte com menos de 12% do todo, "
                      "e o nome não cabe. Junte em 'Outros' ou use colunas")
        marcados = sl.get("dados", {}).get("destaque") or []
        quantas = len(sl.get("dados", {}).get("categorias", []))
        if any(not 0 <= i < quantas for i in marcados):
            falha(f"slide {sl['id']}: 'destaque' aponta para uma categoria "
                  "que não existe. A primeira é 0")
        elif quantas > 1 and len(marcados) == quantas:
            aviso(f"slide {sl['id']}: tudo em destaque é nada em destaque")
        for celula in [str(c) for linha in sl.get("tabela", {}).get(
                "linhas", []) for c in linha[1:]]:
            lido = re.fullmatch(r"[+\-−]?(?:R\$ ?)?([\d.]+(?:,(\d+))?)"
                                r"(?: ?(?:%|p\.p\.))?", celula)
            if not lido or re.fullmatch(r"(19|20)\d\d", celula):
                continue
            v = float(lido[1].replace(".", "").replace(",", "."))
            casas = len(lido[2] or "")
            if not any(abs(abs(x) - v) <= 0.5 * 10 ** -casas + 1e-9
                       for x in todos):
                falha(f"slide {sl['id']}: a tabela mostra {celula} sem "
                      "número registrado")
        if sl["tipo"] == "foto" and (sl.get("foto") or {}).get("imagem"):
            if not (base / sl["foto"]["imagem"]).exists():
                aviso(f"slide {sl['id']}: imagem não encontrada. Sai o lugar "
                      "reservado")
            if not sl["foto"].get("credito"):
                falha(f"slide {sl['id']}: foto sem crédito. Diga autor e "
                      "licença")
            if not sl["foto"].get("descricao"):
                aviso(f"slide {sl['id']}: foto sem descrição para leitor de "
                      "tela")
        maximo = sl.get("dados", {}).get("maximo")
        if maximo and any(v > maximo for v in desenhados):
            falha(f"slide {sl['id']}: 'maximo' menor que um dos valores")
        if sl["tipo"] == "bullets" and sl.get("lateral"):
            aviso(f"slide {sl['id']}: a lateral vai para as notas. Se ela "
                  "traz a dúvida mais forte, use um slide 'declaracao'")

    # a cor da empresa precisa ser lida como texto sobre o fundo
    cor = spec["meta"].get("cor")
    if cor and not re.fullmatch(r"#?[0-9A-Fa-f]{6}", cor):
        falha(f"cor '{cor}': use seis dígitos, como #7A3E9D")
    elif cor:
        fundo = FUNDOS.get(spec["meta"].get("tema", "claro"))
        razao = contraste(cor.lstrip("#"), fundo) if fundo else 21
        if razao < 4.5:
            falha(f"cor {cor}: contraste de {razao:.1f} com o fundo, e o "
                  "mínimo é 4,5. Escureça ou clareie a cor, ou troque o tema")

    # o dado da capa é um número da apresentação, entre 0 e 100
    capa = spec["meta"].get("capa")
    if capa:
        dado = next((n for n in numeros if n["id"] == capa.get("numero")),
                    None)
        if not dado or not isinstance(dado.get("valor"), (int, float)):
            falha("capa: 'numero' não aponta para um número registrado")
        elif not 0 <= dado["valor"] <= 100 or "%" not in str(
                dado.get("unidade")):
            falha("capa: o dado precisa ser uma porcentagem de 0 a 100")
        if not capa.get("legenda"):
            falha("capa: sem 'legenda', ninguém sabe o que é cada traço")

    # números: todo número tem fonte, fórmula ou marca explícita
    modo = spec["meta"].get("modo", "criar")
    for n in numeros:
        if n.get("slide") not in ids_slide:
            falha(f"número {n['id']}: slide inexistente {n.get('slide')}")
        tem_fonte = bool(n.get("fonte_id"))
        tem_formula = bool(n.get("formula"))
        if tem_fonte and n["fonte_id"] not in fontes:
            falha(f"número {n['id']}: fonte inexistente {n['fonte_id']}")
        if (tem_fonte and n["fonte_id"] in fontes
                and isinstance(n.get("valor"), (int, float))):
            trecho = fontes[n["fonte_id"]].get("trecho", "")
            if trecho and not aparece(n["valor"], trecho):
                aviso(f"número {n['id']}: o valor não aparece no trecho da "
                      "fonte. Copie a parte da página que traz o número")
        if tem_formula:
            for entrada in n.get("entradas", []):
                if entrada not in ids_num:
                    falha(f"número {n['id']}: entrada inexistente {entrada}")
            if "{" not in n["formula"]:
                aviso(f"número {n['id']}: fórmula sem referências "
                      "{id}. Ela não vai funcionar na planilha")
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
                falha(f"número {n['id']}: sem valor e sem marca: "
                      "use fonte, fórmula ou '?' explícito")
        if (n.get("valor") is not None and not tem_fonte
                and not tem_formula and not n.get("ilustrativo")):
            falha(f"número {n['id']}: valor sem fonte, sem fórmula e sem "
                  "marca de ilustrativo. Número inventado não entra")

    # fontes completas
    for f in spec.get("fontes", []):
        for campo in ("nome", "periodo", "trecho"):
            if not f.get(campo):
                aviso(f"fonte {f['id']}: sem {campo}")
        if f.get("url") and not f.get("acesso"):
            aviso(f"fonte {f['id']}: URL sem data de acesso")
        if re.search(r"\bvia\b|citando", f.get("nome", "")):
            aviso(f"fonte {f['id']}: use o campo 'via' para dizer quem citou "
                  "o dado, e tente abrir o original")

    # números citados nos títulos têm registro no slide?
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
              "Corrija as falhas antes de gerar os arquivos.")
        return 1
    print(f"ok: nenhuma falha, {len(avisos)} aviso(s).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
