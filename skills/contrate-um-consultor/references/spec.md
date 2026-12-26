# O arquivo storyline.json

Um arquivo JSON descreve a apresentação inteira. Os nomes dos campos não mudam. `check.py` valida; `render.py`
gera o `.pptx` e o `-fontes.xlsx` com o mesmo nome-base do arquivo
(`expansao.json` → `expansao.pptx` + `expansao-fontes.xlsx`).

## Estrutura

```json
{
  "meta": {
    "titulo": "Abrir lojas em cidades médias?",
    "subtitulo": "Decisão sobre um piloto de expansão",
    "cliente": "Rede regional de farmácias",
    "data": "19/12/2026",
    "autor": "Nome de quem apresenta",
    "tema": "azul_noturno",
    "modo": "criar",
    "audiencia": "diretoria",
    "decisao": "aprovar ou vetar a expansão"
  },
  "pensamento_governante": "Vale aprovar um piloto...",
  "sumario_executivo": [
    {"texto": "Frase completa, que já conclui", "secao": "s1"}
  ],
  "secoes": [
    {"id": "s1", "titulo": "O tamanho do crescimento"}
  ],
  "slides": [ ... ],
  "fontes": [ ... ],
  "numeros": [ ... ],
  "proximos_passos": [
    {"acao": "Aprovar o piloto e o limite de gasto", "responsavel": "Diretoria",
     "prazo": "jan/2027"}
  ]
}
```

`modo`: `criar` · `compilar` · `profundo` · `fantasma` · `slide_unico`.
Em `slide_unico`, só `meta` e `slides` são obrigatórios, e o arquivo sai sem
capa, resumo nem lista de fontes. A fonte fica no rodapé e na planilha.
`tema`: `azul_noturno` · `grafite` · `verde_mata`.
`meta.divisores` (opcional): `true` ou `false`. Sem ele, os divisores de seção
aparecem só com 10 ou mais slides de conteúdo.

## Slides

Campos comuns: `id`, `secao`, `tipo`, `titulo_acao`, `unidade` (linha sob
o título), `fontes` (ids das fontes do rodapé), `lateral` opcional
(`{"titulo": "...", "bullets": ["...", "..."]}`, que explica o que o gráfico quer dizer,
sem repetir). Opcionais visuais: `eyebrow` (sobrescreve o nome da seção
acima do título) e `subtitulo` (sobrescreve a linha de unidade).

| `tipo` | Corpo |
|---|---|
| `grafico_barras` | `dados: {categorias: [...], series: [{nome, valores: [...], destaque: true}], casas_decimais: 1, maximo: 100}` |
| `grafico_linha` | idem |
| `numero_grande` | `numero: {valor: "R$ 48 mi", rotulo: "...", contexto: "...", delta: "+12% no ano"}` (`delta` opcional, vira pílula) |
| `tabela` | `tabela: {cabecalhos: [...], linhas: [[...]], larguras: [3,1,1]}` |
| `bullets` | `bullets: ["frase completa...", "..."]` |

Valor `null` numa série é dado que falta: o gráfico deixa o espaço vazio, e o
slide precisa do registro "?" correspondente em `numeros`.

Cada gráfico compara respostas da mesma pergunta, na mesma unidade.

## Fontes

```json
{
  "id": "ibge-pmc-out26",
  "nome": "IBGE, Pesquisa Mensal de Comércio",
  "periodo": "out/2026",
  "url": "https://...",
  "trecho": "trecho copiado da página, com o valor dentro",
  "acesso": "19/12/2026"
}
```

`via` (opcional): quem publicou, quando você não leu no original. Com
`"nome": "IQVIA"` e `"via": "Panorama Farmacêutico"`, o rodapé mostra "IQVIA,
via Panorama Farmacêutico". Não escreva "via" dentro de `nome`.

Pulou um pedaço do texto? Marque com "[...]". Dado lido em gráfico ou tabela:
diga qual é o gráfico e os valores lidos.

Material do usuário também é fonte: `nome` é o arquivo, `trecho` é a
página/aba/célula, `url` pode ficar vazio.

## Números

Cada número que aparece em slide tem um registro:

```json
{
  "id": "n1",
  "slide": "composicao",
  "rotulo": "Farmácias independentes, parte dos pontos de venda",
  "valor": 51.6,
  "unidade": "%",
  "fonte_id": "iqvia-panorama"
}
```

Variantes:

- **Calculado:** `formula` com referências `{id}` + `entradas`:
  `"formula": "{n1} - {n2}", "entradas": ["n1", "n2"]`. Vira fórmula viva
  na planilha, apontando para as células dos números de entrada.
- **Estimativa:** `"estimativa": true` + `premissas: ["...", "..."]`
  (obrigatório) e, quando possível, `formula`.
- **Ilustrativo:** `"ilustrativo": true`, para caso inventado; o
  rodapé do slide avisa.
- **Faltante ("?"):** `"valor": null` + `"faltante": true` + `rotulo`
  dizendo qual dado é necessário. No modo `fantasma` é o esperado; nos
  outros, o rodapé do slide ganha o aviso "DADO NECESSÁRIO (?)".

## O que o check.py confere

**Falha, precisa corrigir:**

- falta resposta em uma frase, resumo ou slides;
- item do resumo, slide, fonte ou entrada de conta aponta para algo que não
  existe;
- slide sem título, título que é só um rótulo ou com mais de 25 palavras;
- gráfico com número de valores diferente do número de categorias;
- número sem fonte, sem fórmula e sem marca; estimativa sem premissas.

**Aviso, quase sempre é erro:**

- título com mais de 21 palavras, curto demais ou com ponto final;
- gráfico sem linha de unidade;
- número no título sem registro no slide;
- valor que não aparece no trecho da fonte;
- fonte incompleta, sem data de acesso ou com "via" escrito dentro do nome.

O script não sabe se o trecho quer dizer o que o slide diz. Essa leitura é sua.
