# Spec do storyline.json

Um arquivo JSON descreve o deck inteiro. `check.py` valida; `render.py`
gera o `.pptx` e o `-fontes.xlsx` com o mesmo nome-base do arquivo
(`expansao.json` → `expansao.pptx` + `expansao-fontes.xlsx`).

## Estrutura

```json
{
  "meta": {
    "titulo": "Expansão para cidades médias do interior",
    "subtitulo": "Decisão de investimento — diretoria",
    "cliente": "Rede FarmaVida (fictícia)",
    "data": "19/12/2026",
    "autor": "Diego Isaac",
    "tema": "azul_noturno",
    "modo": "criar",
    "audiencia": "diretoria",
    "decisao": "aprovar ou vetar a expansão"
  },
  "pensamento_governante": "Devemos expandir...",
  "sumario_executivo": [
    {"texto": "Frase completa com o e-daí embutido", "secao": "s1"}
  ],
  "secoes": [
    {"id": "s1", "titulo": "O interior cresce mais rápido que a capital"}
  ],
  "slides": [ ... ],
  "fontes": [ ... ],
  "numeros": [ ... ],
  "proximos_passos": [
    {"acao": "Aprovar o piloto em 3 praças", "responsavel": "Diretoria",
     "prazo": "jan/2027"}
  ]
}
```

`modo`: `criar` · `compilar` · `profundo` · `fantasma` · `slide_unico`.
`tema`: `azul_noturno` · `grafite` · `verde_mata`.

## Slides

Campos comuns: `id`, `secao`, `tipo`, `titulo_acao`, `unidade` (linha sob
o título), `fontes` (ids das fontes do rodapé), `lateral` opcional
(`{"titulo": "...", "bullets": ["...", "..."]}` — interpreta o exhibit,
não repete). Opcionais visuais: `eyebrow` (sobrescreve o nome da seção
acima do título) e `subtitulo` (sobrescreve a linha de unidade).

| `tipo` | Corpo |
|---|---|
| `grafico_barras` | `dados: {categorias: [...], series: [{nome, valores: [...], destaque: true}], casas_decimais: 1, maximo: 100}` |
| `grafico_linha` | idem |
| `numero_grande` | `numero: {valor: "R$ 48 mi", rotulo: "...", contexto: "...", delta: "+12% no ano"}` (`delta` opcional, vira pílula) |
| `tabela` | `tabela: {cabecalhos: [...], linhas: [[...]], larguras: [3,1,1]}` |
| `bullets` | `bullets: ["frase completa...", "..."]` |

Valor `null` numa série é dado faltante: o gráfico mostra zero e o slide
precisa do registro "?" correspondente em `numeros` — use só no modo
`fantasma` ou com selo de dado necessário.

## Fontes

```json
{
  "id": "ibge-pmc-out26",
  "nome": "IBGE, Pesquisa Mensal de Comércio",
  "periodo": "out/2026",
  "url": "https://...",
  "trecho": "trecho literal de onde o valor saiu",
  "acesso": "19/12/2026"
}
```

Material do usuário também é fonte: `nome` é o arquivo, `trecho` é a
página/aba/célula, `url` pode ficar vazio.

## Números

Cada número que aparece em slide tem um registro:

```json
{
  "id": "n1",
  "slide": "s1-mercado",
  "rotulo": "Crescimento do varejo farmacêutico no interior, 12 meses",
  "valor": 11.4,
  "unidade": "%",
  "fonte_id": "abrafarma-2026"
}
```

Variantes:

- **Calculado:** `formula` com referências `{id}` + `entradas`:
  `"formula": "{n1} - {n2}", "entradas": ["n1", "n2"]`. Vira fórmula viva
  na planilha, apontando para as células dos números de entrada.
- **Estimativa:** `"estimativa": true` + `premissas: ["...", "..."]`
  (obrigatório) e, quando possível, `formula`.
- **Ilustrativo:** `"ilustrativo": true` — caso fictício ou exemplo; o
  rodapé do slide avisa.
- **Faltante ("?"):** `"valor": null` + `"faltante": true` + `rotulo`
  dizendo qual dado é necessário. No modo `fantasma` é o esperado; nos
  outros, o rodapé do slide ganha o aviso "DADO NECESSÁRIO (?)".

## O que o check.py cobra

- pensamento governante, sumário e slides presentes;
- item do sumário aponta para seção existente; slide idem;
- título de ação: até 25 palavras (falha acima; aviso acima de 21),
  sem ponto final, não é rótulo;
- série de gráfico com valores = categorias; gráfico com linha de unidade;
- todo número: slide existente; fonte existente ou fórmula com entradas
  existentes; estimativa com premissas; valor sem fonte/fórmula/marca é
  falha (número inventado não entra);
- fonte com nome, período e data de acesso quando há URL;
- número citado no título tem registro no slide.
