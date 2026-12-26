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
    "tema": "coral",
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
capa, resumo nem lista de fontes. A fonte fica no slide e na planilha.
`tema`: `coral` · `limao` · `sol` · `papel`.
`meta.divisores` (opcional): `true` ou `false`. Sem ele, os divisores de seção
aparecem só com 10 ou mais slides de conteúdo.
`meta.lacunas` (opcional): `false` tira a página "Ainda falta saber", que reúne
todos os números faltantes. `meta.lacunas_titulo` troca o título dela.
O primeiro item de `proximos_passos` é o pedido: ocupa a tela.

## Slides

Campos comuns: `id`, `secao`, `tipo`, `titulo_acao`, `unidade` (o que se mede,
de quem e quando), `fontes` (ids das fontes que aparecem no slide).

Opcionais:

- `ressalva`: uma frase, na tela, logo abaixo do título. Use quando sem ela a
  pessoa entenderia errado: "É o que as pessoas dizem que fazem, e não o que
  fizeram".
- `lateral`: `{"titulo": "...", "bullets": ["...", "..."]}`. Explica o que o
  dado quer dizer para a decisão. **Vai para as notas do slide**, e não para a
  tela.
- `fontes_notas`: ids das fontes citadas só nas notas.

| `tipo` | Corpo |
|---|---|
| `grafico_barras` | `dados: {categorias: [...], series: [{nome, valores: [...]}], casas_decimais: 1}`. Opcionais em `dados`: `prefixo` ("R$ "), `sufixo` ("%"), `comparacao: [0]` (posições que servem de régua, em tinta), `partes: true` (as categorias somam o todo) e `maximo: 100` (a altura da zona vale 100, à vista em tom claro). Com mais de sete categorias, nomes compridos, duas séries ou valor negativo, só `sufixo` continua valendo |
| `grafico_linha` | `categorias`, `series`, `casas_decimais` e `sufixo` |
| `numero_grande` | `numero: {valor: "87%", rotulo: "...", contexto: "..."}`. Se `valor` é uma porcentagem até 100, ou uma faixa como "69% a 79%", a cor ocupa essa parte da tela. Opcionais: `parte: 15.8` (a porcentagem, quando `valor` é outra coisa) e `parte_rotulo`. `rotulo`, `contexto` e `delta` vão para as notas |
| `tabela` | `tabela: {cabecalhos: [...], linhas: [[...]], larguras: [3,1,1]}` |
| `bullets` | `bullets: ["frase completa...", "..."]` |
| `declaracao` | A frase é o `titulo_acao`. Opcionais: `chamada` (linha curta acima, como "A opção mais forte contra") e `apoio` (abaixo) |

Valor `null` numa série é dado que falta: as colunas de tela cheia
mostram "?" no lugar, e os outros gráficos deixam vazio. O slide precisa do
registro correspondente em `numeros`.

Todo valor desenhado precisa de um registro em `numeros` com o mesmo `slide`,
porque a forma do slide sai dele.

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
`"nome": "IQVIA"` e `"via": "Panorama Farmacêutico"`, o slide mostra "IQVIA,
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

`periodo` (opcional) vale para um número medido em data diferente da fonte, como
o ano anterior numa comparação.

Variantes:

- **Calculado:** `formula` com referências `{id}` + `entradas`:
  `"formula": "{n1} - {n2}", "entradas": ["n1", "n2"]`. Vira fórmula viva
  na planilha, apontando para as células dos números de entrada.
- **Estimativa:** `"estimativa": true` + `premissas: ["...", "..."]`
  (obrigatório) e `formula` ou `fonte_id`.
- **Ilustrativo:** `"ilustrativo": true`, para caso inventado; o
  slide avisa.
- **Faltante ("?"):** `"valor": null` + `"faltante": true` + `rotulo`
  dizendo qual dado é necessário. Todos aparecem juntos na
  página "Ainda falta saber". Em `fantasma` e `slide_unico`, também no slide,
  menos em `declaracao`.

## O que o check.py confere

**Falha, precisa corrigir:**

- falta resposta em uma frase, resumo ou slides;
- item do resumo, slide, fonte ou entrada de conta aponta para algo que não
  existe;
- slide sem título, título que é só um rótulo ou com mais de 25 palavras;
- gráfico com número de valores diferente do número de categorias;
- número sem fonte, sem fórmula e sem marca; estimativa sem premissas;
- valor desenhado sem registro no slide;
- `partes` que não somam 100%, ou com fatia menor que 12%; `maximo` menor que
  um valor;
- `tipo` desconhecido ou sem o corpo dele.

**Aviso, quase sempre é erro:**

- título com mais de 21 palavras, curto demais ou com ponto final;
- gráfico sem linha de unidade;
- número no título sem registro no slide;
- valor que não aparece no trecho da fonte;
- `bullets` com lateral, que some da tela: use uma `declaracao`;
- fonte incompleta, sem data de acesso ou com "via" escrito dentro do nome.

O script não sabe se o trecho quer dizer o que o slide diz. Essa leitura é sua.
