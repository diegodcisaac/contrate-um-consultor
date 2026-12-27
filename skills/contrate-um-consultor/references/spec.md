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
    "data": "Dezembro de 2026",
    "autor": "Nome de quem apresenta",
    "tema": "claro",
    "capa": {"numero": "n5", "legenda": "Cada traço é 1% do aumento da população. Em cor, o que ficou nas cidades médias."},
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
`tema`: `claro` · `escuro` · `terra` · `papel`. `cor` (opcional) troca a cor
do tema: "#7A3E9D". `letra` (opcional): `inter` ou `arial`.
`capa` (opcional): o `id` de um número registrado, em %, de 0 a 100, e a
legenda que diz o que é cada traço. `aviso` (opcional) é uma frase curta ao
lado da data, como "Empresa inventada, dados reais de mercado".
`meta.divisores` (opcional): `true` ou `false`. Sem ele, os divisores de seção
aparecem só com 15 ou mais slides de conteúdo.
`meta.lacunas` (opcional): `false` tira a página "Ainda falta saber", que reúne
todos os números faltantes. `meta.lacunas_titulo`, `meta.resumo_titulo` e
`meta.passos_titulo` trocam os títulos das páginas prontas.
O primeiro item de `proximos_passos` é o pedido: aparece já na página da
resposta. Prazos como "jan/2027" viram calendário.

## Slides

Campos comuns: `id`, `secao`, `tipo`, `titulo_acao`, `unidade` (o que se mede,
de quem e quando), `fontes` (ids das fontes que aparecem no slide).

Opcionais:

- `leitura`: uma frase curta na cor do tema, abaixo do gráfico: "0,8 ponto
  separa o primeiro do terceiro".
- `ressalva`: uma frase, na tela, em cinza, abaixo do gráfico ou do número. Use quando sem ela a
  pessoa entenderia errado: "É o que as pessoas dizem que fazem, e não o que
  fizeram".
- `lateral`: `{"titulo": "...", "bullets": ["...", "..."]}`. Explica o que o
  dado quer dizer para a decisão. **Vai para as notas do slide**, e não para a
  tela.
- `fontes_notas`: ids das fontes citadas só nas notas.
- `fonte_tela`: texto curto no lugar da lista, quando o slide tem muitas
  fontes. A lista completa continua nas notas.

| `tipo` | Corpo |
|---|---|
| `grafico_barras` | `dados: {categorias: [...], series: [{nome, valores: [...]}], casas_decimais: 1}`. Opcionais em `dados`: `destaque: [0]` (quais ganham cor, a partir de 0), `detalhes` (uma linha menor abaixo de cada nome), `prefixo` ("R$ "), `sufixo` ("%"), `partes: true` (as categorias somam o todo) e `maximo: 100` (o fio vai até 100) |
| `grafico_linha` | `categorias`, `series`, `casas_decimais`, `prefixo` e `sufixo`. Opcionais: `destaque_desde: 3` (a cor começa neste ponto) e `anotacoes: [{de: 0, ate: 3, texto: "+4,7 pontos em 30 anos"}]` |
| `numero_grande` | `numero: {valor: "87%", rotulo: "..."}`. Se `valor` é uma porcentagem até 100, ou uma faixa como "69% a 79%", a linha mostra a parte. Opcionais: `parte: 15.8` (a porcentagem, quando `valor` é outra coisa), `resto_rotulo` (o que é o resto) e `apoio` (uma frase em cinza). `contexto` e `delta` vão para as notas |
| `tabela` | `tabela: {cabecalhos: [...], linhas: [[...]]}`. Opcionais: `destaque: [linha, coluna]`, `forte: 3` (coluna em peso médio), `apoio: [1, 4]` (colunas em cinza) e `larguras: [3,1,1]` |
| `comparacao` | `comparacao: {opcoes: ["Abrir", "Comprar"], linhas: [["A favor", "...", "..."]]}`. Opcional: `destaque: 0` (a opção escolhida) |
| `texto` | `paragrafos: ["...", "..."]`, até três. Opcional: `fecho`, uma frase embaixo |
| `bullets` | `bullets: [{titulo: "Limitar", texto: "..."}]` ou `["Limitar: ...", "..."]`. Opcional: `destaque: 1` |
| `declaracao` | A frase é o `titulo_acao`. Opcionais: `chamada` (linha curta acima, como "A opção mais forte contra") e `apoio` (abaixo) |
| `foto` | `foto: {imagem: "loja.jpg", credito: "Autor, licença", descricao: "o que a foto mostra"}`. `imagem` parte da pasta do JSON. Opcionais: `tamanho: "meia"` (metade direita da tela) e `foco: 0.3` (o ponto que fica no corte, da esquerda para a direita). `apoio` vai abaixo da frase. Sem `imagem`, sai um lugar reservado |

Valor `null` numa série é dado que falta: as barras mostram "?" no lugar e a
linha deixa vazio. O slide precisa do registro correspondente em `numeros`.

Foto só entra com licença que permita o uso, conferida na página de origem.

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

`curto` e `mede` (opcionais) são para a tela: um nome que caiba em uma linha e
o que a fonte mediu, como "Farmácias por tipo". `via` (opcional): quem publicou, quando você não leu no original. Com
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
  um valor; `destaque` que aponta para o que não existe;
- célula de `tabela` com número que não está em `numeros`, já contando o
  arredondamento;
- capa com dado que não é porcentagem registrada, ou sem legenda;
- foto sem crédito;
- `tipo` desconhecido ou sem o corpo dele.

**Aviso, quase sempre é erro:**

- título com mais de 21 palavras, curto demais ou com ponto final;
- gráfico sem linha de unidade;
- número no título sem registro no slide;
- valor que não aparece no trecho da fonte;
- `bullets` com lateral, que some da tela: use uma `declaracao`;
- fonte incompleta, sem data de acesso ou com "via" escrito dentro do nome.

O script não sabe se o trecho quer dizer o que o slide diz. Essa leitura é sua.
