# Spec do storyline.json

Um arquivo JSON descreve o deck inteiro. `check.py` valida; `render.py`
gera o `.pptx` e o `-fontes.xlsx` com o mesmo nome-base do arquivo
(`expansao.json` → `expansao.pptx` + `expansao-fontes.xlsx`).

## Estrutura

```json
{
  "meta": {
    "titulo": "Expansão para cidades médias do interior",
    "subtitulo": "Decisão de investimento para a diretoria",
    "cliente": "Rede FarmaVida (fictícia)",
    "data": "19/12/2026",
    "autor": "Diego Isaac",
    "tema": "azul_noturno",
    "modo": "criar",
    "audiencia": "diretoria",
    "decisao": "aprovar ou vetar a expansão",
    "capa_dado": {
      "acesos": 675, "valor": "67,5%", "arranjo": "mare",
      "legenda": "do aumento da população ficou nesta faixa de cidade. Cada quadrado: 0,1%.",
      "fonte": "IBGE, Censos 2010 e 2022"
    },
    "titulo_lacunas": "Quatro números separam o piloto da expansão"
  },
  "pensamento_governante": "Devemos expandir...",
  "sumario_executivo": [
    {"secao": "s1", "numero": {"valor": "67,5%", "rotulo": "do aumento da população"},
     "texto": "Frase completa com o e-daí embutido"}
  ],
  "secoes": [
    {"id": "s1", "titulo": "O interior cresce mais rápido que a capital",
     "curto": "Mercado"}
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

**Capa.** `acesos` vai de 1 a 1.000 e precisa bater com `valor` quando ele é
porcentagem. `arranjo` conta como a parte se espalha: `mare` (uma massa que
avança), `espalhado` (poucos no meio de muitos), `miolo` (um bloco pequeno
cercado do resto).

**Opcionais de `meta`:** `fonte` (família tipográfica), `titulo_lacunas`,
`divisores` (liga ou desliga; por padrão, a partir de 14 slides de conteúdo).

**Páginas que o gerador monta sozinho:** capa, resposta com o sumário,
lacunas (todo número `faltante`, com `quem` vai fechar), decisão pedida
(o primeiro item de `proximos_passos`, em corpo de capa) e fontes.

## Slides

Campos comuns: `id`, `secao`, `tipo`, `titulo_acao`, `unidade` (linha sob o
título: métrica, unidade e período), `fontes` e `leitura`.

```json
"leitura": [
  {"grau": "fato", "texto": "A receita nominal cresceu **10,0%**"},
  {"grau": "inferencia", "texto": "Metade do avanço é preço"},
  {"grau": "aposta", "texto": "Preço deve pesar na escolha da loja"},
  {"grau": "falta", "texto": "A fatia online da nossa categoria"}
],
"leitura_posicao": "abaixo"
```

Até três frases. `**texto**` vira negrito. Sem `leitura_posicao`, fica à
direita. Frase com grau `falta` exige um número `faltante` no mesmo slide.

O catálogo que liga a frase ao tipo está em `composicoes.md`. Os campos:

| `tipo` | Campos do corpo |
|---|---|
| `ranking` | `dados: {categorias, series: [{nome, valores}], destaques, casas_decimais, prefixo, sufixo, referencia: {rotulo, valor}, chave: {de, ate, texto}}` |
| `colunas` | `dados: {categorias, series: [{nome, valores, destaque}], destaques}` (até duas séries) |
| `linha`, `inclinacao` | `dados: {categorias, series: [{nome, valores, destaque}], minimo, maximo}`. `inclinacao` tem dois momentos |
| `cascata` | `dados: {categorias, valores, tipos: ["total", "passo", "total"]}` |
| `halteres` | `dados: {nomes: ["antes", "depois"], linhas: [{rotulo, de, para}], destaques, cabecalho_variacao, sufixo}` |
| `composicao` | `dados: {linhas: [{rotulo, partes: [{rotulo, valor, mostra, detalhe, destaque}]}], ligacao: "compara" ou "lupa", sufixo}` |
| `intervalo` | `dados: {linhas: [{rotulo, valor}], margem, empate, destaques, minimo, maximo}` |
| `pontos` | `dados: {linhas: [{rotulo, valor}], destaques, maximo, faltante: {rotulo, entre: [a, b]}}` |
| `base` | `dados: {niveis: [{valor, rotulo, mostra}]}`, do total ao grupo |
| `unidades` | `dados: {por, legenda, linhas: [{rotulo, valor, mostra, destaque}]}` |
| `cem` | `dados: {legenda, partes: [{rotulo, valor, mostra, destaque, apoio}]}`, somando 100 |
| `numero_grande` | `numero: {valor, rotulo, contexto, regua: {total, partes: [{rotulo, valor, destaque}], marca: {valor, rotulo}}}`, `tom: "escuro"` |
| `contraste` | `lados: [{valor, rotulo, texto}, {valor, rotulo, texto}]` |
| `equacao` | `termos: [{valor, rotulo}, {op, valor, rotulo}, {op: "=", valor, rotulo, resultado: true}]` |
| `placar` | `itens: [{valor, rotulo, texto, faixa: [a, b], aberta, destaque}]` |
| `frentes` | `cabecalhos`, `itens: [{evidencia: {valor, rotulo}, acao, texto, medida, destaque}]` |
| `opcoes` | `criterios`, `opcoes: [{nome, veredito, celulas, escolhida}]` |
| `gatilhos` | `etapas: [{quando, nome, texto, passa, para, destaque}]` |
| `declaracao` | `apoio` (a frase é o próprio título) |
| `tabela` | `tabela: {cabecalhos, linhas, larguras, destaque_linha}` |
| `bullets` | `bullets: ["frase completa", "..."]` |

`ranking`, `colunas`, `linha` e `cascata` são gráficos nativos: clicou,
editou o dado, o gráfico redesenha. As outras composições são formas do
PowerPoint, editáveis uma a uma; se o número mudar, gere o deck de novo.

Specs antigas continuam abrindo: `grafico_barras`, `grafico_linha` e
`lateral` ainda funcionam.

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
- **Faltante ("?"):** `"valor": null`, `"faltante": true`, `rotulo` no
  formato "? O dado: por que falta" e `quem` com responsável e prazo. Sai
  sozinho na página de lacunas. No modo `fantasma` é o esperado.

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
- número citado no título tem registro no slide;
- **todo valor desenhado (barra, ponto, área, quadrado) está no registro do
  slide**; número em corpo grande fora do registro vira aviso;
- capa: o número existe no registro e os quadrados batem com ele;
- parte de um todo soma 100;
- frase com grau `falta` tem número `faltante` no mesmo slide, com `quem`;
- ritmo: três composições iguais seguidas, uma delas em mais de 30% do deck,
  deck sem pico, cor em mais da metade das categorias.
