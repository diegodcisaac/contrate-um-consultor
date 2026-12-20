# Estilo: português, formatos e visual

## Português de apresentação executiva

- Frase curta, verbo forte, sujeito nomeado. "A margem caiu" é melhor que
  "observou-se uma redução da margem".
- Sem anglicismo preguiçoso: *market share* vira participação de mercado;
  *churn* pode ficar quando é o termo do setor, mas defina na primeira vez
  ("churn — clientes que cancelam no mês"); *guidance* vira projeção da
  empresa; *pipeline* vira funil/carteira conforme o contexto.
- Número por extenso só até dez e só quando não é dado: "três alavancas",
  mas "3,2% ao mês".
- Título sem ponto final, sem dois-pontos decorativos, sem CAIXA ALTA.
  Pergunta no título só se o slide responde.

## Formatos brasileiros

| Item | No texto | No rótulo/gráfico |
|---|---|---|
| Moeda | R$ 1.234,56 · R$ 40 milhões · R$ 2,3 bilhões | R$ mi · R$ bi |
| Percentual | 6,2% | 6,2% |
| Diferença de percentual | 2,4 pontos percentuais | 2,4 p.p. |
| Múltiplo | 4,5 vezes | 4,5x |
| Data | 19 de dezembro de 2026 | 19/12/2026 |
| Trimestre | primeiro trimestre de 2026 | 1T26 |
| Milhar | 1.234 (ponto) | 1.234 |
| Decimal | 1,5 (vírgula) | 1,5 |

- Linha de unidade sob o título: "**Métrica**, unidade, período" — ex.:
  "Receita líquida, R$ milhões, 2021–2025" ou "Participação de mercado,
  % das vendas, 1T26".
- Rodapé de fonte: "Fonte: IBGE, PMC (out/2026)." Várias fontes separadas
  por ponto e vírgula. Estimativa própria: "Estimativa da equipe; base na
  lateral e no caderno de fontes."
- Comparação honesta: "contra", "ante", "em relação a" — e sempre o
  período dos dois lados.

## Públicos brasileiros e o que muda

- **Diretoria:** decisão na primeira página, corpo enxuto (10–15 slides
  apresentados), backup forte. Tempo de reunião é curto: título que não
  entrega em 5 segundos perde a sala.
- **Conselho:** mais contexto e risco, menos operação; gatilhos de decisão
  e cenários importam mais que o plano detalhado.
- **Sócio-investidor:** caixa, retorno e prazo de payback em destaque;
  premissa escondida destrói confiança mais rápido que número ruim.
- **Comitê interno:** alinhamento e dono de cada frente; próximos passos
  com responsável e data são o slide que importa.
- **Cliente externo:** o deck é também peça de venda da sua competência —
  fonte citada e conta aberta valem mais que slide bonito.

## Temas

Três temas sóbrios, sem identidade de nenhuma consultoria real:

- `azul_noturno` (padrão) — azul profundo, um acento azul; o clássico de
  diretoria.
- `grafite` — preto e branco com um vermelho; imprime e projeta bem em
  sala clara.
- `verde_mata` — verde escuro; bom para agro, saúde, sustentabilidade e
  quem quer fugir do azul corporativo.

Um acento por deck. Destaque é para o que o título nomeia; o resto fica
neutro. Se tudo está destacado, nada está.

## Sistema visual do renderizador

Canvas 13,333 × 7,5 pol, grade fixa em todos os slides:

- **Grade:** margens laterais de 0,55 pol; eyebrow e título entre 0,38 e
  1,35 pol; conteúdo até 6,80 pol; rodapé entre 7,02 e 7,30 pol. Espaço
  em branco é parte do desenho: conteúdo ocupando no máximo ~65% da
  altura, respiro claro abaixo do título e acima do rodapé. Se não cabe,
  divide o slide — nunca encolhe a fonte.
- **Título de ação:** 26 pt semibold, no máximo duas linhas, alinhado à
  esquerda na margem. Acima, eyebrow opcional de 9 pt em caixa alta com a
  seção; abaixo, subtítulo/linha de unidade de 12,5 pt em cinza. Sem
  subtítulo, uma hairline fecha a zona do título.
- **Escala tipográfica:** 9 pt rodapé/eixo → 11 pt rótulos → 13 pt corpo
  → 18 pt cabeçalho de painel → 26–28 pt título → 44–54 pt número
  grande. Corpo nunca abaixo de 11 pt; nota de rodapé nunca abaixo de
  7,5 pt.
- **Sumário executivo:** grade de cartões (até 6; 2×2 ou 3×2), número em
  pílula e texto curto; no máximo dois cartões com wash do acento
  (12%). Os demais ficam neutros, só com hairline.
- **Número grande:** 54 pt no acento, rótulo logo abaixo, contexto em
  cinza; variação (`delta` opcional na spec) vira pílula de 9 pt com
  wash de 12%. Painel lateral interpreta; não repete o número.
- **Gráfico sem legenda:** cada barra/ponto rotulado direto (dentro da
  barra quando ela é alta o bastante, acima quando não é), categorias em
  9–10 pt cinza. Legenda só com 3 ou mais séries; com duas, o nome da
  série vai junto ao gráfico. Sem moldura, sem título de eixo, sem grade
  vertical; com tudo rotulado, grade horizontal e escala somem também —
  sobra a linha de base. Marcadores de linha são círculos preenchidos.
- **Disciplina de cor:** tinta quase preta, um acento, seu tint de 30%
  para comparação/contexto, wash de 12% para painéis e dois cinzas.
  Série de foco no acento saturado; comparação no tint; resto em cinza.
  Fundo cheio escuro/acento só em capa, divisores e slide de número
  único.
- **Divisores:** fundo escuro cheio, eyebrow "02 — SEÇÃO" em 11 pt caixa
  alta, título de 40 pt ancorado à esquerda na metade inferior, pelo
  menos 60% de espaço vazio, número da página no canto inferior direito.
- **Rodapé em todo slide de conteúdo:** fonte à esquerda em 7,5–8,5 pt
  cinza, número da página à direita em 9 pt, hairline acima da faixa.
- **Painéis e small multiples:** lateral de interpretação em wash com
  régua do acento no topo; apêndice de fontes em duas colunas; cartões
  do sumário em grade regular com gutter constante.

Referências de estrutura e composição estudadas no Deck.Gallery
(deck.gallery) para este sistema: Upwork Investor Day 2024, Adyen
Investor Day 2023, Dropbox Q3 2024, Highsnobiety & BCG 2023, RevenueCat
State of Subscription Apps 2025 e OpenAI Brand Guidelines 2022. São
referências de desenho — nenhum layout, texto ou identidade foi copiado.
