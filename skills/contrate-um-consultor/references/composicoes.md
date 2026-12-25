# Composições: da frase ao desenho

O título diz uma relação entre números. A composição é o desenho dessa
relação. Escolha pela frase, nunca pelo formato em que o dado chegou.

Antes de escolher, complete: **"em um segundo, a pessoa precisa ver que..."**.
Se a resposta tem dois "e", são dois slides.

## Qual desenho para qual frase

| A frase diz | `tipo` | O que faz o ponto aparecer |
|---|---|---|
| X é o maior, ou fica acima da média | `ranking` | A barra do título acesa. `referencia` põe a média na fila; `chave` soma um grupo |
| Era A, virou B, por causa de C | `cascata` | Só o que mudou leva cor. O total de chegada pesa mais que o de saída |
| Um subiu e o outro caiu | `inclinacao` | O cruzamento entre dois momentos |
| A curva virou no meio do caminho | `linha` | Uma série acesa, as outras em cinza, nome na ponta |
| Tudo mexeu, menos este item | `halteres` | Antes e depois na mesma escala, com a diferença escrita |
| É a maior parte do todo | `composicao` com uma linha | A faixa inteira é o todo |
| Pesa pouco aqui e muito ali | `composicao` com `ligacao: "compara"` | Duas faixas ligadas pela parte que cresce |
| Dentro desta parte, o que importa é | `composicao` com `ligacao: "lupa"` | A segunda faixa amplia a primeira |
| De cada cem, tantos | `cem` | Cem quadrados, com fração quando o número pede |
| É dezesseis vezes maior | `unidades` | Quadrados de mesmo valor, contáveis |
| Eles empatam | `intervalo` | A margem de erro de cada um e a faixa em que se cruzam |
| Todos estão nesta régua, e nós não sabemos onde | `pontos` | O "?" sobre a faixa possível |
| Estamos falando destas pessoas, não de todas | `base` | Áreas proporcionais: total, quem respondeu, o grupo |
| Este número carrega o argumento | `numero_grande` | Um número em corpo monumental e a régua que o dimensiona |
| Os dois lados se contradizem | `contraste` | Dois números, dois fundos. Um deles pode ser "?" |
| A conta é esta | `equacao` | Os termos em uma linha e o resultado de margem a margem |
| Três fatos sustentam o mesmo ponto | `placar` | Um protagonista e dois apoios na mesma escala |
| Fazer isto, por causa daquilo, medindo assim | `frentes` | Evidência, ação e medida na mesma linha |
| Entre as opções, esta | `opcoes` | Os mesmos critérios para todas, inclusive quando cada uma vence |
| Aprovar por etapas | `gatilhos` | Em cada estação, o que faz passar e o que faz parar |
| Uma frase que vale a pausa | `declaracao` | Só ela na página |

`tabela` fica para o que se consulta em palavras. `bullets` é o último
recurso: quase toda lista esconde uma relação que tem desenho próprio.

## Ritmo do deck

- No máximo dois slides seguidos com a mesma composição, e nenhuma em mais
  de 30% do deck.
- Um pico a cada 8 slides, mais ou menos: `numero_grande`, `contraste` ou
  `declaracao`. É a página que a sala lembra. Escolha o número que carrega o
  argumento, e só um.
- A leitura fica à direita na maior parte do tempo. Em faixa larga, placar e
  régua, ponha embaixo (`leitura_posicao: "abaixo"`).
- Fundo escuro só em capa, pico, lacunas e decisão.

## Os 15 padrões que orientaram o desenho

Estudo feito em 25/12/2026 no [deck.gallery](https://www.deck.gallery/), em
páginas públicas e, no padrão 12, na prévia do conector. De cada deck ficou o
princípio. Nenhum layout, marca, texto ou arte foi reproduzido, e nenhum
número desses decks aparece aqui.

| # | Padrão | Deck de referência | Por que funciona | Onde entra na skill |
|---|---|---|---|---|
| 1 | A capa já prova | [Adyen, Investor Day 2023](https://www.deck.gallery/adyen-investor-day-202/slide/1-investor-day-2023/) | Uma forma só, repetida, vira identidade | `capa_dado`: mil quadrados, os acesos são o dado do deck |
| 2 | Resumo em números | [RevenueCat 2025](https://www.deck.gallery/subscription-apps-2025/slide/3-executive-summary-key-metrics/) | Cada conclusão tem uma âncora que se lê de longe | `numero` em cada item do sumário |
| 3 | Índice em réguas | [Hanzo, Mobile Banking Outlook](https://www.deck.gallery/mobile-banking-outlook/slide/4-report-index-sections/) | Linha fina e descrição curta bastam para orientar | Divisor de seção, com os títulos que vêm |
| 4 | Cabeçalho que situa | [Apple, relatório ambiental 2023](https://www.deck.gallery/apple-environmental-progress-2023/slide/4-report-highlights-summary-key/) | A pessoa sabe em que parte da história está | Trilha das seções no topo |
| 5 | Capítulo monumental | [Red Antler 2025](https://www.deck.gallery/red-antler-state-2025/slide/6-say-less-to-do-more/) | O corte de escala avisa que o assunto mudou | Número gigante no divisor |
| 6 | Uma frase por slide | [Equals](https://www.deck.gallery/equals-pitch-deck/slide/2-spreadsheet-best-way-to-analyze/) | Sem concorrência, a frase é ouvida | `declaracao` e a página da decisão pedida |
| 7 | A pergunta sozinha | [SpaceX 2016](https://www.deck.gallery/spacex-making-life-2016/slide/2-why-go-anywhere-a/) | Dúvida em corpo grande vale tanto quanto resposta | Página de lacunas e o "?" do `contraste` |
| 8 | Número com contexto ao lado | [Tesla, Impact Report 2023](https://www.deck.gallery/tesla-impact-report-2023/slide/6-20-million-tons-co2e-avoided/) | O tamanho chama, a frase ao lado explica | `numero_grande` |
| 9 | Faixa que soma cem | [Tesla, Impact Report 2023](https://www.deck.gallery/tesla-impact-report-2023/slide/3-tackling-climate-change/) | O todo está à vista, então a parte tem tamanho | `composicao` |
| 10 | Escala real | [SpaceX 2016](https://www.deck.gallery/spacex-making-life-2016/slide/5-solar-scale-engineering-challenge/) | A proporção convence antes do número | `unidades`, `cem` e a régua do número grande |
| 11 | Dois públicos, dois números | [Highsnobiety e BCG 2023](https://www.deck.gallery/navigating-what-s-next/slide/5-cultural-pioneer-vs-general-consumer-comparing/) | A tensão está na distância entre os dois | `contraste` |
| 12 | A base em áreas aninhadas | [Artsy, Art Collecting 2021](https://www.deck.gallery/art-collecting-2021/slide/4-survey-sample-2290-2-describes/) | O denominador aparece antes da porcentagem | `base` |
| 13 | Ranking sob a conclusão | [Square, Future of Retail 2022](https://www.deck.gallery/future-of-retail-2022/slide/5-automation-and-staffing-statistics/) | O título diz o que a ordem significa | `ranking` |
| 14 | Compromisso e medida na mesma linha | [Rapha 2025](https://www.deck.gallery/rapha-impact-report-2025/slide/5-impact-commitments-progress-2024-metrics/) | Promessa sem medida fica visível | `frentes` |
| 15 | Agenda em estações | [StoneCo, Investor Day 2023](https://www.deck.gallery/stoneco-investor-day-2023/slide/4-today-agenda-sessions-seven/) | O tempo vira caminho, com paradas | `gatilhos` |

Um contraexemplo também virou regra. Em um
[relatório da IBM de 2023](https://www.deck.gallery/ibm-cost-of-2023/slide/10-cost-trends-2017-2023-total/),
os eixos das linhas não começam em zero e a variação parece maior. Aqui,
`linha`, `inclinacao` e `intervalo` escrevem "O eixo não começa em zero" no
rodapé, e barra sempre começa em zero.

Sem referência no acervo: `halteres`, `intervalo`, `equacao`, `cascata`,
`opcoes`, `pontos`, `placar` e a chave que soma um grupo no `ranking`. São
formas conhecidas da visualização de dados, desenhadas aqui para esta skill.
