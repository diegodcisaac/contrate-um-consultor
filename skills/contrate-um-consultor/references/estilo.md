# Português, números e visual

## Português

- Frase curta, com quem faz e o que faz. "A margem caiu" em vez de "observou-se uma redução da margem".
- Palavra comum antes do termo técnico. Se o termo for necessário, explique na primeira vez: "churn, que é a parte dos clientes que cancela no mês".
- Sem inglês quando há palavra em português: participação de mercado, projeção, canal próprio.
- Título sem ponto final e sem CAIXA ALTA. Pergunta só se o slide responde.
- Sem travessão, sem superlativo e sem promessa. "Pode reduzir" quando é hipótese.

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

- Linha sob o título: o que se mede, de quem, unidade e período. "Motivo para deixar uma instituição, % de 1.092 pessoas que já saíram de alguma, jul-ago/2026".
- Fonte, logo abaixo: "Fonte: IBGE, Pesquisa Mensal de Comércio (12 meses até out/2026)."
- Comparação diz o período dos dois lados.
- Os números dos gráficos seguem o idioma do programa que abre o arquivo. Num PowerPoint em inglês, 20,9 aparece como 20.9.

## O que muda conforme quem assiste

São pontos de partida. O que a pessoa contar sobre quem decide vale mais.

- **Diretoria:** decisão logo no começo, poucos slides, detalhe guardado para perguntas.
- **Conselho:** mais risco e contexto, menos operação.
- **Sócio ou investidor:** caixa, retorno, prazo e premissas à vista.
- **Time:** quem faz o quê e até quando.
- **Cliente:** o problema dele primeiro, e fonte em cada número.

## O visual: o slide é o gráfico

A cor ocupa a tela na proporção do dado e o número aparece no maior corpo que cabe. Duas cores e uma tinta por tema, letra sem serifa, nada decorativo.

- **A pergunta e a resposta.** Se o título da capa termina em "?", a capa ganha uma interrogação enorme. Na página seguinte, com a resposta, sobra só o ponto. Ela volta em "Ainda falta saber", com os dados que faltam.
- **Na tela:** a conclusão, o número, a ressalva que muda a leitura e a fonte.
- **Nas notas do slide:** a lateral, o contexto, o rótulo e o endereço das fontes. Quem apresenta lê ali.

`composicoes.md` mostra qual desenho serve para qual frase.

## Temas

- `coral` (padrão): rosa e vermelho.
- `limao`: limão e verde.
- `sol`: amarelo e lilás.
- `papel`: branco e vermelho. Bom para imprimir e para salas mais formais.

Os nomes antigos continuam valendo: `azul_noturno` abre `sol`, `verde_mata` abre `limao` e `grafite` abre `papel`.

Em cada tema, uma cor é o fundo e a outra é o dado. A tinta marca a comparação. Nenhum tema copia consultoria ou marca real.

## Fontes de letra

Arial Black nos números e nas frases grandes, Arial no resto. As duas vêm no Windows, no Mac e no Office, então quem abre o arquivo não precisa instalar nada. Num computador sem elas, como em alguns com Linux, o programa troca a letra e as quebras de linha mudam.

## O que o render.py já resolve

Você não precisa ajustar isto. Serve para saber o que cabe.

- Tela de 13,33 × 7,5 polegadas. O corpo do texto se ajusta ao espaço.
- Título de até duas linhas curtas. Se passar, encurte a frase.
- Resumo com três a cinco frases. A última fecha em cor cheia: deixe a recomendação para ela.
- Tópicos: três a cinco frases curtas.
- Colunas de tela cheia com até sete categorias e uma série. Com mais categorias, nomes compridos, duas séries ou valor negativo, o gráfico fica menor, com legenda.
- Toda coluna começa no zero.
- Divisores de seção só com 10 ou mais slides de conteúdo.
- Fonte em cada slide e lista completa no último.

Os gráficos são do próprio PowerPoint. O número grande por cima deles é texto: quem editar o dado precisa editar o número também.

Se não couber, divida o slide. Não diminua a letra.
