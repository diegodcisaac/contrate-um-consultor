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

## O visual: espaço, cinza e uma cor

O espaço separa os assuntos e o cinza deixa o apoio em segundo plano. A cor aparece em um lugar só, no que prova o título.

- **Um eixo.** Títulos, números e textos começam na mesma linha vertical, em um quarto da tela. Na margem esquerda ficam a seção e os nomes.
- **Cinco tamanhos de letra.** O número grande, a frase, o título, o texto e a nota. Dois pesos, normal e médio. Nenhum negrito forte.
- **A capa usa o dado do caso.** São cem traços, um para cada 1%. Os que têm cor são o número que motiva a decisão. Em `meta.capa`, diga qual número e o que é cada traço. Sem isso, a capa sai só com o título.
- **Na tela:** a conclusão, o dado, a ressalva que muda a leitura e a fonte.
- **Nas notas do slide:** a lateral, o contexto e o endereço das fontes. Quem apresenta lê ali.

`composicoes.md` mostra qual desenho serve para qual frase.

## Temas

- `claro` (padrão): fundo quase branco e verde. Serve para quase tudo.
- `escuro`: fundo quase preto e azul. Bom para tela grande e sala com pouca luz.
- `terra`: fundo creme e terracota.
- `papel`: branco puro e azul. Bom para imprimir.

`meta.cor` troca a cor do tema por outra, como "#7A3E9D". O contraste com o fundo precisa ser de pelo menos 4,5 para 1. Os nomes antigos continuam abrindo: `coral` abre `terra`, `sol` e `azul_noturno` abrem `escuro`, `limao` e `verde_mata` abrem `claro`, `grafite` abre `papel`.

No PowerPoint, as cores são do tema do arquivo: em Design, Variantes, Cores, dá para trocar todas de uma vez.

## Fontes de letra

A letra é a Inter, de licença livre, e vai dentro do arquivo do PowerPoint. Onde o programa não abrir a letra embutida, ele usa outra sem serifa, e as medidas já contam com isso. Para sair em Arial, que vem no Windows, no Mac e no Office, use `--letra arial` ou `"letra": "arial"` em `meta`.

## O que o render.py já resolve

Você não precisa ajustar isto. Serve para saber o que cabe.

- Tela de 13,33 × 7,5 polegadas, com margens fixas. O tamanho da letra não muda para caber mais texto.
- Quando algo não cabe, ele escreve NÃO CABE e diz em qual slide. Divida o slide ou encurte a frase.
- Título de até duas linhas, cerca de 90 letras. Três ainda cabem.
- Toda barra começa no zero.
- Barras: até cinco com conforto, até sete com nomes curtos. Tabela: até seis linhas.
- Próximos passos: com prazos em meses, vira um calendário. Senão, uma lista.
- Divisores de seção só com 15 ou mais slides de conteúdo.
- Fonte em cada slide e lista completa no último.

Os gráficos são do próprio PowerPoint. Os números escritos ao lado deles são texto: quem editar o dado precisa editar o número também.

Se não couber, divida o slide. Não diminua a letra.
