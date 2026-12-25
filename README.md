![contrate-um-consultor](assets/banner.png)

# Contrate um consultor

Um deck de decisão precisa de três coisas: uma recomendação, a fonte de cada número e a lista do que ainda não se sabe. Esta skill faz o seu agente de IA (Claude Code e similares) entregar as três, em português e com dados brasileiros.

Você conta a decisão que precisa tomar. Recebe um PowerPoint editável, com um título por slide que já entrega a conclusão, e uma planilha com a origem de cada número.

![Capas dos três casos, feitas de mil quadrados cada: 675 acesos em massa, 86 espalhados e 14 em um bloco pequeno](assets/slides/capas.png)

As capas já trazem um dado. São mil quadrados, e os acesos valem o número que resume a tese: 67,5%, 8,6% e 1,4%.

*In English: an agent skill that turns a decision or research into a consulting-style deck, written from scratch for Brazilian Portuguese, Brazilian sources and Brazilian boardrooms.*

Feito por **Diego Isaac**, estrategista de marcas (*Posicionamento. Narrativa. Cultura.*). Mais em [diegoisaac.com.br](https://diegoisaac.com.br).

## Instalação

```bash
npx skills add diegodcisaac/contrate-um-consultor
```

Cole a linha no terminal e aperte Enter. Depois, abra seu agente e peça o deck em português comum. Prefere fazer na mão? Baixe o repositório e copie a pasta `skills/contrate-um-consultor/` para a pasta de skills do seu agente (por exemplo, `~/.agents/skills/` ou `.claude/skills/` no seu projeto).

Para gerar os arquivos, o computador precisa de duas bibliotecas de Python: `pip install python-pptx openpyxl`. Em geral, o próprio agente cuida disso.

## Como ler um slide

![Slide do caso das farmácias com cinco marcações numeradas](assets/slides/anatomia.png)

1. **O título é a conclusão.** Quem lê só os títulos, um depois do outro, entende a história inteira.
2. **A linha de baixo diz o que o número mede.** Métrica, recorte e fonte ficam à vista.
3. **O desenho mostra o verbo do título.** Um quarto vira dois terços, e dá para ver antes de ler.
4. **O quadrado diz o grau de certeza.** Cheio é fato com fonte, meio é inferência, vazado é aposta, "?" é o que falta saber.
5. **A fonte fica no rodapé.** O link e o trecho consultado estão na planilha que acompanha o deck.

| | Título |
|---|---|
| Só o assunto | Motivos de saída dos clientes |
| Lendo o gráfico em voz alta | Benefícios têm 20,9%, tarifas têm 20,5% e atendimento tem 20,1% |
| A conclusão | **Benefício, tarifa e atendimento empatam como principal motivo de saída, perto de 20% cada** |

## Três casos completos

As empresas são genéricas. Os números de mercado são públicos, pesquisados em 19/12/2026 e reconferidos na página de origem em 25/12/2026. Dado interno da empresa, ou que não tem fonte pública, aparece como "?" com a descrição do que falta.

Os três decks em PowerPoint e as planilhas de fontes estão em [Releases](https://github.com/diegodcisaac/contrate-um-consultor/releases/latest).

### A rede de farmácias que queria crescer

Expandir para cidades médias do interior? O varejo farmacêutico movimentou R$ 247,75 bilhões nos 12 meses até janeiro de 2026, alta de 10,66% (IQVIA). No IBGE, o volume vendido pelo setor cresce 5,0% e a receita nominal, 10,0%. A recomendação é um piloto com gatilhos. O retorno fica como "?", porque só a rede tem esse número.

![Quatro slides do caso das farmácias: a resposta, o peso das cidades médias, a conta do faturamento por loja e os números que faltam](assets/slides/01-farmacias-expansao.png)

[Ver todos os slides, os títulos e as fontes](exemplos/01-farmacias-expansao/README.md)

### A fintech que estava perdendo clientes

Onde investir para o cliente ficar? Na pesquisa da Stefanini/Ecglobal, 87% dos entrevistados têm mais de uma conta. Mais da metade dos pedidos de portabilidade de salário foi recusada em 2025, segundo a Zetta. O deck aposta em ser a conta principal, com um plano de 90 dias, e lista os quatro números internos que dizem quanto vale reter.

![Quatro slides do caso da fintech: a base da pesquisa, a régua de reclamações, receita e custo por cliente e a decisão pedida](assets/slides/02-fintech-churn.png)

[Ver todos os slides, os títulos e as fontes](exemplos/02-fintech-churn/README.md)

### A indústria de alimentos diante do canal direto

Vender direto ao consumidor sem brigar com o varejo? Só 1,4% do valor de alimentos foi vendido online em 2024 (NielsenIQ Ebit), enquanto 72% da venda da indústria no país passa pelo varejo (cálculo sobre dados da ABIA). O deck propõe um piloto com teto, declara a aposta que está fazendo e diz o que a derrubaria.

![Quatro slides do caso de alimentos: o peso do varejo, a fatia vendida online, o orçamento da família e o que falta medir](assets/slides/03-alimentos-d2c.png)

[Ver todos os slides, os títulos e as fontes](exemplos/03-alimentos-d2c/README.md)

## Como funciona

1. **Você conta a decisão.** Uma frase basta: "a diretoria precisa decidir se expandimos para o interior". Pesquisa, planilha ou deck antigo ajudam. O agente faz algumas perguntas de múltipla escolha.
2. **Ele propõe a história e você aprova.** Antes de buscar qualquer número, mostra a resposta que o deck defende, os capítulos e o título de cada slide. É o momento mais barato para mudar de ideia.
3. **Você recebe dois arquivos.** No PowerPoint, todo texto se edita, e barras, linhas e cascata são gráficos nativos: mudou o dado, o gráfico muda. A planilha traz fonte, período, link e trecho de cada número, e as contas aparecem como fórmula.

Quatro regras valem sempre:

- **Número sem fonte não entra.** O slide mostra "?", e o deck ganha uma página com o que falta saber e quem vai fechar.
- **O desenho sai da frase.** São 22 composições, cada uma para uma relação: empata, encolhe, concentra, falta. O [catálogo](skills/contrate-um-consultor/references/composicoes.md) diz qual usar.
- **Tudo que é desenhado passa por uma conferência automática.** Barra, ponto ou quadrado sem registro reprova o deck.
- **O agente ataca a própria recomendação.** Quanto custa, qual é a alternativa mais forte e em que ponto ela deixa de valer.

## Pedidos para copiar

| Quando usar | Pedido |
|---|---|
| Você tem a pergunta e ainda não tem a análise | `Monte um deck: a diretoria precisa decidir se expandimos para cidades médias do interior. Use dados públicos brasileiros.` |
| A análise já existe e precisa ficar clara | `Compile este arquivo num deck para o conselho. Mantenha os números e as conclusões.` |
| Algo piorou e você precisa entender por quê | `Monte um deck a partir dos arquivos da pasta pesquisa: por que nosso churn dobrou este ano? É para a diretoria.` |
| A decisão é cara ou difícil de desfazer | `Monte um deck profundo, de 25 a 40 slides: devemos entrar no canal direto ao consumidor em 2027?` |
| Você quer alinhar a mensagem antes dos dados | `Monte um deck fantasma: devemos entrar no mercado de home care no interior de SP? Só a história, sem dados.` |
| É uma mensagem só | `Monte um slide só: nossas três maiores alavancas de custo, a partir desta planilha.` |

## Perguntas frequentes

**Preciso saber programar?** Não. A parte técnica é colar uma linha no terminal. O resto é conversa em português.

**Funciona com os meus arquivos?** Sim. O agente usa o seu material primeiro e busca na web só para preencher lacunas. No pedido de "compilar", ele reorganiza sem mudar número nem conclusão.

**De onde vêm os dados brasileiros?** De fontes públicas, com preferência pelas primárias: IBGE, Banco Central, reguladores, associações de setor e balanços publicados. Quando a fonte primária não está aberta, o deck cita a publicação que a reproduz e diz isso no rodapé, como "IQVIA via Febrafar".

**Os números dos exemplos continuam valendo?** Eles têm data. Cada caso informa o período do dado e o dia da consulta. Para usar numa decisão real, peça ao agente para atualizar.

## Por dentro

A skill mora em [`skills/contrate-um-consultor/`](skills/contrate-um-consultor/SKILL.md). O `SKILL.md` descreve o fluxo, e as referências cobrem as regras de cada slide, a construção da história, o catálogo de composições, o guia de fontes brasileiras, o estilo em português e o formato do `storyline.json`, o arquivo que gera tudo. São três temas visuais: `azul_noturno`, `grafite` e `verde_mata`.

As imagens desta página foram geradas a partir dos arquivos em `exemplos/`, no LibreOffice, com uma fonte de métrica igual à Arial. No PowerPoint, o desenho das letras muda um pouco.

## Inspiração e atribuição

O projeto nasceu do conceito de [hire-your-mck](https://github.com/brianlee0113/hire-your-mck), de Brian Lee (licença MIT, © 2026 Brian Lee): uma skill que transforma decisão e pesquisa em apresentação com padrão de consultoria. Obrigado pela ideia, Brian. Textos, estrutura, formato, código e exemplos deste repositório foram escritos do zero para a realidade brasileira.

O sistema visual aplica ideias de dois projetos abertos de design para agentes: [Taste Skill](https://github.com/Leonxlnx/taste-skill), de Leonxlnx (MIT), e [Impeccable](https://github.com/pbakaus/impeccable), de Paul Bakaus (Apache 2.0). Os 15 padrões de composição foram estudados no [deck.gallery](https://www.deck.gallery/), com o link de cada referência no [catálogo](skills/contrate-um-consultor/references/composicoes.md). Nenhum texto, código, layout ou arte foi copiado.

Sem afiliação com a McKinsey & Company nem com qualquer consultoria.

## Licença

MIT. Veja [LICENSE](LICENSE), que inclui a nota de atribuição.
