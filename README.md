<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/banner-pt-dark.jpg">
  <img src="assets/banner-pt.jpg" alt="Banner. À esquerda, o nome Contrate um consultor e a frase: Informe a decisão. A IA monta a apresentação, com a fonte de cada número. À direita, a ursa Chocolat em cena">
</picture>

# Contrate um consultor

**Informe a decisão que você precisa defender. A IA estrutura o argumento, pesquisa os dados e monta a apresentação em PowerPoint, com a fonte de cada número.**

[English version](README.en.md)

Conhecer a mensagem não basta: é preciso organizá-la em slides e responder à pergunta "de onde saiu esse número?". Esta skill, um pacote de instruções para agentes de IA, define o argumento com você antes de montar o primeiro slide e registra a fonte dos dados.

## Exemplo

A diretoria de uma fintech quer saber onde investir para reter clientes. A empresa é fictícia, e os números são reais.

![Slide com o título "Benefício, tarifa e atendimento empatam como motivo de saída", três barras quase iguais, a frase "0,8 ponto separa o primeiro do terceiro" e a fonte no pé](assets/exemplo-slide.png)

O título enuncia a conclusão, a cor destaca apenas a prova e a fonte aparece no rodapé. O restante fica nas notas do apresentador. Abra a [apresentação completa](exemplos/02-fintech-churn/apresentacao.pdf) ou consulte os [três exemplos](exemplos/README.md).

![Doze slides dos três exemplos: farmácias em fundo claro e verde, fintech em fundo escuro e azul, alimentos em creme e terracota](assets/slides/tres-casos.png)

## O processo

1. **Definição da decisão.** Você descreve o caso, e a IA pergunta apenas o que falta, com opções de resposta.
2. **Aprovação do argumento.** A IA apresenta a resposta em uma frase e o título de cada slide. Você altera o que quiser.
3. **Pesquisa e montagem.** Com o seu aval, a IA busca os dados e monta a apresentação. Antes de entregar, procura o ponto fraco da própria recomendação.

## Entregas

![Chocolat põe um bloco vermelho no alto da coluna mais alta de um gráfico de madeira](assets/chocolat-cena.jpg)

- **Apresentação em PowerPoint**, com textos e gráficos editáveis.
- **Planilha de fontes**, com o período, o link e o trecho que sustenta cada número.
- **Lacunas de informação.** Quando não há fonte, o slide mostra "?" e indica qual dado procurar.

## Como usar

Descreva o seu caso à IA ou adapte um destes pedidos:

- "Preciso convencer a diretoria a investir em [assunto]. Me ajude a montar a apresentação."
- "Transforme este relatório em slides para o meu chefe, sem mudar os números."
- "Monte só a história por enquanto: vale a pena abrir uma segunda loja?"
- "Faça um slide com os três maiores custos desta planilha."

Se for usar dados da empresa, verifique antes se você tem autorização para enviá-los à ferramenta de IA.

## Limites

- **A decisão é sua.** A resposta pode ser "ainda não dá para decidir".
- **A fonte pode estar errada.** Confira os números principais antes de apresentar.
- **A skill não cria peças de campanha nem usa o modelo de slides da sua empresa.** Há quatro temas: dois claros, um escuro e um branco para impressão. A cor de destaque pode ser a da sua empresa.

## Instalação

### No aplicativo Claude, sem terminal

1. Nesta página, clique em **Code** e em **Download ZIP**. Descompacte o arquivo.
2. Abra a pasta `skills` e compacte a pasta `contrate-um-consultor`, que está dentro dela.
3. No Claude, abra **Plugins**, clique em **Add** e em **Upload plugin** e envie o arquivo compactado. Se o menu exibir **Customize**, acesse Skills, clique em **+**, em **Create skill** e em **Upload a skill**.
4. Inicie uma conversa e descreva a decisão.

A execução de código precisa estar ativada nas configurações, porque ela cria os arquivos. Se o menu for diferente, consulte a [ajuda oficial](https://support.claude.com/en/articles/12512180-use-skills-in-claude).

### No Claude Code

```
/plugin marketplace add diegodcisaac/contrate-um-consultor
/plugin install contrate-um-consultor@contrate-um-consultor
```

### Em outros agentes, com terminal

```bash
npx skills add diegodcisaac/contrate-um-consultor -g
```

Requer [Node.js](https://nodejs.org) 22.20 ou superior. A opção `-g` instala a skill para todos os projetos.

Fora do aplicativo, a criação dos arquivos também requer [Python](https://www.python.org) com `python-pptx` e `openpyxl`. A IA pode instalar os dois para você.

## Créditos

Adaptação da [hire-your-mck](https://github.com/brianlee0113/hire-your-mck), de Brian Lee (MIT). Os detalhes estão em [CREDITOS.md](CREDITOS.md). Este projeto não tem ligação com a McKinsey nem com outra consultoria.

## Autor

<img src="assets/chocolat.png" align="right" width="120" alt="Chocolat, uma ursa marrom com uma pequena flor branca junto à orelha">

[Diego Isaac](https://diegoisaac.com.br) é estrategista de marcas e desenvolve skills de IA para estratégia, marca e comunicação. A Chocolat, sua assistente pessoal de IA, colaborou no projeto. O conto [A ursa que sabia o norte e quis saber o destino](https://diegoisaac.com.br/chocolat.html) imagina como essa parceria começou.

## Licença

[MIT](LICENSE).
