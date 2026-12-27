<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/banner-pt-dark.jpg">
  <img src="assets/banner-pt.jpg" alt="Banner. À esquerda, o nome Contrate um consultor e a frase: Conte a decisão. A IA monta o PowerPoint, com a fonte de cada número. À direita, a ursa Chocolat em cena">
</picture>

# Contrate um consultor

**Conte a decisão que você precisa defender. A IA ajuda a pensar, busca os dados e monta a apresentação em PowerPoint, com a fonte de cada número.**

[English version](README.en.md)

Você sabe o que quer dizer, mas trava na hora de montar os slides. Ou monta, e a primeira pergunta é "de onde saiu esse número?". Esta skill (um conjunto de instruções para a IA) organiza a história com você antes de fazer qualquer slide.

## Veja funcionando

A diretoria de uma fintech quer saber onde investir para os clientes ficarem. A empresa é inventada, e os números são reais.

![Slide com o título "Benefício, tarifa e atendimento empatam como motivo de saída", três barras quase iguais, a frase "0,8 ponto separa o primeiro do terceiro" e a fonte no pé](assets/exemplo-slide.png)

O título já diz a conclusão, a cor marca só o que prova o título e a fonte está no pé. O resto fica nas notas, para quem apresenta. [Abra a apresentação inteira](exemplos/02-fintech-churn/apresentacao.pdf) ou veja os [três exemplos](exemplos/README.md).

![Doze slides dos três exemplos: farmácias em fundo claro e verde, fintech em fundo escuro e azul, alimentos em creme e terracota](assets/slides/tres-casos.png)

## Experimente

Copie um destes e complete com o seu caso:

- "Preciso convencer a diretoria a investir em [assunto]. Me ajude a montar a apresentação."
- "Transforme este relatório em slides para o meu chefe, sem mudar os números."
- "Monte só a história por enquanto: vale a pena abrir uma segunda loja?"
- "Faça um slide com os três maiores custos desta planilha."

## Como acontece

1. **Você conta a decisão.** A IA pergunta só o que falta, com opções para escolher.
2. **Ela mostra a história.** A resposta em uma frase e o título de cada slide. Você muda o que quiser.
3. **Com o seu sim, ela busca os dados e monta tudo.** Antes de entregar, procura o ponto fraco da própria recomendação.

## O que você recebe

![Chocolat põe um bloco vermelho no alto da coluna mais alta de um gráfico de madeira](assets/chocolat-cena.jpg)

- **A apresentação em PowerPoint**, com textos e gráficos que você edita.
- **Uma planilha de fontes**, com o período, o link e o trecho de onde saiu cada número.
- **O que falta saber.** Sem fonte, o slide mostra "?" e diz qual dado procurar.

## O que ela não faz

- **Não decide por você.** A resposta pode até ser "ainda não dá para decidir".
- **Não garante que a fonte esteja certa.** Confira os números principais antes de apresentar.
- **Não faz arte de campanha nem usa o modelo da sua empresa.** São quatro temas, dois claros, um escuro e um branco para imprimir. A cor de destaque pode ser a da sua empresa.

Vai usar dados da empresa? Veja antes se você pode enviá-los para a ferramenta de IA.

## Instalação

### No aplicativo Claude, sem terminal

1. Nesta página, clique em **Code**, depois em **Download ZIP**, e descompacte o arquivo.
2. Abra a pasta `skills` e compacte a pasta `contrate-um-consultor` que está dentro dela.
3. No Claude, abra **Plugins**, clique em **Add** e em **Upload plugin**, e envie o arquivo. Se o seu menu mostrar **Customize**, vá em Skills, clique em **+**, em **Create skill** e em **Upload a skill**.
4. Abra uma conversa e conte a sua decisão.

A execução de código precisa estar ligada nas configurações, porque é ela que cria os arquivos. Se o menu estiver diferente, veja a [ajuda oficial](https://support.claude.com/en/articles/12512180-use-skills-in-claude).

### No Claude Code

```
/plugin marketplace add diegodcisaac/contrate-um-consultor
/plugin install contrate-um-consultor@contrate-um-consultor
```

### Em outros agentes, com terminal

```bash
npx skills add diegodcisaac/contrate-um-consultor -g
```

Precisa do [Node.js](https://nodejs.org) 22.20 ou mais novo. O `-g` instala para todos os seus projetos.

Fora do aplicativo, criar os arquivos também precisa de [Python](https://www.python.org) com `python-pptx` e `openpyxl`. A IA pode instalar os dois para você.

## Créditos

Adaptada da [hire-your-mck](https://github.com/brianlee0113/hire-your-mck), de Brian Lee (MIT). Os detalhes estão em [CREDITOS.md](CREDITOS.md). Este projeto não tem ligação com a McKinsey nem com outra consultoria.

## Autor

<img src="assets/chocolat.png" align="right" width="120" alt="Chocolat, uma ursa marrom com uma pequena flor branca junto à orelha">

Feito por [Diego Isaac](https://diegoisaac.com.br), estrategista de marcas explorando a IA, com a ajuda da Chocolat, a assistente pessoal de IA que aparece nas imagens desta página.

## Licença

[MIT](LICENSE).
