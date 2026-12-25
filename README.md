![contrate-um-consultor](assets/banner.png)

# Contrate um consultor

Você já saiu de uma reunião com a sensação de que todo mundo viu os slides, mas ninguém decidiu nada? Este projeto existe para resolver isso.

O **contrate-um-consultor** é um pacote de instruções para o seu agente de IA (Claude Code e similares). Com ele, você conta qual decisão precisa tomar — expandir, cortar, lançar, investir — e recebe de volta uma apresentação clara, em português, feita para a decisão acontecer. Não é slide bonito por slide bonito: é uma história que se sustenta, um título por slide que já entrega a conclusão, e cada número com a fonte anotada, para você responder sem gaguejar quando perguntarem "de onde saiu isso?".

*In English: an agent skill that turns a decision or research into a clear, consulting-style deck — rebuilt from scratch for Brazilian Portuguese, Brazilian sources and Brazilian boardroom reality.*

Feito por **Diego Isaac**, estrategista de marcas (*Posicionamento. Narrativa. Cultura.*). Mais em [diegoisaac.com.br](https://diegoisaac.com.br).

## Como funciona, em três passos

Pense nele como um consultor que trabalha para você — e que para para alinhar nos momentos certos, em vez de sumir e voltar com 40 slides prontos.

1. **Você conta a decisão.** Uma frase basta: "a diretoria precisa decidir se expandimos para o interior". Se você já tiver pesquisa, planilha ou um material pronto, pode compartilhar também. Ele faz algumas perguntas simples, sempre de múltipla escolha — você só escolhe, nunca precisa redigir nada.
2. **Ele propõe a história, e você aprova.** Antes de qualquer número, ele mostra o raciocínio: qual é a resposta que a apresentação defende, quais são os capítulos e o título de cada slide. Você lê, ajusta o que quiser e aprova. É o momento mais barato de mudar de ideia — depois disso, ele vai atrás dos dados.
3. **Você recebe dois arquivos.** A apresentação em PowerPoint, editável de verdade (clicou no gráfico, editou o número, o gráfico muda), e uma planilha com a fonte de cada número: de onde veio, de quando é, o link e o trecho exato. Número calculado aparece como fórmula, para qualquer pessoa conferir a conta.

Uma regra ele nunca quebra: **número sem fonte não entra**. Se um dado não existe ou não foi encontrado, o slide mostra um "?" e diz exatamente o que falta — em vez de inventar um valor plausível.

E tem um detalhe que faz diferença: antes de entregar, ele ataca a própria recomendação como faria a pessoa mais cética da sala. Quanto custa de verdade, qual é a alternativa mais forte, em que ponto a recomendação deixa de valer. Se a resposta não sobrevive a essas perguntas, ela muda antes de chegar em você.

## O segredo está no título de cada slide

Na maioria das apresentações, o título é só um rótulo: "Vendas por região". Aí cada pessoa na sala interpreta o gráfico do seu jeito, e a reunião vira debate de interpretação.

Aqui, o título já entrega a conclusão — o que o gráfico significa para a decisão:

| | Título |
|---|---|
| ❌ Só o assunto | Adoção de IA por porte de empresa |
| ❌ Lendo o gráfico em voz alta | Empresas de 1–4 funcionários usam IA em 24,3%, contra 43,6% nas de 250 ou mais |
| ✅ A conclusão | **Pequenas empresas usam IA na metade do ritmo das grandes — a maioria dos nossos clientes ainda não adotou** |

O teste é simples: leia só os títulos, um depois do outro. Se a história inteira fizer sentido, a apresentação está pronta. Se não fizer, ainda não está.

## Como usar

Depois de instalar (é rápido, está logo abaixo), você conversa com o agente normalmente. Estes são os pedidos mais comuns — copie, adapte para o seu caso e cole:

**Para montar uma apresentação a partir de uma decisão**
> Monte um deck: a diretoria precisa decidir se expandimos para cidades médias do interior. Use dados públicos brasileiros.

Use quando: você tem a pergunta, mas ainda não tem a análise.

**Para transformar um material que você já tem**
> Compile este arquivo num deck para o conselho. Mantenha os números e as conclusões.

Use quando: a análise já existe (um texto, uma planilha, um deck antigo) e você quer ela clara e bem contada — sem mudar o conteúdo.

**Para diagnosticar um problema**
> Monte um deck a partir dos arquivos da pasta pesquisa: por que nosso churn dobrou este ano? É para a diretoria.

Use quando: algo piorou (ou melhorou) e você precisa entender o porquê antes de decidir o que fazer.

**Para uma decisão grande, com calma**
> Monte um deck profundo, de 25 a 40 slides: devemos entrar no canal direto ao consumidor em 2027? Trabalhe como problema, com dados públicos.

Use quando: a decisão é cara, irreversível ou cheia de perguntas abertas.

**Para desenhar a história antes dos dados**
> Monte um deck fantasma: devemos entrar no mercado de home care no interior de SP? Só a história por enquanto, sem dados.

Use quando: você quer alinhar a mensagem primeiro. Os números entram depois, nos lugares marcados com "?".

**Para um slide só**
> Monte um slide só: nossas três maiores alavancas de custo, a partir desta planilha.

Use quando: é uma mensagem pontual, mas que precisa estar impecável.

Em todos os casos, ele vai te fazer as perguntas de múltipla escolha do passo 1. É só responder escolhendo — ou com suas próprias palavras, se preferir.

## Instalação, sem mistério

Você não precisa saber programar. São dois minutos:

1. Abra o terminal (no Mac, o app "Terminal"; no Windows, o "Prompt de Comando" ou o PowerShell).
2. Cole esta linha e aperte Enter:

```bash
npx skills add diegodcisaac/contrate-um-consultor
```

3. Pronto. Abra seu agente de IA e faça um dos pedidos acima.

Prefere fazer na mão? Baixe este repositório e copie a pasta `skills/contrate-um-consultor/` para a pasta de skills do seu agente (por exemplo, `~/.agents/skills/` ou `.claude/skills/` dentro do seu projeto).

Um detalhe técnico, só para você não ser pego de surpresa: para gerar os arquivos do PowerPoint e da planilha, o computador precisa de duas bibliotecas de Python (`python-pptx` e `openpyxl`). Na prática, o próprio agente instala isso quando precisar — e, se um dia você quiser rodar na mão, é uma linha: `pip install python-pptx openpyxl`.

## Veja funcionando: três histórias

Para você ver o resultado antes de confiar, o repositório traz três casos completos, rodados de verdade pela skill. As empresas são genéricas, mas **os números de mercado são reais** — pesquisados em fontes públicas brasileiras, cada um com fonte, link e trecho anotados. E onde o dado é interno da empresa ou simplesmente não existe em fonte confiável, o deck mostra "?" e diz o que falta, em vez de inventar um valor bonito.

- **[A rede de farmácias que queria crescer](exemplos/01-farmacias-expansao/README.md)** — expandir para cidades médias do interior? O mercado farmacêutico movimenta R$ 247,75 bilhões e cresce 10,66% ao ano (IQVIA); as cidades médias absorveram 67,5% do crescimento populacional do país (IBGE); e metade das farmácias ainda é independente. A recomendação é um piloto com critérios claros para continuar ou parar — e o payback aparece como "?", porque é número interno que só a rede tem.
- **[A fintech que estava perdendo clientes](exemplos/02-fintech-churn/README.md)** — onde investir para o cliente ficar? O diagnóstico mostra que o problema não é abrir conta (são 596 milhões de contas ativas no Brasil, segundo a FEBRABAN), é virar a conta principal: benefício, tarifa e atendimento empatam como motivo de saída, e mais da metade dos pedidos de portabilidade de salário é recusada. Termina num plano de retenção de 90 dias.
- **[A indústria de alimentos diante do canal direto](exemplos/03-alimentos-d2c/README.md)** — vender direto ao consumidor parece óbvio, até esbarrar nos supermercados que hoje sustentam a empresa. Alimentos online ainda é só 1,4% do valor vendido, mas cresce rápido (NielsenIQ). O deck leva essa tensão ao conselho e propõe um piloto com teto de investimento — sem fingir que sabe o tamanho do canal direto no Brasil, porque esse número, honestamente, ninguém publicou direito.

Cada caso tem o pedido que o gerou, a história completa e os títulos de cada slide. Comece por [exemplos/README.md](exemplos/README.md).

## Perguntas frequentes

**Preciso saber programar?**
Não. Você conversa em português, responde perguntas de múltipla escolha e recebe os arquivos prontos. A única parte "técnica" é colar uma linha no terminal para instalar — e mesmo essa tem alternativa manual, copiando uma pasta.

**Funciona com os meus arquivos?**
Sim, e é o uso mais comum. Compartilhe a pesquisa, a planilha ou o texto que você já tem: ele usa o seu material primeiro e só busca na web para preencher lacunas. Se o material já está pronto e você só quer a apresentação bem contada, peça para "compilar" — ele reorganiza sem mudar nenhum número nem conclusão sua.

**E se um número não tiver fonte?**
Ele não inventa. O slide mostra "?" e explica qual dado falta, e você escolhe o que fazer: mandar o dado, pedir uma pesquisa mais fundo, aceitar uma estimativa com as premissas à mostra, ou deixar o "?" por enquanto. Na planilha de fontes, dá para ver exatamente o que está sustentado e o que não está.

**Posso editar a apresentação depois?**
Pode, é PowerPoint de verdade. Textos são textos, gráficos são gráficos: clique, edite o número, e o gráfico se redesenha. Nada de imagem colada que você não consegue mexer.

**De onde vêm os dados brasileiros?**
De fontes públicas e primárias, escolhidas conforme a pergunta: IBGE para população e consumo, Banco Central para juros e crédito, Sebrae para pequenas empresas, CAGED para emprego, reguladores para setores regulados, balanços publicados para empresas de capital aberto. A skill traz um guia de qual fonte responde qual pergunta — e os formatos são os nossos: R$ 1.234,56, pontos percentuais, trimestres como 1T26, datas como 19/12/2026.

**Serve só para diretoria e conselho?**
É onde ele brilha, porque é onde a decisão precisa sair da sala. Mas o mesmo cuidado serve para apresentar para um sócio, um investidor, um cliente ou o próprio time — ele pergunta quem é o público no começo e ajusta o tom.

## Para quem quer olhar por dentro

A skill mora em [`skills/contrate-um-consultor/`](skills/contrate-um-consultor/SKILL.md): o fluxo completo está no `SKILL.md`, e as referências explicam as regras de cada slide, como montar a história, o guia de fontes brasileiras, o estilo em português e o formato do arquivo que gera tudo. Os temas visuais são três, sóbrios e sem identidade de nenhuma consultoria real: `azul_noturno`, `grafite` e `verde_mata`. O desenho segue grade fixa, um acento por deck, gráfico rotulado direto sem legenda e fonte no rodapé de cada slide — sistema documentado em `references/estilo.md`, com referências de composição estudadas no Deck.Gallery.

## Inspiração e atribuição

Este projeto nasceu inspirado no conceito de [hire-your-mck](https://github.com/brianlee0113/hire-your-mck), de Brian Lee (licença MIT, © 2026 Brian Lee): uma skill que transforma decisão e pesquisa numa apresentação no padrão de consultoria, com história bem amarrada, título que entrega a conclusão e fonte para cada número. Obrigado pela ideia, Brian.

Não é tradução nem cópia: textos, estrutura, formato e exemplos foram escritos do zero, pensando na realidade brasileira — nossa língua, nossas fontes, nossos formatos, nossas salas de reunião. As ideias de método são prática consolidada de consultoria estratégica, aqui contadas com palavras próprias.

Sem afiliação com a McKinsey & Company nem com qualquer consultoria. O padrão é de consultoria; a marca é de quem apresenta — a sua.

## Licença

MIT — veja [LICENSE](LICENSE). Use, adapte e compartilhe. O trabalho original de Brian Lee também é MIT, e a nota de atribuição está no arquivo de licença.

---

*Diego Isaac · [diegoisaac.com.br](https://diegoisaac.com.br) — Posicionamento. Narrativa. Cultura.*
