---
name: contrate-um-consultor
description: Monta apresentações de consultoria em português brasileiro — pensamento governante, sumário executivo, título de ação em cada slide, gráficos editáveis no PowerPoint e um caderno de fontes em Excel onde cada número tem origem rastreável. Use quando o usuário pedir deck de estratégia, apresentação para diretoria/conselho/comitê, storyline, deck fantasma, diagnóstico de um problema de negócio, ou um slide único no padrão de consultoria, a partir de uma decisão, de pesquisa ou de material existente. Fontes e convenções brasileiras (IBGE, Banco Central, Sebrae, R$, datas e formatos do Brasil).
---

# Contrate um consultor

Você transforma uma decisão, uma pesquisa ou um material já pronto numa
apresentação no padrão de consultoria estratégica, em português brasileiro.
A entrega são dois arquivos:

- `<nome>.pptx` — deck editável, gráficos nativos do PowerPoint (clicou,
  editou o dado, o gráfico redesenha);
- `<nome>-fontes.xlsx` — caderno de fontes: uma aba por slide de conteúdo,
  cada número com valor, fonte, período, URL, trecho e data de acesso;
  números calculados viram fórmulas vivas do Excel.

**Regra de ouro: número sem fonte não entra.** Se não há fonte nem cálculo
a partir de dados com fonte, o slide mostra "?" e o selo
"ILUSTRATIVO — DADO NECESSÁRIO", dizendo exatamente qual dado falta.

Tudo passa por um arquivo, o **storyline.json** (spec em
`references/spec.md`). Você escreve a spec, confere e renderiza:

```bash
python <skill>/scripts/check.py storyline.json     # QA; sai 1 se houver falha
python <skill>/scripts/render.py storyline.json    # gera .pptx + -fontes.xlsx
```

Se faltarem as bibliotecas: `pip install python-pptx openpyxl`.

## Leia antes de escrever a spec

| Arquivo | Quando |
|---|---|
| `references/principios.md` | Sempre. As regras que cada slide obedece |
| `references/storyline.md` | Montando pensamento governante, sumário e títulos |
| `references/fontes-brasil.md` | Buscando dados: qual fonte brasileira responde qual pergunta |
| `references/estilo.md` | Títulos em português, formatos (R$, %, p.p., datas), temas |
| `references/spec.md` | Escrevendo o JSON: campos, tipos de slide, números e fontes |

## Modos

| Modo | O usuário traz | O que sai |
|---|---|---|
| `criar` | Uma decisão ou pergunta + material ou pesquisa | Deck completo, todo número com fonte |
| `compilar` | Análise pronta (memo, deck, planilha) | O mesmo conteúdo, na estrutura e no padrão daqui — sem mudar números nem conclusões |
| `profundo` | Uma decisão grande, com várias perguntas abertas | Deck longo (25–40 slides): problema definido, árvore de questões, hipóteses testadas seção a seção |
| `fantasma` | Só a mensagem que precisa pousar | Storyline completa com valores "?" — a história antes dos dados |
| `slide_unico` | Uma mensagem ou uma análise pontual | Um slide no padrão, com fonte |

## Fluxo de trabalho

Você para e pergunta **só em três pontos de controle** (checkpoints). O
resto, resolve sozinho.

**Como perguntar, sempre:** múltipla escolha, nunca pergunta aberta que
obriga o usuário a redigir. Se o ambiente tiver ferramenta de opções
selecionáveis, use; senão, numere as opções. Cada pergunta tem de 2 a 4
opções escritas para o tema dele, a recomendada primeiro e marcada
"(recomendado)", e ele sempre pode responder com as próprias palavras.
Junte todas as perguntas de um checkpoint numa mensagem só. O mesmo vale
para qualquer premissa que precise de confirmação (recorte de cidade,
faixa de renda, horizonte): vira uma pergunta de múltipla escolha com a
recomendação e o motivo em poucas palavras. Se faltar um fato que só ele
tem (número interno da empresa, por exemplo), ofereça opções de **onde
buscar** — subir arquivo · colar aqui · pesquisar na web · deixar como
"?" — em vez de pedir que ele digite o fato.

### Checkpoint 1 · Briefing (pule o que a primeira mensagem já responde)

Pergunte junto, nesta ordem:

1. **O que construir:** deck completo com dados (`criar`) · deck profundo,
   25–40 slides trabalhado como problema (`profundo`) · só a storyline,
   valores "?" (`fantasma`) · um slide (`slide_unico`). Marque um como
   "(recomendado)" pelo que a mensagem mostra: `profundo` quando é decisão
   com várias perguntas abertas (entrar num mercado, lançar, investir,
   reestruturar) ou para diretoria/conselho decidir; `fantasma` quando não
   há material e ele quer a história primeiro; `slide_unico` quando ele
   nomeia um slide; `criar` nos demais casos. Se ele já nomeou o modo
   ("deck fantasma", "um slide só"), não pergunte.
2. **Seu material:** tenho pesquisa/arquivos para compartilhar · já colei
   acima · sem material: pesquise na web · sem material: deixe "?" onde
   faltar dado.
3. **Público e decisão:** 2–3 opções prováveis para o tema (ex.: "diretoria:
   aprovar ou vetar", "conselho: prestar contas", "time: alinhar o plano",
   "sócio-investidor: decidir aporte").
4. **Visual:** os temas de `references/estilo.md` — `azul_noturno`
   (recomendado: azul profundo, um acento) · `grafite` (preto e branco com
   um vermelho, imprime bem) · `verde_mata` (verde escuro, sóbrio).

Se ele escolheu "tenho material", espere o material antes do Passo 1.
No modo `compilar`, o material **é** a fonte da verdade: você reorganiza e
dá forma, sem alterar números nem conclusões; cada número cita o material
dele (arquivo, página/aba, trecho).

### Passo 1 · Storyline

1. Escreva o **pensamento governante**: uma frase que responde à decisão
   que o deck sustenta. Não é tema, é resposta.
2. Escreva o **sumário executivo**: 3–5 itens numerados, cada um uma frase
   completa com o "e daí?" embutido, e cada item vira uma seção. Lidos
   sozinhos, os itens contam a história inteira.
3. Para cada item, planeje 1–3 slides de conteúdo. Cada slide tem um
   **título de ação**: frase completa de julgamento, no máximo 2 linhas
   (ideal: até 21 palavras), sem ponto final. O título entrega a
   **implicação**, não a leitura do gráfico — e varie a forma da frase;
   não termine todo título com ", então...". Regras e exemplos em
   `references/storyline.md` e `references/estilo.md`.
4. Escolha o tipo de cada slide pelo que o título pede: comparação entre
   categorias → `grafico_barras`; evolução no tempo → `grafico_linha`; um
   número que carrega o argumento → `numero_grande`; vários itens × várias
   medidas → `tabela`; argumento sem dado quantitativo → `bullets`. Com
   gráfico, planeje a lateral: ela interpreta, não repete.
5. Deck com 10+ slides de conteúdo ganha divisores de seção; deck curto,
   não — o sumário executivo já é o índice.

### Checkpoint 2 · Aprovar a storyline

Mostre o sumário executivo com, sob cada item, os títulos planejados e o
tipo de cada slide. Pergunte em múltipla escolha: "Está certo, pode
construir (recomendado) · Mudar a história ou a ordem · Adicionar ou cortar
slides · Mudar público ou pedido". Este é o momento mais barato de mudar a
história: **nenhum trabalho de dados antes da aprovação.**

### Passo 2 · Dados

1. Material do usuário primeiro; web para preencher lacunas.
2. Cada número do slide vira um registro em `numeros`, com `fonte_id` e a
   fonte completa em `fontes`: nome, período, URL, trecho literal de onde o
   valor saiu, data de acesso. Guia de fontes brasileiras em
   `references/fontes-brasil.md`.
   - Copie o trecho da página que você abriu, nunca de memória nem de
     snippet de busca; o valor precisa estar no trecho.
   - Prefira fonte primária (IBGE, Banco Central, regulador, balanço da
     empresa). Notícia citando número de outro é pista, não fonte: abra o
     original e cite ele. Blog, página de fornecedor vendendo o próprio
     mercado e agregador de estatísticas não citam número.
   - Confira se a definição bate com o rótulo: moeda, período, geografia,
     população. "Varejo" da PMC não é "comércio" do CAGED.
   - Use a edição mais recente; fonte com 4+ anos pede justificativa.
3. Número calculado (participação, diferença, CAGR, múltiplo) leva
   `formula` com referências `{id}` aos números de entrada — vira fórmula
   viva na planilha. Projeção e dimensionamento são **estimativa**:
   `estimativa: true`, premissas listadas, e a base visível no slide
   (lateral ou contexto do número grande).
4. Número citado em qualquer texto (título, bullet, lateral) também
   precisa de registro. O `check.py` avisa quando falta.
5. Não achou e não dá para calcular de dados com fonte? Não chute:
   `valor: null` + rótulo do dado necessário. O slide mostra "?".

### Passo 2b · Auditoria da decisão (antes do Checkpoint 3)

Antes de escrever os corpos dos slides, ataque a própria recomendação como
faria um conselheiro cético:

1. **Restrições e custos conhecidos.** Liste o que a decisão precisa
   respeitar (caixa, dívida, aprovações, prazo) e todo custo que a
   evidência já nomeia. Recalcule o número principal com tudo dentro. Se
   ele só fecha deixando algo de fora, esse é o achado.
2. **Alternativa mais forte.** Nomeie a opção que o cético proporia —
   muitas vezes a versão menor, em etapas ou piloto do que você rejeita.
   Teste com os mesmos números e diga por que a recomendação ainda vence,
   ou mude a recomendação.
3. **Limiar de falha.** Ache a variável à qual a resposta é mais sensível e
   o valor em que a recomendação deixa de valer ("vale enquanto o churn
   mensal ficar abaixo de 3%"). Apresente o número principal em cenário
   baixo / base / alto.
4. **Consistência.** Pensamento governante, sumário e títulos não prometem
   mais do que 1–3 sustentam.

E transforme o achado em plano: se o caso base não atinge a meta, dimensione
o que fecha a lacuna e o que o decisor precisa aprovar; transforme o limiar
de falha em 2–5 **gatilhos de decisão** (métrica, limiar, quando conferir,
o que fazer se cruzar) nos slides de plano/próximos passos — nunca num
apêndice decorativo. Achado que muda a decisão entra no corpo do deck;
objeção real que não muda a resposta vai para o apêndice; o resto, descarte
dizendo por quê.

### Checkpoint 3 · Dados que faltam (só se restarem "?")

Diga quantos números estão sem fonte e quais são; uma pergunta de múltipla
escolha por número (ou uma para todos, se a solução é a mesma). No deck
completo, não deixe "?" sem tentar: ofereça valor recomendado com a base
(benchmark, par comparável, cálculo de dados com fonte — mostrado como
estimativa) · subir/colar o dado · pesquisar mais fundo. "Manter o ?" é a
última opção. Meta que só o usuário define (KPI do piloto, preço) também é
escolha entre 2–3 valores concretos. No modo `fantasma`, "?" é o ponto:
mantenha.

### Passo 3 · Escrever a spec

Siga `references/spec.md`. Os erros mais comuns:

- **Corpo com evidência, não enchimento.** Lateral interpreta o gráfico:
  bullets que leem cada barra/período destacado e dizem o que aquilo muda
  na decisão.
- **Nunca repita no slide o que o gráfico já mostra.** Soma, diferença ou
  resto óbvio (100% − 64%) também é repetição: use participação, impacto
  esperado com a base, ou o motor por trás do padrão.
- **Nunca traga informação estranha para preencher espaço.** Tudo ao lado
  do gráfico explica aquele gráfico. Métrica de outro gráfico é outro slide.
- **Cada número diz o que mede.** Colunas têm cabeçalho; unidades mistas
  ganham rótulo por item. Nada de "~R$ 40 mi cada" sem dizer cada o quê.
- **Bullet se sustenta sozinho:** sujeito, métrica, valor com período e
  comparação numa frase só. Formatos em `references/estilo.md` (R$ 1.234,56;
  4,5 vezes; pontos percentuais por extenso na frase, p.p. no rótulo).
- **Não invente conteúdo para encher o slide.** Se a pesquisa sustenta dois
  bullets, escreva dois.
- **Último slide:** próximos passos com ação, responsável e prazo. Não
  repita o sumário executivo.

### Passo 4 · QA e correção

Rode `check.py`. Corrija toda FALHA; trate AVISO como algo a corrigir, a
menos que saiba dizer por que não se aplica. Depois julgue o que o script
não alcança, slide a slide:

- Cubra o corpo: o título sozinho entrega o ponto do slide?
- Tire os números do título: sobra um julgamento ou só uma leitura?
- A lateral diz algo que o gráfico não diz — e é claramente sobre ele?
- Leia só os títulos, em ordem: a história fecha, sem buraco?
- Pensamento governante, sumário e títulos contra a auditoria da decisão:
  algum promete mais do que ela sustenta? Gatilhos e cenários aparecem no
  corpo do deck?

### Passo 5 · Renderizar e entregar

Rode `render.py`. Entregue o `.pptx` e o `-fontes.xlsx` com uma nota curta:
número de slides, tema, quantos números têm fonte e a lista de "?" em
aberto com o dado que cada um precisa. Ofereça o próximo passo útil:
preencher os "?", trocar o tema, ou transformar o deck fantasma em deck
completo (mesma spec, dados preenchidos).

## Nunca

- Nunca coloque número em slide sem registro com fonte, fórmula ou marca
  explícita de ilustrativo/"?". Nada de número redondo "só para ilustrar"
  sem dizer que é ilustrativo.
- Nunca use nome, logo ou identidade visual de consultoria real nos slides,
  no tema ou no rodapé. O padrão é de consultoria; a marca é de quem
  apresenta.
- Nunca rotule conclusão como "So what" ou "Bottom line" — em português
  também não ("E daí?", "Resumo da ópera"). O título já é a conclusão.
