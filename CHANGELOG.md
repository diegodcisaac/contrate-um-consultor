# Mudanças

## 0.4.1

- Revisão de linguagem na documentação e nas instruções da skill. O método e os critérios não mudaram.

## 0.4.0

**O visual, com mais espaço**

- Fundo claro ou escuro, margens largas, letra em peso normal e médio, apoio em cinza. A cor aparece só no que prova o título.
- Títulos, números e textos no mesmo eixo, em todos os slides.
- A capa mostra o dado do caso em cem traços, um para cada 1%.
- Quatro temas: `claro`, `escuro`, `terra` e `papel`. `meta.cor` aceita a cor da empresa. Os nomes antigos continuam abrindo.
- A letra é a Inter, de licença livre, embutida no arquivo. `--letra arial` gera em Arial.
- Nada encolhe para caber. Quando falta espaço, o gerador avisa em qual slide.

**No arquivo**

- Três tipos novos de slide: `comparacao`, `texto` e `foto`.
- Campos novos: `destaque`, `destaque_desde`, `anotacoes`, `detalhes`, `leitura`, `resto_rotulo`, `fonte_tela`, `capa`, `aviso`, `cor`, `curto` e `mede`. O antigo `comparacao` dentro de `dados` deu lugar a `destaque`.
- Prazos em meses viram um calendário.
- A conferência agora lê também os números das tabelas, a capa e o crédito das fotos.

**Os exemplos**

- Os três foram refeitos com os mesmos números. O das farmácias ganhou a série do IBGE sobre pessoas com 60 anos ou mais, de 1980 a 2022, e três slides.

## 0.3.0

**O visual, refeito**

- O slide é o gráfico: a cor ocupa a tela na proporção do dado, com o número no maior corpo que cabe.
- Quatro temas de duas cores: `coral`, `limao`, `sol` e `papel`. Os nomes antigos continuam funcionando.
- Letra sem serifa que já vem no Windows, no Mac e no Office: Arial Black e Arial.
- A capa que faz uma pergunta ganha uma interrogação enorme. Na página da resposta, sobra o ponto.
- O texto de apoio saiu da tela e foi para as notas do slide.

**No arquivo**

- Tipo novo de slide: `declaracao`, uma frase sozinha.
- Campos novos: `ressalva`, `fontes_notas`, `comparacao`, `partes`, `prefixo`, `sufixo`, `parte` e `parte_rotulo`, e `periodo` em cada número.
- Uma página reúne tudo que ainda falta saber.
- A conferência falha quando um valor desenhado não tem número registrado.
- Páginas numeradas, títulos de verdade e descrição dos gráficos para leitor de tela.

**Os exemplos**

- Os três foram refeitos com os mesmos números. Entrou um, 6,43, para mostrar a lista inteira de reclamações.
- As ressalvas que mudam a leitura voltaram para a tela.

## 0.2.0

**A conversa**

- Linguagem simples, com menos perguntas: a IA pergunta só o que falta.
- A resposta pode ser "ainda não dá para decidir" ou "vale um teste".
- Regras novas para não prometer mais do que o dado mostra.

**Os arquivos**

- O campo `via` mostra quando o dado foi lido em outro lugar, e não no original.
- A conferência avisa quando o valor não aparece no trecho da fonte.
- Pedido de um slide só gera um slide só.
- Dado que falta fica em branco no gráfico. Antes aparecia como zero.
- Título de duas linhas não cobre mais o subtítulo.
- Apresentação curta não leva divisores de seção.

**Os exemplos**

- Os três foram refeitos, com cada número conferido na página em 25/12/2026. Saíram dados que a fonte não confirmava e conclusões que o dado não sustentava.
- Cada exemplo agora tem a apresentação em PDF.

## 0.1.0

- Primeira versão.
