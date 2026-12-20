# Caso 1 — Rede regional de farmácias: expandir para o interior?

**Empresa:** rede regional de farmácias (empresa genérica — o que é real aqui é o mercado). **Público:** diretoria. **Decisão:** aprovar piloto de expansão para cidades médias do interior, com gatilhos. **Tema:** `azul_noturno`. **Resultado:** deck de 16 slides (capa, sumário, 4 divisores, 8 de conteúdo, próximos passos, apêndice de fontes) + caderno de fontes com aba por slide e fórmulas vivas.

> **Os números de mercado são reais**, pesquisados em fontes públicas brasileiras em 19/12/2026, cada um com fonte, período, URL e trecho no caderno de fontes. O que continua genérico é a empresa — por isso os dados internos dela aparecem como "?", dizendo exatamente o que falta, em vez de valor inventado. São 22 números com fonte, 1 calculado(s) por fórmula viva e 2 faltante(s) marcado(s).

O mercado é real e grande: R$ 247,75 bilhões crescendo 10,66% (IQVIA), volume +5,0% em 12 meses (IBGE PMC), cidades médias com 67,5% do crescimento populacional entre censos e 51,6% das farmácias ainda independentes. A recomendação não finge saber o payback da rede: aprova piloto com gatilhos e marca o payback e o ticket médio como "?" — dado interno e dado sem fonte pública, respectivamente.

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck para a diretoria de uma rede regional
de farmácias decidir se expande para cidades médias do interior. Use dados
públicos brasileiros reais (IQVIA, ABRAFARMA, IBGE) com fonte para cada
número; onde o dado for interno ou não existir, deixe "?".
```

## Pensamento governante

> Devemos aprovar um piloto em cidades médias do interior — o mercado cresce dois dígitos, a população migrou para lá e metade das lojas ainda é independente; a escala só sai depois que o piloto provar payback com números internos

## Títulos de ação (leia só eles: a história fecha)

1. O mercado chegou a R$ 247,75 bilhões crescendo 10,66% — quem não expande encolhe em participação
2. O volume vendido cresce 5,0% em 12 meses e quase metade das embalagens já é de genéricos
3. As cidades médias absorveram 67,5% do crescimento populacional do país entre os censos
4. Envelhecimento e orçamento apertado empurram a demanda: saúde já é 9,6% da despesa das famílias
5. Metade das 94.238 farmácias do país ainda é independente — o interior não foi consolidado
6. As grandes redes já detêm 49,2% do mercado com só 12.008 lojas — escala virou vantagem decisiva
7. O online já é 23,6% da receita das grandes redes e cresce 56,98% ao ano
8. Aprovamos o piloto hoje e a escala só depois: payback interno é o dado que falta para decidir grande

## Fontes reais utilizadas

| Fonte | Período do dado | URL | Acesso |
|---|---|---|---|
| Febrafar, com dados IQVIA | 12 meses até jan/2026 | https://febrafar.com.br/febrafar-cresce-1231-supera-mercado-alcanca-18-mil-lojas-e-amplia-participacao-para-169-no-varejo-farmaceutico/ | 19/12/2026 |
| IBGE, Pesquisa Mensal de Comércio (PMC) | 12 meses até out/2026 | https://agenciadenoticias.ibge.gov.br/agencia-sala-de-imprensa/2013-agencia-de-noticias/releases/48932-em-outubro-comercio-varejista-registra-variacao-de-0-1 | 19/12/2026 |
| PróGenéricos, citando Anuário Estatístico do Mercado Farmacêutico (CMED) | 2025 | https://progenericos.org.br/2026/10/19/progenericos-celebra-25-anos-de-atuacao-com-economia-bilionaria-para-os-brasileiros-recorde-de-vendas-de-medicamentos-genericos-e-aposta-nos-biossimilares-para-ampliar-o-acesso-a-saude/ | 19/12/2026 |
| IBGE, Censo Demográfico 2022 (via Agência Cidades) | 2010–2022 | https://www.agenciacidades.com.br/reportagens/2026/11/04/cidades-medias-concentram-675-do-crescimento-populacional.html | 19/12/2026 |
| IBGE, Censo 2022 | 2022 | https://www.ibge.gov.br/estatisticas/sociais/populacao/38186-censo-2022-numero-de-pessoas-com-65-anos-ou-mais-de-idade-cresceu-57-4-em-12-anos | 19/12/2026 |
| IBGE, Pesquisa de Orçamentos Familiares (POF) | 2024–2025 | https://agenciadenoticias.ibge.gov.br/agencia-noticias/2012-agencia-de-noticias/noticias/48781-despesas-com-alimentacao-e-saude-ganham-espaco-no-orcamento-das-familias | 19/12/2026 |
| Panorama Farmacêutico, com dados IQVIA | até abr/2026 | https://panoramafarmaceutico.com.br/mapa-revela-perfil-das-farmacias-por-estado/ | 19/12/2026 |
| Panorama Farmacêutico, citando Abrafarma, FIA/USP e IQVIA | 12 meses até set/2026 | https://panoramafarmaceutico.com.br/abrafarma-completa-35-anos-e-mira-novos-desafios/ | 19/12/2026 |
| Febrafar, citando IQVIA | out/2025 | https://febrafar.com.br/o-varejo-farmaceutico-ja-nao-tolera-improviso-alerta-edison-tamascia/ | 19/12/2026 |

## Números calculados (fórmulas vivas no caderno)

- Faturamento médio por loja das grandes redes: R$ 130,22 bilhões ÷ 12.008 lojas = **cerca de R$ 10,8 milhões por loja ao ano** (fórmula viva no caderno)

## O que ficou como "?" — e por quê

- **Payback da loja-modelo** — investimento, margem e maturação são internos da rede; nenhum benchmark público substitui.
- **Ticket médio por compra em cidades médias** — não há fonte pública confiável; o piloto mede desde a primeira semana.

## Como regenerar

Os binários (`.pptx`, `.xlsx`) ficam fora do repositório; gere a partir da storyline:

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
