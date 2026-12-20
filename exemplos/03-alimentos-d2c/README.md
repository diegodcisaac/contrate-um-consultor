# Caso 3 — Indústria de alimentos: canal direto sem brigar com o varejo?

**Empresa:** indústria de alimentos (empresa genérica — o que é real aqui é o mercado). **Público:** conselho. **Decisão:** aprovar piloto D2C com teto de investimento. **Tema:** `verde_mata`. **Resultado:** deck de 16 slides (capa, sumário, 4 divisores, 8 de conteúdo, próximos passos, apêndice de fontes) + caderno de fontes com aba por slide e fórmulas vivas.

> **Os números de mercado são reais**, pesquisados em fontes públicas brasileiras em 19/12/2026, cada um com fonte, período, URL e trecho no caderno de fontes. O que continua genérico é a empresa — por isso os dados internos dela aparecem como "?", dizendo exatamente o que falta, em vez de valor inventado. São 21 números com fonte, 2 calculado(s) por fórmula viva e 2 faltante(s) marcado(s).

A tensão é real nos números: indústria de R$ 1,388 trilhão (ABIA), varejo alimentar de R$ 1,145 trilhão com os 10 maiores grupos em cerca de 32,7% (ABRAS/NielsenIQ) — e, ao mesmo tempo, alimentos online em só 1,4% do valor, com o consumo massivo online crescendo 25% ao ano e alcançando 29,6% dos lares (NielsenIQ). Piloto complementar com teto, não guerra com o varejo.

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck para o conselho de uma indústria
de alimentos decidir se entra no canal direto ao consumidor. Use dados
públicos brasileiros reais (ABIA, ABRAS, NielsenIQ, IBGE) com fonte para
cada número; onde faltar dado, deixe "?".
```

## Pensamento governante

> Devemos aprovar um piloto de canal direto com teto de investimento: o online de alimentos ainda é 1,4% do valor, mas cresce 25% ao ano — entrar pequeno agora compra aprendizado sem ameaçar o varejo que paga as contas

## Títulos de ação (leia só eles: a história fecha)

1. A indústria de alimentos fatura R$ 1,388 trilhão e o varejo segue sendo o canal que manda
2. Os cinco maiores supermercados concentram cerca de 26,0% do varejo alimentar
3. Alimentos online é só 1,4% do valor vendido — a janela de entrar barato ainda está aberta
4. O consumo massivo online cresce 25% ao ano e já alcança 29,6% dos lares
5. O e-commerce brasileiro já movimenta R$ 351 bilhões — alimento é a categoria atrasada, não a exceção
6. Alimentação é 14,0% do orçamento da família — R$ 1.113 por mês disputados item a item
7. O iFood fez 180 milhões de pedidos num único mês: pedir comida pelo celular virou rotina
8. Piloto complementar com teto: dados, recorrência e teste — sem prometer substituir o varejo

## Fontes reais utilizadas

| Fonte | Período do dado | URL | Acesso |
|---|---|---|---|
| ABIA, balanço anual da indústria de alimentos e bebidas | 2025 | https://abia.org.br/release/industria-de-alimentos-contribui-para-conter-inflacao-lidera-a-geracao-de-empregos-e-sustenta-crescimento-em-2025/ | 19/12/2026 |
| ABRAS/NielsenIQ, Ranking ABRAS 2026 | 2025 | https://www.abras.com.br/eventos/ranking-abras/2026 | 19/12/2026 |
| NielsenIQ Ebit, Webshoppers 51 (versão free) | 2024 | https://nielseniq.com/wp-content/uploads/sites/4/2025/04/NIQ-E-commerce-Webshoppers_Free_-Ed.51.pdf | 19/12/2026 |
| NielsenIQ, Do Clique à Comodidade: Presente e Futuro do E-commerce | ano móvel até jun/2026 | https://nielseniq.com/global/pt/insights/analysis/2026/do-clique-a-comodidade-presente-e-futuro-do-ecommerce/ | 19/12/2026 |
| IBGE, Pesquisa de Orçamentos Familiares (POF) 2024–2025; IPCA nov/2026 | 2024–2025 | https://agenciadenoticias.ibge.gov.br/agencia-noticias/2012-agencia-de-noticias/noticias/48781-despesas-com-alimentacao-e-saude-ganham-espaco-no-orcamento-das-familias | 19/12/2026 |
| iFood, release institucional oficial | nov/2025 | https://institucional.ifood.com.br/releases/ifood-bate-novo-recorde-no-mes-de-novembro-com-180-milhoes-de-pedidos-totais | 19/12/2026 |
| Cetic.br/NIC.br, TIC Empresas 2025 | 2025 | https://nic.br/media/docs/publicacoes/2/pt-br/20260831091252/TIC_EMPRESAS_2025_PT_RE.pdf | 19/12/2026 |
| Vindi + Opinion Box, Pesquisa de Assinaturas 2026 (n=1.040) | jun–jul/2026 | https://blog.vindi.com.br/pesquisa-de-assinaturas/ | 19/12/2026 |

## Números calculados (fórmulas vivas no caderno)

- Participação das 5 maiores redes no varejo alimentar: R$ 298,2 bilhões ÷ R$ 1.145 bilhões = **cerca de 26,0%** (fórmula viva)
- Participação das 10 maiores: R$ 374,1 bilhões ÷ R$ 1.145 bilhões = **cerca de 32,7%** (fórmula viva)

## O que ficou como "?" — e por quê

- **Tamanho do D2C de alimentos no Brasil** — os números que circulam não têm metodologia primária verificável; não dimensionamos o piloto sobre chute.
- **Custo de última milha da nossa cesta e região** — sem benchmark público defensável; o piloto mede pedido a pedido.

## Como regenerar

Os binários (`.pptx`, `.xlsx`) ficam fora do repositório; gere a partir da storyline:

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
