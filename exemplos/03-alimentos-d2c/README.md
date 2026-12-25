# Caso 3: a indústria de alimentos deve entrar no canal direto sem brigar com o varejo?

![Todos os slides do caso](../../assets/slides/03-alimentos-d2c-completo.png)

**Empresa:** indústria de alimentos, genérica. **Público:** conselho. **Decisão:** aprovar um piloto de canal direto com teto de investimento. **Tema:** `verde_mata`. **Resultado:** 13 slides e uma planilha com 42 números com fonte, 7 calculados por fórmula viva e 5 marcados como "?".

O varejo leva 72% da venda da indústria no país (cálculo sobre dados da ABIA), e só 1,4% do valor de alimentos foi vendido online em 2024 (NielsenIQ Ebit). O crescimento de 25% que aparece no setor é da cesta inteira de consumo massivo, e o deck avisa que ele não vale como taxa de alimentos. O piloto é uma aposta, com o que a derrubaria escrito no slide.

Os números de mercado foram pesquisados em 19/12/2026 e reconferidos na página de origem em 25/12/2026.

## Pensamento governante

> Devemos aprovar um piloto de canal direto com teto: pequeno para não ferir o varejo, medido para decidir a escala

## Títulos dos slides

Leia só eles: a história fecha.

1. O varejo leva 72% da venda da indústria no país: é ele que o canal direto não pode ferir
2. Cinco redes fazem 26% do varejo alimentar: a conversa com elas vem antes do piloto
3. Alimento vende pela internet um terço da média do consumo massivo
4. Três em cada dez lares já compram consumo massivo pela internet
5. De cada R$ 100 da família, cerca de R$ 9,50 vão para comer em casa
6. O pedido por aplicativo tem número. A compra direta da indústria é o que o piloto precisa medir
7. Loja própria se justifica pelo dado do consumidor; se a meta for só vender, marketplace vem antes
8. O conselho aprova um teto, não um canal: cada etapa tem regra para passar e parar

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck para o conselho de uma indústria
de alimentos decidir se entra no canal direto ao consumidor. Use dados
públicos brasileiros reais (ABIA, ABRAS, NielsenIQ, IBGE) com fonte para
cada número; onde faltar dado, deixe "?".
```

Depois da primeira versão, textos e gráficos foram revisados contra as fontes e o desenho foi refeito.

## Números calculados

- Varejo nas vendas do mercado interno: 732 ÷ (732 + 287,9) = **cerca de 72%**
- Cinco maiores redes no varejo alimentar: R$ 298,2 bilhões ÷ R$ 1.145 bilhões = **26,0%**
- Comida em casa no orçamento: 14,0% × 67,9% = **cerca de R$ 9,50 de cada R$ 100**

## O que ficou como "?"

- Fatia vendida online na nossa categoria: a publicação abre só as cestas maiores.
- Ritmo de crescimento de alimentos online isolado: a publicação só abre o consumo massivo total.
- Tamanho do canal direto de alimentos no Brasil: sem fonte pública com método localizada.
- Valor do teto de investimento e meta de margem por pedido: definição interna do conselho.
- Custo de última milha da nossa cesta e região: medir no piloto.

## Limites dos dados

- O faturamento de cada rede foi lido na imprensa, arredondado a uma casa.
- Os 180 milhões de pedidos do iFood são número da própria empresa, sem auditoria pública localizada.

## Fontes

| Fonte | Período do dado | Acesso |
|---|---|---|
| [ABIA, balanço anual da indústria de alimentos e bebidas](https://abia.org.br/release/industria-de-alimentos-contribui-para-conter-inflacao-lidera-a-geracao-de-empregos-e-sustenta-crescimento-em-2025/) | 2025 | 25/12/2026 |
| [ABRAS/NielsenIQ, Ranking ABRAS 2026](https://www.abras.com.br/eventos/ranking-abras/2026) | 2025 | 25/12/2026 |
| [Ranking ABRAS 2026 (via IstoÉ Dinheiro)](https://istoedinheiro.com.br/redes-supermercado-faturam) | 2025 | 25/12/2026 |
| [NielsenIQ Ebit, Webshoppers 51 (versão free)](https://nielseniq.com/wp-content/uploads/sites/4/2025/04/NIQ-E-commerce-Webshoppers_Free_-Ed.51.pdf) | 2023 e 2024 | 25/12/2026 |
| [NielsenIQ, Do Clique à Comodidade: Presente e Futuro do E-commerce](https://nielseniq.com/global/pt/insights/analysis/2026/do-clique-a-comodidade-presente-e-futuro-do-ecommerce/) | ano móvel até jun/2026 | 25/12/2026 |
| [IBGE, Pesquisa de Orçamentos Familiares (POF)](https://agenciadenoticias.ibge.gov.br/agencia-noticias/2012-agencia-de-noticias/noticias/48781-despesas-com-alimentacao-e-saude-ganham-espaco-no-orcamento-das-familias) | 2024–2025 | 25/12/2026 |
| [IBGE, IPCA (via Agência Brasil)](https://agenciabrasil.ebc.com.br/economia/noticia/2026-12/inflacao-oficial-fica-em-036-em-novembro-puxada-por-alimentos) | nov/2026 | 25/12/2026 |
| [iFood, número da empresa (via Mobile Time)](https://www.mobiletime.com.br/noticias/05/12/2025/ifood-180-mi-de-pedidos/) | nov/2025 | 25/12/2026 |
| [Cetic.br/NIC.br, TIC Empresas 2025](https://nic.br/media/docs/publicacoes/2/pt-br/20260831091252/TIC_EMPRESAS_2025_PT_RE.pdf) | 2025 | 25/12/2026 |
| [Vindi + Opinion Box, Pesquisa de Assinaturas 2026 (n=1.040)](https://blog.vindi.com.br/pesquisa-de-assinaturas/) | jun–jul/2026 | 25/12/2026 |

## Como regenerar

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
