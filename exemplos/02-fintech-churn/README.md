# Caso 2 — Fintech: onde investir para o cliente ficar?

**Empresa:** fintech de conta digital (empresa genérica — o que é real aqui é o mercado). **Público:** diretoria. **Decisão:** aprovar plano de retenção de 90 dias focado em principalidade. **Tema:** `grafite`. **Resultado:** deck de 16 slides (capa, sumário, 4 divisores, 8 de conteúdo, próximos passos, apêndice de fontes) + caderno de fontes com aba por slide e fórmulas vivas.

> **Os números de mercado são reais**, pesquisados em fontes públicas brasileiras em 19/12/2026, cada um com fonte, período, URL e trecho no caderno de fontes. O que continua genérico é a empresa — por isso os dados internos dela aparecem como "?", dizendo exatamente o que falta, em vez de valor inventado. São 24 números com fonte, 1 calculado(s) por fórmula viva e 2 faltante(s) marcado(s).

O diagnóstico muda a pergunta: com 596 milhões de contas ativas (FEBRABAN) e 87% dos clientes com mais de uma conta, o problema é principalidade, não aquisição. Motivos de saída empatam perto de 20% (benefício, tarifa, atendimento); negativa de crédito rompe a relação para 79%; salário ancora a conta principal, mas mais da metade dos pedidos de portabilidade é recusada (Zetta).

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck para a diretoria de uma fintech de
conta digital: o cancelamento está subindo, onde investir para reter?
Use dados públicos brasileiros reais (Banco Central, FEBRABAN, releases)
com fonte para cada número; onde faltar dado, deixe "?".
```

## Pensamento governante

> O problema não é abrir conta, é virar a conta principal: investir em portabilidade de salário que funciona, recuperação após negativa de crédito e atendimento — não em mais aquisição

## Títulos de ação (leia só eles: a história fecha)

1. O Brasil tem 596 milhões de contas ativas: abrir conta deixou de ser o problema
2. 87% dos clientes têm mais de uma conta e 28% pretendem trocar a principal em seis meses
3. Benefício, tarifa e atendimento empatam como motivo de saída — nenhum é preço sozinho
4. Negativa de crédito rompe ou enfraquece a relação para 79% dos clientes
5. Salário é o motivo número um da conta principal — confiança e facilidade vêm logo atrás
6. Mais da metade dos pedidos de portabilidade salarial é recusada — a âncora vaza na operação
7. Reclamação procedente separa quem retém de quem expulsa: de 12,04 a 55,52 por milhão de clientes
8. Cliente ativo gera US$ 17,7 por mês e custa US$ 1,1 para servir — perder o maduro é o prejuízo

## Fontes reais utilizadas

| Fonte | Período do dado | URL | Acesso |
|---|---|---|---|
| FEBRABAN/Deloitte, Pesquisa de Tecnologia Bancária 2026 | 2025 | https://portal.febraban.org.br/noticia/4469/pt-br | 19/12/2026 |
| Banco Central do Brasil, balanço dos 6 anos do Pix (via Agência Gov) | out/2026 | https://gazetadeparnaiba.com.br/2026/11/16/pix-completa-6-anos-como-motor-de-inclusao-e-supera-1-bilhao-de-chaves-cadastradas/ | 19/12/2026 |
| Grupo Stefanini/Ecglobal, pesquisa Principalidade Bancária (via Money Report) | 2026 | https://www.moneyreport.com.br/dinheiro-2/em-busca-de-credito-consumidor-diversifica-contas-e-acirra-disputa-entre-bancos-e-fintechs/ | 19/12/2026 |
| binds.co, O Novo Comportamento Financeiro do Brasileiro 2026 (n=1.609) | jul–ago/2026 | https://binds.co/conteudos/o-novo-comportamento-financeiro/ | 19/12/2026 |
| Banco Central, Estatísticas Monetárias e de Crédito (via ZMoney) | out/2026 | https://zmoney.com.br/blog/inadimplencia-familias-recorde-rotativo-outubro-2026/ | 19/12/2026 |
| Mobile Time/Opinion Box, Super Panorama (via Let's Money; n=4.037) | set/2026 | https://www.letsmoney.com.br/fintech/nubank-lidera-conta-principal-pesquisa/ | 19/12/2026 |
| Zetta, estudo de portabilidade salarial (via Finsiders Brasil) | 2025 | https://finsidersbrasil.com.br/economia-open/open-finance-entra-no-radar-para-reduzir-recusas-na-portabilidade-salarial/ | 19/12/2026 |
| Banco Central, Ranking de Reclamações (via Finsiders Brasil) | 4T25 | https://finsidersbrasil.com.br/estudos-e-relatorios/picpay-c6-e-bradesco-lideram-queixas-contra-bancos-no-4o-tri-diz-bc/ | 19/12/2026 |
| Nu Holdings, release oficial de resultados | 3T26 | https://filemanager-cdn.mziq.com/published/59a081d2-0d63-4bb5-b786-4c07ae26bc74/a9e74bbf-2187-4c98-a99b-e4819109576e | 19/12/2026 |
| Inter&Co, Release de Resultados 4T25 | 4T25 | https://api.mziq.com/mzfilemanager/v2/d/b4dc0b14-a83a-40a9-9545-d9e4f18ed7af/346264e3-6f9e-2860-2cc3-e073a15767bd?origin=2 | 19/12/2026 |

## Números calculados (fórmulas vivas no caderno)

- Receita por cliente ativo ÷ custo de servir (Nubank, 3T26): US$ 17,7 ÷ US$ 1,1 = **cerca de 16 vezes** (fórmula viva no caderno)

## O que ficou como "?" — e por quê

- **Nossa taxa interna de sucesso de portabilidade salarial, por etapa** — dado interno; sem ele não dimensionamos o ganho.
- **Nossa taxa de cancelamento mensal e custo de aquisição** — não há série pública brasileira comparável de churn formal de conta digital; medimos dentro de casa.

## Como regenerar

Os binários (`.pptx`, `.xlsx`) ficam fora do repositório; gere a partir da storyline:

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
