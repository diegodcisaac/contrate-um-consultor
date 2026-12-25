# Caso 2: onde a fintech deve investir para o cliente ficar?

![Todos os slides do caso](../../assets/slides/02-fintech-churn-completo.png)

**Empresa:** fintech de conta digital, genérica. **Público:** diretoria. **Decisão:** aprovar um plano de retenção de 90 dias. **Tema:** `grafite`. **Resultado:** 15 slides e uma planilha com 52 números com fonte, 6 calculados por fórmula viva e 4 marcados como "?".

Com 87% dos entrevistados em mais de uma instituição (Stefanini/Ecglobal), o deck aposta em ser a conta principal. A aposta está declarada: benefício, tarifa e atendimento empatam como motivo de saída, e a conta entre reter e repor depende de quatro números internos da empresa.

Os números de mercado foram pesquisados em 19/12/2026 e reconferidos na página de origem em 25/12/2026.

## Pensamento governante

> Antes de gastar mais em aquisição, devemos virar a conta principal de quem já é cliente

## Títulos dos slides

Leia só eles: a história fecha.

1. Abrir conta no digital virou o comum: em 2025, ele passou a agência
2. 87% têm conta em mais de uma instituição: a disputa é por ser a principal
3. Oito em cada dez já deixaram alguma instituição: sair é comum
4. Três motivos empatam na saída: não existe uma causa única para consertar
5. Falta de crédito é o motivo de 11% das saídas; depois de uma negativa, 79% dizem romper ou esfriar
6. Quatro razões quase empatam na conta principal, e o salário é a que se ataca por processo
7. Mais da metade dos pedidos foi recusada em 2025; em 2022, 87% das recusas eram cadastro
8. O índice da pior do ranking é 8,6 vezes o da melhor, e ainda não sabemos onde estamos
9. Cliente ativo vale a briga: no Nu, a receita mensal é 16 vezes o custo de servir
10. Três frentes em 90 dias, cada uma com a medida que diz se funcionou

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck para a diretoria de uma fintech de
conta digital: o cancelamento está subindo, onde investir para reter?
Use dados públicos brasileiros reais (Banco Central, FEBRABAN, releases)
com fonte para cada número; onde faltar dado, deixe "?".
```

Depois da primeira versão, textos e gráficos foram revisados contra as fontes e o desenho foi refeito.

## Números calculados

- Receita por cliente ativo dividida pelo custo de servir (Nu, operação global, 3T26): US$ 17,7 ÷ US$ 1,1 = **cerca de 16 vezes**
- Parcela que já deixou uma instituição: 1.112 ÷ 1.320 pessoas = **84,2%**
- Maior índice de reclamações do ranking sobre o menor: 55,52 ÷ 6,43 = **8,6 vezes**

## O que ficou como "?"

- Nossa portabilidade concluída, por etapa: sem ela, o ganho da primeira frente não tem tamanho.
- Nosso índice de reclamações procedentes, no formato do Banco Central: é a linha de base da frente de atendimento.
- Nossa taxa interna de cancelamento mensal: sem série pública brasileira comparável.
- Nosso custo de aquisição por cliente: dado interno.

## Limites dos dados

- A amostra da binds.co tem 60,1% de pessoas com ensino superior e 59,2% com 45 anos ou mais. Ela indica direção e não representa a população.
- Cada pergunta da binds.co teve a sua base: 1.436 respostas sobre número de instituições, 1.320 sobre já ter deixado alguma e 1.092 sobre o motivo.
- As 87% de recusas por cadastro são de 2022. Para 2025, o estudo da Zetta não abre a causa.
- As instituições do ranking do Banco Central aparecem sem o nome. A lista completa é pública e está na fonte.
- A pesquisa Stefanini/Ecglobal foi lida na imprensa, sem relatório público com datas de campo e margem de erro.
- A Zetta é uma entidade do setor e tem interesse no tema da portabilidade.
- O release da Nu não detalha o que entra no custo de servir. A diferença para a receita não é margem.

## Fontes

| Fonte | Período do dado | Acesso |
|---|---|---|
| [FEBRABAN/Deloitte, Pesquisa de Tecnologia Bancária 2026](https://cmsarquivos.febraban.org.br/Arquivos/documentos/PDF/Pesquisa%20Febraban%202026.pdf) | 2025 | 25/12/2026 |
| [Banco Central do Brasil, balanço dos 6 anos do Pix (via Agência Gov)](https://agenciagov.ebc.com.br/noticias/202611/pix-celebra-6-anos-como-motor-de-inclusao-e-eficiencia-financeira-em-todo-o-brasil) | out/2026 | 25/12/2026 |
| [Grupo Stefanini/Ecglobal, pesquisa Principalidade Bancária (via Money Report)](https://www.moneyreport.com.br/dinheiro-2/em-busca-de-credito-consumidor-diversifica-contas-e-acirra-disputa-entre-bancos-e-fintechs/) | 2026 | 25/12/2026 |
| [binds.co, O Novo Comportamento Financeiro do Brasileiro 2026 (n=1.609)](https://binds.co/conteudos/o-novo-comportamento-financeiro/) | jul–ago/2026 | 25/12/2026 |
| [Banco Central, Estatísticas Monetárias e de Crédito (via ZMoney)](https://zmoney.com.br/blog/inadimplencia-familias-recorde-rotativo-outubro-2026/) | out/2026 | 25/12/2026 |
| [Mobile Time/Opinion Box, Super Panorama (via Let's Money; n=4.037)](https://www.letsmoney.com.br/fintech/nubank-lidera-conta-principal-pesquisa/) | set/2026 | 25/12/2026 |
| [Zetta, estudo de portabilidade salarial (via Finsiders Brasil)](https://finsidersbrasil.com.br/economia-open/open-finance-entra-no-radar-para-reduzir-recusas-na-portabilidade-salarial/) | 2022 a 2025 | 25/12/2026 |
| [Banco Central, Ranking de Reclamações (via Finsiders Brasil)](https://finsidersbrasil.com.br/estudos-e-relatorios/picpay-c6-e-bradesco-lideram-queixas-contra-bancos-no-4o-tri-diz-bc/) | 4T25 | 25/12/2026 |
| [Nu Holdings, release oficial de resultados](https://filemanager-cdn.mziq.com/published/59a081d2-0d63-4bb5-b786-4c07ae26bc74/a9e74bbf-2187-4c98-a99b-e4819109576e) | 3T26 | 25/12/2026 |
| [Inter&Co, Release de Resultados 4T25](https://api.mziq.com/mzfilemanager/v2/d/b4dc0b14-a83a-40a9-9545-d9e4f18ed7af/346264e3-6f9e-2860-2cc3-e073a15767bd?origin=2) | 4T25 | 25/12/2026 |

## Como regenerar

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
