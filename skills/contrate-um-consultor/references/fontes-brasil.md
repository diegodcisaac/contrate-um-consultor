# Fontes brasileiras: qual fonte responde qual pergunta

A regra geral: fonte primária primeiro (órgão de estatística, regulador,
balanço da própria empresa), pesquisa setorial respeitável depois, notícia
só como pista para achar o original. Blog, página de fornecedor vendendo
o próprio mercado e agregador de estatísticas não sustentam número em
slide.

## Mapa rápido

| Pergunta | Fonte primária | Observações |
|---|---|---|
| População, renda, domicílios, perfil do consumidor | IBGE — Censo, PNAD Contínua, POF | Censo para recorte municipal; PNAD para série trimestral; POF para gasto por categoria |
| Varejo e serviços: vendas, ritmo do setor | IBGE — PMC (comércio), PMS (serviços) | PMC ampliada inclui material de construção e veículos; confira o recorte |
| Inflação, juros, câmbio, crédito, expectativas | Banco Central — IPCA (IBGE), Selic, Focus, SGS | Focus é expectativa de mercado, não fato: rotule como expectativa |
| Emprego formal, admissões e desligamentos | CAGED (Ministério do Trabalho), RAIS | CAGED é fluxo mensal; RAIS é estoque anual, sai com defasagem |
| Pequenas empresas: abertura, mortalidade, perfil | Sebrae / DataSebrae, Receita Federal (CNPJ) | DataSebrae cruza CNPJ com RAIS; bom para dimensionar mercado local |
| Conjuntura, confiança, sondagens | FGV IBRE — sondagens, ICC, IGP-M | Confiança é sentimento: não confunda com venda realizada |
| Estudos econômicos e sociais, séries longas | IPEA / IPEADATA | Ótimo para série histórica e recorte regional |
| Empresa listada: receita, margem, guidance | B3 e CVM — demonstrações, release de resultados, fato relevante | Release é a empresa falando de si: primária para ela, interessada para o mercado |
| Setor regulado | ANATEL (telecom), ANEEL (energia), ANS (saúde suplementar), ANVISA (farma/alimentos), BACEN (financeiro), ANAC, ANTT | Cada regulador publica anuário e base aberta; prefira a base ao release |
| Varejo alimentar e farma | ABRAS, ABRAFARMA, IQVIA (assinatura) | Associação defende o setor: confira definição e cobertura antes de citar |
| Franchising | ABF | Número de unidades e faturamento do sistema; franquia ≠ loja própria |
| E-commerce e comportamento digital | Ebit/Nielsen, Opinion Box, Comscore | Metodologia muda entre edições: compare com cuidado |
| Agro | CONAB, IBGE (PAM/LSPA), CEPEA/ESALQ | Safra é estimativa até fechar: rotule como estimativa |
| Imóvel e construção | CBIC, FipeZAP, Secovi (regional) | FipeZAP é preço anunciado, não preço fechado |
| Saúde | ANS, DATASUS, IBGE (PNS) | Cobertura de plano ≠ acesso real; defina a métrica |

## Como citar

Cada fonte registrada em `fontes` carrega: **nome** (órgão + publicação),
**período** do dado (não da publicação), **URL**, **trecho** literal de
onde o valor saiu e **data de acesso** em dd/mm/aaaa. No rodapé do slide
vai a forma curta: "Fonte: IBGE, PNAD Contínua (1T26)." A forma completa
mora no caderno de fontes.

Exemplo de registro:

```json
{
  "id": "ibge-pnad-1t26",
  "nome": "IBGE, PNAD Contínua",
  "periodo": "1T26",
  "url": "https://www.ibge.gov.br/estatisticas/sociais/trabalho/9171-pesquisa-nacional-por-amostra-de-domicilios-continua-mensal.html",
  "trecho": "A taxa de desocupação foi de 6,2% no trimestre encerrado em março de 2026",
  "acesso": "19/12/2026"
}
```

## Armadilhas brasileiras frequentes

- **Nominal × real:** receita crescendo 8% com IPCA de 5% é crescimento
  real de ~3%. Diga qual dos dois o slide mostra.
- **Ano-calendário × acumulado 12 meses × trimestre:** PMC e PNAD publicam
  os três; misturar na mesma série inventa tendência.
- **Recorte geográfico:** Brasil, UF, região metropolitana e município são
  números diferentes com o mesmo nome. O rótulo do slide diz qual é.
- **Definição do setor:** "varejo" da PMC, "comércio" do CAGED e
  "faturamento do setor" de associação setorial não são a mesma coisa.
- **Dado defasado com cara de atual:** RAIS e POF saem com atraso; Censo é
  decenal. Fonte antiga pode ser a melhor disponível — desde que o slide
  diga o período e por que ela ainda vale.
- **Expectativa × realizado:** Focus, guidance de empresa e projeção de
  associação são promessa, não fato. Rotule e, se o número sustenta a
  decisão, mostre o realizado mais recente ao lado.
- **Amostra de pesquisa de mercado:** n pequeno, recorte online e pergunta
  indutora inflam intenção de compra. Registre n e método no trecho.
