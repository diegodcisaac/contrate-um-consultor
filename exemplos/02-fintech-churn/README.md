# Caso 2 — Fintech B2B: por que o churn dobrou?

**Empresa fictícia:** PagaFácil B2B. **Público:** diretoria. **Decisão:** aprovar o plano de retenção de 90 dias. **Tema:** `grafite`. **Resultado:** deck de 15 slides (capa, sumário, 4 divisores, 7 de conteúdo, próximos passos, apêndice de fontes) + caderno de fontes com fórmulas vivas.

> Todos os números são **ilustrativos** — marcados assim nos slides e no caderno de fontes.

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck de diagnóstico para a diretoria:
nosso churn mensal dobrou em doze meses. A partir dos dados internos de
produto e CRM, explique a causa, descarte as hipóteses fracas e proponha
um plano de 90 dias com gatilhos de decisão.
```

## Pensamento governante

> O churn dobrou porque trocamos o cliente que atendemos sem trocar o produto: a entrada de microempresas, que cancelam mais de quatro vezes mais, explica a maior parte da alta — e é reversível em 90 dias sem fechar a torneira de aquisição

## Títulos de ação

1. O churn mensal dobrou em doze meses, com aceleração clara a partir do segundo trimestre
2. Repor quem cancela custa R$ 11,4 milhões ao ano — quase tudo que a aquisição nova traz de receita
3. Microempresa cancela mais de quatro vezes mais que a empresa média — e virou a maioria da base nova
4. Quem não emite a primeira cobrança em sete dias cancela na metade do tempo de quem emite
5. Preço, suporte e concorrência pioram o quadro, mas nenhum dos três explica a dobra
6. O plano de 90 dias separa a oferta por porte e ataca a ativação antes de gastar mais em aquisição
7. No fim do trimestre, três números decidem se voltamos a acelerar a aquisição de microempresas

## Fontes referenciadas

Dados internos de produto e CRM (base, cancelamentos por porte, ativação) e Sebrae/DataSebrae para o recorte de porte por funcionários.

## Números calculados (fórmulas vivas no caderno)

- Múltiplo do churn: 4,3% ÷ 2,1% = **2,05 vezes**
- Cancelamentos ao ano: 10.000 clientes × 4,3% × 12 = **5.160** (estimativa, premissas registradas)
- Custo de reposição: 5.160 × R$ 2.210 = **R$ 11,4 milhões/ano** (estimativa)
- Razão de churn micro × média: 6,8% ÷ 1,6% = **4,25 vezes**

## Como regenerar

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
