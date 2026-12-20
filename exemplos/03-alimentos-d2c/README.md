# Caso 3 — Indústria de alimentos: entrar no D2C?

**Empresa fictícia:** Alimentos Serra Alta. **Público:** conselho. **Decisão:** aprovar piloto de canal direto ao consumidor com teto de investimento. **Tema:** `verde_mata`. **Resultado:** deck de 15 slides (capa, sumário, 4 divisores, 7 de conteúdo, próximos passos, apêndice de fontes) + caderno de fontes com fórmulas vivas.

> Todos os números são **ilustrativos** — marcados assim nos slides e no caderno de fontes. O benchmark de assinatura é tratado no deck como hipótese a validar no piloto, não como fato.

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck para o conselho de uma indústria de
alimentos decidir se entra no canal digital direto ao consumidor.
Considere margem no varejo, conta do pedido D2C por faixa de cesta,
assinatura e o conflito com os grandes clientes de varejo. Proponha
piloto controlado com gatilhos.
```

## Pensamento governante

> Devemos entrar no digital direto ao consumidor como piloto controlado, não como canal principal: o D2C entrega margem e dado do consumidor, mas só fecha a conta em cestas acima de R$ 180 e sem canibalizar o varejo que paga a fábrica hoje

## Títulos de ação

1. Alimentos pela internet crescem dois dígitos ao ano e já movem uma fatia relevante do consumo urbano
2. Nossa margem bruta no varejo caiu 4,6 pontos percentuais em três anos, sem contrapartida em volume
3. A margem do pedido D2C só fica positiva acima de R$ 180 de cesta — abaixo, frete e mídia comem tudo
4. Assinante vale 3,1 vezes o comprador avulso no primeiro ano — a assinatura é o produto, não um recurso
5. O maior risco do D2C não é logístico, é o conflito com o varejo que hoje paga a fábrica
6. O piloto de seis meses custa no máximo R$ 2,4 milhões e responde às duas hipóteses que importam
7. Três gatilhos decidem o futuro do canal no fim do piloto — sem eles, o D2C vira custo fixo disfarçado

## Fontes referenciadas

Ebit/Nielsen Webshoppers (e-commerce de alimentos), IBGE PMC (varejo físico como comparação), tabelas de frete (Correios/transportadoras), benchmark de marcas brasileiras de alimentos com D2C e dados internos comerciais e financeiros.

## Números calculados (fórmulas vivas no caderno)

- Queda da margem no varejo: 31,2% − 26,6% = **4,6 p.p.**
- Receita anual do assinante: 7,2 compras × R$ 168 = **R$ 1.209,60** (estimativa de benchmark)
- Receita anual do avulso: 2,6 compras × R$ 150 = **R$ 390,00** (estimativa de benchmark)
- Razão assinante × avulso: **3,1 vezes**

## Como regenerar

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
