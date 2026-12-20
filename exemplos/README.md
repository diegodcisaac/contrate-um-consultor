# Exemplos

Três casos brasileiros rodados de verdade pela skill, de ponta a ponta: storyline, pesquisa em fontes públicas reais, QA pelo `check.py`, deck e caderno de fontes gerados pelo `render.py`. As empresas são genéricas — uma rede regional, uma fintech, uma indústria — mas **os números de mercado são reais**, pesquisados em 19/12/2026, cada um com fonte, período, URL e trecho literal no caderno de fontes. O que é dado interno da empresa, ou não existe em fonte pública confiável, aparece como "?" dizendo o que falta. Nada de número plausível inventado.

| Caso | Decisão | Público | Tema | O que ele demonstra |
|---|---|---|---|---|
| [01 — Farmácias: expansão para o interior](01-farmacias-expansao/README.md) | Aprovar piloto em cidades médias, com gatilhos | Diretoria | `azul_noturno` | Mercado de R$ 247,75 bilhões (IQVIA), cidades médias com 67,5% do crescimento populacional (IBGE), payback marcado como "?" por ser dado interno |
| [02 — Fintech: onde investir para reter](02-fintech-churn/README.md) | Aprovar plano de retenção de 90 dias | Diretoria | `grafite` | 596 milhões de contas ativas (FEBRABAN), motivos de saída empatados, portabilidade salarial que vaza (Zetta), valor do cliente maduro (releases) |
| [03 — Alimentos: canal direto sem guerra com o varejo](03-alimentos-d2c/README.md) | Aprovar piloto D2C com teto de investimento | Conselho | `verde_mata` | Indústria de R$ 1,388 trilhão (ABIA), alimentos online em 1,4% do valor crescendo rápido (NielsenIQ), tamanho do D2C como "?" honesto |

Cada pasta tem `storyline.json` (a spec completa, com todas as fontes) e um README com o prompt que reproduz o caso, o pensamento governante, os títulos de ação, a tabela de fontes reais e o que ficou como "?". Os binários gerados (`.pptx` e `-fontes.xlsx`) não vão para o repositório — regenere com:

```bash
pip install python-pptx openpyxl
python ../skills/contrate-um-consultor/scripts/check.py 01-farmacias-expansao/storyline.json
python ../skills/contrate-um-consultor/scripts/render.py 01-farmacias-expansao/storyline.json
```

Para criar o seu caso, comece pelo modo `fantasma` se ainda não tem dados — a história primeiro, os números depois — ou pelo `criar` com o material que você já tem.
