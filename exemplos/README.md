# Exemplos

Três casos fictícios brasileiros, cada um rodado de ponta a ponta: storyline aprovada no papel, QA pelo `check.py`, deck e caderno de fontes gerados pelo `render.py`. Os números são ilustrativos e estão marcados como tal; as referências de fonte mostram onde cada dado seria buscado de verdade.

| Caso | Decisão | Público | Tema | O que ele demonstra |
|---|---|---|---|---|
| [01 — Farmácias: expansão para o interior](01-farmacias-expansao/README.md) | Investir em 12 praças novas | Diretoria | `azul_noturno` | Fontes públicas brasileiras (IBGE, Sebrae, CAGED), payback calculado, piloto com gatilhos |
| [02 — Fintech B2B: churn dobrando](02-fintech-churn/README.md) | Aprovar plano de retenção de 90 dias | Diretoria | `grafite` | Diagnóstico com hipótese descartada, custo de reposição como fórmula viva |
| [03 — Alimentos: entrar no D2C](03-alimentos-d2c/README.md) | Aprovar piloto com teto de investimento | Conselho | `verde_mata` | Benchmark tratado como hipótese, conflito de canal, decisão por gatilhos |

Cada pasta tem `storyline.json` (a spec completa) e um README com o prompt que reproduz o caso, o pensamento governante, os títulos de ação e as contas. Os binários gerados (`.pptx` e `-fontes.xlsx`) não vão para o repositório — regenere com:

```bash
pip install python-pptx openpyxl
python ../skills/contrate-um-consultor/scripts/check.py 01-farmacias-expansao/storyline.json
python ../skills/contrate-um-consultor/scripts/render.py 01-farmacias-expansao/storyline.json
```

Para criar o seu caso, comece pelo modo `fantasma` se ainda não tem dados — a história primeiro, os números depois — ou pelo `criar` com o material que você já tem.
