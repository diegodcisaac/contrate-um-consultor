# Exemplos

Três casos brasileiros de ponta a ponta: história, pesquisa em fontes públicas, checagem pelo `check.py` e arquivos gerados pelo `render.py`. As empresas são genéricas. Os números de mercado são públicos, pesquisados em 19/12/2026 e reconferidos na página de origem em 25/12/2026. O que é dado interno, ou não tem fonte pública, aparece como "?" com a descrição do que falta.

| Caso | Decisão | Público | Tema | Números com fonte | Calculados | "?" |
|---|---|---|---|---|---|---|
| [Farmácias: expandir para o interior?](01-farmacias-expansao/README.md) | Aprovar um piloto de expansão para cidades médias do interior, com gatilhos | Diretoria | `azul_noturno` | 55 | 11 | 4 |
| [Fintech: onde investir para reter?](02-fintech-churn/README.md) | Aprovar um plano de retenção de 90 dias | Diretoria | `grafite` | 52 | 6 | 4 |
| [Alimentos: canal direto sem brigar com o varejo?](03-alimentos-d2c/README.md) | Aprovar um piloto de canal direto com teto de investimento | Conselho | `verde_mata` | 42 | 7 | 5 |

Cada pasta tem o `storyline.json`, com a história e todas as fontes, e um README com todos os slides, os títulos, os limites dos dados e o prompt que reproduz o caso.

Os arquivos prontos (`.pptx` e `-fontes.xlsx`) estão em [Releases](https://github.com/diegodcisaac/contrate-um-consultor/releases/latest). Para gerar na sua máquina:

```bash
pip install python-pptx openpyxl
python ../skills/contrate-um-consultor/scripts/check.py 01-farmacias-expansao/storyline.json
python ../skills/contrate-um-consultor/scripts/render.py 01-farmacias-expansao/storyline.json
```

Para criar o seu caso sem dados, comece pelo modo `fantasma`: a história primeiro, os números depois. Com material pronto, use o modo `criar`.
