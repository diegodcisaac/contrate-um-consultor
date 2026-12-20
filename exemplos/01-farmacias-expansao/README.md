# Caso 1 — Rede regional de farmácias: expandir para o interior?

**Empresa fictícia:** Rede FarmaVida. **Público:** diretoria. **Decisão:** aprovar ou vetar a expansão para cidades médias do interior. **Tema:** `azul_noturno`. **Resultado:** deck de 16 slides (capa, sumário, 4 divisores, 8 de conteúdo, próximos passos, apêndice de fontes) + caderno de fontes com 8 abas de slide e fórmulas vivas.

> Todos os números são **ilustrativos** — estão marcados assim nos slides e no caderno de fontes. As referências mostram onde cada dado seria buscado de verdade numa análise real.

## Prompt que reproduz o caso

```text
/contrate-um-consultor Monte um deck para a diretoria de uma rede regional
de farmácias decidir se expande para cidades médias do interior a partir
de 2027. Use dados públicos brasileiros (IBGE, Sebrae, CAGED, ABRAFARMA)
e trate o piloto antes da escala. Números internos da loja-modelo eu
forneço; onde faltar dado, deixe "?".
```

## Pensamento governante

> Devemos expandir para cidades médias do interior a partir de 2027, começando por 12 praças onde a concorrência regional é fraca e a loja nova paga o investimento em menos de três anos

## Títulos de ação (leia só eles: a história fecha)

1. O interior cresce quase o dobro da capital e já responde pela maior parte do ganho do setor
2. Renda, envelhecimento e crédito explicam o ritmo do interior — nenhum dos três depende de um ciclo curto
3. Nas cidades médias, sete em cada dez farmácias ainda são independentes ou de redes locais pequenas
4. Doze praças combinam população, renda e concorrência fraca — são o mapa do piloto e da primeira onda
5. A loja-modelo do interior paga o investimento em 34 meses, mesmo faturando menos que a loja da capital
6. A loja nova atinge o ponto de equilíbrio no mês 14 e a maturidade de vendas no terceiro ano
7. O gargalo da expansão é contratar farmacêutico e gerente locais — demanda não é o problema
8. A expansão avança por gatilhos: se o piloto não bater as metas, a primeira onda não sai do papel

## Fontes referenciadas

ABRAFARMA (setor), IBGE PMC (varejo), IBGE PNAD Contínua (renda/emprego), IBGE Censo 2022 (população municipal), Sebrae/DataSebrae (perfil das empresas por município), ANVISA (cadastro de farmácias), CAGED (emprego formal por ocupação) e dados internos da rede (loja-modelo).

## Números calculados (fórmulas vivas no caderno)

- Diferença de crescimento interior × capital: 11,4% − 6,3% = **5,1 p.p.**
- Independentes + redes locais: 46% + 24% = **70%** das lojas
- Payback: R$ 1,9 mi ÷ R$ 56 mil/mês = **33,9 meses** (estimativa, premissas registradas)

## Como regenerar

Os binários (`.pptx`, `.xlsx`) ficam fora do repositório; gere a partir da storyline:

```bash
pip install python-pptx openpyxl
python ../../skills/contrate-um-consultor/scripts/check.py storyline.json
python ../../skills/contrate-um-consultor/scripts/render.py storyline.json
```
