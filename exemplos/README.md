# Três exemplos

As empresas são inventadas. Os números de mercado são reais, com fonte, período, link e trecho. Onde faltou dado, a apresentação mostra "?".

| A decisão | A resposta | A apresentação |
| --- | --- | --- |
| [Abrir farmácias em cidades médias?](01-farmacias-expansao/README.md) | Vale aprovar um piloto em poucas cidades médias. | [PDF](01-farmacias-expansao/apresentacao.pdf) |
| [Onde investir para o cliente ficar?](02-fintech-churn/README.md) | Vale investir 90 dias em três pontos: portabilidade do salário, resposta a quem teve crédito negado e atendimento. | [PDF](02-fintech-churn/apresentacao.pdf) |
| [Vender direto ao consumidor?](03-alimentos-d2c/README.md) | Vale testar a venda direta com limite de gasto, para aprender. | [PDF](03-alimentos-d2c/apresentacao.pdf) |

Repare que nenhuma das três diz um "sim" direto. Os dados públicos mostram o mercado. O que decide costuma estar dentro da empresa, e a apresentação diz o que falta medir.

## Gerar os arquivos do PowerPoint

O repositório guarda o PDF e o arquivo que gera a apresentação. Para ter o PowerPoint e a planilha de fontes, com [Python](https://www.python.org) instalado, rode na pasta principal:

```bash
pip install python-pptx openpyxl
python skills/contrate-um-consultor/scripts/check.py exemplos/02-fintech-churn/storyline.json
python skills/contrate-um-consultor/scripts/render.py exemplos/02-fintech-churn/storyline.json
```

[Voltar à página principal](../README.md)
