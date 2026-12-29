# Três exemplos

As empresas são fictícias. Os números de mercado são reais, com fonte, período, link e trecho. Quando falta um dado, a apresentação mostra "?".

| A decisão | A resposta | A apresentação |
| --- | --- | --- |
| [Abrir farmácias em cidades médias?](01-farmacias-expansao/README.md) | Vale aprovar um piloto em poucas cidades médias. | [PDF](01-farmacias-expansao/apresentacao.pdf) |
| [Onde investir para o cliente ficar?](02-fintech-churn/README.md) | Vale investir 90 dias em salário, crédito negado e atendimento. | [PDF](02-fintech-churn/apresentacao.pdf) |
| [Vender direto ao consumidor?](03-alimentos-d2c/README.md) | Vale testar a venda direta com limite de gasto, para aprender. | [PDF](03-alimentos-d2c/apresentacao.pdf) |

Nenhuma das três recomenda um "sim" sem condições. Os dados públicos descrevem o mercado, e as informações decisivas costumam estar dentro da empresa. A apresentação indica o que falta medir.

## Gerar os arquivos do PowerPoint

O repositório contém o PDF e o arquivo que gera a apresentação. Para obter o PowerPoint e a planilha de fontes, instale o [Python](https://www.python.org) e execute na pasta principal:

```bash
pip install python-pptx openpyxl
python skills/contrate-um-consultor/scripts/check.py exemplos/02-fintech-churn/storyline.json
python skills/contrate-um-consultor/scripts/render.py exemplos/02-fintech-churn/storyline.json
```

[Voltar à página principal](../README.md)
