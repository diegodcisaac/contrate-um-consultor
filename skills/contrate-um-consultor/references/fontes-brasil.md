# Fontes brasileiras: onde procurar cada resposta

Procure primeiro quem produziu o dado: órgão de estatística, regulador, balanço da empresa, instituto que fez a pesquisa. Notícia serve para chegar até ele. Se o original não abrir, use a notícia e registre quem publicou em `via`.

Os sites mudam. Confirme a edição mais recente antes de citar.

## Mapa rápido

| Pergunta | Fonte primária | Observações |
|---|---|---|
| População, renda, domicílios, perfil do consumidor | IBGE: Censo, PNAD Contínua, POF | Censo para recorte municipal; PNAD para série trimestral; POF para gasto por categoria |
| Varejo e serviços: vendas, ritmo do setor | IBGE: PMC (comércio), PMS (serviços) | PMC ampliada inclui material de construção e veículos; confira o recorte |
| Inflação, juros, câmbio, crédito, expectativas | Banco Central (Selic, Focus, SGS) e IBGE (IPCA) | Focus é expectativa de mercado, não fato: rotule como expectativa |
| Emprego formal, admissões e desligamentos | CAGED (Ministério do Trabalho), RAIS | CAGED é fluxo mensal; RAIS é estoque anual, sai com defasagem |
| Pequenas empresas: abertura, mortalidade, perfil | Sebrae / DataSebrae, Receita Federal (CNPJ) | DataSebrae cruza CNPJ com RAIS; bom para dimensionar mercado local |
| Conjuntura, confiança, sondagens | FGV IBRE: sondagens, ICC, IGP-M | Confiança é sentimento: não confunda com venda realizada |
| Estudos econômicos e sociais, séries longas | IPEA / IPEADATA | Bom para série histórica e recorte regional |
| Empresa listada: receita, margem, projeções | B3 e CVM: demonstrações, release de resultados, fato relevante | Release é a empresa falando de si: primária para ela, interessada para o mercado |
| Setor regulado | ANATEL (telecom), ANEEL (energia), ANS (saúde suplementar), ANVISA (farma/alimentos), Banco Central (financeiro), ANAC, ANTT | Cada regulador publica anuário e base aberta; prefira a base ao release |
| Varejo alimentar e farma | ABRAS, ABRAFARMA, IQVIA (assinatura) | Associação defende o setor: confira definição e cobertura antes de citar |
| Franchising | ABF | Número de unidades e faturamento do sistema; franquia ≠ loja própria |
| Comércio online e comportamento digital | NielsenIQ Ebit, CETIC.br (TIC Domicílios), Opinion Box, Comscore | Metodologia muda entre edições: compare com cuidado |
| Agro | CONAB, IBGE (PAM/LSPA), CEPEA/ESALQ | Safra é estimativa até fechar: rotule como estimativa |
| Imóvel e construção | CBIC, FipeZAP, Secovi (regional) | FipeZAP é preço anunciado, não preço fechado |
| Saúde | ANS, DATASUS, IBGE (PNS) | Cobertura de plano ≠ acesso real; defina a métrica |

## Como registrar

Cada fonte em `fontes` leva **nome** (quem produziu e a publicação), **período** do dado, e não da publicação, **link**, **trecho** copiado da página e **data de acesso** em dd/mm/aaaa. Se você leu em outro lugar, `via` diz onde.

O rodapé mostra a forma curta: "Fonte: IQVIA, via Panorama Farmacêutico (até abr/2026)." A completa fica na planilha.

Exemplo, tirado do caso das farmácias:

```json
{
  "id": "iqvia-panorama",
  "nome": "IQVIA",
  "via": "Panorama Farmacêutico",
  "periodo": "até abr/2026",
  "url": "https://panoramafarmaceutico.com.br/mapa-revela-perfil-das-farmacias-por-estado/",
  "trecho": "48.631 PDVs são independentes, equivalentes a 51,6% da base",
  "acesso": "25/12/2026"
}
```

## Cuidados frequentes

- **Valor ou volume.** Receita que cresce 8% com preços 5% maiores cresceu cerca de 3% de verdade. Diga qual dos dois o slide mostra.
- **Ano, 12 meses ou trimestre.** A mesma pesquisa publica os três. Não misture na mesma série.
- **Lugar.** Brasil, estado, região metropolitana e município são números diferentes. Cidade média não é o mesmo que interior.
- **Definição.** "Varejo" da PMC, "comércio" do CAGED e "faturamento do setor" de uma associação medem coisas diferentes.
- **Base.** Veja quem respondeu e quantos foram. "20% de quem já saiu" não é "20% dos clientes".
- **Dado antigo.** O Censo sai a cada dez anos e pode ser o melhor disponível. O slide diz o período e por que ainda vale.
- **Previsão.** Focus, projeção de empresa e projeção de associação são expectativa. Escreva isso e mostre o último dado realizado ao lado.
- **Interesse.** Associação e fornecedor defendem o próprio lado. O dado pode ser bom, e o slide avisa de quem é.
- **Pesquisa de opinião.** Anote número de entrevistados e método. Diferença pequena entre respostas é empate.
