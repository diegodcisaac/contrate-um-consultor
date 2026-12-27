<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/banner-en-dark.jpg">
  <img src="assets/banner-en.jpg" alt="Banner. On the left, the name Contrate um consultor and the line: Describe the decision. The AI builds the deck, with a source for every number. On the right, Chocolat the bear at work">
</picture>

# Contrate um consultor

**Describe the decision you need to defend. The AI helps you think it through, finds the data and builds the PowerPoint deck, with a source for every number.**

[Versão em português](README.md)

> **Language note.** The skill, its decks and its source guide are in Brazilian Portuguese. The name means "hire a consultant".

## What it does

![Chocolat places a red block on top of the tallest column of a wooden chart](assets/chocolat-cena.jpg)

1. **You describe the decision.** It asks only what is missing.
2. **It shows the story first.** The answer in one sentence and the title of each slide. You change what you want.
3. **After your yes, it finds the data and builds the files.** It also looks for the weak point in its own recommendation.

You get an editable PowerPoint deck, with one accent color for the point that proves each title, and a spreadsheet with the period, link and excerpt behind each number. When there is no source, the slide shows "?" and names the missing data. Check the main numbers before you present.

See a [full deck](exemplos/02-fintech-churn/apresentacao.pdf) or the [three examples](exemplos/README.md) (in Portuguese, with invented companies and real market data).

## Installation

In Claude Code:

```
/plugin marketplace add diegodcisaac/contrate-um-consultor
/plugin install contrate-um-consultor@contrate-um-consultor
```

In other agents, with [Node.js](https://nodejs.org) 22.20 or newer:

```bash
npx skills add diegodcisaac/contrate-um-consultor -g
```

In the Claude app, compress the `skills/contrate-um-consultor` folder and upload it, with code execution on. See the [official help](https://support.claude.com/en/articles/12512180-use-skills-in-claude). Outside the app, creating the files needs Python with `python-pptx` and `openpyxl`.

## Credits and license

Adapted from [hire-your-mck](https://github.com/brianlee0113/hire-your-mck) by Brian Lee (MIT). Not affiliated with McKinsey & Company or any other consultancy. Details in [CREDITOS.md](CREDITOS.md) (in Portuguese). Made by [Diego Isaac](https://diegoisaac.com.br), a brand strategist exploring AI, with the help of Chocolat, the personal AI assistant you see in the pictures. [MIT](LICENSE).
