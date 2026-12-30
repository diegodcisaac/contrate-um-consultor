<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/banner-en-dark.jpg">
  <img src="assets/banner-en.jpg" alt="Banner. On the left, the name Contrate um consultor and the line: State the decision. The AI builds the presentation, with a source for every number. On the right, Chocolat the bear at work">
</picture>

# Contrate um consultor

**State the decision you need to defend. The AI structures the argument, researches the data and builds the PowerPoint presentation, with a source for every number.**

[Versão em português](README.md)

> **Language note.** The name means "hire a consultant". The skill, its presentations and its source guide are in Brazilian Portuguese.

Knowing the message is not enough: you have to organize it into slides and answer the question "where did that number come from?". This skill, a package of instructions for AI agents, defines the argument with you before building the first slide and records the source of the data.

## Example

The board of a fintech wants to know where to invest to retain customers. The company is fictional, and the numbers are real. The slides are in Portuguese.

![Slide in Portuguese, titled "Benefits, fees and service are tied as reasons for leaving", with three nearly equal bars, the line "0.8 points separate the first from the third" and the source at the bottom](assets/exemplo-slide.png)

The title states the conclusion, the color highlights only the evidence and the source appears in the footer. Everything else goes in the speaker notes. Open the [full presentation](exemplos/02-fintech-churn/apresentacao.pdf) or see the [three examples](exemplos/README.md), in Portuguese.

![Twelve slides in Portuguese, from the three examples: pharmacies on a light background with green, fintech on a dark background with blue, food in cream and terracotta](assets/slides/tres-casos.png)

## The process

1. **Defining the decision.** You describe the case, and the AI asks only what is missing, with answer options.
2. **Approving the argument.** The AI presents the answer in one sentence and the title of each slide. You change whatever you want.
3. **Research and assembly.** With your approval, the AI finds the data and builds the presentation. Before delivering it, the AI looks for the weak point in its own recommendation.

## Deliverables

![Chocolat places a red block on top of the tallest column of a wooden chart](assets/chocolat-cena.jpg)

- **PowerPoint presentation**, with editable text and charts.
- **Source spreadsheet**, with the period, the link and the excerpt that supports each number.
- **Information gaps.** When there is no source, the slide shows "?" and indicates which data to look for.

## How to use it

Describe your case to the AI or adapt one of these requests:

- "I need to convince the board to invest in [subject]. Help me build the presentation."
- "Turn this report into slides for my boss, without changing the numbers."
- "Build only the story for now: is it worth opening a second store?"
- "Make one slide with the three largest costs in this spreadsheet."

If you plan to use company data, check first that you are authorized to send it to the AI tool.

## Limits

- **The decision is yours.** The answer may be "it is not yet possible to decide".
- **The source may be wrong.** Check the main numbers before you present.
- **The skill does not create campaign pieces or use your company's slide template.** There are four themes: two light, one dark and one white for printing. The accent color can be your company's.

## Installation

### In the Claude app, without a terminal

1. On the [main page of the repository](https://github.com/diegodcisaac/contrate-um-consultor), click **Code**, then **Download ZIP**. Unzip the file.
2. Open the `skills` folder and compress the `contrate-um-consultor` folder inside it.
3. In Claude, open **Plugins**, click **Add**, then **Upload plugin**, and send the compressed file. If the menu shows **Customize**, go to Skills, click **+**, then **Create skill** and **Upload a skill**.
4. Start a conversation and describe the decision.

Code execution must be enabled in the settings, because it creates the files. If the menu differs, see the [official help](https://support.claude.com/en/articles/12512180-use-skills-in-claude).

### In Claude Code

```
/plugin marketplace add diegodcisaac/contrate-um-consultor
/plugin install contrate-um-consultor@contrate-um-consultor
```

### In other agents, with a terminal

```bash
npx skills add diegodcisaac/contrate-um-consultor -g
```

Requires [Node.js](https://nodejs.org) 22.20 or later. The `-g` option installs the skill for all projects.

Outside the app, creating the files also requires [Python](https://www.python.org) with `python-pptx` and `openpyxl`. The AI can install both for you.

## Credits

Adapted from [hire-your-mck](https://github.com/brianlee0113/hire-your-mck), by Brian Lee (MIT). Details are in [CREDITOS.md](CREDITOS.md) (in Portuguese). This project is not affiliated with McKinsey or any other consultancy.

## Author

<img src="assets/chocolat.png" align="right" width="120" alt="Chocolat, a brown bear with a small white flower by her ear">

[Diego Isaac](https://diegoisaac.com.br) is a brand strategist who develops AI skills for strategy, branding and communication. Chocolat, the author's personal AI assistant, collaborated on the project. The tale [A ursa que sabia o norte e quis saber o destino](https://diegoisaac.com.br/chocolat.html), in Portuguese, imagines how that partnership began.

## License

[MIT](LICENSE).
