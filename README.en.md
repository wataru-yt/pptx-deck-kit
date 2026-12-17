# pptx-deck-kit

[日本語](README.md) | English

A Claude Code plugin for building PowerPoint decks (.pptx). Decks are assembled by a `build.js` script ([pptxgenjs](https://gitbrent.github.io/PptxGenJS/)), so rebuilding gives the same result and every change shows up as a diff.

**Built for decks you present while you talk** (talks, proposals, meetings). Parts for decks meant to be read on their own are not included yet.

![Slides made with this plugin (KPI tree, market growth, roles, funnel, architecture, roadmap)](docs/images/showcase.png)

All six slides above come from the bundled samples (`sample-*.js`). The content is fictional. The samples were written and revised in Claude Code with Claude Opus 5.5 and Claude Sonnet 5.5 ([per-file breakdown and source pages, in Japanese](docs/images/SOURCES.md)).

What's inside is a way of making decks: a library of slide parts, rules for how each page should look, and a step that renders the deck to images and reviews it, packaged as three Claude Code skills.

- **One message per slide**: the title only names the topic, there is one point, and there is one figure
- **Lead sentence on or off**: put the conclusion under the title (company reports), or leave it out, make the visual bigger and write the key point inside it
- **No cover or section templates**: the kit only has parts for diagrams, charts and tables; Claude designs covers, section pages and text pages for each deck
- **Infographics first**: before falling back to lists and tables, look for a picture made of real screenshots, arrows, icons and countable marks
- **One place to look**: in a chart, only the thing that matters gets the accent color and a large value; everything else is gray
- **Pick the figure from what you want to say**: compare, breakdown, trend, cause, flow, plan, each with figures to use and figures to avoid
- **Check the result as images**: the parts emit warnings, and a checklist reviews every page

> **Note:** the rules, samples and default fonts are written for **Japanese** decks (the skill texts are in Japanese, and length limits count full-width characters). Claude Code reads them fine and you can ask for an English deck, but English output has not been tuned or tested yet.

## Install

Claude Code 2.1.275 or later. In a terminal:

```bash
claude plugin install pptx-deck-kit --marketplace wataru-yt/pptx-deck-kit
```

Or inside Claude Code:

```
/plugin install pptx-deck-kit --marketplace wataru-yt/pptx-deck-kit
```

You get three skills: `pptx-deck-kit:pptx-deck-design` (layout rules and parts), `pptx-deck-kit:pptx-build-sync` (keeps `build.js` and the .pptx in sync and renders them to images), and `pptx-deck-kit:theme` (colors, logo, font sizes; run it as `/pptx-deck-kit:theme`). pptxgenjs is installed with the plugin.

### Also needed

| For | You need |
|---|---|
| Building decks | Node.js (pptxgenjs comes with the plugin) |
| Rendering to images for review | PowerPoint (Mac) or LibreOffice, plus pdftoppm (poppler) or `pip install pymupdf pillow` |
| Recoloring icons to match the deck | `pip install pillow` |
| Rebuilding a deck on your company template's layouts | `pip install python-pptx` |

To render with LibreOffice, set `RENDER_WITH=libreoffice`.

The default font is BIZ UDPGothic (Noto Sans JP can be chosen in a theme). Windows 10 and 11 include BIZ UDPGothic; elsewhere, install it from [Google Fonts](https://fonts.google.com/specimen/BIZ+UDPGothic) (OFL). A .pptx is shown with the fonts on the machine that opens it, so a missing font is replaced. If the font is missing when rendering, `render_pptx.sh` tells you first and falls back to Hiragino or Noto Sans CJK JP.

## Usage

Just ask Claude Code for the deck you want. The skills load automatically.

```
Make a deck asking the executive meeting to approve a new expense system. About 12 slides.
```

Claude Code first states the argument in one sentence, decides each page's question, one-line message and figure, then writes `build.js`. It renders the deck to images, fixes what the warnings and checklist catch, and then hands it over.

## Samples

`plugins/pptx-deck-kit/skills/pptx-deck-design/assets/` has samples you can copy as a starting point.

| Sample | Contents |
|---|---|
| `sample-charts.js` | 30 standard charts, one per slide |
| `sample-flow.js` | Flowcharts, swimlanes, cycles, org charts, RACI |
| `sample-map.js` | 2×2 positioning, funnels, icon-based architecture |
| `sample-diagrams.js` | Milestones, status maps, decision pages |
| `sample-showcase.js` | Dense examples (KPI tree, cause breakdown, evaluation, plan, Gantt) |
| `sample-visual.js` | A whole deck with no lead sentences, built from infographics (input → AI → screen, counted marks, same-scale lengths, annotated screen) |
| `sample-proposal.js` | A whole proposal (a café's new breakfast menu: visitors → reasons → new menu → profit → trial and approval) |
| `sample-training.js` | A whole introductory session (your first app: how small to start → how apps work → order of work → each step → pitfalls → exercise) |
| `sample-analysis.js` | A whole management report (proposal → trend → breakdown → causes → measures → plan and decision) |

## Use your company's look

The easiest way is to ask. The first time you make a deck, Claude asks once how it should look (company template / colors and logo / let Claude choose) and whether to put a lead sentence under the title (off / on). You can change it later the same way.

```
/pptx-deck-kit:theme Our color is green (#00806E) and the logo is logo.png.
Put "© Example Inc." and "Confidential" in the footer, and "Example Inc. IT Department" on the cover.
Apply this to this project only.
```

You can also just hand over your company's .pptx or .potx. Besides colors and fonts, it reads the backgrounds of the cover, section and body layouts, text positions, section navigation and page numbers (how much it can read depends on the template).

Before saving, Claude builds two preview pages (chart and flow, plus your cover and section backgrounds if you gave it a template) and asks whether the look is right.

![Preview pages shown before saving](docs/images/theme-preview.png)

The settings and logo are saved in the project's `.claude/pptx-deck/` (the full example is in [`docs/example-theme/`](docs/example-theme)). From then on, decks in that project use this look. The same deck (`sample-showcase.js`) before and after:

| Before (default) | After |
|---|---|
| ![Three pages before the theme](docs/images/theme-before.png) | ![Three pages after the theme](docs/images/theme-after.png) |

### Writing the theme file yourself

Colors, fonts, font sizes, backgrounds, header, section navigation, footer, and the logo and department for the cover live in a JSON theme outside the plugin, so updates don't erase them.

- This project only: `<project>/.claude/pptx-deck/theme.json`
- All your decks: `~/.claude/pptx-deck/theme.json`
- Priority: `build.js` → project → personal → defaults. Colors in a theme file win over colors in `build.js`.

```json
{
  "extends": "corporate",
  "colors": { "emph": "00806E" },
  "font": { "face": "Noto Sans JP" },
  "footer": { "style": "band", "copyright": "© Example Inc.", "confidential": "Confidential", "logo": "logo.png" },
  "cover": { "affil": "Example Inc. Corporate Planning", "logo": "logo.png" }
}
```

Set `"lead": false` to drop the lead sentence under the title, or `true` to keep it (the default). For a single deck, pass `lead` to `createDeck` in `build.js`.

Built-in themes: `standard` (the default), `corporate` (navy footer band) and `pitch` (vivid accent). To make a theme from a company template:

```bash
python3 <skills>/pptx-deck-design/scripts/theme_from_pptx.py template.potx ~/.claude/pptx-deck/theme.json
```

Text can be made smaller only down to a floor (title 20pt, lead 18pt, body and labels 14pt, key value 24pt). Slides are 16:9 only. Body pages need a plain background, either light or dark enough for white text to read clearly (mid tones and pictured or patterned backgrounds are not supported; covers and section pages are not limited).

A theme file copies the look of a template as images and colors. If you want the deck built on your company template's own layouts, ask for that: `into_template.py` rebuilds the finished deck on those layouts, putting titles, leads and page numbers into the template's placeholders, and lists whatever could not follow the template (no placeholder for the lead, text overlapping template artwork, and so on). Templates that are not 16:9, or whose body background cannot hold figures, are not converted.

Team writing rules can go in `rules.md` in the same folder, and the skill reads it first (core rules such as one message per slide cannot be turned off). All theme settings are listed in `plugins/pptx-deck-kit/skills/pptx-deck-design/references/tokens.md`.

## Icons and logos

- Line icons (people, database, cloud, …) are bundled and recolored to the deck's palette with `scripts/tint_icons.py`. They are based on [Lucide](https://lucide.dev) (ISC) and [Tabler Icons](https://tabler.io/icons) (MIT); see `THIRD_PARTY_NOTICES.md`
- Other companies' product logos (Slack, GitHub, …) are trademarks and are not bundled. Fetch them from the official sites with `scripts/fetch_icon.py`

## Developing the plugin

Open Claude Code with the local working copy instead of the installed version (that session only; run `/reload-plugins` after edits):

```bash
claude --plugin-dir plugins/pptx-deck-kit
```

Before publishing, compare the decks built from the samples with the published version (run `npm install` in `plugins/pptx-deck-kit` the first time):

```bash
python3 scripts/check_output.py
```

Also regenerate every sample and README image before publishing (after the version bump and all edits). This rewrites `docs/images/` and `docs/images/SOURCES.md` (which records the AI models used) and produces a catalog of every part in `build/parts-light.pdf` and `build/parts-dark.pdf`. `check_output.py` reports a stale set. Requires LibreOffice and the Python packages PyMuPDF and Pillow.

```bash
python3 scripts/build_samples.py --model "<AI model used for the changes>"
```

To ship an update, bump `version` in `plugins/pptx-deck-kit/.claude-plugin/plugin.json` (and in `package.json` / `package-lock.json`).

## License

MIT. See `LICENSE`.
