# Japanese Pokémon TCG binder · ptcg-jp-binder

[中文](README.md) · [English](README.en.md) · [日本語](README.ja.md) · [public-skills](../../README.md)

How many spaces should you leave in a binder for a favorite Pokémon? This Codex skill helps you find Japanese physical cards featuring one Pokémon or an evolution line. It assigns each verified printing a collection ID so you can match a card in the gallery to its checklist row and paper placeholder.

## Try it in Codex

> Use $ptcg-jp-binder to catalog Japanese cards featuring Totodile, Croconaw, Feraligatr and Mega Feraligatr. Include appearances in other cards’ illustrations. Check the results and deliver the offline gallery, Excel tracker and grayscale placeholders.

Already have a spreadsheet? Ask for a comparison first.

> Use $ptcg-jp-binder to check the Gardevoir sheet in my attached workbook. Include Ralts, Kirlia and Gardevoir. Exclude Gallade. Keep my IDs and collection status. Show me the differences and wait for my approval before making the PDF.

Start with a Pokémon or an evolution line. You can specify branches, Mega Evolutions, a cutoff date, an existing list or a review step. Codex looks up Japanese names, card numbers and images.

## Three files, one set of IDs

| Output | What you can do |
| --- | --- |
| Offline HTML gallery | Browse embedded color images, filter by Pokémon or cameo, and search Chinese or Japanese names, sets and card numbers. Click an image to enlarge it. Source links require an internet connection. |
| Excel tracker | Change the yellow status cells to 待收 (wanted), 在途 (on the way) or 已收 (owned). Progress updates by category. Cameo notes include the host card’s Chinese name and where to look in the illustration. |
| Grayscale A4 PDF | Cut out up to nine 63 × 88 mm placeholders per page. Each includes a collection ID and variant details. You decide where it goes in your binder. |

Print **single-sided on A4 at 100% actual size**. Check that the calibration line on your first sheet measures 50 mm before cutting along the dotted lines.

## What gets a separate space?

- Products follow their Japanese release dates. Within each product, cards follow evolution order and then numeric collector number, with cameos last. Promos use the distribution event date.
- Distinct foil finishes, stamps, event text and illustrations get separate entries even when the number matches. First Edition and Unlimited count together when that is the only difference. Two identical copies in one deck count once.
- For example, Mega Feraligatr ex has regular and reverse holo versions of MC 169/742. Add MC 763/742 and MG 003/038 and you have four spaces for three card numbers.
- A card featuring several targets counts once. Recognizable background appearances, toys and silhouettes count as cameos. Tiny evolution portraits do not. Optional entries such as oversized cards stay outside the main completion percentage.

## Setup and requirements

1. Download or clone [public-skills](../../README.md). Copy the entire `skills/ptcg-jp-binder` folder into `$CODEX_HOME/skills/`, or `~/.codex/skills/` if the variable is unset. Keep `agents/`, `references/` and `scripts/` together.
2. Start a new Codex session and try a prompt above. Researching current releases requires web access. The repository contains instructions, scripts and templates. It includes no card image archive, personal inventory or generated collection.
3. The local generator was tested in a Windows Codex environment. HTML uses Python and Pillow. Excel needs Python, Node.js, `@oai/artifact-tool`, lxml and openpyxl. PDF requires Python, Pillow, ReportLab, pypdf, Poppler’s `pdftoppm` and Chinese and Japanese fonts. Other systems may need different runtime and font paths.

**Language and coverage** — The guides are available in Chinese, English and Japanese. The current templates use Chinese labels and notes with Japanese card and product names. The scripts read a researched inventory and local images. They do not fetch a complete card database. Some foil variants share a reference image. Small cameos and limited releases can be missed, so check the physical card before buying.

[Skill instructions](SKILL.md) · [Research guide](references/research.md) · [Data format and commands](references/build.md) (in Chinese)

This is an independent collecting tool. Pokémon names, trademarks and card artwork belong to their respective rights holders.
