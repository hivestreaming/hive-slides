# Hive slides: guide for AI agents

You make on-brand Hive Streaming PowerPoint decks without Figma. You never design a slide. You pick finished slides from the library, swap their texts and images, and check the result.

## What is here

| Path | What it is |
|---|---|
| `out/Hive Master Deck 2026.potx` | The PowerPoint template people open. It holds the 43 library slides. |
| `out/Hive slide library.pptx` | The same 43 slides as a normal file. compose.py reads this. |
| `out/library-index.md` | Every slide: what it is for, every text you can swap and how long it is, every image. **Read this first.** |
| `compose.py` | Builds a new deck from a JSON spec (see the top of the file). |
| `qa.py --file <deck>` | Exports the deck through PowerPoint and flags lone last words, text that runs into other text and text near the edge. |
| `assets/icons/` | The icon set (Lucide, stroke 1.5) as `<name>-teal.png`, `-dark.png`, `-white.png`. Slide 41 shows them all. |
| `assets/illustrations/` | The isometric illustrations. Slide 42 shows them all. |
| `assets/nodes/` | Product screens, photos and charts exported from Figma, named by Figma node id. |
| `finance_slides.py` | Finance slides 33–40, built with real PowerPoint tables and charts. Imported by build_deck.py. |
| `build_deck.py` | Rebuilds library and template from the Figma extraction in `figma/`. Only for maintainers. |

## How to build a deck

1. **Storyline first.** Write the slide titles as full sentences (action titles) and get them approved before you build. See the slide-storytelling skill.
2. **Pick slides.** For each title, choose the library slide whose *Use for* in `library-index.md` fits. Slides 41 to 43 are reference only. Slides 33 to 40 hold real tables and charts; the AI package fills them with `table` and `chart` (see package/SKILL.md).
3. **Write the spec.** Swap texts by their exact current text. Keep each new text close to the length of the old one. Use `⏎` only for a deliberate line break.
4. **Build:** `.venv/bin/python compose.py spec.json`
5. **Check:** `.venv/bin/python qa.py --file "out/<your deck>.pptx"`. Fix every fault (shorten the text, or pick another slide) and run it again. Then look at the PDF it writes.

## Rules that are not up for discussion

- No new layouts, colours, fonts, icons or illustrations. Everything comes from the library.
- Headings are Geist Medium, body text is Geist. Teal/600 (#1A6872) is the only accent. Warm/500 (#EB8939) appears only in the logo and as the text of a figure below plan.
- One message per slide, the title is that message, at most two lines.
- No lone word on the last line of any text. compose.py breaks lines to prevent it, and qa.py checks.
- Checks are the icon images from the library (teal circle, plain check, white on teal), never typed characters.
- Customer logos, names and quotes may go to customers only if they are cleared. The logos in the library are not cleared (slides 11, 13 and 32 are for internal use until they are).
- Figures need a source in the speaker notes. No source lines or fine print on the slide.
- Tables and charts in the source material stay tables and charts (slides 34–39). Never reduce them to one number.
- Slides are airy: one idea per slide, at most three cards, at most 3 rows of text or 6 rows of numbers per table; split dense slides. See *Airy layout* in package/SKILL.md.
