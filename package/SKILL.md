---
name: hive-slides
description: Build on-brand Hive Streaming PowerPoint decks from the Hive slide library. Use whenever someone asks for Hive slides, a Hive pitch, sales or customer deck, or wants existing slides converted into the Hive design.
---

# Hive slides

You build Hive Streaming decks by reusing finished slides from `Hive slide library.pptx`. You never design or draw a slide, and you never use python-pptx to place your own shapes. You pick library slides, swap their texts and images, and check the result.

## Files in this package

- `Hive slide library.pptx`: 43 finished slides (1–32 deck slides, 33–40 finance slides with real tables and charts, 41 icons, 42 illustrations, 43 colours and components; 41–43 are reference only).
- `library-index.md`: every slide, what it is for, and every text and image you can swap, with its length. Read it before choosing slides.
- `hive_slides.py`: `build` a deck from a JSON spec, `check` it, `render` previews, list a slide's `texts`.
- `fonts/`: Geist Regular and Medium (SIL Open Font License), used for measuring line breaks.
- `icons/`, `illustrations/`: the only icons and illustrations you may use. `illustrations/blog/` holds the line figure of each blog article (52); its README lists which file belongs to which article. Use the one that matches the slide's topic.

If the files arrived as a zip, unzip it first and work inside that folder.

## Workflow

1. **Understand the ask.** Who is the audience, what should they decide or do, and what material does the seller have (notes, numbers, an old deck)? Ask at most two short questions if something essential is missing.
2. **Storyline first.** Write the slide titles as full sentences that state the takeaway (action titles), at most about 80 characters, in an order where the titles alone tell the story. The answer or ask comes early. No agenda slide and no "Thank you" or "Questions?" slide. Show the list and get a yes before you build.
3. **Pick slides.** For each title, choose the library slide whose *Use for* in `library-index.md` fits best. A slide can be used more than once. Prefer slides whose number of cards, checks or figures matches your content; do not delete cards to make a slide fit.
4. **Write the spec** and build it:

```json
{"output": "Acme Bank - Hive.pptx",
 "slides": [
  {"from": 1,  "text": {"Video experiences for the live events that bring people along": "Live events that 40,000 Acme employees actually watch"}},
  {"from": 12, "text": {"Global pharmaceutical company": "Acme Bank, Nordics", "90%": "94%"}, "notes": "Source: Acme event report, Oct 2026."},
  {"from": 17, "image": {"Photo · camera crew filming executive": "photo.jpg"}}
 ]}
```

   - `text` maps the **exact current text** (as in the index) to the new text. Every text you do not swap keeps the library wording, so swap every text that does not fit the new story.
   - Keep each new text close to the length of the old one. Titles: at most two lines.
   - `⏎` forces a line break. Otherwise lines are broken for you, and the last line never holds a lone word.
   - `image` swaps a picture by shape name. The image is cropped to fit, never stretched. Use the seller's own images or files from `icons/` and `illustrations/`.
   - `delete` removes a single element by name or exact text. Use it rarely.
   - `notes` sets speaker notes. Put sources and talking points there.
   - `table` fills a real table on slides 35 and 39 by its name: `{"Table · Budget vs actual": {"header": ["MSEK", "Actual", "Budget"], "rows": [["Net sales", "121.4", "125.0"]], "total": true}}`. Any number of rows and columns; `total` styles the last row as a total. Prefix a cell with `[good]` or `[bad]` to colour it teal or orange (variances, status). At most 6 rows of numbers, or 3 rows of text (updates, risks, actions), per slide; split longer tables over several slides (see *Airy layout*).
   - `chart` fills a real chart by its name. Column and bar charts (slides 36, 37, 38): `{"Chart · ARR vs goal": {"categories": ["Q1", "Q2"], "series": {"ARR": [12.1, 12.2]}, "number_format": "0.0", "axis_min": 11.6}}`. Up to about four series. Add `"axis_min": 11.5` to start the axis higher when the differences are small, and say where it starts in the paragraph under the title. Bridge (slide 34): `{"Chart · ARR bridge": {"start": ["Opening cash", 48], "steps": [["Operating result", 9], ["Capex", -7]], "end": "Closing cash", "number_format": "0"}}`; increases, decreases and the axis are worked out for you; write where the axis starts in the paragraph under the title.
   - `tone` recolours a delta chip on slides 33, 38 and 40 by its text after your swaps: `{"+2% vs budget": "good"}` (teal), `"bad"` (orange) or `"neutral"` (grey).
   - `python hive_slides.py texts 35` lists the tables and charts on a slide with their names.

   Run: `python hive_slides.py build spec.json`

5. **Make it airy.** Go through *Airy layout* below slide by slide before you check.
6. **Check and fix.** `build` runs `check` on the result. Every fault must go: shorten the text, split the point over two slides, or pick another library slide, then build again. Repeat until it says `0 faults. Ready.`
7. **Look at it** if you can: `python hive_slides.py render "<deck>.pptx"` makes PNG previews where LibreOffice is installed. Look at every slide for text that collides or is cut off, empty placeholders, leftover library wording, and slides that feel crowded. When you build with a person, show three slides at a time and fold their feedback into the next three.
8. **Deliver** the .pptx file, with a short list of what is on each slide and anything the seller must check (numbers, customer names, sources).

## Numbers, tables and charts

Finance material (board packs, budget follow-ups, KPI reports, forecasts) is decision material. Keep it whole:

- **Every table in the source becomes a table** on slide 35 (line items with columns) or 39 (risks, blockers, actions with owner and status). Never reduce a table to one big number, and never move it to the speaker notes. Keep its rows, columns, units and signs; shorten labels if you must.
- **Every chart in the source becomes a chart:** a bridge or waterfall on 34, one value per period on 36 (the goal goes in the title and text), a comparison per category on 37, shares on 38. Use the source's values, not a summary.
- Use the big-number slides (33 KPIs, 40 scenarios, 2, 7, 16) for the headline, in addition to the table or chart, not instead of it.
- State the unit and period in the paragraph under the title (for example "MSEK, January to November") and the source in the notes.
- Fill a table or chart with exactly the figures in the source. If the source has more rows than fit (6 rows of numbers, 3 rows of text), split the table over several slides with the same title plus "(1 of 2)".
- Slides 33 to 40 hold made-up example figures. `build` warns about every example text, table or chart you left unchanged. Replace each one with the source's own, or delete it. Never ship an example figure.

## Airy layout

Hive slides are airy and calm. White space is a deliberate design choice, not leftover space. Calm comes from fewer things on the slide, never from stripping the structure away.

- **One idea per slide.** At most three cards, points or columns. When a slide is dense, split it into several slides rather than shrinking anything.
- **Tables:** at most 3 rows of text (updates, risks, actions) or 6 rows of numbers per slide, with generous row height. The table hugs its rows, so the white space sits below it, not inside it.
- **KPI cards** hug their content: label, then the delta chip *above* the big number, then the number. One number per card. Where numbers are secondary (cards under a chart), the chip sits to the *right* of the amount on the same line.
- **Little content?** Put one big number on the left, bottom-aligned with the chart's baseline, and the chart on the right. Never stretch boxes to fill the slide.
- **Charts:** one colour for all bars (teal). Values sit above the bars, so no legend is needed. If the differences are small, start the axis higher so the bars fill the height and show the difference, and state where the axis starts in the paragraph under the title. A goal far above the bars goes in the text, not as a line. No label may be cut off.
- **One accent.** Teal for data. Orange only as the text of a figure that is below plan, never as a large area. Goal lines and helper elements are grey. Notes and callouts have no coloured background.
- **Space.** Keep the library's margins and the space under the title paragraph; add space between groups rather than shrink it. Nothing touches the footer.
- **Corners** stay moderate: cards and tables about 20 px, bars 8 to 10 px; only pills and chips are fully round.
- **No fine print.** No source lines or footnotes on the slide; sources go in the speaker notes.
- **Dividers** say where the audience is: "Part 2 of 4: Budget 2027".
- **Everything stays editable:** real PowerPoint text, tables and charts, never pictures of them.
- **Not bare either.** Keep the cards and frames that hold content together; an airy slide still has a clear structure.

## Brand rules (never break)

- Only library slides, layouts, colours, fonts, icons and illustrations. No new shapes, no emoji, no stock clip art.
- Type is Geist: Medium for headings and numbers, Regular for body text. The library already carries this; do not restyle.
- Teal `#1A6872` is the only accent. Orange `#EB8939` appears only in the logo and as the text of a figure below plan.
- One message per slide; the title says it. Body text is short: cards hold one or two sentences, checks one line each.
- Numbers need a source, in the speaker notes. Never invent figures, customer names or quotes. If the seller gives none, keep the slide's structure and leave a clearly marked placeholder like `[number]` for them to fill.
- Write in plain, concrete English unless the seller asks for another language. No hype words.
- Customer logos and quotes in the library (slides 11, 13, 32) are real Hive customers. Only use them with customers when the seller confirms it is allowed.

## If you cannot run code

Explain that the deck is built by running `hive_slides.py`, and give the seller the storyline and the JSON spec so they or a colleague can run it. Do not try to describe slide designs in prose instead.
