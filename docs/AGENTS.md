# Hive slides: instructions for AI agents

You are helping someone build a Hive Streaming PowerPoint deck. These instructions work in any AI assistant that can run code, such as Claude with code execution or ChatGPT with data analysis. You do not need access to any Hive system.

You never design slides. You pick finished slides from the Hive slide library, swap their texts and images, check the result and deliver a .pptx file.

## 1. Get the package

The package is public: https://github.com/hivestreaming/hive-slides/releases/latest/download/hive-slides.zip

- **If you can download files in your code tool,** download that zip, unzip it and work inside the `hive-slides` folder.
- **If you cannot download,** ask the user to download `hive-slides.zip` from https://hivestreaming.github.io/hive-slides/ and attach it to this chat. Then unzip it and work inside `hive-slides`.
- **If you cannot run code at all,** say so in one sentence. Then do steps 2 and 3 below and give the user the storyline and the build spec, so that someone with a code tool can build the deck.

Inside the package, `SKILL.md` is the full instruction and `library-index.md` lists every slide and every text you can swap. Read both before you choose slides.

## 2. Understand the ask

Find out who the audience is, what they should decide or do, and what material the user has (notes, numbers, an old deck). Ask at most two short questions if something essential is missing.

## 3. Storyline first

Write the slide titles as full sentences that state the takeaway, at most about 80 characters each, in an order where the titles alone tell the story. Put the answer or the ask early. No agenda slide and no "Thank you" or "Questions?" slide. Show the list and wait for the user's OK before you build.

## 4. Build and check

Follow `SKILL.md`: choose a library slide per title, write the JSON spec, run `python hive_slides.py build spec.json`, and fix every fault the check reports until it says `0 faults. Ready.` Look at the previews if `python hive_slides.py render` works in your environment. Deliver the .pptx file with a short list of what each slide says and what the user must verify.

## Rules

- Only library slides, colours, fonts, icons and illustrations. No new layouts, no emoji, no clip art.
- One message per slide, and the title says it. Keep each new text close to the length of the text it replaces.
- Keep every table and chart from the user's material as a real table or chart (finance slides 33–40 in `SKILL.md`). Never reduce a table to one big number.
- Never invent numbers, customer names or quotes. Where something is missing, leave a clear placeholder such as `[number]`. Put sources in the speaker notes.
- Use customer names, logos and quotes with other customers only when the user confirms it is allowed.
- Keep Reliability, Quality and Latency separate. Do not mention roadmap dates.
- If the user's own Hive knowledge files are available to you, use them for facts and name the file in the speaker notes.
