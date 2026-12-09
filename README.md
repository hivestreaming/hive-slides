# Hive slides

On-brand Hive Streaming PowerPoint decks without Figma: a library of 43 finished slides (33–40 are finance slides with real, editable tables and charts) rebuilt from the Hive Master Deck in Figma, plus the tools an AI agent uses to compose and check decks from them.

- **Using it (people):** open `out/Hive Master Deck 2026.potx`, keep the slides you need, change the texts.
- **Using it (agents):** read [AGENTS.md](AGENTS.md).
- **Preview:** `out/Hive slide library.pdf`.
- **Sellers with Claude or ChatGPT:** the AI package (`build_package.py` → `dist/hive-slides.zip`) holds `package/SKILL.md`, `package/hive_slides.py`, the library, fonts, icons and illustrations. The landing page in `docs/` explains setup.

## Setup

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
npm install        # lucide-static, only needed to re-render icons
```

Geist (Regular and Medium) must be installed. PowerPoint for Mac is needed for `qa.py`.

## Rebuilding after a Figma change

The source is Figma "Hive Marketing", section "Company Deck · Stiltest v2 (DRAFT)" (node 1999:24834).

1. Re-extract the slides into `figma/slides_*.txt` (geometry, text styles, paints; the format is described in `build_deck.py`) and re-export changed images into `assets/nodes/` named by node id.
2. `.venv/bin/python build_deck.py` writes the template and the library.
3. `.venv/bin/python qa.py` exports through PowerPoint, compares every slide with Figma in `out/qa/compare-NN.png` and lists typographic faults. Aim for 0.
4. `.venv/bin/python make_index.py` refreshes `out/library-index.md`.

Customer logos in slides 11, 13 and 32 are not cleared for external use.
