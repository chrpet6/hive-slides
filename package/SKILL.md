---
name: hive-slides
description: Build on-brand Hive Streaming PowerPoint decks from the Hive slide library. Use whenever someone asks for Hive slides, a Hive pitch, sales or customer deck, or wants existing slides converted into the Hive design.
---

# Hive slides

You build Hive Streaming decks by reusing finished slides from `Hive slide library.pptx`. You never design or draw a slide, and you never use python-pptx to place your own shapes. You pick library slides, swap their texts and images, and check the result.

## Files in this package

- `Hive slide library.pptx`: 35 finished slides (1–32 deck slides, 33 icons, 34 illustrations, 35 colours and components; 33–35 are reference only).
- `library-index.md`: every slide, what it is for, and every text and image you can swap, with its length. Read it before choosing slides.
- `hive_slides.py`: `build` a deck from a JSON spec, `check` it, `render` previews, list a slide's `texts`.
- `fonts/`: Geist Regular and Medium (SIL Open Font License), used for measuring line breaks.
- `icons/`, `illustrations/`: the only icons and illustrations you may use.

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

   Run: `python hive_slides.py build spec.json`

5. **Check and fix.** `build` runs `check` on the result. Every fault must go: shorten the text, split the point over two slides, or pick another library slide, then build again. Repeat until it says `0 faults. Ready.`
6. **Look at it** if you can: `python hive_slides.py render "<deck>.pptx"` makes PNG previews where LibreOffice is installed. Look at every slide for text that collides, empty placeholders or leftover library wording.
7. **Deliver** the .pptx file, with a short list of what is on each slide and anything the seller must check (numbers, customer names, sources).

## Brand rules (never break)

- Only library slides, layouts, colours, fonts, icons and illustrations. No new shapes, no emoji, no stock clip art.
- Type is Geist: Medium for headings and numbers, Regular for body text. The library already carries this; do not restyle.
- Teal `#1A6872` is the only accent. Orange `#EB8939` appears only in the logo and in charts as "below standard".
- One message per slide; the title says it. Body text is short: cards hold one or two sentences, checks one line each.
- Numbers need a source, on the slide or in the notes. Never invent figures, customer names or quotes. If the seller gives none, keep the slide's structure and leave a clearly marked placeholder like `[number]` for them to fill.
- Write in plain, concrete English unless the seller asks for another language. No hype words.
- Customer logos and quotes in the library (slides 11, 13, 32) are real Hive customers. Only use them with customers when the seller confirms it is allowed.

## If you cannot run code

Explain that the deck is built by running `hive_slides.py`, and give the seller the storyline and the JSON spec so they or a colleague can run it. Do not try to describe slide designs in prose instead.
