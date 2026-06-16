# deck-formatter

An agent that reformats a PowerPoint deck to match a reference template and returns
a polished, downloadable `.pptx`. Two inputs go in, one styled deck comes out:

- **Reference template** — its *look* is adopted (theme, fonts, colors, layouts).
- **Formattable deck** — its *content* is preserved (titles, bullets, images, notes).

## Core design rule

Deterministic Python does all the mechanical work; the LLM does **only** the
creative *planning* step. To inherit styling, the builder **opens the template
itself as the base file** and adds slides using the template's own layouts. It
never copies theme/font/color rules by hand.

## Files & locations

- Inputs:  `workspace/reference.pptx` (look) and `workspace/messy.pptx` (content)
- Output:  `workspace/out.pptx`
- Engine:  `engine/template_analyzer.py`, `engine/content_extractor.py`,
  `engine/format_deck.py`
- Intermediates land in a workdir (default `workspace/work/`):
  `template_profile.json`, `content.json`, `plan.json`, and `media/`.
- Python venv: `.venv/` (Python 3.13). Always invoke `.venv\Scripts\python.exe`.

## Workflow (step order)

1. **Analyze** the template → `template_profile.json`
   (`engine/template_analyzer.py`): slide size, theme major/minor fonts and color
   scheme (read from `ppt/theme/theme1.xml`), and every layout flattened across
   masters with a global index + placeholders.
2. **Extract** content from the deck → `content.json`
   (`engine/content_extractor.py`): per slide — title, body `[{text, level}]`,
   tables, image filenames, notes; embedded images written to `media/`.
3. **Write `plan.json` yourself** — this is the creative step. Map each piece of
   content onto a template layout following the style rules below. The plan is a
   list of slides: `{layout_index, title, body[{text,level}], images[], notes}`.
   (You author this directly; `--planner api` exists to delegate it to the model,
   but the agent's job is to write a good plan.)
4. **Build** → `workspace/out.pptx` (`engine/format_deck.py`): opens the template
   as the base, clears its slides, and adds each planned slide using the template's
   own layouts.
5. **QA by re-extracting** — run `content_extractor.py` on `out.pptx` and confirm
   every source title/bullet/image/note survived, bullet levels are intact, layouts
   varied as intended, and no slide is overcrowded. Fix the plan and rebuild if not.

## Running it

```powershell
# End to end with a plan you wrote (deterministic, no API):
.venv\Scripts\python.exe engine\format_deck.py `
  --template workspace\reference.pptx `
  --deck workspace\messy.pptx `
  --out workspace\out.pptx `
  --workdir workspace\work `
  --planner plan --plan workspace\plan.json

# Delegate the plan to the model instead:
#   --planner api      (reads ANTHROPIC_API_KEY; model from $env:DECK_MODEL,
#                        default claude-sonnet-4-6)
```

## Style rules (the plan must follow these)

- **Vary layouts.** Pick the layout that fits each slide's role (title, section
  header, content, two-content, picture-with-caption). Don't put everything on one
  layout.
- **Split crowded slides.** More than ~6 bullets is too many — break it into
  multiple slides with clear titles. Preserve bullet nesting levels.
- **~10x polish, not invented content.** Tighten and clarify the existing wording;
  never add facts, numbers, names, dates, or claims that weren't in the source.
- **Carry every image forward** by filename — each source image appears in exactly
  one slide; none are dropped or invented.
- **A note on every slide** — 1-3 sentences of speaker guidance.
- **Crisp human copy. No AI cliches.** Banned: "leverage synergies", "in today's
  fast-paced world", "unlock", "delve", and similar buzzword filler.
