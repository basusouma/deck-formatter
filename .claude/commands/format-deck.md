---
description: Reformat workspace/messy.pptx to match workspace/reference.pptx
---

Run the deck-formatter workflow to restyle the content deck to match the reference
template, then QA the result. Read `CLAUDE.md` first for the full design rules.

Inputs / output (override only if the user names different paths):
- template: `workspace/reference.pptx`  (the look)
- deck:     `workspace/messy.pptx`       (the content)
- out:      `workspace/out.pptx`
- workdir:  `workspace/work`

Always invoke Python via `.venv\Scripts\python.exe`.

Steps:

1. **Analyze** the template:
   `.venv\Scripts\python.exe engine\template_analyzer.py workspace\reference.pptx`
   Note the available layouts (global_index + placeholders), slide size, and theme.

2. **Extract** the content:
   `.venv\Scripts\python.exe engine\content_extractor.py workspace\messy.pptx workspace\work\media`
   Note every title, bullet (with level), table, image filename, and note.

3. **Write `workspace\plan.json` yourself** — this is the creative step. For each
   slide choose a fitting `layout_index` and lay the content out following the
   style rules in `CLAUDE.md`:
   - vary layouts to match each slide's role;
   - split any slide with more than ~6 bullets, preserving nesting levels;
   - ~10x polish of the existing wording — tighten and clarify, never invent
     facts, numbers, names, or dates;
   - carry every image forward by filename (each appears in exactly one slide);
   - add a 1-3 sentence speaker note to every slide;
   - crisp human copy, no AI cliches ("leverage synergies", "in today's
     fast-paced world", "unlock", "delve").
   Plan shape: `{"slides": [{layout_index, title, body:[{text,level}], images:[], notes}]}`.

4. **Build** the deck:
   ```
   .venv\Scripts\python.exe engine\format_deck.py `
     --template workspace\reference.pptx --deck workspace\messy.pptx `
     --out workspace\out.pptx --workdir workspace\work `
     --planner plan --plan workspace\plan.json
   ```

5. **QA by re-extracting** the output:
   `.venv\Scripts\python.exe engine\content_extractor.py workspace\out.pptx workspace\work\out_media`
   Confirm every source title/bullet/image/note survived, bullet levels are intact,
   layouts varied, and no slide is overcrowded. If anything is off, revise
   `plan.json` and rebuild. Then report what changed (layouts chosen, slides split,
   polish applied) and point the user to `workspace/out.pptx`.

$ARGUMENTS
