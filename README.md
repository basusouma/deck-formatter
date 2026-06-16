# deck-formatter

Reformat a PowerPoint deck to match a reference template and get back a polished,
downloadable `.pptx`. You provide two files:

- **Reference template** — its *look* is adopted (theme, fonts, colors, layouts).
- **Formattable deck** — its *content* is preserved (titles, bullets, images, notes).

> **Live demo: [deck.getlazy.space](https://deck.getlazy.space)** — the hosted
> instance is **password-gated**. It runs on a single shared Anthropic key
> protected by an access password, per-IP rate limits, upload and slide caps, and a
> soft monthly budget — so the key can be exposed to known users without runaway
> cost. See [Web mode](#3-web-fastapi--my-key-but-gated).

## Design

Deterministic Python does all the mechanical work; an LLM does **only** the creative
*planning* step (deciding which layout each slide gets and polishing the copy). To
inherit styling, the builder **opens the template itself as the base file** and adds
slides using the template's own layouts — it never copies theme/font/color rules by
hand.

Pipeline: **analyze → extract → plan → build** (then QA by re-extracting).

```
engine/
  template_analyzer.py   analyze the template -> profile (size, theme, layouts)
  content_extractor.py   extract the deck     -> content (titles, bullets, images, notes)
  format_deck.py         orchestrates analyze -> extract -> plan -> build
web/app.py               FastAPI UI + POST /format
deploy/*.ps1             setup / run / serve / deploy helpers
workspace/               inputs, intermediates, and out.pptx (git-ignored)
```

## Setup

Requires Python 3 (a venv is created locally) and, for the planning step, an
Anthropic API key.

```powershell
# From the project root:
.\deploy\setup.ps1
# Optional: also install the Claude Code CLI (for the Claude Code run mode)
.\deploy\setup.ps1 -InstallClaudeCode

# The planner needs an API key:
$env:ANTHROPIC_API_KEY = "sk-ant-..."
# Optional model override (default: claude-sonnet-4-6)
$env:DECK_MODEL = "claude-sonnet-4-6"

# Web mode only — gate the shared key behind a password (see "Web" below):
$env:GATE_PASSWORD = "choose-a-password"
```

`setup.ps1` auto-detects a base Python; pass `-Python <path>` if needed.

## Run modes

All three modes take the same two inputs and produce `workspace/out.pptx`.

### 1. Claude Code (agentic)

The agent writes the plan itself following the style rules, then builds and QAs.
Drop your files in `workspace/` as `reference.pptx` (look) and `messy.pptx`
(content), then run the slash command:

```powershell
# inside the project, in an interactive `claude` session:
/format-deck
```

Or one-shot via the CLI, which `deploy\run.ps1 -Engine claudecode` wraps:

```powershell
.\deploy\run.ps1 -Reference path\to\brand.pptx -Deck path\to\draft.pptx -Engine claudecode
```

There is also a `deck-formatter` subagent (`.claude/agents/deck-formatter.md`) that
encapsulates the same workflow.

### 2. CLI (Python pipeline)

Run the engine directly. Two planner options:

```powershell
# Let the model plan (needs ANTHROPIC_API_KEY):
.\deploy\run.ps1 -Reference brand.pptx -Deck draft.pptx -Engine api

# ...which is equivalent to:
.venv\Scripts\python.exe engine\format_deck.py `
  --template workspace\reference.pptx --deck workspace\messy.pptx `
  --out workspace\out.pptx --workdir workspace\work --planner api

# Or supply a plan.json you wrote yourself (deterministic, no API call):
.venv\Scripts\python.exe engine\format_deck.py `
  --template workspace\reference.pptx --deck workspace\messy.pptx `
  --out workspace\out.pptx --workdir workspace\work `
  --planner plan --plan workspace\plan.json
```

Intermediates are written to the workdir: `template_profile.json`, `content.json`,
`plan.json`, and `media/`.

### 3. Web (FastAPI) — "my key, but gated"

A one-page UI with a password field and two file pickers. It POSTs both decks to
`/format` (which runs analyze → extract → **api**-plan → build) and downloads the
result. The server holds one shared `ANTHROPIC_API_KEY` and only spends it for
callers who supply the right password, with several guards to bound abuse and cost:

- **Password gate** — the password travels in an `X-Gate-Password` header;
  mismatch returns 401. The key and password are never logged.
- **Per-IP rate limiting** — `RATE_PER_MIN` (default 5) and `RATE_PER_DAY`
  (default 20); over-limit returns 429.
- **Hard caps** — uploads over `MAX_UPLOAD_MB` (default 20) return 413; decks over
  `MAX_SLIDES` (default 40) return 413.
- **Bounded planner** — `PLANNER_MAX_TOKENS` (default 6000) caps per-request cost.
- **Soft monthly budget** — a best-effort in-memory tally estimates spend per
  request; once it nears `SOFT_BUDGET_USD` (default 4.50) the app returns a
  friendly "monthly demo limit reached" instead of calling the API. This tally is
  approximate and **resets on restart** — the real hard cap is the Anthropic
  Console workspace spend limit, which you should set to your true ceiling.

```powershell
$env:ANTHROPIC_API_KEY = "sk-ant-..."   # required
$env:GATE_PASSWORD     = "a-password"   # required
.\deploy\serve.ps1                       # http://127.0.0.1:8000
.\deploy\serve.ps1 -Port 8080 -Reload    # custom port + auto-reload
```

**Deploy.** Three options, all setting the secrets out-of-band (never in the repo):

- **Render** — `render.yaml` blueprint; set `ANTHROPIC_API_KEY`, `GATE_PASSWORD`,
  and `SOFT_BUDGET_USD` in the dashboard **Environment** tab (declared `sync:false`).
- **Docker** — `docker build -t deck-formatter .` then
  `docker run -p 8000:8000 -e ANTHROPIC_API_KEY=... -e GATE_PASSWORD=... deck-formatter`.
- **Azure App Service** (Linux, Python 3.11):

  ```powershell
  az login
  .\deploy\deploy.ps1 -ResourceGroup deckfmt-rg -AppName my-deck-formatter
  ```

### Cost control

The in-app `SOFT_BUDGET_USD` tally is **best-effort** and resets when the process
restarts. The real hard cap is the **Anthropic Console workspace spend limit** —
put the demo key in its own workspace and set that limit to your true monthly
ceiling. Use a workspace-scoped key, never a root key.

## Style rules (enforced by the planner)

- **Vary layouts** to fit each slide's role; don't reuse one layout for everything.
- **Split crowded slides** (more than ~6 bullets) into multiple slides; preserve
  bullet nesting levels.
- **~10x polish, not invented content** — tighten the existing wording; never add
  facts, numbers, names, or dates that weren't in the source.
- **Carry every image forward** by filename; each appears in exactly one slide.
- **A 1-3 sentence speaker note** on every slide.
- **Crisp human copy, no AI cliches** — no "leverage synergies", "in today's
  fast-paced world", "unlock", "delve", or similar filler.

## Assumptions

- **Windows / PowerShell** is the target shell; scripts call `.venv\Scripts\python.exe`.
- **No `python` on PATH here**, so the venv is built from a detected interpreter
  (Anaconda's Python 3.13 on this machine). Azure runs Python **3.11**.
- The **default fixtures** live at `workspace/reference.pptx` and
  `workspace/messy.pptx`; `run.ps1` copies your inputs into those names. Regenerate
  the synthetic fixtures with `workspace/make_fixtures.py`.
- The builder maps a slide's body text into the layout's **first content/body/
  subtitle placeholder**. Layouts with no such placeholder (e.g. "Title Only") will
  drop body text — the planner is told to pick fitting layouts to avoid this.
- **Images** go into a picture placeholder when the chosen layout has one; otherwise
  they're placed directly on the slide. (The default fixtures contain no images.)
- The **web `/format` endpoint uses the api planner**, so it requires both
  `ANTHROPIC_API_KEY` and `GATE_PASSWORD`. It is gated (password + per-IP rate
  limits + size/slide caps + a soft monthly budget) so the shared key can be
  exposed to known users; the soft budget is best-effort and resets on restart,
  so set the Anthropic Console workspace spend limit as the real hard cap.
- `requirements.txt` includes two deps beyond the core five — `uvicorn[standard]`
  and `python-multipart` — because FastAPI file uploads require them.

## License

[MIT](LICENSE) © 2026 basusouma
