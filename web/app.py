"""FastAPI front end for deck-formatter -- "my key, but gated" mode.

The server holds a workspace-scoped ANTHROPIC_API_KEY and only spends it for
callers who know GATE_PASSWORD. Several guards bound abuse and cost:

  - password gate (401 on mismatch);
  - per-IP rate limiting (a few/min, ~20/day);
  - hard caps on upload size (20 MB) and deck length (~40 slides);
  - a conservative max_tokens on the planner call;
  - a best-effort in-memory monthly cost estimate that trips a soft budget.

Secrets (the API key and the password) are never logged.

Run:
    .venv\\Scripts\\python.exe -m uvicorn app:app --app-dir web --port 8000
"""

import hmac
import logging
import os
import shutil
import sys
import tempfile
import threading
import time
import traceback
from collections import defaultdict, deque
from datetime import datetime, timezone

from fastapi import FastAPI, File, Request, UploadFile, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from starlette.background import BackgroundTask
from pptx import Presentation

# Make the deterministic engine importable.
ENGINE = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "engine"
)
if ENGINE not in sys.path:
    sys.path.insert(0, ENGINE)

from template_analyzer import analyze  # noqa: E402
from content_extractor import extract  # noqa: E402
from format_deck import build, SYSTEM_PROMPT, _strip_to_json  # noqa: E402

# Load secrets from a local .env if one exists (dev convenience). override=False
# means real environment variables always win -- so on Render/Docker the values
# set in the dashboard / `-e` flags take precedence and the absent .env is a no-op.
from dotenv import load_dotenv  # noqa: E402

load_dotenv(
    os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), ".env"),
    override=False,
)

# --------------------------------------------------------------------------- #
# Config (all overridable via env)
# --------------------------------------------------------------------------- #
GATE_PASSWORD = os.environ.get("GATE_PASSWORD")          # required to use /format
API_KEY = os.environ.get("ANTHROPIC_API_KEY")            # workspace-scoped key
MODEL = os.environ.get("DECK_MODEL", "claude-sonnet-4-6")

SOFT_BUDGET_USD = float(os.environ.get("SOFT_BUDGET_USD", "4.50"))
PLANNER_MAX_TOKENS = int(os.environ.get("PLANNER_MAX_TOKENS", "6000"))

MAX_UPLOAD_BYTES = int(os.environ.get("MAX_UPLOAD_MB", "20")) * 1024 * 1024
MAX_SLIDES = int(os.environ.get("MAX_SLIDES", "40"))
RATE_PER_MIN = int(os.environ.get("RATE_PER_MIN", "5"))
RATE_PER_DAY = int(os.environ.get("RATE_PER_DAY", "20"))

PPTX_MIME = (
    "application/vnd.openxmlformats-officedocument.presentationml.presentation"
)

# Approximate Anthropic pricing in USD per 1M tokens (input, output). Used only
# for the soft-budget estimate; keep roughly in step with current list prices.
PRICING = {
    "claude-sonnet-4-6": (3.0, 15.0),
    "claude-opus-4-8": (15.0, 75.0),
    "claude-haiku-4-5": (1.0, 5.0),
}
DEFAULT_PRICE = (3.0, 15.0)

# --------------------------------------------------------------------------- #
# In-memory state (best-effort; see budget note below)
# --------------------------------------------------------------------------- #
_lock = threading.Lock()
_hits = defaultdict(deque)  # ip -> deque[float timestamps], last 24h

# NOTE: This monthly cost tally is BEST-EFFORT only. It lives in process memory,
# is approximate (estimated from token usage, not billed amounts), and RESETS ON
# RESTART or on any redeploy/scale event. It is a courtesy throttle, not a real
# spending control. The actual hard cap is the Anthropic Console workspace spend
# limit -- set that to your true monthly ceiling.
_budget = {"month": None, "spent_usd": 0.0}


def _client_ip(request: Request) -> str:
    fwd = request.headers.get("x-forwarded-for")
    if fwd:
        return fwd.split(",")[0].strip()
    return request.client.host if request.client else "unknown"


def _rate_ok(ip: str, now: float) -> bool:
    """Record a hit and report whether the caller is within per-IP limits."""
    dq = _hits[ip]
    while dq and now - dq[0] > 86400:
        dq.popleft()
    in_last_min = sum(1 for t in dq if now - t < 60)
    if in_last_min >= RATE_PER_MIN or len(dq) >= RATE_PER_DAY:
        return False
    dq.append(now)
    return True


def _budget_remaining_usd() -> float:
    month = datetime.now(timezone.utc).strftime("%Y-%m")
    if _budget["month"] != month:  # new month (or first call) -> reset
        _budget["month"] = month
        _budget["spent_usd"] = 0.0
    return SOFT_BUDGET_USD - _budget["spent_usd"]


def _estimate_cost_usd(input_tokens: int, output_tokens: int) -> float:
    pin, pout = PRICING.get(MODEL, DEFAULT_PRICE)
    return input_tokens / 1_000_000 * pin + output_tokens / 1_000_000 * pout


def _sanitize(text: str) -> str:
    """Strip the API key from anything we log or return to the client."""
    if API_KEY and text:
        text = text.replace(API_KEY, "***REDACTED***")
    return text


# --------------------------------------------------------------------------- #
# App
# --------------------------------------------------------------------------- #
logging.basicConfig(level=logging.INFO, stream=sys.stdout)
log = logging.getLogger("deck-formatter")
app = FastAPI(title="deck-formatter (gated)")

PAGE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>deck-formatter</title>
<style>
  body { font: 16px/1.5 system-ui, sans-serif; max-width: 640px; margin: 6vh auto;
         padding: 0 1.5rem; color: #1a1a1a; }
  h1 { font-size: 1.6rem; margin-bottom: .25rem; }
  p.sub { color: #666; margin-top: 0; }
  .field { margin: 1.25rem 0; }
  label { display: block; font-weight: 600; margin-bottom: .35rem; }
  input { width: 100%; box-sizing: border-box; }
  input[type=password] { padding: .5rem; border: 1px solid #ccc; border-radius: 6px; }
  button { font-size: 1rem; font-weight: 600; padding: .6rem 1.4rem; border: 0;
           border-radius: 8px; background: #1a1a1a; color: #fff; cursor: pointer; }
  button:disabled { opacity: .5; cursor: default; }
  #status { margin-top: 1.25rem; min-height: 1.5rem; color: #444; }
  #status.err { color: #b00020; }
  .note { color: #888; font-size: .85rem; }
</style>
</head>
<body>
  <h1>deck-formatter</h1>
  <p class="sub">Restyle a deck to match a reference template. The template's look
  is adopted; your deck's content is preserved.</p>

  <div class="field">
    <label for="password">Access password</label>
    <input id="password" type="password" autocomplete="off"
           placeholder="required">
  </div>
  <div class="field">
    <label for="reference">Reference template (.pptx) — the look</label>
    <input id="reference" type="file" accept=".pptx">
  </div>
  <div class="field">
    <label for="deck">Your deck (.pptx) — the content</label>
    <input id="deck" type="file" accept=".pptx">
  </div>

  <button id="go">Format</button>
  <div id="status"></div>
  <p class="note">Shared demo: limited requests per day and a small monthly budget.
  Max 20 MB and ~40 slides per deck.</p>

<script>
const $ = (id) => document.getElementById(id);
const status = $("status");
function setStatus(msg, isErr) {
  status.textContent = msg;
  status.className = isErr ? "err" : "";
}

$("go").addEventListener("click", async () => {
  const password = $("password").value;
  const reference = $("reference").files[0];
  const deck = $("deck").files[0];
  if (!password) { setStatus("Enter the access password.", true); return; }
  if (!reference || !deck) {
    setStatus("Pick both a reference template and a deck first.", true);
    return;
  }

  const fd = new FormData();
  fd.append("reference", reference);
  fd.append("deck", deck);

  $("go").disabled = true;
  setStatus("Formatting… analyzing, planning, and building your deck.");
  try {
    // Password travels in a header, not in the form body or the URL.
    const res = await fetch("/format", {
      method: "POST",
      headers: { "X-Gate-Password": password },
      body: fd,
    });
    if (!res.ok) {
      const detail = await res.text();
      throw new Error(detail || ("HTTP " + res.status));
    }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "formatted-deck.pptx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    setStatus("Done — your formatted deck downloaded.");
  } catch (e) {
    setStatus("Error: " + e.message, true);
  } finally {
    $("go").disabled = false;
  }
});
</script>
</body>
</html>
"""


@app.get("/", response_class=HTMLResponse)
def index():
    return PAGE


@app.post("/format")
async def format_deck(
    request: Request,
    reference: UploadFile = File(...),
    deck: UploadFile = File(...),
):
    # 0. Server must be configured with both secrets.
    if not GATE_PASSWORD or not API_KEY:
        raise HTTPException(500, "Server is not configured.")

    # 1. Password gate (constant-time compare; never logged).
    supplied = request.headers.get("x-gate-password", "")
    if not hmac.compare_digest(supplied, GATE_PASSWORD):
        raise HTTPException(401, "Invalid or missing access password.")

    ip = _client_ip(request)
    now = time.time()

    # 2. Per-IP rate limit + 3. soft monthly budget (checked together under lock).
    with _lock:
        if not _rate_ok(ip, now):
            raise HTTPException(429, "Rate limit reached. Please try again later.")
        if _budget_remaining_usd() <= 0:
            raise HTTPException(429, "Monthly demo limit reached, try later.")

    # 4. Read uploads and enforce the size cap.
    ref_bytes = await reference.read()
    deck_bytes = await deck.read()
    for name, data in (("reference", ref_bytes), ("deck", deck_bytes)):
        if len(data) > MAX_UPLOAD_BYTES:
            raise HTTPException(
                413, f"{name} exceeds the {MAX_UPLOAD_BYTES // (1024 * 1024)} MB limit."
            )

    workdir = tempfile.mkdtemp(prefix="deckfmt_")
    step = "setup"
    try:
        template_path = os.path.join(workdir, "reference.pptx")
        deck_path = os.path.join(workdir, "deck.pptx")
        media_dir = os.path.join(workdir, "media")
        out_path = os.path.join(workdir, "formatted-deck.pptx")
        with open(template_path, "wb") as fh:
            fh.write(ref_bytes)
        with open(deck_path, "wb") as fh:
            fh.write(deck_bytes)

        # 5. Slide-count cap (also rejects non-.pptx, which won't open).
        try:
            slide_count = len(Presentation(deck_path).slides)
        except Exception:
            raise HTTPException(400, "The deck could not be read as a .pptx file.")
        if slide_count > MAX_SLIDES:
            raise HTTPException(
                413, f"Deck has {slide_count} slides; the limit is {MAX_SLIDES}."
            )

        # 6. analyze -> extract -> plan (bounded) -> build.
        # Each step is labeled so a failure points at the exact stage. The outer
        # handler logs the full traceback (to stdout, which Render captures) and
        # returns the real error type + message -- with the API key scrubbed.
        step = "analyze"
        profile = analyze(template_path)

        step = "extract"
        content = extract(deck_path, media_dir)

        step = "plan"
        from anthropic import Anthropic

        client = Anthropic(api_key=API_KEY)
        user = (
            "TEMPLATE PROFILE:\n"
            + _json(profile)
            + "\n\nCONTENT:\n"
            + _json(content)
            + "\n\nReturn the plan JSON now."
        )
        resp = client.messages.create(
            model=MODEL,
            max_tokens=PLANNER_MAX_TOKENS,  # conservative: bounds per-request cost
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user}],
        )

        # Tally the estimated cost against the soft monthly budget.
        usage = getattr(resp, "usage", None)
        if usage is not None:
            cost = _estimate_cost_usd(usage.input_tokens, usage.output_tokens)
            with _lock:
                _budget_remaining_usd()  # roll month if needed
                _budget["spent_usd"] += cost

        text = "".join(b.text for b in resp.content if b.type == "text")
        plan = _strip_to_json(text)

        step = "build"
        build(template_path, plan, media_dir, out_path)

        # Stream the result, then clean up the temp workdir.
        return FileResponse(
            out_path,
            media_type=PPTX_MIME,
            filename="formatted-deck.pptx",
            background=BackgroundTask(shutil.rmtree, workdir, ignore_errors=True),
        )
    except HTTPException:
        shutil.rmtree(workdir, ignore_errors=True)
        raise
    except Exception as exc:
        shutil.rmtree(workdir, ignore_errors=True)
        tb = _sanitize(traceback.format_exc())
        log.error("FORMAT FAILED at step '%s':\n%s", step, tb)
        # Surface the real error type + message (key scrubbed) instead of a bare 500.
        detail = _sanitize(f"[{step}] {type(exc).__name__}: {exc}")
        raise HTTPException(500, detail)


def _json(obj):
    import json

    return json.dumps(obj, indent=2)
