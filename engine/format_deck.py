"""End-to-end deck reformatter: analyze -> extract -> plan -> build.

Pipeline
--------
1. analyze  the reference template      -> <workdir>/template_profile.json
2. extract  content from the input deck -> <workdir>/content.json  (+ media/)
3. plan     map content onto layouts    -> <workdir>/plan.json
4. build    open the TEMPLATE itself as the base file and add slides using its
            own layouts -- styling is inherited, never copied by hand.

The plan step has two modes (--planner):
  plan : load a plan.json supplied with --plan (deterministic, no LLM).
  api  : call the Anthropic API to produce the plan from profile + content.

Plan schema (what the builder consumes and the API is told to emit):
  {
    "slides": [
      {
        "layout_index": <int, global index from template_profile.layouts>,
        "title": <str|null>,
        "body": [ {"text": <str>, "level": <int>}, ... ],   # -> content placeholder
        "images": [ <filename in media dir>, ... ],
        "notes": <str|null>
      }, ...
    ]
  }

Usage:
  python engine/format_deck.py --template ref.pptx --deck in.pptx --out out.pptx \
      --workdir work --planner plan --plan plan.json
  python engine/format_deck.py --template ref.pptx --deck in.pptx --out out.pptx \
      --workdir work --planner api
"""

import argparse
import json
import os
import sys

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Inches

# Same-dir engine modules (sys.path[0] is engine/ when run as a script).
from template_analyzer import analyze
from content_extractor import extract

DEFAULT_MODEL = "claude-sonnet-4-6"

SYSTEM_PROMPT = """\
You are a presentation designer. You are given (a) a TEMPLATE PROFILE describing \
the available slide layouts of a deck template, and (b) the raw CONTENT extracted \
from a source deck. Produce a PLAN that re-lays the content onto the template.

Return ONLY a JSON object, no prose and no code fences, of the form:
{"slides": [
  {"layout_index": <int>, "title": <string|null>,
   "body": [{"text": <string>, "level": <int 0-4>}],
   "images": [<filename string>], "notes": <string>}
]}

Rules you MUST follow:
- layout_index must be one of the global_index values in the template profile.
- VARY the layouts. Do not put every slide on the same layout; choose the layout \
that fits each slide's role (title, section header, content, two-content, \
picture-with-caption, etc.).
- SPLIT dense slides. If a slide carries too many bullets to read comfortably \
(roughly more than 6), break it into multiple slides with clear titles.
- Carry EVERY image forward by filename. Every image filename present in the \
content must appear in exactly one slide's "images" list. Never drop an image and \
never invent a filename that wasn't provided.
- Add a NOTE of 1-3 sentences to every slide (speaker guidance).
- Write crisp, human copy. Tighten the source wording; keep it concrete.
- NO AI-cliche filler. Never use phrases like "leverage synergies", "in today's \
fast-paced world", "unlock", or "delve". No buzzword padding.
- NO invented facts. Use only information present in the provided content; do not \
add numbers, names, dates, or claims that are not there.
"""


# --------------------------------------------------------------------------- #
# Planning
# --------------------------------------------------------------------------- #
def _strip_to_json(text):
    """Best-effort extraction of a JSON object from a model response."""
    text = text.strip()
    if text.startswith("```"):
        text = text.split("\n", 1)[1] if "\n" in text else text
        if text.endswith("```"):
            text = text[: -3]
        if text.lstrip().startswith("json"):
            text = text.lstrip()[4:]
    start, end = text.find("{"), text.rfind("}")
    if start != -1 and end != -1:
        text = text[start : end + 1]
    return json.loads(text)


def plan_from_api(profile, content, model):
    """Call the Anthropic API to turn profile + content into a plan."""
    from anthropic import Anthropic

    client = Anthropic()  # reads ANTHROPIC_API_KEY from env
    user = (
        "TEMPLATE PROFILE:\n"
        + json.dumps(profile, indent=2)
        + "\n\nCONTENT:\n"
        + json.dumps(content, indent=2)
        + "\n\nReturn the plan JSON now."
    )
    resp = client.messages.create(
        model=model,
        max_tokens=8192,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": user}],
    )
    text = "".join(block.text for block in resp.content if block.type == "text")
    return _strip_to_json(text)


# --------------------------------------------------------------------------- #
# Building
# --------------------------------------------------------------------------- #
_CONTENT_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}


def _flat_layouts(prs):
    """Layouts flattened across masters -- order matches template_analyzer."""
    layouts = []
    for master in prs.slide_masters:
        layouts.extend(master.slide_layouts)
    return layouts


def _clear_slides(prs):
    """Remove any slides the template ships with, keeping masters/layouts/theme.

    Drops both the slide-id entries AND the underlying slide parts/relationships.
    Removing only the id entries leaves orphaned slideN.xml parts in the package,
    which then collide with freshly added slides on save (duplicate zip entries ->
    a corrupt .pptx). A blank template has no slides so this only bites real decks.
    """
    prs_part = prs.part
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        rId = sld_id.get(qn("r:id"))
        if rId:
            prs_part.drop_rel(rId)  # unreference the part so it isn't serialized
        sld_id_lst.remove(sld_id)


def _content_placeholder(slide):
    title = slide.shapes.title
    for ph in slide.placeholders:
        if title is not None and ph == title:
            continue
        if ph.placeholder_format.type in _CONTENT_TYPES:
            return ph
    return None


def _picture_placeholders(slide):
    return [
        ph
        for ph in slide.placeholders
        if ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE
    ]


def _fill_body(placeholder, body):
    tf = placeholder.text_frame
    tf.clear()
    for i, item in enumerate(body):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.text = item.get("text", "")
        para.level = int(item.get("level", 0))


def _set_notes(slide, notes):
    """Write speaker notes if the template supports them. Returns False (without
    raising) when the notes master has no notes placeholder -- some real-world
    templates ship a stripped notes master, and missing notes must never abort
    the build."""
    try:
        tf = slide.notes_slide.notes_text_frame
        if tf is not None:
            tf.text = notes
            return True
    except Exception:
        pass
    return False


def _place_images(slide, images, media_dir):
    pic_phs = _picture_placeholders(slide)
    for i, filename in enumerate(images):
        path = os.path.join(media_dir, filename)
        if not os.path.exists(path):
            print(f"  ! image not found, skipping: {filename}", file=sys.stderr)
            continue
        if i < len(pic_phs):
            pic_phs[i].insert_picture(path)
        else:
            # No (more) picture placeholders -> drop it on the slide directly.
            slide.shapes.add_picture(
                path, Inches(1), Inches(2), height=Inches(4.5)
            )


def build(template_path, plan, media_dir, out_path):
    prs = Presentation(template_path)  # the template IS the base file
    _clear_slides(prs)
    layouts = _flat_layouts(prs)

    for n, spec in enumerate(plan.get("slides", [])):
        layout_index = spec.get("layout_index", 0)
        if not 0 <= layout_index < len(layouts):
            raise ValueError(
                f"slide {n}: layout_index {layout_index} out of range "
                f"(0..{len(layouts) - 1})"
            )
        slide = prs.slides.add_slide(layouts[layout_index])

        title = spec.get("title")
        if title and slide.shapes.title is not None:
            slide.shapes.title.text = title

        body = spec.get("body") or []
        if body:
            ph = _content_placeholder(slide)
            if ph is not None:
                _fill_body(ph, body)
            else:
                print(
                    f"  ! slide {n} (layout {layout_index}) has no content "
                    f"placeholder; {len(body)} body item(s) dropped",
                    file=sys.stderr,
                )

        _place_images(slide, spec.get("images") or [], media_dir)

        notes = spec.get("notes")
        if notes and not _set_notes(slide, notes):
            print(
                f"  ! slide {n}: template notes master has no notes placeholder; "
                f"speaker note dropped",
                file=sys.stderr,
            )

    prs.save(out_path)
    return len(plan.get("slides", []))


# --------------------------------------------------------------------------- #
# Orchestration
# --------------------------------------------------------------------------- #
def _dump(obj, path):
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, indent=2)


def main():
    ap = argparse.ArgumentParser(description="Reformat a deck to match a template.")
    ap.add_argument("--template", required=True, help="reference .pptx (look source)")
    ap.add_argument("--deck", required=True, help="formattable .pptx (content source)")
    ap.add_argument("--out", required=True, help="output .pptx path")
    ap.add_argument("--workdir", required=True, help="dir for json/media intermediates")
    ap.add_argument(
        "--planner",
        choices=["plan", "api"],
        default="plan",
        help="plan: use --plan file; api: call Anthropic",
    )
    ap.add_argument("--plan", help="plan.json (required when --planner plan)")
    args = ap.parse_args()

    os.makedirs(args.workdir, exist_ok=True)
    media_dir = os.path.join(args.workdir, "media")

    # 1. analyze
    print("[1/4] analyze template ...")
    profile = analyze(args.template)
    _dump(profile, os.path.join(args.workdir, "template_profile.json"))

    # 2. extract
    print("[2/4] extract content ...")
    content = extract(args.deck, media_dir)
    _dump(content, os.path.join(args.workdir, "content.json"))

    # 3. plan
    print(f"[3/4] plan ({args.planner}) ...")
    if args.planner == "plan":
        if not args.plan:
            sys.exit("--plan is required when --planner plan")
        with open(args.plan, encoding="utf-8") as fh:
            plan = json.load(fh)
    else:
        model = os.environ.get("DECK_MODEL", DEFAULT_MODEL)
        print(f"      model: {model}")
        plan = plan_from_api(profile, content, model)
    _dump(plan, os.path.join(args.workdir, "plan.json"))

    # 4. build
    print("[4/4] build deck ...")
    n = build(args.template, plan, media_dir, args.out)
    print(f"done -> {args.out} ({n} slide(s))")


if __name__ == "__main__":
    main()
