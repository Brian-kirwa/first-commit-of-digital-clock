#!/usr/bin/env python3
"""
make_slides.py - Build a PowerPoint deck on ONE TOPIC from a very large document.

Put this file in the same folder as your big document (PDF, DOCX or TXT), then run:

    python make_slides.py --file "Sanctuary_Messages.pdf" --topic "Baptism"

Optional:
    --slides 10          number of content slides (default 8)
    --ai                 use Claude to write better slide text (needs ANTHROPIC_API_KEY)
    --also "immersion,rebirth"   extra related words to search for
    --folder "C:/books"  folder holding the file (default: the folder of this script)
    --out "my.pptx"      output file name

If you run it with no arguments it will simply ask you for the file name and topic.

Install once:
    pip install python-pptx pypdf python-docx
    pip install anthropic          (only if you want --ai)
"""

import argparse
import json
import math
import os
import re
import sys
from collections import Counter

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# --------------------------------------------------------------------------
# SETTINGS YOU MAY WANT TO CHANGE
# --------------------------------------------------------------------------
AI_MODEL = "claude-sonnet-5-5"   # model used when you pass --ai
TOP_PASSAGES = 60                # how many best-matching passages to keep
CHUNK_SIZE = 900                 # approx. characters per passage

NAVY = RGBColor(0x1F, 0x2A, 0x44)
GOLD = RGBColor(0xC9, 0xA2, 0x27)
CREAM = RGBColor(0xF7, 0xF5, 0xEF)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREY = RGBColor(0x6B, 0x72, 0x80)
TEXT = RGBColor(0x22, 0x28, 0x33)

SENT_SPLIT = re.compile(r"(?<=[.!?])\s+(?=[A-Z\"'\u201c])")
STOPWORDS = set("""
about above after again against all also and any are because been before being between both but can
could did does doing down during each few for from further had has have having her here hers him his
how into its itself just more most much must not now off once only other our ours out over own same
she should some such than that the their theirs them then there these they this those through too
under until very was were what when where which while who whom why will with would you your yours
shall unto upon thus therefore shall hath thou thee thy
""".split())


# --------------------------------------------------------------------------
# 1. LOAD THE DOCUMENT  (returns a list of (label, text))
# --------------------------------------------------------------------------
def load_pdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:
        sys.exit("Missing package. Run: pip install pypdf")
    reader = PdfReader(path)
    units, empty = [], 0
    total = len(reader.pages)
    for i, page in enumerate(reader.pages, 1):
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        if not text.strip():
            empty += 1
        units.append((f"p. {i}", text))
        if i % 50 == 0:
            print(f"   read {i}/{total} pages...")
    if empty > total * 0.5:
        print("WARNING: most pages have no text. This looks like a scanned PDF; "
              "run OCR on it first (e.g. with ocrmypdf).")
    return units


def load_docx(path):
    try:
        from docx import Document
    except ImportError:
        sys.exit("Missing package. Run: pip install python-docx")
    doc = Document(path)
    units, heading, buf, n = [], "", [], 0

    def flush():
        nonlocal buf, n
        if buf:
            n += 1
            label = heading if heading else f"section {n}"
            units.append((label, "\n".join(buf)))
            buf = []

    for para in doc.paragraphs:
        t = para.text.strip()
        if not t:
            continue
        if para.style is not None and para.style.name.lower().startswith("heading"):
            flush()
            heading = t[:60]
            continue
        buf.append(t)
        if sum(len(b) for b in buf) > 3000:
            flush()
    flush()
    return units


def load_txt(path):
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        text = f.read()
    step = 3000
    return [(f"part {i // step + 1}", text[i:i + step]) for i in range(0, len(text), step)]


def load_document(path):
    """Loads once, then caches the text so later topics start instantly."""
    cache = os.path.join(os.path.dirname(path) or ".",
                         "." + os.path.basename(path) + ".cache.json")
    if os.path.exists(cache) and os.path.getmtime(cache) >= os.path.getmtime(path):
        with open(cache, "r", encoding="utf-8") as f:
            print("Using cached text from a previous run.")
            return [tuple(u) for u in json.load(f)]
    ext = os.path.splitext(path)[1].lower()
    loaders = {".pdf": load_pdf, ".docx": load_docx, ".txt": load_txt, ".md": load_txt}
    if ext not in loaders:
        sys.exit(f"Unsupported file type '{ext}'. Use PDF, DOCX or TXT.")
    units = loaders[ext](path)
    try:
        with open(cache, "w", encoding="utf-8") as f:
            json.dump(units, f)
    except OSError:
        pass
    return units


# --------------------------------------------------------------------------
# 2. SPLIT INTO PASSAGES AND FIND THE ONES ABOUT THE TOPIC
# --------------------------------------------------------------------------
def make_chunks(units, target=CHUNK_SIZE):
    chunks = []
    for label, text in units:
        text = re.sub(r"-\n(\w)", r"\1", text)          # fix hyphenated line breaks
        text = re.sub(r"\s+", " ", text).strip()
        if not text:
            continue
        buf = ""
        for sent in SENT_SPLIT.split(text):
            if buf and len(buf) + len(sent) > target:
                chunks.append({"label": label, "text": buf})
                buf = sent
            else:
                buf = (buf + " " + sent).strip()
        if buf:
            chunks.append({"label": label, "text": buf})
    return chunks


def stem(word):
    """Crude stemmer so 'baptism' also finds baptize, baptized, baptizing..."""
    word = word.lower()
    for suf in ("ization", "ation", "ism", "ising", "izing", "ing", "ize", "ise",
                "ion", "ed", "es", "s", "al"):
        if word.endswith(suf) and len(word) - len(suf) >= 4:
            return word[: -len(suf)]
    return word


def build_patterns(topic, also):
    words = [w for w in re.findall(r"[A-Za-z']+", topic + " " + (also or "").replace(",", " "))
             if w.lower() not in STOPWORDS and len(w) > 2]
    stems = sorted(set(stem(w) for w in words))
    return [re.compile(r"\b" + re.escape(s) + r"\w*", re.I) for s in stems], stems


def rank_chunks(chunks, patterns, top_k):
    scored = []
    for i, c in enumerate(chunks):
        hits = [len(p.findall(c["text"])) for p in patterns]
        total = sum(hits)
        if not total:
            continue
        distinct = sum(1 for h in hits if h)
        words = max(len(c["text"].split()), 1)
        scored.append(((total * (1 + 0.5 * (distinct - 1))) / math.sqrt(words), i))
    scored.sort(reverse=True)
    keep = sorted(i for _, i in scored[:top_k])      # back into document order
    return [chunks[i] for i in keep], len(scored)


# --------------------------------------------------------------------------
# 3A. OFFLINE OUTLINE (no AI): pick the best sentences and group them
# --------------------------------------------------------------------------
def top_keywords(text, exclude, n=3):
    words = [w.lower() for w in re.findall(r"[A-Za-z]{5,}", text)]
    words = [w for w in words if w not in STOPWORDS and stem(w) not in exclude]
    return [w for w, _ in Counter(words).most_common(n)]


def offline_outline(topic, passages, patterns, stems, n_slides, per_slide=4):
    items = []
    for c in passages:
        for s in SENT_SPLIT.split(c["text"]):
            s = s.strip()
            if 50 <= len(s) <= 280 and any(p.search(s) for p in patterns):
                items.append((c["label"], s))
    seen, uniq = set(), []
    for label, s in items:
        key = re.sub(r"\W+", "", s.lower())[:70]
        if key not in seen:
            seen.add(key)
            uniq.append((label, s))
    want = n_slides * per_slide
    if len(uniq) > want:                       # spread evenly across the whole book
        step = len(uniq) / want
        uniq = [uniq[int(i * step)] for i in range(want)]

    slides = []
    for k in range(0, len(uniq), per_slide):
        group = uniq[k:k + per_slide]
        kws = top_keywords(" ".join(s for _, s in group), set(stems))
        title = f"{topic}: " + (", ".join(kws).title() if kws else f"Part {len(slides) + 1}")
        slides.append({
            "title": title,
            "bullets": [f"{s} ({label})" for label, s in group],
            "notes": "Sources: " + ", ".join(sorted(set(l for l, _ in group))),
        })
    return {"title": topic, "subtitle": "Compiled from the source document", "slides": slides}


# --------------------------------------------------------------------------
# 3B. AI OUTLINE (Claude writes proper slide text from the best passages)
# --------------------------------------------------------------------------
def ai_outline(topic, passages, n_slides):
    try:
        import anthropic
    except ImportError:
        raise RuntimeError("pip install anthropic")
    if not os.environ.get("ANTHROPIC_API_KEY"):
        raise RuntimeError("ANTHROPIC_API_KEY is not set")

    excerpts, size = [], 0
    for c in passages:
        piece = f"[{c['label']}] {c['text']}"
        if size + len(piece) > 90000:
            break
        excerpts.append(piece)
        size += len(piece)

    prompt = f"""You are building a PowerPoint presentation on the topic "{topic}" using ONLY the
excerpts below, taken from a large book. Do not add outside teaching.

Return ONLY valid JSON (no markdown fences) in this exact shape:
{{"title": "...", "subtitle": "...",
  "slides": [{{"title": "short slide title",
              "bullets": ["concise point (p. X)", "..."],
              "notes": "speaker notes with fuller explanation and any short quotation"}}]}}

Rules:
- Exactly {n_slides} content slides, in a logical teaching order (definition, purpose, requirements,
  symbolism, practice, application, conclusion - whatever fits the material).
- 3 to 5 bullets per slide, each under 25 words, each ending with its page reference like (p. 123).
- Keep wording faithful to the source; quote briefly where the author's words matter.

EXCERPTS:
{chr(10).join(excerpts)}"""

    client = anthropic.Anthropic()
    msg = client.messages.create(model=AI_MODEL, max_tokens=6000,
                                 messages=[{"role": "user", "content": prompt}])
    text = "".join(b.text for b in msg.content if b.type == "text").strip()
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text)
    return json.loads(text)


# --------------------------------------------------------------------------
# 4. BUILD THE POWERPOINT
# --------------------------------------------------------------------------
def add_text(slide, x, y, w, h, text, size, color, bold=False, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    return tb


def add_bullets(slide, items, x, y, w, h, size, color):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, t in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = t
        r.font.size = Pt(size)
        r.font.color.rgb = color
        p.space_after = Pt(12)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", "342900")
        pPr.set("indent", "-342900")
        bu = etree.SubElement(pPr, qn("a:buChar"))
        bu.set("char", "\u2022")


def rect(slide, x, y, w, h, color):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    return shp


def set_bg(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def build_deck(outline, topic, out_path, sources_summary):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]

    # Title slide
    s = prs.slides.add_slide(blank)
    set_bg(s, NAVY)
    rect(s, 0.9, 3.55, 2.2, 0.08, GOLD)
    add_text(s, 0.9, 1.9, 11.5, 1.6, outline.get("title", topic), 50, WHITE, bold=True)
    add_text(s, 0.9, 3.85, 11.5, 1.0, outline.get("subtitle", ""), 24, CREAM)

    # Content slides
    slides = outline["slides"]
    for n, item in enumerate(slides, 1):
        s = prs.slides.add_slide(blank)
        set_bg(s, CREAM)
        rect(s, 0, 0, 13.333, 1.3, NAVY)
        rect(s, 0, 1.3, 13.333, 0.06, GOLD)
        add_text(s, 0.7, 0.25, 11.9, 0.9, item["title"], 32, WHITE, bold=True)

        bullets = item["bullets"]
        chars = sum(len(b) for b in bullets)
        size = 24 if chars < 450 else 22 if chars < 650 else 20 if chars < 850 else 18
        add_bullets(s, bullets, 0.8, 1.8, 11.8, 4.9, size, TEXT)
        add_text(s, 0.7, 6.95, 9, 0.4, f"{topic}", 12, GREY)
        add_text(s, 11.6, 6.95, 1.1, 0.4, f"{n} / {len(slides)}", 12, GREY, align=PP_ALIGN.RIGHT)
        if item.get("notes"):
            s.notes_slide.notes_text_frame.text = item["notes"]

    # Sources slide
    s = prs.slides.add_slide(blank)
    set_bg(s, NAVY)
    add_text(s, 0.9, 0.8, 11.5, 1.0, "Sources", 40, WHITE, bold=True)
    rect(s, 0.9, 1.75, 1.5, 0.07, GOLD)
    add_bullets(s, sources_summary, 0.9, 2.2, 11.5, 4.0, 20, CREAM)

    prs.save(out_path)


# --------------------------------------------------------------------------
# 5. MAIN
# --------------------------------------------------------------------------
def resolve_file(folder, name):
    candidates = [name] + [name + e for e in (".pdf", ".docx", ".txt")]
    for c in candidates:
        p = os.path.join(folder, c)
        if os.path.isfile(p):
            return p
    here = [f for f in os.listdir(folder) if f.lower().endswith((".pdf", ".docx", ".txt"))]
    sys.exit(f"Could not find '{name}' in {folder}.\nFiles I can read there: {here}")


def main():
    ap = argparse.ArgumentParser(description="Create PowerPoint slides on a topic from a large document.")
    ap.add_argument("--file", help="document file name (inside the folder)")
    ap.add_argument("--topic", help="topic, e.g. Baptism")
    ap.add_argument("--folder", default=os.path.dirname(os.path.abspath(__file__)))
    ap.add_argument("--slides", type=int, default=8)
    ap.add_argument("--also", default="", help="comma-separated related words to search for")
    ap.add_argument("--ai", action="store_true", help="use Claude to write the slide text")
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    file_name = args.file or input("Document file name (in this folder): ").strip().strip('"')
    topic = args.topic or input("Topic for the slides (e.g. Baptism): ").strip()
    if not file_name or not topic:
        sys.exit("File name and topic are both required.")

    path = resolve_file(args.folder, file_name)
    print(f"Reading {os.path.basename(path)} ...")
    units = load_document(path)
    chunks = make_chunks(units)
    print(f"   {len(units)} pages/sections, {len(chunks)} passages.")

    patterns, stems = build_patterns(topic, args.also)
    print(f"Searching for: {', '.join(stems)}*")
    passages, matched = rank_chunks(chunks, patterns, TOP_PASSAGES)
    if not passages:
        sys.exit(f"Nothing found about '{topic}'. Try --also with related words.")
    print(f"   {matched} matching passages; using the best {len(passages)}.")

    outline = None
    if args.ai:
        try:
            print("Asking Claude to write the slides ...")
            outline = ai_outline(topic, passages, args.slides)
        except Exception as e:
            print(f"AI step failed ({e}). Falling back to offline mode.")
    if outline is None:
        outline = offline_outline(topic, passages, patterns, stems, args.slides)
    if not outline["slides"]:
        sys.exit("Found passages but could not form slides. Try --ai or --also.")

    labels = [c["label"] for c in passages]
    sources = [f"Document: {os.path.basename(path)}",
               f"Passages drawn from: {labels[0]} to {labels[-1]}",
               f"{matched} passages mentioned the topic across the document"]

    out = args.out or f"{re.sub(r'[^A-Za-z0-9]+', '_', topic).strip('_')}_slides.pptx"
    out = os.path.join(args.folder, out) if not os.path.isabs(out) else out
    build_deck(outline, topic, out, sources)
    print(f"\nDone! Saved: {out}")


if __name__ == "__main__":
    main()