#!/usr/bin/env python3
"""
document_to_topic_slides.py  -  Turn a huge document (700+ pages) into a PowerPoint on ONE topic.

USAGE (put this file in the same folder as your document):
    python document_to_topic_slides.py                                   # it will ask you questions
    python document_to_topic_slides.py "Sanctuary Messages.pdf" "Baptism"
    python document_to_topic_slides.py "Sanctuary Messages.pdf" "Baptism" --slides 40
    python document_to_topic_slides.py "Sanctuary Messages.pdf" "Baptism" --keywords "immersion,water,Jordan,born again"

INSTALL (once):
    pip install python-pptx pymupdf python-docx anthropic

OPTIONAL BUT RECOMMENDED (much better slide wording):
    Set your Anthropic API key and the script will use Claude to write the slides:
        Windows (cmd):   setx ANTHROPIC_API_KEY "your-key"      (then reopen the terminal)
        Mac/Linux:       export ANTHROPIC_API_KEY="your-key"
    Without a key the script still works: it picks the best sentences from your
    document itself ("extractive" mode).

Supports: .pdf  .docx  .txt
Output  : <topic>_slides.pptx  (saved next to this script)
"""

import argparse
import json
import math
import os
import re
import sys
from collections import Counter

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MODEL = os.environ.get("CLAUDE_MODEL", "claude-sonnet-5-5")

STOPWORDS = set(
    "a an and are as at be but by for from has have he her his i if in into is it its "
    "me my not of on or our she so that the their them then there these they this to "
    "was we were what when which who will with you your about".split()
)

# ----------------------------------------------------------------------------
# 1. READ THE DOCUMENT  ->  list of "pages" (text per page)
# ----------------------------------------------------------------------------

def find_file(folder, name):
    """Find the file in the folder (exact, case-insensitive, or partial match)."""
    exact = os.path.join(folder, name)
    if os.path.isfile(exact):
        return exact
    files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
    low = name.lower()
    for f in files:
        if f.lower() == low:
            return os.path.join(folder, f)
    matches = [f for f in files if low in f.lower()]
    if len(matches) == 1:
        return os.path.join(folder, matches[0])
    if len(matches) > 1:
        print("More than one file matches:", *matches, sep="\n  ")
        sys.exit(1)
    print(f"Could not find '{name}' in {folder}")
    docs = [f for f in files if f.lower().endswith((".pdf", ".docx", ".txt"))]
    print("Documents there:", *docs, sep="\n  ")
    sys.exit(1)


def read_pages(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        try:
            import fitz  # PyMuPDF (fast)
            with fitz.open(path) as doc:
                pages = [p.get_text("text") for p in doc]
        except ImportError:
            from pypdf import PdfReader
            pages = [(p.extract_text() or "") for p in PdfReader(path).pages]
        if sum(len(p) for p in pages) < 100 * max(1, len(pages)):
            print("WARNING: very little text found. This looks like a scanned PDF.\n"
                  "         OCR it first (e.g. with 'ocrmypdf') and run this again.")
        return pages
    if ext == ".docx":
        from docx import Document
        text = "\n".join(p.text for p in Document(path).paragraphs)
        return chunk_text(text)
    if ext == ".txt":
        with open(path, encoding="utf-8", errors="ignore") as f:
            return chunk_text(f.read())
    print("Unsupported file type. Use PDF, DOCX or TXT.")
    sys.exit(1)


def chunk_text(text, size=3000):
    """DOCX/TXT have no pages, so make pseudo-pages (~3000 characters)."""
    pages, cur = [], ""
    for p in text.split("\n"):
        if len(cur) + len(p) > size and cur:
            pages.append(cur)
            cur = ""
        cur += p + "\n"
    if cur.strip():
        pages.append(cur)
    return pages


# ----------------------------------------------------------------------------
# 2. FIND HEADINGS (chapter / sermon titles) and BUILD PASSAGES
# ----------------------------------------------------------------------------

HEADING_WORDS = re.compile(r"^(chapter|part|section|message|sermon|lesson|book)\b", re.I)


def looks_like_heading(line):
    line = line.strip()
    if not (4 <= len(line) <= 90) or line.endswith((".", ",", ";", ":")):
        return False
    if re.fullmatch(r"[\d\s\-–.]+", line):  # page numbers
        return False
    if HEADING_WORDS.match(line):
        return True
    letters = [c for c in line if c.isalpha()]
    if len(letters) >= 4 and sum(c.isupper() for c in letters) / len(letters) > 0.85:
        return True  # ALL CAPS TITLE
    words = line.split()
    if 2 <= len(words) <= 8 and all(w[0].isupper() or w.lower() in STOPWORDS
                                    for w in words if w[0].isalpha()):
        return True  # Title Case Line
    return False


def clean(text):
    text = text.replace("\u00ad", "").replace("\r", "")
    return re.sub(r"-\n(?=[a-z])", "", text)  # re-join hyphenated words


def sentences(text):
    text = re.sub(r"\s+", " ", text).strip()
    parts = re.split(r"(?<=[.!?])[\"')\u201d]?\s+(?=[A-Z\u201c\"'(])", text)
    return [p.strip() for p in parts if len(p.strip()) > 25]


def build_passages(pages, window=5):
    """Split each page into passages of ~5 sentences, remembering page + heading."""
    passages, heading = [], "Introduction"
    for pno, raw in enumerate(pages, start=1):
        lines = [l for l in clean(raw).split("\n") if l.strip()]
        for l in lines[:6]:  # headings normally sit at the top of the page
            if looks_like_heading(l):
                heading = l.strip().title() if l.strip().isupper() else l.strip()
                break
        sents = sentences(" ".join(lines))
        for i in range(0, len(sents), window):
            chunk = sents[i:i + window]
            passages.append({"idx": len(passages), "page": pno, "heading": heading,
                             "sents": chunk, "text": " ".join(chunk)})
    return passages


# ----------------------------------------------------------------------------
# 3. SCORE PASSAGES AGAINST THE TOPIC
# ----------------------------------------------------------------------------

def stem(word):
    word = word.lower()
    return word[:max(4, len(word) - 3)] if len(word) > 5 else word  # baptism -> bapt


def topic_terms(topic, extra):
    words = [w for w in re.findall(r"[A-Za-z']+", topic) if w.lower() not in STOPWORDS]
    core = {stem(w) for w in words}
    side = set()
    for k in extra:
        side.update(stem(w) for w in re.findall(r"[A-Za-z']+", k) if w.lower() not in STOPWORDS)
    return core, side - core, topic.lower()


def score_text(text, core, side, phrase):
    low = text.lower()
    counts = Counter(t for t in re.findall(r"[a-z']+", low) if len(t) > 2)
    s = 0.0
    for weight, group in ((3.0, core), (1.0, side)):
        for st in group:
            n = sum(c for t, c in counts.items() if t.startswith(st))
            if n:
                s += weight * (1 + math.log(n))
    if len(phrase.split()) > 1 and phrase in low:
        s += 4
    return s


def select_clusters(passages, core, side, phrase, n_clusters):
    for p in passages:
        p["score"] = score_text(p["text"], core, side, phrase)
    hits = [p for p in passages if p["score"] > 0]
    if not hits:
        return []
    # merge neighbouring hits (same/next page, same heading) into clusters
    clusters, cur = [], [hits[0]]
    for p in hits[1:]:
        last = cur[-1]
        near = p["page"] - last["page"] <= 1 and p["heading"] == last["heading"]
        if near and sum(len(x["text"]) for x in cur) < 1800:
            cur.append(p)
        else:
            clusters.append(cur)
            cur = [p]
    clusters.append(cur)
    out = [{
        "passages": c,
        "sents": [s for x in c for s in x["sents"]],
        "score": sum(x["score"] for x in c),
        "page_from": c[0]["page"], "page_to": c[-1]["page"],
        "heading": c[0]["heading"],
        "text": " ".join(x["text"] for x in c),
    } for c in clusters]
    out.sort(key=lambda c: c["score"], reverse=True)
    best = out[:n_clusters]
    best.sort(key=lambda c: c["page_from"])  # back into document order
    return best


# ----------------------------------------------------------------------------
# 4. WRITE THE SLIDE CONTENT  (Claude if available, otherwise extractive)
# ----------------------------------------------------------------------------

def get_client():
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key:
        return None
    try:
        import anthropic
        return anthropic.Anthropic(api_key=key)
    except ImportError:
        print("Tip: pip install anthropic   (to use Claude for better slides)")
        return None


def parse_json(text):
    m = re.search(r"\{.*\}", re.sub(r"```(?:json)?", "", text), re.S)
    return json.loads(m.group(0)) if m else None


def llm_slide(client, topic, c):
    prompt = f"""You are building a PowerPoint about "{topic}" from a source document.
Use ONLY the source text below. Do not add outside teaching.

SOURCE (from "{c['heading']}", pages {c['page_from']}-{c['page_to']}):
\"\"\"{c['text'][:6000]}\"\"\"

Return ONLY JSON:
{{"title": "clear slide title, max 8 words",
  "bullets": ["3 to 5 bullets, each under 22 words, faithful to the source"],
  "quote": "one powerful sentence copied EXACTLY from the source, or empty string",
  "relevant": true or false  (false if the text does not really teach about {topic})}}"""
    try:
        r = client.messages.create(model=MODEL, max_tokens=700,
                                   messages=[{"role": "user", "content": prompt}])
        d = parse_json(r.content[0].text)
        return d if d and d.get("bullets") else None
    except Exception as e:
        print(f"   (Claude call failed: {e}) - using extractive mode for this slide")
        return None


def shorten(text, limit):
    text = text.strip()
    if len(text) <= limit:
        return text
    return text[:limit].rsplit(" ", 1)[0].rstrip(",;:- ") + "\u2026"


def extractive_slide(c, core, side, phrase):
    scored = sorted(((score_text(s, core, side, phrase), i, s) for i, s in enumerate(c["sents"])),
                    reverse=True)
    top = sorted(scored[:4], key=lambda x: x[1])  # keep reading order
    best = scored[0][2]
    return {"title": shorten(re.sub(r"^[^A-Za-z]+", "", best), 60),
            "bullets": [shorten(s, 170) for _, _, s in top],
            "quote": best if len(best) < 260 else "", "relevant": True}


def llm_overview(client, topic, slides):
    digest = "\n".join(f"- {s['title']}: {'; '.join(s['bullets'][:2])}" for s in slides)[:7000]
    prompt = f"""These slides were built from a document about "{topic}":
{digest}

Return ONLY JSON:
{{"overview": ["5 bullets previewing what this presentation covers"],
  "takeaways": ["5 concise key takeaways drawn from the slides above"]}}"""
    try:
        r = client.messages.create(model=MODEL, max_tokens=700,
                                   messages=[{"role": "user", "content": prompt}])
        return parse_json(r.content[0].text)
    except Exception:
        return None


# ----------------------------------------------------------------------------
# 5. BUILD THE POWERPOINT
# ----------------------------------------------------------------------------

NAVY = RGBColor(0x14, 0x24, 0x3F)
GOLD = RGBColor(0xC9, 0x9A, 0x2E)
INK = RGBColor(0x22, 0x2B, 0x38)
GREY = RGBColor(0x6B, 0x74, 0x82)
PAPER = RGBColor(0xFA, 0xF8, 0xF3)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "Calibri"


def rect(slide, x, y, w, h, color):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    return shp


def textbox(slide, x, y, w, h, text, size, color, bold=False, italic=False,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size, r.font.bold, r.font.italic = Pt(size), bold, italic
    r.font.color.rgb, r.font.name = color, FONT
    return tb


def bullets_box(slide, x, y, w, h, items, size=22):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(12)
        mark = p.add_run()
        mark.text = "\u25A0  "
        mark.font.size, mark.font.color.rgb, mark.font.name = Pt(size - 8), GOLD, FONT
        r = p.add_run()
        r.text = item
        r.font.size, r.font.color.rgb, r.font.name = Pt(size), INK, FONT


def footer(slide, left, number):
    textbox(slide, Inches(0.8), Inches(6.95), Inches(10), Inches(0.35), left, 11, GREY)
    textbox(slide, Inches(11.6), Inches(6.95), Inches(1.1), Inches(0.35), str(number), 11, GREY,
            align=PP_ALIGN.RIGHT)


def pages_label(c):
    return (f"p. {c['page_from']}" if c["page_from"] == c["page_to"]
            else f"pp. {c['page_from']}\u2013{c['page_to']}")


def build_deck(topic, doc_name, slides, overview, takeaways, quotes, out_path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    count = [0]

    def new(bg=PAPER):
        s = prs.slides.add_slide(blank)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = bg
        count[0] += 1
        return s

    def light_slide(title):
        s = new()
        rect(s, 0, 0, Inches(0.25), Inches(7.5), GOLD)
        textbox(s, Inches(0.8), Inches(0.5), Inches(11.7), Inches(1.2), title, 34, NAVY,
                bold=True, anchor=MSO_ANCHOR.MIDDLE)
        rect(s, Inches(0.8), Inches(1.75), Inches(1.2), Inches(0.05), GOLD)
        return s

    # Title slide
    s = new(NAVY)
    rect(s, Inches(0.8), Inches(2.6), Inches(1.4), Inches(0.08), GOLD)
    textbox(s, Inches(0.8), Inches(2.8), Inches(11.5), Inches(1.5), topic.title(), 54, WHITE, bold=True)
    textbox(s, Inches(0.8), Inches(4.4), Inches(11.5), Inches(0.8),
            f"Insights from {os.path.splitext(doc_name)[0]}", 24, GOLD)

    # Overview
    s = light_slide("Overview")
    bullets_box(s, Inches(0.8), Inches(2.05), Inches(11.7), Inches(4.7), overview, 24)
    footer(s, topic.title(), count[0])

    # Content slides (+ section dividers when the chapter/heading changes)
    last, multiple = None, len({x["heading"] for x in slides}) > 1
    for it in slides:
        if multiple and it["heading"] != last:
            d = new(NAVY)
            textbox(d, Inches(0.8), Inches(2.5), Inches(11.5), Inches(0.5), "SECTION", 16, GOLD, bold=True)
            textbox(d, Inches(0.8), Inches(3.0), Inches(11.5), Inches(1.8), it["heading"], 40, WHITE, bold=True)
            last = it["heading"]
        s = light_slide(it["title"])
        bullets_box(s, Inches(0.8), Inches(2.05), Inches(11.7), Inches(4.7), it["bullets"], 22)
        footer(s, f"{it['heading']}  \u00B7  {pages_label(it)}", count[0])
        s.notes_slide.notes_text_frame.text = (
            f"SOURCE TEXT ({it['heading']}, {pages_label(it)}):\n\n{it['text'][:3000]}")

    # Key quotes (3 per slide)
    for i in range(0, len(quotes), 3):
        s = new(NAVY)
        textbox(s, Inches(0.8), Inches(0.5), Inches(11.5), Inches(0.9),
                "In Their Words" if i == 0 else "In Their Words (continued)", 34, GOLD, bold=True)
        y = 1.6
        for q, ref in quotes[i:i + 3]:
            textbox(s, Inches(0.8), Inches(y), Inches(11.7), Inches(1.2), f"\u201C{q}\u201D", 20, WHITE, italic=True)
            textbox(s, Inches(0.8), Inches(y + 1.3), Inches(11.7), Inches(0.35), f"\u2014 {ref}", 13, GOLD)
            y += 1.8
        footer(s, topic.title(), count[0])

    # Takeaways
    s = light_slide("Key Takeaways")
    bullets_box(s, Inches(0.8), Inches(2.05), Inches(11.7), Inches(4.7), takeaways, 24)
    footer(s, topic.title(), count[0])

    # Sources
    s = light_slide("Where to Read More")
    refs = {}
    for it in slides:
        refs.setdefault(it["heading"], []).append(it)
    lines = [f"{h}  \u2014  {', '.join(pages_label(x) for x in v[:4])}" for h, v in list(refs.items())[:9]]
    bullets_box(s, Inches(0.8), Inches(2.05), Inches(11.7), Inches(4.7), lines, 18)
    footer(s, doc_name, count[0])

    prs.save(out_path)
    return count[0]


# ----------------------------------------------------------------------------
# 6. MAIN
# ----------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Make a PowerPoint on one topic from a huge document.")
    ap.add_argument("filename", nargs="?", help="document name (in the same folder as this script)")
    ap.add_argument("topic", nargs="?", help="topic, e.g. Baptism")
    ap.add_argument("--folder", default=SCRIPT_DIR, help="folder holding the document (default: script folder)")
    ap.add_argument("--slides", type=int, default=30, help="approximate number of slides (default 30)")
    ap.add_argument("--keywords", default="", help="extra related words, comma separated")
    args = ap.parse_args()

    filename = args.filename or input("Document file name (in this folder): ").strip().strip('"')
    topic = args.topic or input("Topic you want slides on: ").strip()
    if not topic:
        sys.exit("Please give a topic.")

    path = find_file(args.folder, filename)
    print(f"Reading {os.path.basename(path)} ...")
    pages = read_pages(path)
    print(f"  {len(pages)} pages read.")

    passages = build_passages(pages)
    extra = [k.strip() for k in args.keywords.split(",") if k.strip()]
    core, side, phrase = topic_terms(topic, extra)

    n_content = max(8, args.slides - 5)  # + title, overview, quotes, takeaways, sources
    candidates = select_clusters(passages, core, side, phrase, int(n_content * 1.4))
    if not candidates:
        sys.exit(f"No mention of '{topic}' found. Try --keywords with related words.")
    print(f"  Found {len(candidates)} relevant sections about '{topic}'.")

    client = get_client()
    print("Writing slides with Claude ..." if client else
          "No ANTHROPIC_API_KEY found - using extractive mode (set a key for better wording).")

    slides = []
    for i, c in enumerate(candidates, 1):
        data = llm_slide(client, topic, c) if client else None
        if data is None:
            data = extractive_slide(c, core, side, phrase)
        if not data.get("relevant", True):
            continue
        c.update(title=data["title"], bullets=data["bullets"][:5], quote=data.get("quote", ""))
        slides.append(c)
        print(f"  [{i}/{len(candidates)}] {c['title']}")

    slides = sorted(slides, key=lambda c: c["score"], reverse=True)[:n_content]
    slides.sort(key=lambda c: c["page_from"])
    if not slides:
        sys.exit("Nothing relevant was found.")

    quotes = [(c["quote"], f"{c['heading']}, {pages_label(c)}") for c in slides
              if 40 < len(c["quote"]) < 260 and c["quote"] in c["text"]]
    quotes = sorted(quotes, key=lambda q: -len(q[0]))[:6]
    quotes.sort(key=lambda q: q[1])

    extra_data = llm_overview(client, topic, slides) if client else None
    step = max(1, len(slides) // 5)
    if extra_data:
        overview, takeaways = extra_data["overview"][:5], extra_data["takeaways"][:5]
    else:
        overview = [s["title"] for s in slides[::step]][:5]
        takeaways = [s["bullets"][0] for s in slides[::step]][:5]

    safe = re.sub(r"[^A-Za-z0-9_-]+", "_", topic).strip("_")
    out = os.path.join(SCRIPT_DIR, f"{safe}_slides.pptx")
    total = build_deck(topic, os.path.basename(path), slides, overview, takeaways, quotes, out)
    print(f"\nDone! {total} slides saved to:\n  {out}")
    print("Tip: each slide's Speaker Notes contain the original text from your document.")


if __name__ == "__main__":
    main()