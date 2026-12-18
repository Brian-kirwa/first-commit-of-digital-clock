#!/usr/bin/env python3
"""
pdf_topic_to_pptx.py
--------------------
Put this file in the SAME folder as your big PDF (700+ pages is fine).
Give it the PDF's file name and a topic (e.g. "Baptism") and it builds a
PowerPoint containing EVERY passage in the PDF that talks about that topic,
word-for-word (not summarised), grouped by chapter/sermon and tagged with the
page number it came from.

Install once:
    pip install pymupdf python-pptx

Usage (interactive - it will ask you):
    python pdf_topic_to_pptx.py

Usage (one line):
    python pdf_topic_to_pptx.py "Sanctuary Message.pdf" "Baptism"

Useful options:
    --keywords "baptize, baptized, immersion, water baptism"   extra search words
    --context 1        also include 1 paragraph before/after each hit (default 0)
    --min-hits 1       a paragraph needs at least this many keyword hits (default 1)
    --font 24          body font size (default 24)
    --max-chars 750    max characters of text on one slide (default 750)
    --out MyFile.pptx  output name (default: <topic>_slides.pptx)
"""

import argparse
import re
import sys
from pathlib import Path

try:
    import pymupdf as fitz          # newer PyMuPDF
except ImportError:                  # older PyMuPDF
    import fitz

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# ----------------------------------------------------------------- styling --
NAVY = RGBColor(0x1F, 0x2A, 0x44)
GOLD = RGBColor(0xC8, 0x9B, 0x3C)
CREAM = RGBColor(0xFA, 0xF7, 0xF0)
INK = RGBColor(0x22, 0x22, 0x22)
GREY = RGBColor(0x77, 0x77, 0x77)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEAD_FONT = "Georgia"
BODY_FONT = "Calibri"


# ------------------------------------------------------- 1. read the PDF -----
def clean(text: str) -> str:
    text = text.replace("\u00ad", "")                 # soft hyphens
    text = re.sub(r"-\n(?=[a-z])", "", text)          # re-join hyphenated words
    text = re.sub(r"\s*\n\s*", " ", text)             # line breaks -> spaces
    return re.sub(r"\s{2,}", " ", text).strip()


def load_paragraphs(pdf_path: Path):
    """Return (paragraphs, chapters).
    paragraphs: list of dicts {text, page}
    chapters:   list of (start_page, title) from the PDF bookmarks (if any)
    """
    doc = fitz.open(pdf_path)
    paragraphs = []
    total_chars = 0

    for page_no, page in enumerate(doc, start=1):
        # "blocks" are paragraph-like chunks, already in reading order
        for b in page.get_text("blocks", sort=True):
            if b[6] != 0:                              # skip images
                continue
            txt = clean(b[4])
            if len(txt) < 3 or re.fullmatch(r"\d{1,4}", txt):   # blanks / page numbers
                continue
            total_chars += len(txt)
            paragraphs.append({"text": txt, "page": page_no})

    if total_chars < 200:
        sys.exit(
            "\n!! This PDF has almost no readable text - it is probably a scanned "
            "image.\n   Run OCR first (e.g. `pip install ocrmypdf` then "
            "`ocrmypdf in.pdf out.pdf`) and try again."
        )

    # chapter names from bookmarks (level 1 and 2)
    chapters = sorted(
        {(p, t.strip()) for lvl, t, p in doc.get_toc() if lvl <= 2 and p > 0}
    )
    return paragraphs, chapters


def guess_chapters_from_text(paragraphs):
    """Fallback when the PDF has no bookmarks: look for 'Chapter 5', 'Sermon 12', etc."""
    pat = re.compile(r"^(chapter|sermon|message|part|section)\s+[\dIVXLC]+\b.{0,80}$", re.I)
    found = []
    for p in paragraphs:
        if len(p["text"]) <= 90 and pat.match(p["text"]):
            found.append((p["page"], p["text"]))
    return sorted(set(found))


def chapter_for_page(page, chapters):
    title = None
    for start, t in chapters:
        if start <= page:
            title = t
        else:
            break
    return title or "Document"


# ------------------------------------------------- 2. find the topic text ----
def stem(word: str) -> str:
    """Crude stemmer so 'baptism' also matches baptize / baptized / baptizing / baptist."""
    w = word.lower()
    for suf in ("ization", "ations", "ation", "ism", "ize", "ized", "izing",
                "ing", "ed", "es", "s"):
        if w.endswith(suf) and len(w) - len(suf) >= 4:
            return w[: -len(suf)]
    return w


def build_pattern(topic: str, extra: str):
    terms = [t.strip() for t in re.split(r"[,;]", f"{topic},{extra}") if t.strip()]
    parts = []
    for term in terms:
        words = term.split()
        if len(words) == 1:
            parts.append(r"\b" + re.escape(stem(words[0])) + r"\w*")
        else:                                   # phrase: stem each word
            parts.append(r"\b" + r"\W+".join(re.escape(stem(w)) + r"\w*" for w in words))
    return re.compile("|".join(parts), re.I), terms


def find_passages(paragraphs, pattern, context, min_hits):
    hit_idx = [i for i, p in enumerate(paragraphs)
               if len(pattern.findall(p["text"])) >= min_hits]
    keep = set()
    for i in hit_idx:
        for j in range(i - context, i + context + 1):
            if 0 <= j < len(paragraphs):
                keep.add(j)
    return sorted(keep), set(hit_idx)


# ----------------------------------------------------- 3. build the slides ---
def split_text(text: str, limit: int):
    """Split a long paragraph into chunks <= limit chars, at sentence ends."""
    if len(text) <= limit:
        return [text]
    sentences = re.split(r"(?<=[.!?\"”’])\s+", text)
    chunks, cur = [], ""
    for s in sentences:
        while len(s) > limit:                              # very long sentence
            cut = s.rfind(" ", 0, limit)
            cut = cut if cut > 0 else limit
            if cur:
                chunks.append(cur); cur = ""
            chunks.append(s[:cut]); s = s[cut:].strip()
        if len(cur) + len(s) + 1 <= limit:
            cur = f"{cur} {s}".strip()
        else:
            chunks.append(cur); cur = s
    if cur:
        chunks.append(cur)
    return chunks


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_text(slide, text, x, y, w, h, size, color, font=BODY_FONT, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size, r.font.bold, r.font.name = Pt(size), bold, font
    r.font.color.rgb = color
    return tb


def add_highlighted(tf_paragraph, text, pattern, size, font=BODY_FONT):
    """Write text; keyword matches are bold + gold."""
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = tf_paragraph.add_run(); r.text = text[pos:m.start()]
            r.font.size, r.font.name = Pt(size), font; r.font.color.rgb = INK
        r = tf_paragraph.add_run(); r.text = m.group(0)
        r.font.size, r.font.name, r.font.bold = Pt(size), font, True
        r.font.color.rgb = RGBColor(0xA8, 0x6F, 0x00)
        pos = m.end()
    if pos < len(text):
        r = tf_paragraph.add_run(); r.text = text[pos:]
        r.font.size, r.font.name = Pt(size), font; r.font.color.rgb = INK


def build_deck(topic, terms, paragraphs, chapters, keep, hits, pattern, args, out):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    W, H = prs.slide_width, prs.slide_height

    # group kept paragraphs by chapter
    groups = {}
    for i in keep:
        p = paragraphs[i]
        groups.setdefault(chapter_for_page(p["page"], chapters), []).append(i)

    # --- title slide
    s = prs.slides.add_slide(blank); set_bg(s, NAVY)
    add_text(s, topic.upper(), Inches(0.8), Inches(2.4), W - Inches(1.6), Inches(1.6),
             54, WHITE, HEAD_FONT, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    bar = s.shapes.add_shape(1, Inches(5.9), Inches(4.1), Inches(1.5), Inches(0.06))
    bar.fill.solid(); bar.fill.fore_color.rgb = GOLD; bar.line.fill.background()
    add_text(s, f"Passages from: {args.pdf_name}", Inches(0.8), Inches(4.4),
             W - Inches(1.6), Inches(0.6), 20, GOLD, BODY_FONT, False, PP_ALIGN.CENTER)
    add_text(s, f"{len(hits)} paragraphs found in {len(groups)} section(s)",
             Inches(0.8), Inches(5.0), W - Inches(1.6), Inches(0.5), 16,
             RGBColor(0xCC, 0xCC, 0xCC), BODY_FONT, False, PP_ALIGN.CENTER)

    slide_count = 1
    for chapter, idxs in groups.items():
        # --- section divider
        s = prs.slides.add_slide(blank); set_bg(s, NAVY)
        pages = sorted({paragraphs[i]["page"] for i in idxs})
        add_text(s, chapter, Inches(0.8), Inches(2.5), W - Inches(1.6), Inches(1.8),
                 38, WHITE, HEAD_FONT, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        rng = f"page {pages[0]}" if len(pages) == 1 else f"pages {pages[0]}–{pages[-1]}"
        add_text(s, f"{rng}  •  {len(idxs)} passage(s)", Inches(0.8), Inches(4.4),
                 W - Inches(1.6), Inches(0.5), 18, GOLD)
        slide_count += 1

        # --- content slides: pack paragraphs until the slide is "full"
        batch, used = [], 0

        def flush():
            nonlocal batch, used, slide_count
            if not batch:
                return
            s = prs.slides.add_slide(blank); set_bg(s, CREAM)
            band = s.shapes.add_shape(1, 0, 0, W, Inches(0.95))
            band.fill.solid(); band.fill.fore_color.rgb = NAVY; band.line.fill.background()
            add_text(s, f"{topic} — {chapter}"[:95], Inches(0.6), Inches(0.12),
                     W - Inches(1.2), Inches(0.7), 24, WHITE, HEAD_FONT, True,
                     PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
            tb = s.shapes.add_textbox(Inches(0.7), Inches(1.25), W - Inches(1.4), Inches(5.3))
            tf = tb.text_frame; tf.word_wrap = True
            for n, (txt, is_hit, pg) in enumerate(batch):
                para = tf.paragraphs[0] if n == 0 else tf.add_paragraph()
                para.space_after = Pt(12)
                add_highlighted(para, txt, pattern, args.font)
            pgs = sorted({b[2] for b in batch})
            label = f"p. {pgs[0]}" if len(pgs) == 1 else f"pp. {pgs[0]}–{pgs[-1]}"
            add_text(s, f"{args.pdf_name}  |  {label}", Inches(0.6), Inches(6.9),
                     W - Inches(1.2), Inches(0.4), 12, GREY)
            batch, used = [], 0
            slide_count += 1

        for i in idxs:
            p = paragraphs[i]
            for chunk in split_text(p["text"], args.max_chars):
                if used + len(chunk) > args.max_chars and batch:
                    flush()
                batch.append((chunk, i in hits, p["page"]))
                used += len(chunk)
        flush()

    prs.save(out)
    return slide_count


# ------------------------------------------------------------------ main ----
def main():
    ap = argparse.ArgumentParser(description="Build a PowerPoint of every passage about a topic in a big PDF.")
    ap.add_argument("pdf", nargs="?", help="PDF file name (in the same folder as this script)")
    ap.add_argument("topic", nargs="?", help='Topic, e.g. "Baptism"')
    ap.add_argument("--keywords", default="", help="extra comma-separated search words/phrases")
    ap.add_argument("--context", type=int, default=0, help="paragraphs of context around each hit")
    ap.add_argument("--min-hits", type=int, default=1)
    ap.add_argument("--font", type=int, default=24)
    ap.add_argument("--max-chars", type=int, default=750)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    folder = Path(__file__).resolve().parent
    pdf_name = args.pdf or input("PDF file name (in this folder): ").strip().strip('"')
    topic = args.topic or input("Topic (e.g. Baptism): ").strip()

    pdf_path = Path(pdf_name)
    if not pdf_path.is_absolute():
        pdf_path = folder / pdf_name
    if not pdf_path.exists():                                     # try without/with .pdf
        alt = pdf_path.with_suffix(".pdf")
        if alt.exists():
            pdf_path = alt
        else:
            pdfs = "\n  ".join(p.name for p in folder.glob("*.pdf")) or "(none)"
            sys.exit(f"\nCannot find '{pdf_name}' in {folder}\nPDFs here:\n  {pdfs}")
    args.pdf_name = pdf_path.name

    print(f"Reading {pdf_path.name} ... (large files take a minute)")
    paragraphs, chapters = load_paragraphs(pdf_path)
    if not chapters:
        chapters = guess_chapters_from_text(paragraphs)
    print(f"  {len(paragraphs):,} paragraphs, {len(chapters)} chapter markers found")

    pattern, terms = build_pattern(topic, args.keywords)
    print(f"Searching for: {', '.join(terms)}  (plus related word forms)")
    keep, hits = find_passages(paragraphs, pattern, args.context, args.min_hits)
    if not hits:
        sys.exit("No passages found. Try --keywords with other words for the topic.")

    out = folder / (args.out or f"{re.sub(r'[^A-Za-z0-9]+', '_', topic).strip('_')}_slides.pptx")
    n = build_deck(topic, terms, paragraphs, chapters, keep, hits, pattern, args, out)
    print(f"\nDone! {len(hits)} matching paragraphs -> {n} slides\nSaved: {out}")


if __name__ == "__main__":
    main()