#!/usr/bin/env python3
"""
youtube_to_pdf_transcript.py  -  YouTube link  ->  PDF transcript (saved next to this script)

USAGE:
    python youtube_to_pdf_transcript.py                      # asks you for the link
    python youtube_to_pdf_transcript.py "https://www.youtube.com/watch?v=XXXXXXXXXXX"
    python youtube_to_pdf_transcript.py URL --lang sw        # spoken language (en, sw, fr ...)
    python youtube_to_pdf_transcript.py URL --whisper        # skip captions, transcribe the audio
    python youtube_to_pdf_transcript.py URL --model small    # Whisper size: tiny/base/small/medium/large-v3
    python youtube_to_pdf_transcript.py URL --no-timestamps

INSTALL (once):
    pip install yt-dlp youtube-transcript-api faster-whisper reportlab

HOW IT WORKS:
    1. FAST PATH  - if the video has captions (manual or auto-generated), they are downloaded
                    in seconds.
    2. FALLBACK   - if there are no captions (or you use --whisper), the audio is downloaded
                    and transcribed on your own computer with Whisper (free, no API key).
                    Slower: roughly real-time on a normal laptop with the 'base' model.
"""

import argparse
import html
import os
import re
import sys
import tempfile
from datetime import datetime

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))


# ----------------------------------------------------------------------------
# 1. VIDEO INFO
# ----------------------------------------------------------------------------

def video_id_from_url(url):
    m = re.search(r"(?:v=|youtu\.be/|shorts/|embed/|live/)([A-Za-z0-9_-]{11})", url)
    if m:
        return m.group(1)
    if re.fullmatch(r"[A-Za-z0-9_-]{11}", url.strip()):
        return url.strip()
    sys.exit("That does not look like a YouTube link.")


def get_info(url):
    try:
        import yt_dlp
        with yt_dlp.YoutubeDL({"quiet": True, "no_warnings": True, "skip_download": True}) as ydl:
            i = ydl.extract_info(url, download=False)
        return {"title": i.get("title") or "YouTube video", "channel": i.get("uploader") or "",
                "duration": i.get("duration") or 0, "date": i.get("upload_date") or ""}
    except Exception as e:
        print(f"  (could not read video details: {e})")
        return {"title": "YouTube video", "channel": "", "duration": 0, "date": ""}


# ----------------------------------------------------------------------------
# 2a. CAPTIONS (fast)
# ----------------------------------------------------------------------------

def fetch_captions(video_id, lang):
    """Returns list of (start_seconds, text) or None."""
    try:
        from youtube_transcript_api import YouTubeTranscriptApi
    except ImportError:
        print("  youtube-transcript-api is not installed; skipping captions.")
        return None
    langs = [lang] if lang else ["en", "en-US", "en-GB"]
    try:
        try:  # newer versions (1.x)
            api = YouTubeTranscriptApi()
            try:
                data = api.fetch(video_id, languages=langs)
            except Exception:
                # any language available (e.g. sermon in Swahili with auto captions)
                tl = api.list(video_id)
                first = next(iter(tl))
                data = first.fetch()
            return [(float(s.start), s.text) for s in data]
        except AttributeError:  # older versions (0.x)
            try:
                data = YouTubeTranscriptApi.get_transcript(video_id, languages=langs)
            except Exception:
                tl = YouTubeTranscriptApi.list_transcripts(video_id)
                data = next(iter(tl)).fetch()
            return [(float(s["start"]), s["text"]) for s in data]
    except Exception as e:
        print(f"  No captions available ({type(e).__name__}).")
        return None


# ----------------------------------------------------------------------------
# 2b. WHISPER (works on any video with speech)
# ----------------------------------------------------------------------------

def whisper_transcribe(url, lang, model_size):
    try:
        import yt_dlp
        from faster_whisper import WhisperModel
    except ImportError:
        sys.exit("Install the tools first:  pip install yt-dlp faster-whisper")

    with tempfile.TemporaryDirectory() as tmp:
        print("  Downloading audio ...")
        opts = {"format": "bestaudio[ext=m4a]/bestaudio/best", "quiet": True, "no_warnings": True,
                "outtmpl": os.path.join(tmp, "audio.%(ext)s")}
        with yt_dlp.YoutubeDL(opts) as ydl:
            ydl.download([url])
        audio = os.path.join(tmp, os.listdir(tmp)[0])

        print(f"  Loading Whisper model '{model_size}' (first time downloads it) ...")
        model = WhisperModel(model_size, device="auto", compute_type="auto")
        print("  Transcribing - this can take a while for long videos ...")
        segments, info = model.transcribe(audio, language=lang or None, vad_filter=True)
        print(f"  Detected language: {info.language}")
        out, last = [], -1
        for seg in segments:
            out.append((float(seg.start), seg.text.strip()))
            minute = int(seg.end // 60)
            if minute != last:
                print(f"    ... {minute} min transcribed", end="\r")
                last = minute
        print()
        return out


# ----------------------------------------------------------------------------
# 3. TURN LINES INTO READABLE PARAGRAPHS
# ----------------------------------------------------------------------------

NOISE = re.compile(r"\[(?:music|applause|laughter|silence|\u266a)[^\]]*\]|\u266a+", re.I)


def make_paragraphs(lines, gap=15, max_chars=650):
    """lines: [(start, text)] -> [(start, paragraph_text)]"""
    paras, cur, cur_start, prev = [], "", 0.0, None
    for start, text in lines:
        text = NOISE.sub("", text.replace("\n", " ")).replace(">>", "").strip()
        text = re.sub(r"\s+", " ", text)
        if not text:
            continue
        new_para = False
        if cur:
            long_pause = prev is not None and start - prev > gap
            # captions often have no punctuation, so also split when a paragraph gets very long
            too_long = (len(cur) > max_chars and re.search(r"[.!?\u201d\"']$", cur)) or len(cur) > max_chars * 1.5
            new_para = long_pause or too_long
        if new_para:
            paras.append((cur_start, cur))
            cur = ""
        if not cur:
            cur_start = start
        cur = f"{cur} {text}".strip()
        prev = start
    if cur:
        paras.append((cur_start, cur))
    return paras


def stamp(sec):
    sec = int(sec)
    h, m, s = sec // 3600, (sec % 3600) // 60, sec % 60
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


# ----------------------------------------------------------------------------
# 4. WRITE THE PDF
# ----------------------------------------------------------------------------

def pick_font():
    """Use a Unicode font if one exists on this computer (for accents etc.)."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    candidates = [
        ("DejaVuSans", "DejaVuSans-Bold",
         ["C:/Windows/Fonts/segoeui.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
          "/Library/Fonts/Arial Unicode.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf"],
         ["C:/Windows/Fonts/segoeuib.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
          "/Library/Fonts/Arial Unicode.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"]),
    ]
    for reg_name, bold_name, regs, bolds in candidates:
        r = next((p for p in regs if os.path.exists(p)), None)
        b = next((p for p in bolds if os.path.exists(p)), None)
        if r:
            try:
                pdfmetrics.registerFont(TTFont("TX", r))
                pdfmetrics.registerFont(TTFont("TX-B", b or r))
                return "TX", "TX-B"
            except Exception:
                pass
    return "Helvetica", "Helvetica-Bold"


def safe_filename(title):
    name = re.sub(r'[\\/:*?"<>|]+', " ", title)
    name = re.sub(r"\s+", " ", name).strip()[:90]
    return name or "transcript"


def build_pdf(path, info, url, paragraphs, method, timestamps):
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import HRFlowable, Paragraph, SimpleDocTemplate, Spacer

    font, bold = pick_font()
    esc = lambda t: html.escape(t, quote=False)

    title = ParagraphStyle("t", fontName=bold, fontSize=20, leading=25, textColor=colors.HexColor("#14243F"),
                           spaceAfter=6)
    meta = ParagraphStyle("m", fontName=font, fontSize=9.5, leading=14, textColor=colors.HexColor("#6B7482"))
    body = ParagraphStyle("b", fontName=font, fontSize=11, leading=17, alignment=TA_LEFT, spaceAfter=9)

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(font, 8.5)
        canvas.setFillColor(colors.HexColor("#6B7482"))
        canvas.drawRightString(A4[0] - 22 * mm, 12 * mm, f"Page {doc.page}")
        canvas.drawString(22 * mm, 12 * mm, info["title"][:80])
        canvas.restoreState()

    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=22 * mm, rightMargin=22 * mm,
                            topMargin=20 * mm, bottomMargin=22 * mm, title=f"Transcript - {info['title']}")
    story = [Paragraph(esc(info["title"]), title)]
    bits = []
    if info["channel"]:
        bits.append(f"Channel: {esc(info['channel'])}")
    if info["duration"]:
        bits.append(f"Length: {stamp(info['duration'])}")
    bits.append(f"Source: <link href='{esc(url)}' color='#2557A7'>{esc(url)}</link>")
    bits.append(f"Transcribed {datetime.now():%d %b %Y} ({method})")
    story += [Paragraph("<br/>".join(bits), meta), Spacer(1, 8),
              HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#C99A2E")), Spacer(1, 12)]

    for start, text in paragraphs:
        prefix = f"<font color='#C99A2E' size='9'><b>[{stamp(start)}]</b></font>&nbsp;&nbsp;" if timestamps else ""
        story.append(Paragraph(prefix + esc(text), body))

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


# ----------------------------------------------------------------------------
# 5. MAIN
# ----------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Transcribe a YouTube video into a PDF.")
    ap.add_argument("url", nargs="?", help="YouTube link")
    ap.add_argument("--lang", default="", help="spoken language code, e.g. en, sw, fr (default: auto)")
    ap.add_argument("--whisper", action="store_true", help="skip captions and transcribe the audio")
    ap.add_argument("--model", default="base", help="Whisper model size (tiny/base/small/medium/large-v3)")
    ap.add_argument("--no-timestamps", action="store_true", help="leave out [mm:ss] markers")
    args = ap.parse_args()

    url = (args.url or input("Paste the YouTube link: ")).strip().strip('"')
    vid = video_id_from_url(url)
    url = f"https://www.youtube.com/watch?v={vid}"

    print("Reading video details ...")
    info = get_info(url)
    print(f"  {info['title']}")

    lines, method = None, ""
    if not args.whisper:
        print("Looking for captions ...")
        lines = fetch_captions(vid, args.lang)
        method = "YouTube captions"
    if not lines:
        print("Transcribing the audio with Whisper ...")
        lines = whisper_transcribe(url, args.lang, args.model)
        method = f"Whisper '{args.model}' speech recognition"

    paragraphs = make_paragraphs(lines)
    if not paragraphs:
        sys.exit("No speech could be transcribed.")

    out = os.path.join(SCRIPT_DIR, safe_filename(info["title"]) + " - transcript.pdf")
    build_pdf(out, info, url, paragraphs, method, not args.no_timestamps)
    words = sum(len(t.split()) for _, t in paragraphs)
    print(f"\nDone! {words:,} words saved to:\n  {out}")
    


if __name__ == "__main__":
    main()