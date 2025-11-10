#!/usr/bin/env python3

import argparse
import os
import sys

# External libs
try:
    import pyttsx3
    from PyPDF2 import PdfReader
    from pptx import Presentation
except Exception as e:
    print("Missing dependency:", e)
    print("Run: pip install pyttsx3 PyPDF2 python-pptx")
    sys.exit(1)


def extract_text_from_pdf(path, page_range=None):
    text_chunks = []
    reader = PdfReader(path)
    num_pages = len(reader.pages)
    start, end = 0, num_pages - 1
    if page_range:
        start, end = page_range
        start = max(0, start)
        end = min(num_pages - 1, end)
    for i in range(start, end + 1):
        page = reader.pages[i]
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        if text.strip():
            text_chunks.append(f"\n\n--- Page {i+1} ---\n\n" + text)
    return "\n".join(text_chunks)


def extract_text_from_pptx(path, slide_range=None):
    prs = Presentation(path)
    num_slides = len(prs.slides)
    start, end = 0, num_slides - 1
    if slide_range:
        start, end = slide_range
        start = max(0, start)
        end = min(num_slides - 1, end)
    text_chunks = []
    for i in range(start, end + 1):
        slide = prs.slides[i]
        slide_text = []
        for shape in slide.shapes:
            # text frame (regular text)
            if hasattr(shape, "text"):
                txt = shape.text.strip()
                if txt:
                    slide_text.append(txt)
            # nested text frames (like in placeholders)
            if hasattr(shape, "text_frame") and shape.text_frame:
                t = shape.text_frame.text.strip()
                if t:
                    slide_text.append(t)
        if slide_text:
            text_chunks.append(f"\n\n--- Slide {i+1} ---\n\n" + "\n".join(slide_text))
    return "\n".join(text_chunks)


def extract_text_from_txt(path):
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        return f.read()


def init_tts(rate=None, volume=None, voice_index=None):
    engine = pyttsx3.init()
    # rate
    if rate is not None:
        engine.setProperty("rate", rate)
    if volume is not None:
        engine.setProperty("volume", max(0.0, min(1.0, volume)))
    # set voice if requested
    voices = engine.getProperty("voices")
    if voice_index is not None:
        try:
            engine.setProperty("voice", voices[voice_index].id)
        except Exception:
            pass
    return engine


def choose_voice_demo():
    """Print available voices for the system (index -> name)."""
    engine = pyttsx3.init()
    voices = engine.getProperty("voices")
    print("Available voices:")
    for i, v in enumerate(voices):
        print(i, "-", getattr(v, "name", "unknown"), "| id:", getattr(v, "id", "n/a"))
    engine.stop()


def main():
    parser = argparse.ArgumentParser(description="Read PDFs/PPTX/TXT aloud.")
    parser.add_argument("file", help="Path to file (pdf, pptx, txt).")
    parser.add_argument("--start", type=int, help="Start page/slide (1-based).")
    parser.add_argument("--end", type=int, help="End page/slide (1-based).")
    parser.add_argument("--rate", type=int, default=160, help="Speech rate (words per minute). Default 160.")
    parser.add_argument("--volume", type=float, help="Volume 0.0-1.0")
    parser.add_argument("--voice", type=int, help="Voice index (run --list-voices to see indices).")
    parser.add_argument("--list-voices", action="store_true", help="List available TTS voices and exit.")
    parser.add_argument("--save", metavar="OUTFILE", help="Save audio to file (e.g. out.mp3 or out.wav).")
    parser.add_argument("--lang-note", action="store_true", help="Show note about OCR for scanned PDFs.")
    args = parser.parse_args()

    if args.list_voices:
        choose_voice_demo()
        return

    if args.lang_note:
        print("If your PDF is scanned (images), use OCR (pytesseract + pdf2image) to get text.")
        return

    path = args.file
    if not os.path.isfile(path):
        print("File not found:", path)
        sys.exit(1)

    _, ext = os.path.splitext(path)
    ext = ext.lower()

    page_range = None
    if args.start or args.end:
        # convert to 0-based indices
        s = (args.start - 1) if args.start else 0
        e = (args.end - 1) if args.end else None
        page_range = (s, e if e is not None else 10**9)  # e capped inside extractors

    text = ""
    if ext == ".pdf":
        text = extract_text_from_pdf(path, page_range=page_range)
    elif ext in (".ppt", ".pptx"):
        text = extract_text_from_pptx(path, slide_range=page_range)
    elif ext in (".txt",):
        text = extract_text_from_txt(path)
    else:
        print("Unsupported file type:", ext)
        print("Supported: .pdf, .pptx/.ppt, .txt")
        sys.exit(1)

    if not text.strip():
        print("No selectable text found in the document.")
        print("If it's a scanned PDF, see the note: run with --lang-note")
        sys.exit(0)

    # initialize engine
    engine = init_tts(rate=args.rate, volume=args.volume, voice_index=args.voice)

    # If user asked to save audio
    if args.save:
        out = args.save
        print(f"Saving audio to {out} ...")
        # pyttsx3's save_to_file supports WAV/MP3 depending on platform/engine
        engine.save_to_file(text, out)
        engine.runAndWait()
        print("Saved.")
    else:
        print("Reading aloud now... (Ctrl+C to stop)")
        engine.say(text)
        try:
            engine.runAndWait()
        except KeyboardInterrupt:
            engine.stop()
            print("\nStopped by user.")


if __name__ == "__main__":
    main()
