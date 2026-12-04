"""Automated PDF acceptance (nocoly-brand-design, whitepaper layouts 10) + page images for visual review."""
from __future__ import annotations

import re
from pathlib import Path

import rts_brand as B

A4 = (595.3, 841.9)
FONT_OK = re.compile(r"inter|noto", re.I)


def _norm(text: str) -> str:
    return " ".join(text.replace(" ", " ").split())


def _rgb(hex_color: str) -> tuple[int, int, int]:
    return tuple(int(hex_color[i:i + 2], 16) for i in (0, 2, 4))


def _mm(pt: float) -> float:
    return pt / 72 * 25.4


BODY_BOTTOM_MM = B.PAGE_H_MM - B.MARGIN_MM


def page_bottom_mm(page) -> float:
    """Lowest text or drawing on a page, ignoring the running footer below the body area."""
    ys = [s["bbox"][3] for b in page.get_text("dict")["blocks"] for l in b.get("lines", []) for s in l["spans"]
          if s["text"].strip()]
    ys += [d["rect"].y1 for d in page.get_drawings()]
    ys = [_mm(y) for y in ys if _mm(y) < BODY_BOTTOM_MM + 1]
    return max(ys, default=B.MARGIN_MM)


def page2_state(pdf: Path) -> tuple[bool, float]:
    """(page 2 overflowed onto page 3, free space under the page-2 content above the safety band)."""
    import fitz

    with fitz.open(str(pdf)) as doc:
        if doc.page_count < 3:
            return False, 0.0
        return top_text(doc[2]) != "Session Record", BODY_BOTTOM_MM - B.PAGE2_BOTTOM_SAFETY_MM - page_bottom_mm(doc[1])


def top_text(page) -> str:
    """Text of the topmost line in the body area (the running header and footer sit outside it)."""
    spans = [s for b in page.get_text("dict")["blocks"] for l in b.get("lines", []) for s in l["spans"]
             if s["text"].strip() and _mm(s["bbox"][1]) >= B.MARGIN_MM - 1]
    return min(spans, key=lambda s: (s["bbox"][1], s["bbox"][0]))["text"].strip() if spans else ""


def run_qa(pdf: Path, model: dict | None, png_dir: Path, dpi: int = 110) -> dict:
    import fitz

    problems: list[str] = []
    doc = fitz.open(str(pdf))
    if doc.needs_pass:
        problems.append("PDF is encrypted.")
    pages = [p for p in doc]
    texts = [p.get_text() for p in pages]
    full = _norm("\n".join(texts))

    for i, p in enumerate(pages, 1):
        w, h = p.rect.width, p.rect.height
        if abs(w - A4[0]) > 2 or abs(h - A4[1]) > 2:
            problems.append(f"Page {i} is {w:.0f}x{h:.0f} pt, not A4 portrait.")
        m = re.search(r"Page (\d+) of (\d+)", texts[i - 1])
        if i == 1:
            if m:
                problems.append("The cover shows a page number.")
        elif not m or (int(m[1]), int(m[2])) != (i, len(pages)):
            problems.append(f"Page {i}: footer page number is {m[0] if m else 'missing'}, expected "
                            f"'Page {i} of {len(pages)}'.")

    fonts = {}
    for p in pages:
        for xref, ext, ftype, base, *_ in p.get_fonts(full=True):
            fonts[base.split("+")[-1]] = ext
    for base, ext in sorted(fonts.items()):
        if not FONT_OK.search(base):
            problems.append(f"Unexpected font {base} (fallback or substitution).")
        if ext in ("n/a", ""):
            problems.append(f"Font {base} is not embedded.")

    if model:
        expected = [model["report_no"], model["title"], model["cover"]["subtitle"], "Session Record",
                    "Person Enquiries", "Sign-off"]
        expected += [v for _, v in model["cover"]["meta"]]
        expected += [v for _, v in model["figures"]] + [lab for lab, _ in model["figures"]]
        for person in model["persons"]:
            expected.append(f"Person {person['index']} · {person['name']}")
            for it in person["items"]:
                expected += [f"Question {it['n']}", f"Answer {it['n']}"]
        expected += [s["company"] for s in model["signers"]]
        missing = [e for e in expected if _norm(e) not in full]
        if missing:
            problems.append("Text missing from the PDF: " + ", ".join(dict.fromkeys(missing)))

    # Page plan: Man-day Summary opens page 2, Session Record opens a later page.
    def opens(page_no, title):
        return top_text(pages[page_no - 1]) == title

    if len(pages) < 3 or not opens(2, "Man-day Summary"):
        problems.append("Page 2 does not open with Man-day Summary.")
    record = next((i for i in range(2, len(pages) + 1) if opens(i, "Session Record")), None)
    if record != 3:
        problems.append("Session Record does not open page 3 (page 2 overflowed or the page plan broke).")
    if len(pages) >= 3:
        fill = (page_bottom_mm(pages[1]) - B.MARGIN_MM) / (BODY_BOTTOM_MM - B.MARGIN_MM)
        if fill < 0.85:
            problems.append(f"Page 2 is only {fill:.0%} filled; it should use the full page.")
    for i, p in enumerate(pages, 1):  # the marking must be on every page, in its top band
        top = [s for b in p.get_text("dict")["blocks"] for l in b.get("lines", []) for s in l["spans"]
               if B.CONFIDENTIAL in s["text"] and _mm(s["bbox"][3]) < 35]
        if not top:
            problems.append(f"Page {i} does not show '{B.CONFIDENTIAL}' at the top.")

    # The sign-off must sit on one page: its heading and all three Designation lines together.
    sign_pages = [i for i, t in enumerate(texts, 1) if "Sign-off" in t]
    if sign_pages and texts[sign_pages[-1] - 1].count("Designation") != 3:
        problems.append(f"Sign-off block is split across pages (page {sign_pages[-1]}).")

    # A section heading (12 pt) must not be the last line on a content page.
    for i, p in enumerate(pages[1:], 2):
        spans = [s for b in p.get_text("dict")["blocks"] for l in b.get("lines", []) for s in l["spans"]
                 if s["text"].strip() and s["bbox"][3] < p.rect.height - 30]
        if spans:
            last = max(spans, key=lambda s: s["bbox"][3])
            if abs(last["size"] - B.SIZE_H2) < 0.3:
                problems.append(f"Page {i} ends with a heading: {last['text'].strip()!r}.")

    png_dir.mkdir(parents=True, exist_ok=True)
    for old in png_dir.glob("page-*.png"):
        old.unlink()
    pngs = []
    for i, p in enumerate(pages, 1):
        pix = p.get_pixmap(dpi=dpi)
        if i == 1:  # the cover colour must be the one confirmed for this report (ink blue), edge to edge
            want = _rgb(B.COVER_BG)
            for fx, fy in ((0.01, 0.01), (0.99, 0.5), (0.5, 0.62), (0.01, 0.99), (0.99, 0.99)):
                got = pix.pixel(int(fx * (pix.width - 1)), int(fy * (pix.height - 1)))[:3]
                if max(abs(a - b) for a, b in zip(got, want)) > 8:
                    problems.append(f"Cover background at ({fx:.0%}, {fy:.0%}) is {got}, expected {want}.")
                    break
        out = png_dir / f"page-{i}.png"
        pix.save(str(out))
        pngs.append(str(out))
    doc.close()
    return {"pages": len(pages), "fonts": sorted(fonts), "problems": problems, "pngs": pngs}
