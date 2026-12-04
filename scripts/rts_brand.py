"""Nocoly brand tokens for the Remote Technical Support Report.

Every value here comes from the nocoly-brand-design skill (Nocoly brand):
  references/common/design-foundation.md            colour tokens, type scale, contrast, no shadows
  references/brands/nocoly.md                        Inter (Latin) + Noto Sans CJK, weights 400/500/700
  references/common/logo.md                          which logo, size band, clear space
  references/common/document-heading-numbering.md   native Heading 1-4, no heading numbers
  references/materials/whitepaper/layouts.md         A4 page system, table style, PDF acceptance
Change the design in that skill first, then mirror it here. The generator reads only this module.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

# ---- colour (design-foundation.md 1.1 / 1.1.1) --------------------------------------------------
INK = "082C5E"        # ink blue (dominant colour): headings, item labels, key figures - 13.71:1 on white
CLOUD = "E0E5EC"      # cloud grey: table header fill (whitepaper layouts 7.1)
TEXT = "151A21"       # title / body text - 17.47:1
SECONDARY = "4E535C"  # labels, captions, footer - 7.9:1, safe at 7.5 pt
RULE = "D6DBE2"       # dark divider: rule under each enquiry pair
LINE = "767A80"       # fill-in lines in the sign-off (graphic, 4.3:1 > 3:1)
SIGN_LINE = TEXT      # signature line

# ---- type (design-foundation.md 1.2: base 10 pt, at most four sizes on a page) -----------------
SIZE_BODY = 10.0      # body, table text, person headings (bold)
SIZE_SMALL = 7.5      # labels, captions, footer = 0.75 x base (floor is 0.7 x)
SIZE_H2 = 12.0        # section headings = 1.2 x base
SIZE_TITLE = 20.0     # Heading 1 style size (the cover sets its own 36 pt)
SIZE_FIGURE = 28.0    # page 2 key figures = 2.8 x base, "core numbers" in design-foundation 1.2
LINE_SPACING = 1.4    # body; headings use 1.2

# ---- data visualisation (design-foundation 1.1.2: brand blue ramp for real data series) ------
BAR_USED = "082C5E"       # brand-900: man-days used before this session
BAR_CURRENT = "1677FF"    # brand-500: this session
BAR_REMAINING = "CADFFD"  # brand-100: remaining

# ---- marking (user decision 2026-12-04): top right of every page, in capitals ------------------
CONFIDENTIAL = "PRIVATE AND CONFIDENTIAL"

# ---- page 2 fill: Man-day Summary + Session Summary take one full page ------------------------
PAGE2_BOTTOM_SAFETY_MM = 8   # keep this much clear above the bottom margin after filling
PAGE2_GAPS_MM = {"bar": 4.0, "statement": 2.0, "session": 4.0, "narrative": 2.0}   # base gaps
# Share of the free space per gap: the bar stays near its figures; most goes between the sections.
PAGE2_FILL_WEIGHTS = {"bar": 0.15, "statement": 0.25, "session": 0.35, "narrative": 0.25}

# ---- spacing (pt, 6 pt module with 3 pt half steps; space above a heading > space below) --------
SPACE_PARA_AFTER = 6
SPACE_H1_AFTER = 12
SPACE_H2_BEFORE = 24
SPACE_H2_AFTER = 9
SPACE_H3_BEFORE = 18
SPACE_H3_AFTER = 6
CELL_PAD_X = 6        # left/right padding inside data tables
CELL_PAD_Y = 4        # top/bottom padding inside data tables

# ---- page (whitepaper layouts 3.2: A4 portrait, 18 mm margins) ----------------------------------
PAGE_W_MM, PAGE_H_MM = 210, 297
MARGIN_MM = 18
CONTENT_W_MM = PAGE_W_MM - 2 * MARGIN_MM   # 174 mm
HEADER_DISTANCE_MM = 7
FOOTER_DISTANCE_MM = 8

# ---- cover (colour confirmed with the user on 2026-12-04: ink blue; generation-checklist 5) -----
COVER_BG = INK          # full-bleed cover background
COVER_TEXT = "FFFFFF"   # title, subtitle, metadata values - 13.71:1 on ink blue
COVER_LABEL = "9CABBF"  # white at 60 % over ink blue, flattened (design-foundation opacity table: 5.85:1)
SIZE_COVER_TITLE = 36.0  # whitepaper layouts 5.1: cover title 30-42 pt
SIZE_COVER_SUB = 15.0    # whitepaper layouts 5.1: cover subtitle 14-18 pt
COVER_TITLE_BEFORE_PT = 192  # puts the title block at about one third of the page height
COVER_LOGO_WIDTH_MM = 29.6   # 84 pt: the 1/6 end of the logo band, used when the page has room

# ---- logo (logo.md: brand mark for external business documents) --------------------------------
LOGO_FILE = "assets/common/logos/png/nocoly.png"            # standard version, white pages
LOGO_FILE_DARK = "assets/common/logos/png/nocoly_dark.png"  # official reversed version, ink-blue cover

# ---- fonts (nocoly.md 3: Inter for Latin text, Noto Sans CJK SC for Chinese; 400 / 500 / 700) --
# Word needs static instances: (family with Regular + Bold, family whose Regular face is Medium).
LATIN_FAMILIES = [("Inter", "Inter Medium"), ("Inter 18pt", "Inter 18pt Medium")]
CJK_FAMILIES = ["Noto Sans CJK SC", "Noto Sans SC"]


class BrandError(Exception):
    pass


def skill_dir() -> Path:
    return Path(__file__).resolve().parent.parent


def brand_design_dirs() -> list[Path]:
    """Places where the nocoly-brand-design skill may live, most specific first."""
    dirs: list[Path] = []
    env = os.environ.get("NOCOLY_BRAND_DESIGN_DIR")
    if env:
        dirs.append(Path(env).expanduser())
    home = Path.home()
    dirs += [
        skill_dir().parent / "nocoly-brand-design",
        home / ".claude" / "skills" / "nocoly-brand-design",
        home / ".agents" / "skills" / "nocoly-brand-design",
    ]
    onedrive = os.environ.get("OneDriveCommercial")
    if onedrive:
        dirs.append(Path(onedrive) / "Nocoly Skills" / "nocoly-brand-design")
    return dirs


def find_logo(dark: bool = False) -> Path:
    name = LOGO_FILE_DARK if dark else LOGO_FILE
    for d in brand_design_dirs():
        p = d / name
        if p.is_file():
            return p
    raise BrandError(
        f"Nocoly logo not found (looked for {name}): the nocoly-brand-design skill is missing. With the "
        "user's OK, run: python scripts/rts.py setup (it clones the skill). Or set NOCOLY_BRAND_DESIGN_DIR."
    )


def _font_dirs():
    if sys.platform == "win32":
        yield Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        local = os.environ.get("LOCALAPPDATA")
        if local:
            yield Path(local) / "Microsoft" / "Windows" / "Fonts"
    elif sys.platform == "darwin":
        yield Path.home() / "Library" / "Fonts"
        yield Path("/Library/Fonts")
    else:
        yield Path.home() / ".local" / "share" / "fonts"
        yield Path.home() / ".fonts"
        yield Path("/usr/share/fonts")
        yield Path("/usr/local/share/fonts")


def scan_fonts() -> dict[tuple[str, str], tuple[Path, bool]]:
    """(legacy family, subfamily) -> (file, is_variable) for installed Inter / Noto fonts."""
    from fontTools.ttLib import TTFont

    found: dict[tuple[str, str], tuple[Path, bool]] = {}
    for d in _font_dirs():
        if not d.is_dir():
            continue
        for p in d.rglob("*"):
            name = p.name.lower()
            if p.suffix.lower() not in (".ttf", ".otf") or not ("inter" in name or "noto" in name):
                continue
            try:
                font = TTFont(str(p), lazy=True, fontNumber=0)
                family = font["name"].getDebugName(1)
                sub = font["name"].getDebugName(2)
                variable = "fvar" in font
                font.close()
            except Exception:
                continue
            if family and sub:
                found.setdefault((family, sub), (p, variable))
    return found


def pick_fonts() -> dict:
    """Choose installed static Inter faces for Word; fail loudly instead of falling back."""
    found = scan_fonts()

    def static(family: str, sub: str):
        hit = found.get((family, sub))
        return hit[0] if hit and not hit[1] else None

    for family, medium in LATIN_FAMILIES:
        regular, bold, med = static(family, "Regular"), static(family, "Bold"), static(medium, "Regular")
        if regular and bold and med:
            cjk = next((c for c in CJK_FAMILIES if any(k[0] == c for k in found)), None)
            return {
                "regular": family,
                "medium": medium,
                "cjk": cjk or CJK_FAMILIES[0],
                "cjk_installed": bool(cjk),
                "files": {"regular": regular, "bold": bold, "medium": med},
            }
    raise BrandError(
        "Inter is not installed as static fonts (Regular, Medium and Bold faces); Word cannot use the "
        "variable font alone. With the user's OK, run: python scripts/rts.py setup (it installs the "
        "bundled Inter fonts, SIL OFL, for the current user). Do not substitute another font "
        "(nocoly-brand-design, nocoly.md 3.5)."
    )
