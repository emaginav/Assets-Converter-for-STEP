"""
Lyreco house style for this tool: colours and fonts.

The values are copied by hand from STEP Content Studio's lyreco_theme.py,
which in turn took them from the token layer of the Lyreco design system:

    AI Lyreco/lyreco-design-system/variables.css   (v2.0.0)

That file stays the source of truth. There is deliberately no live link: the
tool has to run offline and as a standalone .exe on machines where that
folder does not exist. Put new colours here, not inline in app.py.
"""

LYRECO_BLUE = "#2d2e87"        # Pantone 2738C, the foundation of the brand
LYRECO_GREEN = "#9ac31c"       # Pantone 375C, accent strips only, never text on white
LYRECO_NAVY_DARK = "#1e1f5e"
LYRECO_INK = "#1a1a2e"

BLUE_40 = "#ababcf"            # disabled buttons
BLUE_10 = "#eaeaf3"            # hover and selection fills

TEXT_PRIMARY = "#2a3a4e"
TEXT_MUTED = "#4a6280"

BG_PAGE = "#f5f7fa"
BG_CARD = "#ffffff"
BG_CARD_ALT = "#f8fafc"        # input fields, log
BORDER_DEFAULT = "#e0e8f0"

ACCENT_FOREST = "#2e7d32"      # success signal (not the brand green)
ACCENT_RED = "#c62828"
# 6.5:1 on white. The lighter brand orange (#e65100) is only 3.8:1 and fails
# WCAG AA as text, so warnings in text use this darker variant.
ACCENT_ORANGE_TEXT = "#a63a00"

COLORS = {
    "bg": BG_PAGE,
    "surface": BG_CARD,
    "border": BORDER_DEFAULT,
    "text": TEXT_PRIMARY,
    "muted": TEXT_MUTED,
    "primary": LYRECO_BLUE,
    "primary_hover": LYRECO_NAVY_DARK,
    "primary_soft": BLUE_10,
    "primary_muted": BLUE_40,
    "success": ACCENT_FOREST,
    "warning_text": ACCENT_ORANGE_TEXT,
    "danger": ACCENT_RED,
    "accent2": LYRECO_GREEN,
    "input_bg": BG_CARD_ALT,
    "ink": LYRECO_INK,
}

# Jost is the brand font but is rarely installed, and bundling a font into a
# one-file exe costs more than it is worth. Segoe UI on Windows, then Arial,
# which the brand guidelines prescribe for internal use anyway.
FONT_STACK = ("Jost", "Segoe UI", "Helvetica Neue", "Arial")
MONO_STACK = ("Consolas", "Menlo", "DejaVu Sans Mono", "Courier New")


def resolve_fonts(root):
    """Best available (text font, mono font). Needs an existing Tk root."""
    try:
        from tkinter import font as tkfont
        available = {name.lower() for name in tkfont.families(root)}
    except Exception:
        return "Segoe UI", "Consolas"

    def first(stack, fallback):
        return next((f for f in stack if f.lower() in available), fallback)

    return first(FONT_STACK, "Segoe UI"), first(MONO_STACK, "Consolas")
