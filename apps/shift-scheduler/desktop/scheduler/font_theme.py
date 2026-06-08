import tkinter.font as tkfont

SF_TEXT_CANDIDATES = [
    "SF Pro Text",
    "SF UI Text",
    "San Francisco",
    "SF Pro",
]
SF_DISPLAY_CANDIDATES = [
    "SF Pro Display",
    "SF UI Display",
    "SF Pro Text",
    "San Francisco",
    "SF Pro",
]
SEMIBOLD_CANDIDATES = [
    "SF Pro Display",
    "SF Pro Text",
    "San Francisco",
    "Segoe UI Semibold",
    "Segoe UI",
]

FALLBACK_TEXT = "Segoe UI"
FALLBACK_DISPLAY = "Segoe UI"


def _families(widget):
    if widget is None:
        return {}
    try:
        return {name.lower(): name for name in tkfont.families(widget)}
    except Exception:
        return {}


def _pick(families, candidates, fallback):
    for candidate in candidates:
        hit = families.get(candidate.lower())
        if hit:
            return hit
    hit = families.get(fallback.lower())
    if hit:
        return hit
    return fallback


def resolve_font_families(widget=None):
    families = _families(widget)
    if not families:
        return {
            "text": FALLBACK_TEXT,
            "display": FALLBACK_DISPLAY,
            "semibold": "Segoe UI Semibold",
        }

    text_family = _pick(families, SF_TEXT_CANDIDATES, FALLBACK_TEXT)
    display_family = _pick(families, SF_DISPLAY_CANDIDATES, text_family)
    semibold_family = _pick(families, SEMIBOLD_CANDIDATES, text_family)
    return {"text": text_family, "display": display_family, "semibold": semibold_family}


def default_text_family(widget=None):
    return resolve_font_families(widget)["text"]


def default_display_family(widget=None):
    return resolve_font_families(widget)["display"]


def default_semibold_family(widget=None):
    return resolve_font_families(widget)["semibold"]


def apply_named_fonts(widget):
    if widget is None:
        return
    resolved = resolve_font_families(widget)
    text_family = resolved["text"]
    semibold_family = resolved["semibold"]
    targets = {
        "TkDefaultFont": (text_family, 10, "normal"),
        "TkTextFont": (text_family, 10, "normal"),
        "TkMenuFont": (text_family, 10, "normal"),
        "TkCaptionFont": (text_family, 10, "normal"),
        "TkSmallCaptionFont": (text_family, 9, "normal"),
        "TkTooltipFont": (text_family, 9, "normal"),
        "TkHeadingFont": (semibold_family, 10, "bold"),
    }
    for name, spec in targets.items():
        try:
            tkfont.nametofont(name).configure(family=spec[0], size=spec[1], weight=spec[2])
        except Exception:
            pass
