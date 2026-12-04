"""AI Excel Studio - reference-image handling (layout image + colour image).

Works on top of engine.py (engine.py itself is unchanged).

  * Layout reference image  -> structure only (sheets, KPI cards, charts, columns).
  * Colour reference image  -> the exact palette. Colours are extracted from the pixels
    with Pillow, so the hex codes are real, not guessed by the AI. The AI (optional) only
    decides which colour plays which role. The palette is then ENFORCED on the final spec,
    so the AI planner cannot drift away from it.
"""
from __future__ import annotations

import colorsys
import io

import engine as E

ROLES = ("primary", "accent", "background", "surface", "text")

COLOR_GUIDE = """
You are a colour-palette analyst for spreadsheet design. You get a reference image plus a list of
colours that were measured from its pixels. Assign those colours to workbook roles and return ONLY JSON:
{"palette":{"primary":"#hex","accent":"#hex","background":"#hex","surface":"#hex","text":"#hex"},
 "font":"<one of: Calibri, Arial, Segoe UI, Georgia, Cambria, Verdana, Tahoma, Trebuchet MS, Garamond, Century Gothic, Times New Roman>",
 "mood":"short description of the visual theme",
 "notes":"anything you could not determine"}
Roles: primary = header bars/titles (strong, readable with white or black text on it); accent = highlights, chart series;
background = sheet background; surface = alternating rows / KPI cards (slightly different from background);
text = body text (must contrast strongly with background).
USE THE MEASURED COLOURS EXACTLY (copy their hex codes). Only invent a colour if no measured colour can work for a role.
"""


# ------------------------------------------------------------- colour maths
def _rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _hx(rgb) -> str:
    return "#%02X%02X%02X" % tuple(int(round(x)) for x in rgb)


def _dist(a, b) -> float:
    return sum((x - y) ** 2 for x, y in zip(a, b)) ** 0.5


def _lum(h: str) -> float:
    r, g, b = _rgb(h)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255


def _sat(h: str) -> float:
    return colorsys.rgb_to_hsv(*[x / 255 for x in _rgb(h)])[1]


def _blend(a: str, b: str, t: float) -> str:
    ca, cb = _rgb(a), _rgb(b)
    return _hx([x + (y - x) * t for x, y in zip(ca, cb)])


# ------------------------------------------------------- swatch extraction
def extract_swatches(data: bytes, n: int = 8) -> list[tuple[str, float]]:
    """Dominant colours of an image as [(hex, share 0-1)], most common first."""
    from PIL import Image
    im = Image.open(io.BytesIO(data))
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        base = Image.new("RGBA", im.size, (255, 255, 255, 255))
        im = Image.alpha_composite(base, im)
    im = im.convert("RGB")
    im.thumbnail((180, 180))
    q = im.quantize(colors=16, method=0)  # 0 = median cut
    pal = q.getpalette() or []
    counts = sorted(q.getcolors() or [], reverse=True)
    total = float(sum(c for c, _ in counts)) or 1.0
    merged: list[list] = []
    for c, i in counts:
        rgb = tuple(pal[i * 3:i * 3 + 3])
        if len(rgb) < 3 or c / total < 0.005:
            continue
        for m in merged:
            if _dist(rgb, _rgb(m[0])) < 28:
                m[1] += c
                break
        else:
            merged.append([_hx(rgb), c])
    merged.sort(key=lambda m: -m[1])
    return [(h, c / total) for h, c in merged[:n]] or [("#1E3A8A", 1.0)]


def fix_contrast(roles: dict) -> dict:
    """Make sure body text stays readable on the background."""
    r = dict(roles)
    if abs(_lum(r["text"]) - _lum(r["background"])) < 0.45:
        r["text"] = "#111827" if _lum(r["background"]) >= 0.5 else "#F9FAFB"
    return r


def heuristic_roles(swatches) -> dict:
    """Offline role assignment from measured swatches (no AI needed)."""
    freq = {h: s for h, s in swatches}
    cols = list(freq) or ["#1E3A8A"]
    by_lum = sorted(cols, key=_lum)
    dark_theme = _lum(by_lum[-1]) < 0.45
    if dark_theme:
        background, text = by_lum[0], by_lum[-1]
    else:
        light = [c for c in cols if _lum(c) > 0.8]
        background = max(light, key=lambda c: freq[c]) if light else by_lum[-1]
        text = by_lum[0] if by_lum[0] != background else "#111827"
    rest = [c for c in cols if c not in (background, text)]
    chroma = sorted(rest, key=lambda c: -_sat(c) * (0.5 + freq[c]))
    primary = chroma[0] if chroma else (_blend(background, "#000000", 0.6) if not dark_theme else "#38BDF8")
    others = [c for c in chroma if c != primary]
    far = [c for c in others if _dist(_rgb(c), _rgb(primary)) > 60]
    accent = far[0] if far else (others[0] if others else _blend(primary, background, 0.45))
    left = [c for c in others if c != accent and _dist(_rgb(c), _rgb(background)) > 8]
    left.sort(key=lambda c: abs(_lum(c) - _lum(background)))
    surface = left[0] if left and abs(_lum(left[0]) - _lum(background)) < 0.3 else _blend(background, primary, 0.08)
    return fix_contrast({"primary": primary, "accent": accent, "background": background,
                         "surface": surface, "text": text})


# --------------------------------------------------------------- AI roles
def analyze_colors(data: bytes, mime: str, swatches, notes: str = "") -> dict:
    """Ask Gemini which measured colour plays which role. Returns {"roles", "font", "mood", "notes"}."""
    from google.genai import types
    listing = ", ".join(f"{h} ({s * 100:.0f}%)" for h, s in swatches)
    parts = [f"Measured colours (hex, share of image): {listing}\nExtra notes from the user: {notes or 'none'}",
             types.Part.from_bytes(data=data, mime_type=mime or "image/png")]
    res = E._json_call(parts, COLOR_GUIDE, 0.2)
    pal = res.get("palette", res) if isinstance(res, dict) else {}
    cand = [h for h, _ in swatches]
    fallback = heuristic_roles(swatches)
    roles = {}
    for r in ROLES:
        raw = str(pal.get(r) or "").strip().lstrip("#")
        h = ("#" + raw.upper()) if len(raw) == 6 and all(c in "0123456789abcdefABCDEF" for c in raw) else None
        if h is None:
            h = fallback[r]
        else:  # snap to a measured colour when the AI is close, so the hex stays exact
            near = min(cand, key=lambda c: _dist(_rgb(c), _rgb(h)))
            if _dist(_rgb(near), _rgb(h)) < 40:
                h = near
        roles[r] = h
    font = res.get("font") if isinstance(res, dict) and res.get("font") in E.FONTS else None
    return {"roles": fix_contrast(roles), "font": font,
            "mood": str(res.get("mood", ""))[:200] if isinstance(res, dict) else "",
            "notes": str(res.get("notes", ""))[:300] if isinstance(res, dict) else ""}


# ---------------------------------------------------- enforcing the palette
def apply_palette(spec: dict, roles: dict, font: str | None = None) -> dict:
    """Force the colour-reference palette onto a (normalised) spec. Returns the same spec object."""
    th = {k: roles[k] for k in ROLES}
    th["name"] = "Custom"
    th["font"] = font or (spec.get("theme") or {}).get("font") or "Calibri"
    spec["theme"] = E.norm_theme(th)
    return spec


# ------------------------------------------------------- layout + planning
def analyze_layout(images, notes: str, has_color_ref: bool) -> dict:
    """Analyse layout reference images. When a colour reference exists, colours are dropped from the result."""
    extra = ("\nIMPORTANT: Describe layout and functionality only. A separate colour reference image is supplied, "
             "so ignore the colours in these images." if has_color_ref else "")
    design = E.analyze_images(images, (notes or "") + extra)
    if has_color_ref and isinstance(design, dict):
        design.pop("palette", None)
    return design


def plan_workbook(project_type: str, description: str, layout_design=None, dataset_summary=None,
                  roles: dict | None = None, mood: str = "", theme_pref: str | None = None) -> dict:
    """Plan from the three inputs: text prompt, layout design, colour palette."""
    import json
    parts = [f"Project type: {project_type}\nUser description: {description}"]
    if layout_design:
        parts.append("LAYOUT REFERENCE (from the user's layout image). Mirror its structure as closely as the spec format "
                     "allows: sheet types and order, KPI cards, chart types and positions, table columns, trackers. "
                     "List anything you had to guess under assumptions:\n" + json.dumps(layout_design)[:12000])
    if roles:
        parts.append("COLOUR REFERENCE (measured from the user's colour image). Set the theme to EXACTLY these colours "
                     "(the app enforces them afterwards, so do not alter them): " + json.dumps(roles)
                     + (f"\nVisual mood: {mood}" if mood else ""))
    elif theme_pref and theme_pref != "Let the AI choose":
        parts.append(f"Preferred theme: {theme_pref}")
    if dataset_summary:
        parts.append("The user imported real data. These sheets will be inserted automatically with their real rows; "
                     "do NOT invent rows for them. Use the exact sheet and column names in dashboard KPIs/charts and formulas:\n"
                     + dataset_summary)
    return E._json_call(parts, E.SPEC_GUIDE, 0.5)
