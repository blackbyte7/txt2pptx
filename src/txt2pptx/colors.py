"""Small color helpers for deriving a chart palette from a template's accents."""

from __future__ import annotations

import colorsys
import itertools

RGB = tuple[float, float, float]
_MIN_DISTANCE = 0.30  # between any two palette colors
_MIN_CONTRAST = 3.0  # against the slide background (WCAG minimum for graphics)


def parse(hex_color: str) -> RGB:
    value = hex_color.lstrip("#")
    return int(value[0:2], 16) / 255, int(value[2:4], 16) / 255, int(value[4:6], 16) / 255


def to_hex(color: RGB) -> str:
    return "#" + "".join(f"{round(max(0.0, min(1.0, c)) * 255):02X}" for c in color)


def luminance(hex_color: str) -> float:
    """WCAG relative luminance."""
    r, g, b = (c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in parse(hex_color))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a: str, b: str) -> float:
    """WCAG contrast ratio (1 = identical, 21 = black on white)."""
    high, low = sorted((luminance(a), luminance(b)), reverse=True)
    return (high + 0.05) / (low + 0.05)


def distance(a: str, b: str) -> float:
    """Perceptually weighted RGB distance ("redmean"), scaled so that black to white is about 1."""
    (r1, g1, b1), (r2, g2, b2) = parse(a), parse(b)
    mean = (r1 + r2) / 2
    squared = (2 + mean) * (r1 - r2) ** 2 + 4 * (g1 - g2) ** 2 + (3 - mean) * (b1 - b2) ** 2
    return (squared / 9) ** 0.5


def mix(a: str, b: str, share: float) -> str:
    """Blend *share* of *b* into *a*."""
    red, green, blue = (x + (y - x) * share for x, y in zip(parse(a), parse(b), strict=True))
    return to_hex((red, green, blue))


def extend_palette(accents: list[str], background: str, size: int) -> list[str]:
    """Keep *accents* and add derived colors that differ from all others and from *background*."""
    palette = [c.upper() for c in accents]
    candidates = list(_candidates(accents, dark=luminance(background) < 0.2))
    candidates = [c for c in candidates if contrast(c, background) >= _MIN_CONTRAST]
    threshold = _MIN_DISTANCE
    while len(palette) < size and threshold > 0.02:
        for color in candidates:
            if len(palette) < size and all(distance(color, other) >= threshold for other in palette):
                palette.append(color)
        threshold *= 0.8  # relax gradually: "similar" still beats "identical"
    return palette[:size]


def _candidates(accents: list[str], *, dark: bool) -> itertools.chain[str]:
    """Hue rotations first (most distinct), then lighter and darker variants."""
    hls = [colorsys.rgb_to_hls(*parse(c)) for c in accents]
    colorful = [c for c in hls if c[2] > 0.15] or [(0.6, 0.5, 0.6)]
    base_light = 0.65 if dark else 0.45
    rotated = (
        to_hex(colorsys.hls_to_rgb((h + turn) % 1.0, base_light, max(0.45, min(s, 0.75))))
        for turn in (0.5, 0.33, 0.67, 0.17, 0.83, 0.08, 0.92, 0.25, 0.75)
        for h, _, s in colorful
    )
    shaded = (
        to_hex(colorsys.hls_to_rgb(h, light, s))
        for light in (0.75, 0.3, 0.6, 0.4, 0.85, 0.2)
        for h, _, s in colorful
    )
    return itertools.chain(rotated, shaded)
