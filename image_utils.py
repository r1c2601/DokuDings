from __future__ import annotations

from pathlib import Path
from PIL import Image


def remove_white_background(
    source_path: str | Path,
    output_dir: str | Path,
    output_name: str | None = None,
    threshold: int = 240,
    soft_band: int = 20,
) -> Path:
    """
    Lädt ein PNG/JPG/JPEG, stellt weiße bzw. nahezu weiße Hintergrundpixel
    mit weicher Kante transparent frei und speichert das Ergebnis als PNG
    im Zielordner (`images/`).
    """
    src = Path(source_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    target_name = output_name if output_name else f"{src.stem}_sign.png"
    if not target_name.lower().endswith(".png"):
        target_name = f"{target_name}.png"
    dst = out_dir / target_name

    img = Image.open(src).convert("RGBA")
    pixels = img.getdata()

    new_pixels = []
    lower = max(0, threshold - soft_band)

    for r, g, b, a in pixels:
        if a == 0:
            new_pixels.append((r, g, b, 0))
            continue

        # Helligkeit / Nähe zu Weiß prüfen
        min_ch = min(r, g, b)
        if min_ch >= threshold:
            new_pixels.append((r, g, b, 0))
        elif min_ch > lower and soft_band > 0:
            # Weicher Übergang gegen ausgefranste Ränder
            ratio = (threshold - min_ch) / soft_band
            new_alpha = int(a * ratio)
            new_pixels.append((r, g, b, new_alpha))
        else:
            new_pixels.append((r, g, b, a))

    img.putdata(new_pixels)
    img.save(dst, format="PNG")
    return dst