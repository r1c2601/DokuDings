from __future__ import annotations

from pathlib import Path
from typing import Union

import numpy as np
from PIL import Image, ImageChops, ImageFilter, ImageOps


def _estimate_background(gray: Image.Image, radius: int = 35) -> Image.Image:
    """Schätzt ungleichmäßige Beleuchtung/Papierfarbe über einen großen Weichzeichner."""
    w, h = gray.size
    scale = max(1, min(w, h) // 160)
    small = gray.resize((max(1, w // scale), max(1, h // scale)), Image.Resampling.BILINEAR)
    blur_r = max(2, radius // scale)
    blurred = small.filter(ImageFilter.GaussianBlur(radius=blur_r))
    return blurred.resize((w, h), Image.Resampling.BILINEAR)


def remove_white_background(
    source_path: Union[str, Path],
    output_dir: Union[str, Path],
    output_name: str = "unterschrift.png",
    threshold: int = 240,
    soft_band: int = 20,
    trim_padding: int = 12,
) -> Path:
    """
    Stellt eine Unterschrift (auch bei Schatten/Graupapier) als transparentes PNG frei.

    - Nutzt lokale Hintergrund-Normalisierung (gegen Schatten/Verläufe).
    - Erhält feine Tintentstriche mit weicher Kante.
    - Schneidet optional leere Ränder rund um den Schriftzug zu.
    """
    src = Path(source_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / output_name

    with Image.open(src) as raw:
        img = ImageOps.exif_transpose(raw).convert("RGB")

    gray = ImageOps.grayscale(img)
    bg = _estimate_background(gray, radius=max(24, min(img.size) // 6))

    # Differenz: dunkle Tinte wird hell, flacher Hintergrund wird ~0
    diff = ImageChops.subtract(bg, gray, scale=1.0, offset=0)
    diff_arr = np.asarray(diff, dtype=np.float32)

    # Rand-Rauschen schätzen (äußere 6% des Bildes)
    h, w = diff_arr.shape
    bh = max(1, int(h * 0.06))
    bw = max(1, int(w * 0.06))
    border = np.concatenate(
        [
            diff_arr[:bh, :].ravel(),
            diff_arr[-bh:, :].ravel(),
            diff_arr[:, :bw].ravel(),
            diff_arr[:, -bw:].ravel(),
        ]
    )
    noise_floor = float(np.percentile(border, 85)) if border.size else 8.0

    # Dynamische Schwelle: berücksichtigt sowohl noise_floor als auch threshold/soft_band
    sensitivity = max(10.0, (255.0 - float(threshold)) + float(soft_band))
    low = noise_floor + max(6.0, sensitivity * 0.25)
    high = low + max(18.0, sensitivity * 1.15)

    alpha = np.clip((diff_arr - low) / max(1.0, (high - low)), 0.0, 1.0)
    # Leichte Gamma-Korrektur für kräftigere Tinte bei feinen Kugelschreiberstrichen
    alpha = np.power(alpha, 0.72)

    # Minimale Restflecken unterhalb 4% Alpha komplett entfernen
    alpha = np.where(alpha < 0.04, 0.0, alpha)
    alpha_u8 = (alpha * 255.0).astype(np.uint8)

    # Tinte leicht abdunkeln, damit keine grauen Halos bleiben
    rgb_arr = np.asarray(img, dtype=np.float32)
    ink_darken = np.clip(1.0 - alpha * 0.35, 0.25, 1.0)[..., None]
    rgb_clean = np.clip(rgb_arr * ink_darken, 0, 255).astype(np.uint8)

    rgba = Image.fromarray(
        np.dstack([rgb_clean, alpha_u8]),
        mode="RGBA",
    )

    # Auf den eigentlichen Unterschriftsbereich zuschneiden
    bbox = rgba.getbbox()
    if bbox:
        x0, y0, x1, y1 = bbox
        x0 = max(0, x0 - trim_padding)
        y0 = max(0, y0 - trim_padding)
        x1 = min(rgba.width, x1 + trim_padding)
        y1 = min(rgba.height, y1 + trim_padding)
        rgba = rgba.crop((x0, y0, x1, y1))

    rgba.save(out_path, format="PNG")
    return out_path
