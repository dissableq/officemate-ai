from __future__ import annotations

import argparse
from pathlib import Path
from PIL import Image, ImageChops, ImageDraw, ImageFilter


def find_inner_tile_bbox(img: Image.Image) -> tuple[int, int, int, int]:
    """Crop the frosted inner card body while excluding the outer drop-shadow halo."""
    # Check if image matches standard 1024x1024 generated card layout
    if img.width == 1024 and img.height == 1024:
        # Tightly captures the inner translucent card face without outer white/shadow ring
        return (160, 156, 864, 860)

    rgb = img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    diff = ImageChops.difference(rgb, bg)
    gray = diff.convert("L").point(lambda p: 255 if p > 28 else 0)
    bbox = gray.getbbox()
    if not bbox:
        return (0, 0, img.width, img.height)

    left, top, right, bottom = bbox
    side = min(right - left, bottom - top)
    inset = int(side * 0.04)
    cx = (left + right) / 2.0
    cy = (top + bottom) / 2.0 - side * 0.015
    half = max(32, side / 2.0 - inset)
    return (
        max(0, int(round(cx - half))),
        max(0, int(round(cy - half))),
        min(img.width, int(round(cx + half))),
        min(img.height, int(round(cy + half))),
    )


def apply_squircle_mask(tile: Image.Image, target_size: int = 512) -> Image.Image:
    canvas = Image.new("RGBA", (target_size, target_size), (0, 0, 0, 0))
    margin = int(round(target_size * 0.055))
    inner_size = target_size - margin * 2
    radius = int(round(inner_size * 0.225))

    resized = tile.convert("RGBA").resize((inner_size, inner_size), Image.Resampling.LANCZOS)

    # Anti-aliased 4x supersampled rounded-square alpha mask
    scale = 4
    mask_hi = Image.new("L", (inner_size * scale, inner_size * scale), 0)
    draw = ImageDraw.Draw(mask_hi)
    draw.rounded_rectangle(
        (0, 0, inner_size * scale - 1, inner_size * scale - 1),
        radius=radius * scale,
        fill=255,
    )
    mask = mask_hi.resize((inner_size, inner_size), Image.Resampling.LANCZOS)

    # Subtle ambient drop shadow beneath the card
    shadow_mask = mask.filter(ImageFilter.GaussianBlur(radius=max(3, int(target_size * 0.02))))
    shadow = Image.new("RGBA", (inner_size, inner_size), (15, 23, 42, 48))
    shadow.putalpha(shadow_mask)
    canvas.alpha_composite(shadow, (margin, margin + int(target_size * 0.014)))

    masked_tile = Image.new("RGBA", (inner_size, inner_size), (0, 0, 0, 0))
    masked_tile.paste(resized, (0, 0), mask)

    # Crisp Fluent-style hairline border around the card
    border_layer = Image.new("RGBA", (inner_size, inner_size), (0, 0, 0, 0))
    bdraw = ImageDraw.Draw(border_layer)
    bdraw.rounded_rectangle(
        (1, 1, inner_size - 2, inner_size - 2),
        radius=radius,
        outline=(203, 213, 225, 220),
        width=max(2, int(target_size * 0.006)),
    )
    masked_tile = Image.alpha_composite(masked_tile, border_layer)

    canvas.alpha_composite(masked_tile, (margin, margin))
    return canvas


def main() -> None:
    parser = argparse.ArgumentParser(description="Build OfficeMate AI Windows & UI icons")
    parser.add_argument("--input", required=True, help="Path to generated raw PNG/JPG icon")
    args = parser.parse_args()

    src_path = Path(args.input).resolve()
    if not src_path.exists():
        raise FileNotFoundError(f"Source icon not found: {src_path}")

    root = Path(__file__).resolve().parent.parent
    build_dir = root / "build"
    assets_dir = root / "src" / "assets"
    docs_dir = root / "docs"
    build_dir.mkdir(parents=True, exist_ok=True)
    assets_dir.mkdir(parents=True, exist_ok=True)
    docs_dir.mkdir(parents=True, exist_ok=True)

    raw_img = Image.open(src_path).convert("RGBA")
    bbox = find_inner_tile_bbox(raw_img)
    cropped = raw_img.crop(bbox)
    master = apply_squircle_mask(cropped, 512)

    icon_png = build_dir / "icon.png"
    master.save(icon_png, format="PNG")

    icon_ico = build_dir / "icon.ico"
    ico_sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    master.save(icon_ico, format="ICO", sizes=ico_sizes)

    logo_ui = assets_dir / "logo.png"
    master.resize((128, 128), Image.Resampling.LANCZOS).save(logo_ui, format="PNG")

    logo_docs = docs_dir / "logo.png"
    master.resize((256, 256), Image.Resampling.LANCZOS).save(logo_docs, format="PNG")

    print(
        f"ICONS_BUILT_OK: bbox={bbox}, icon_png={icon_png}, icon_ico={icon_ico}, "
        f"logo_ui={logo_ui}, logo_docs={logo_docs}"
    )


if __name__ == "__main__":
    main()
