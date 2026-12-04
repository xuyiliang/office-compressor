"""Generate multi-resolution Windows .ico icon using Pillow."""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw


def create_app_icon(out_path: Path) -> Path:
    """Create a crisp modern compression icon at `out_path`."""
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Rounded indigo/blue background card
    draw.rounded_rectangle(
        (14, 14, 242, 242),
        radius=52,
        fill=(37, 99, 235, 255),
    )
    # Subtle inner highlight border
    draw.rounded_rectangle(
        (18, 18, 238, 238),
        radius=48,
        outline=(96, 165, 250, 140),
        width=4,
    )

    # Stylized document card in center
    draw.rounded_rectangle(
        (78, 56, 178, 200),
        radius=16,
        fill=(255, 255, 255, 245),
    )
    # Horizontal lines inside document
    draw.rounded_rectangle((96, 84, 160, 96), radius=5, fill=(147, 197, 253, 255))
    draw.rounded_rectangle((96, 114, 160, 126), radius=5, fill=(147, 197, 253, 255))
    draw.rounded_rectangle((96, 144, 142, 156), radius=5, fill=(191, 219, 254, 255))

    # Left & Right inward compression arrows
    # Left arrow pointing right ->
    draw.rectangle((28, 118, 60, 138), fill=(255, 255, 255, 255))
    draw.polygon([(56, 98), (90, 128), (56, 158)], fill=(250, 204, 21, 255))

    # Right arrow pointing left <-
    draw.rectangle((196, 118, 228, 138), fill=(255, 255, 255, 255))
    draw.polygon([(200, 98), (166, 128), (200, 158)], fill=(250, 204, 21, 255))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(
        out_path,
        format="ICO",
        sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )
    return out_path


if __name__ == "__main__":
    target = Path(__file__).resolve().parent / "assets" / "app.ico"
    create_app_icon(target)
    print(f"Generated icon: {target}")
