"""生成应用图标 assets/app.ico（一次性脚本，改了配色再跑）。"""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "app.ico"

BLUE = (37, 99, 235)
BLUE_DARK = (29, 78, 216)
WHITE = (255, 255, 255)


def render(size: int) -> Image.Image:
    scale = 8                              # 先放大再缩小，边缘更平滑
    box = size * scale
    image = Image.new("RGBA", (box, box), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)

    radius = int(box * 0.22)
    draw.rounded_rectangle([0, 0, box - 1, box - 1], radius=radius, fill=BLUE,
                           outline=BLUE_DARK, width=max(1, box // 48))

    # 两张叠起来的"表格"
    margin = int(box * 0.2)
    sheet_w = int(box * 0.52)
    sheet_h = int(box * 0.44)
    for offset, alpha in ((int(box * 0.06), 110), (0, 255)):
        left = margin + offset
        top = margin + offset
        fill = (255, 255, 255, alpha)
        draw.rounded_rectangle([left, top, left + sheet_w, top + sheet_h],
                               radius=int(box * 0.04), fill=fill)
    # 表格横线
    line_left = margin + int(box * 0.06)
    line_top = margin + int(box * 0.06)
    line_right = line_left + sheet_w - int(box * 0.1)
    for index in range(3):
        y = line_top + int(sheet_h * (0.28 + index * 0.24))
        draw.line([line_left, y, line_right, y], fill=BLUE, width=max(2, box // 26))

    # 右下角的加号（合并）
    cx = int(box * 0.74)
    cy = int(box * 0.74)
    arm = int(box * 0.1)
    width = max(3, box // 18)
    draw.line([cx - arm, cy, cx + arm, cy], fill=WHITE, width=width)
    draw.line([cx, cy - arm, cx, cy + arm], fill=WHITE, width=width)

    return image.resize((size, size), Image.LANCZOS)


def main() -> None:
    OUT.parent.mkdir(parents=True, exist_ok=True)
    sizes = [16, 24, 32, 48, 64, 128, 256]
    images = [render(size) for size in sizes]
    images[-1].save(OUT, format="ICO", sizes=[(s, s) for s in sizes], append_images=images[:-1])
    print("已生成图标:", OUT, f"({OUT.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
