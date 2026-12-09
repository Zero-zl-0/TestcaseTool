"""生成应用图标（开发时运行一次即可）。"""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets"
ASSETS.mkdir(exist_ok=True)

SCALE = 4
SIZE = 256


def mix(start: tuple[int, int, int], end: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    return tuple(round(a + (b - a) * t) for a, b in zip(start, end))


def draw_icon() -> Image.Image:
    canvas = Image.new("RGBA", (SIZE * SCALE, SIZE * SCALE), (0, 0, 0, 0))
    draw = ImageDraw.Draw(canvas)

    # 深海军蓝渐变圆角底板
    top = (21, 50, 79)
    bottom = (38, 89, 130)
    for y in range(SIZE * SCALE):
        color = mix(top, bottom, y / (SIZE * SCALE - 1))
        draw.line([(0, y), (SIZE * SCALE, y)], fill=color + (255,))

    mask = Image.new("L", (SIZE * SCALE, SIZE * SCALE), 0)
    mask_draw = ImageDraw.Draw(mask)
    radius = 48 * SCALE
    mask_draw.rounded_rectangle(
        [0, 0, SIZE * SCALE - 1, SIZE * SCALE - 1],
        radius=radius,
        fill=255,
    )
    canvas.putalpha(mask)

    s = SCALE

    def xy(*values: float) -> list[float]:
        return [v * s for v in values]

    # 右侧的 Excel 表格
    draw.rounded_rectangle(
        xy(150, 54, 224, 202),
        radius=10 * s,
        fill=(255, 255, 255, 255),
    )
    draw.rounded_rectangle(
        xy(150, 54, 224, 88),
        radius=10 * s,
        fill=(47, 156, 122, 255),
    )
    draw.rectangle(xy(150, 78, 224, 88), fill=(47, 156, 122, 255))
    grid = (188, 211, 231, 255)
    for x in (174, 198):
        draw.line(xy(x, 88, x, 200), fill=grid, width=max(1, round(1.5 * s)))
    for y in (112, 140, 168):
        draw.line(xy(152, y, 222, y), fill=grid, width=max(1, round(1.5 * s)))

    # 左侧层级分支
    line_color = (255, 255, 255, 255)
    line_width = max(2, round(5.5 * s))
    draw.line(xy(63, 128, 92, 128), fill=line_color, width=line_width)
    draw.line(xy(92, 80, 92, 176), fill=line_color, width=line_width)
    draw.line(xy(92, 80, 126, 80), fill=line_color, width=line_width)
    draw.line(xy(92, 176, 126, 176), fill=line_color, width=line_width)
    for cx, cy, r, fill in (
        (58, 128, 14, (255, 255, 255, 255)),
        (136, 80, 12, (255, 255, 255, 255)),
        (136, 176, 12, (255, 255, 255, 255)),
    ):
        draw.ellipse(xy(cx - r, cy - r, cx + r, cy + r), fill=fill)
    draw.ellipse(xy(52, 122, 64, 134), fill=(31, 75, 111, 255))
    draw.ellipse(xy(130, 74, 142, 86), fill=(47, 156, 122, 255))
    draw.ellipse(xy(130, 170, 142, 182), fill=(47, 156, 122, 255))

    return canvas.resize((SIZE, SIZE), Image.Resampling.LANCZOS)


def main() -> None:
    icon = draw_icon()
    icon.save(ASSETS / "app.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    icon.resize((192, 192), Image.Resampling.LANCZOS).save(ASSETS / "app_ui.png")
    # 纯 ASCII 输出，避免 CI 控制台使用非 UTF-8 代码页时失败
    print(f"Generated: {ASSETS / 'app.ico'}")
    print(f"Generated: {ASSETS / 'app_ui.png'}")


if __name__ == "__main__":
    main()
