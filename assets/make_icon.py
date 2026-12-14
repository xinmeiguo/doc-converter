"""生成 docconv 项目图标（桌面快捷方式用，各尺寸单独渲染）。

构图语义：左「PDF 文档」<—— 双向箭头 ——> 右「DOCX 文档」，一眼看出格式互转。

风格对齐 Windows 圆角方块图标（扁平 + 实心图形 + 彩色底板）：
  1. 底：靛蓝 -> 紫 竖向渐变 + 左上柔光 + 外圈细描边
  2. 双文档：白 -> 极浅灰渐变 + 向右下柔和投影（与底分层）
  3. 色带：PDF 红 / DOCX 蓝，横向渐变 + 顶部内高光，带内白字
  4. 箭头：纯白，粗壮，带投影

小尺寸分档（不做无脑缩放，避免糊成一团）：
  - <=24px  无文档，改「左红竖条 + 白双向箭头 + 右蓝竖条」
  - 25-48px 双文档 + 色带（无文字、无文字线），箭头加粗
  - >=64px  完整细节（文档文字线 + 色带内 "PDF"/"DOCX" 白字）

输出：assets/docconv.ico、assets/docconv_256.png、assets/docconv_64.png、
      assets/icon_preview.png
"""
import io
import struct

from PIL import Image, ImageDraw, ImageFilter, ImageFont

# ── 配色 ────────────────────────────────────────────────────────────────
BG_TOP = (0x4C, 0x46, 0xE8)      # 靛蓝
BG_BOTTOM = (0x7A, 0x3B, 0xEF)   # 紫
PDF_L, PDF_R = (0xF7, 0x5A, 0x4E), (0xD9, 0x2B, 0x20)
DOC_L, DOC_R = (0x42, 0x8D, 0xFA), (0x1B, 0x58, 0xD0)
FONT_PATH = "C:/Windows/Fonts/segoeuib.ttf"

SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]


def vgrad(w: int, h: int, top: tuple, bottom: tuple) -> Image.Image:
    base = Image.new("RGB", (1, h))
    px = base.load()
    for y in range(h):
        t = y / max(1, h - 1)
        px[0, y] = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3))
    return base.resize((w, h), Image.BILINEAR)


def hgrad(w: int, h: int, left: tuple, right: tuple) -> Image.Image:
    base = Image.new("RGB", (w, 1))
    px = base.load()
    for x in range(w):
        t = x / max(1, w - 1)
        px[x, 0] = tuple(int(left[i] + (right[i] - left[i]) * t) for i in range(3))
    return base.resize((w, h), Image.BILINEAR)


def backplate(N: int, size: int) -> Image.Image:
    """圆角底板：竖向渐变 + 左上柔光。"""
    bg = vgrad(N, N, BG_TOP, BG_BOTTOM).convert("RGBA")

    glow = Image.new("L", (N, N), 0)
    ImageDraw.Draw(glow).ellipse(
        [-N * 0.30, -N * 0.58, N * 0.92, N * 0.50], fill=56
    )
    glow = glow.filter(ImageFilter.GaussianBlur(N * 0.15))
    halo = Image.new("RGBA", (N, N), (255, 255, 255, 255))
    bg.alpha_composite(
        Image.composite(halo, Image.new("RGBA", (N, N), (0, 0, 0, 0)), glow)
    )

    # 底部压暗，让底不至于发飘
    shade = Image.new("L", (N, N), 0)
    ImageDraw.Draw(shade).ellipse(
        [-N * 0.30, N * 0.42, N * 1.30, N * 1.55], fill=52
    )
    shade = shade.filter(ImageFilter.GaussianBlur(N * 0.16))
    bg.alpha_composite(
        Image.composite(
            Image.new("RGBA", (N, N), (0, 0, 0, 255)),
            Image.new("RGBA", (N, N), (0, 0, 0, 0)),
            shade,
        )
    )
    return bg


def soft_shadow(shape_draw_fn, N: int, blur: float, alpha: int, dy: float) -> Image.Image:
    """把某个形状画到透明层，偏移 + 模糊后作为投影返回。"""
    layer = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    shape_draw_fn(ImageDraw.Draw(layer), (0, 0, 0, alpha))
    layer = layer.filter(ImageFilter.GaussianBlur(blur))
    return layer.transform(
        (N, N), Image.AFFINE, (1, 0, 0, 0, 1, -dy), resample=Image.BILINEAR
    )


def draw_document(content: Image.Image, d, N: int, x0: int, x1: int,
                  y0: int, y1: int, band_colors: tuple, label: str | None) -> None:
    """画一张带底部色带的白色文档。"""
    w, h = x1 - x0, y1 - y0
    fold = int(min(w, h) * 0.24)
    paper = [(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)]

    # 投影
    off = int(N * 0.013)
    content.alpha_composite(
        soft_shadow(
            lambda dd, fill: dd.polygon(
                [(x + off, y + off) for x, y in paper], fill=fill
            ),
            N, N * 0.020, 110, 0,
        )
    )

    # 纸面：白 -> 浅灰
    pmask = Image.new("L", (N, N), 0)
    ImageDraw.Draw(pmask).polygon(paper, fill=255)
    pgrad = vgrad(N, N, (255, 255, 255), (0xEC, 0xF1, 0xFA)).convert("RGBA")
    content.paste(pgrad, (0, 0), pmask)

    # 折角
    d.polygon(
        [(x1 - fold, y0), (x1, y0 + fold), (x1 - fold, y0 + fold)],
        fill=(0xBD, 0xCB, 0xE4, 255),
    )
    d.line(
        [(x1 - fold, y0), (x1 - fold, y0 + fold)],
        fill=(0xDD, 0xE6, 0xF5, 255),
        width=max(1, int(N * 0.004)),
    )

    # 底部色带
    bh = int(h * 0.215)
    by0 = y1 - bh
    band = hgrad(w, bh, band_colors[0], band_colors[1]).convert("RGBA")
    bmask = Image.new("L", (w, bh), 0)
    ImageDraw.Draw(bmask).rectangle([0, 0, w - 1, bh - 1], fill=255)
    content.paste(band, (x0, by0), bmask)

    # 色带顶部内高光
    hh = max(1, int(bh * 0.42))
    hi = Image.new("RGBA", (w, hh), (255, 255, 255, 0))
    hp = hi.load()
    for yy in range(hh):
        a = int(70 * (1 - yy / hh) ** 1.5)
        for xx in range(w):
            hp[xx, yy] = (255, 255, 255, a)
    content.alpha_composite(hi, (x0, by0))

    # 色带内白字
    if label:
        font = ImageFont.truetype(FONT_PATH, int(bh * 0.64))
        d.text(
            (x0 + w / 2, by0 + bh * 0.53),
            label, font=font, fill=(255, 255, 255, 255), anchor="mm",
        )
    return by0


def draw_text_lines(d, N: int, x0: int, x1: int, band_top: int, y0: int) -> None:
    pad = int(N * 0.036)
    lx0, lx1 = x0 + pad, x1 - pad
    span = band_top - y0
    for i, (ratio, wr, alpha) in enumerate(
        ((0.28, 0.92, 255), (0.44, 1.00, 255), (0.60, 0.62, 200))
    ):
        ly = int(y0 + span * ratio)
        ln = int((lx1 - lx0) * wr)
        d.rounded_rectangle(
            [lx0, ly, lx0 + ln, ly + max(1, int(N * 0.021))],
            radius=int(N * 0.011),
            fill=(0xC4, 0xD2, 0xE8, alpha),
        )


def draw_arrows(content: Image.Image, d, N: int, ax0: int, ax1: int,
                cy: int, head: int, half_h: int, shaft_half: int) -> None:
    """双头横向箭头：整体一体化绘制 + 投影。"""

    def shape(dd, fill):
        dd.polygon([(ax0, cy), (ax0 + head, cy - half_h), (ax0 + head, cy + half_h)], fill=fill)
        dd.polygon([(ax1, cy), (ax1 - head, cy - half_h), (ax1 - head, cy + half_h)], fill=fill)
        dd.rectangle([ax0 + int(head * 0.55), cy - shaft_half,
                      ax1 - int(head * 0.55), cy + shaft_half], fill=fill)

    content.alpha_composite(soft_shadow(shape, N, N * 0.016, 120, int(N * 0.010)))
    shape(d, (255, 255, 255, 255))


def render(size: int) -> Image.Image:
    ss = 8 if size >= 128 else (6 if size >= 48 else 4)
    N = size * ss

    margin = int(N * 0.052)
    radius = int(N * (0.20 if size <= 24 else 0.222))

    bg = backplate(N, size)
    content = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    d = ImageDraw.Draw(content)

    cy = int(N * 0.472)
    if size <= 24:
        # ── 小尺寸：双竖条 + 白箭头 ──────────────────────────────────
        bw = int(N * 0.135)
        by0, by1 = int(N * 0.300), int(N * 0.644)
        br = int(bw * 0.32)
        for bx, cols in ((int(N * 0.095), (PDF_L, PDF_R)),
                         (int(N * 0.770), (DOC_L, DOC_R))):
            bar = hgrad(bw, by1 - by0, cols[0], cols[1]).convert("RGBA")
            m = Image.new("L", (bw, by1 - by0), 0)
            ImageDraw.Draw(m).rounded_rectangle(
                [0, 0, bw - 1, by1 - by0 - 1], radius=br, fill=255
            )
            content.paste(bar, (bx, by0), m)
        draw_arrows(content, d, N,
                    int(N * 0.245), int(N * 0.755), cy,
                    head=int(N * 0.102), half_h=int(N * 0.130),
                    shaft_half=int(N * 0.054))
    else:
        # ── 大中尺寸：双文档 + 箭头 ─────────────────────────────────
        detail = size >= 64
        dy0, dy1 = int(N * 0.298), int(N * 0.664)
        lx0, lx1 = int(N * 0.086), int(N * 0.329)
        rx0, rx1 = int(N * 0.671), int(N * 0.914)
        cy = (dy0 + dy1) // 2

        bl = draw_document(content, d, N, lx0, lx1, dy0, dy1,
                           (PDF_L, PDF_R), "PDF" if detail else None)
        br_ = draw_document(content, d, N, rx0, rx1, dy0, dy1,
                            (DOC_L, DOC_R), "DOCX" if detail else None)
        if detail:
            draw_text_lines(d, N, lx0, lx1, bl, dy0)
            draw_text_lines(d, N, rx0, rx1, br_, dy0)

        if size >= 48:
            head, half_h, shaft_half = int(N * 0.064), int(N * 0.078), int(N * 0.024)
        else:
            head, half_h, shaft_half = int(N * 0.076), int(N * 0.092), int(N * 0.034)
        draw_arrows(content, d, N,
                    int(N * 0.352), int(N * 0.648), cy,
                    head=head, half_h=half_h, shaft_half=shaft_half)

    # ── 合成 + 圆角裁剪 ─────────────────────────────────────────────
    out = bg.copy()
    out.alpha_composite(content)

    round_mask = Image.new("L", (N, N), 0)
    ImageDraw.Draw(round_mask).rounded_rectangle(
        [margin, margin, N - margin, N - margin], radius=radius, fill=255
    )
    result = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    result.paste(out, (0, 0), round_mask)

    # 外圈细描边
    if size >= 32:
        ImageDraw.Draw(result).rounded_rectangle(
            [margin, margin, N - margin, N - margin],
            radius=radius,
            outline=(255, 255, 255, 34),
            width=max(1, int(N * 0.006)),
        )

    return result.resize((size, size), Image.LANCZOS)


def make_preview(frames: dict) -> Image.Image:
    """对照预览：浅色 / 深色两种桌面背景下的大图 + 小图。"""
    W, H = 1120, 560
    img = Image.new("RGB", (W, H), (0xF4, 0xF6, 0xFA))
    d = ImageDraw.Draw(img)
    d.rectangle([W // 2, 0, W, H], fill=(0x1B, 0x1E, 0x26))

    try:
        f14 = ImageFont.truetype("C:/Windows/Fonts/msyh.ttc", 14, index=0)
    except OSError:
        f14 = ImageFont.load_default()

    big = frames[256]
    for cx, x in ((0, 40), (1, W // 2 + 40)):
        img.paste(big, (x, 40), big)
        d.text((x + 20, 320), "docconv.exe",
               fill=(0x2A, 0x30, 0x3C) if cx == 0 else (0xE8, 0xEC, 0xF4), font=f14)

        # 桌面真实尺寸：48 / 32 / 16
        sx = x + 300
        for s in (48, 32, 16):
            f = frames[s]
            img.paste(f, (sx, 40 + (48 - s)), f)
            d.text((sx, 104), f"{s}px",
                   fill=(0x6C, 0x74, 0x86) if cx == 0 else (0x9A, 0xA3, 0xB4), font=f14)
            sx += s + 40

        # 任务栏尺寸 24
        img.paste(frames[24], (x + 300, 150), frames[24])
        d.text((x + 300, 188), "24px 任务栏",
               fill=(0x6C, 0x74, 0x86) if cx == 0 else (0x9A, 0xA3, 0xB4), font=f14)

        fam = [frames[s] for s in (128, 64, 48, 32, 24, 16)]
        fx = x
        for f in fam:
            img.paste(f, (fx, 400), f)
            fx += f.size[0] + 18
    return img


frames = {s: render(s) for s in SIZES}

frames[256].save("assets/docconv_256.png")
frames[64].save("assets/docconv_64.png")
frames[48].save("assets/docconv_48.png")
make_preview(frames).save("assets/icon_preview.png")

# ── 手工拼装 ICO（各尺寸 PNG 压缩条目，Vista+ 原生支持）─────────────────
pngs = {}
for s in SIZES:
    buf = io.BytesIO()
    frames[s].save(buf, format="PNG", optimize=True)
    pngs[s] = buf.getvalue()

out = io.BytesIO()
out.write(struct.pack("<HHH", 0, 1, len(SIZES)))
offset = 6 + 16 * len(SIZES)
for s in SIZES:
    data = pngs[s]
    w = 0 if s >= 256 else s
    out.write(struct.pack("<BBBBHHII", w, w, 0, 0, 1, 32, len(data), offset))
    offset += len(data)
for s in SIZES:
    out.write(pngs[s])

with open("assets/docconv.ico", "wb") as f:
    f.write(out.getvalue())

print("icon written: assets/docconv.ico")
print("previews: assets/docconv_256.png / docconv_64.png / icon_preview.png")
