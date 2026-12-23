# -*- coding: utf-8 -*-
"""一梯队两册的封面：沿用第一册《色彩与影调》的骨架（上部数据墙 + 下部黑带排版），
各自换成自己书里的真实数据当墙。

《色彩与影调》：768 个真实色值，按「色相 48 列 × 明度 16 行」落格；
                一色一格，768 格 = 768 色，不再就近复用（第一册旧封面是 672 格复用）。
《影片片单》：  128 部主片的页首原片画面，按书中顺序排 8 列 × 16 行，像八条胶片。

两册的黑带排版、字号比例、分隔线、页脚位置完全一致；只有墙的含义与墙高随数据走。
"""
import io, os
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
BOOK_C = os.environ.get('CTA_BOOK_COLOR') or os.path.join(ROOT, 'books', 'color')
BOOK_F = os.environ.get('CTA_BOOK_FILM') or os.path.join(ROOT, 'books', 'film')
DATA_C = os.path.join(BOOK_C, '00_数据')
FRAMES = os.path.join(BOOK_F, '00_数据', '画面')

FONTS = os.environ.get('CTA_FONT_DIR') or (
    r'C:\Windows\Fonts' if os.name == 'nt' else '/usr/share/fonts')
SERIF_B = os.path.join(FONTS, 'NotoSerifCN-Bold.ttf')
SERIF = os.path.join(FONTS, 'NotoSerifCN-Regular.ttf')
SANS = os.path.join(FONTS, 'NotoSansCN-Regular.ttf')
KAI = os.path.join(FONTS, 'LXGWenKaiCN-Regular.ttf')

BG = (18, 17, 16)
PAPER = (237, 232, 224)
MUTED = (150, 141, 130)
RULE = (108, 96, 84)

RATIO = 17 / 5.4          # 片单页首画面 3.15:1


def hex2rgb(h):
    h = h.strip().lstrip('#')
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rgb2hsl(rgb):
    r, g, b = [v / 255.0 for v in rgb]
    mx, mn = max(r, g, b), min(r, g, b)
    l = (mx + mn) / 2
    if mx == mn:
        return 0.0, 0.0, l
    d = mx - mn
    s = d / (2 - mx - mn) if l > 0.5 else d / (mx + mn)
    if mx == r:
        h = ((g - b) / d) % 6
    elif mx == g:
        h = (b - r) / d + 2
    else:
        h = (r - g) / d + 4
    return h * 60, s, l


# ---------------------------------------------------------------- 数据

def load_colors():
    """按书内顺序读出 768 个色值（128 条 × 6 色）。"""
    cols = []
    with io.open(os.path.join(DATA_C, '色卡.tsv'), encoding='utf-8') as f:
        next(f)
        for line in f:
            if not line.strip():
                continue
            a = line.rstrip('\n').split('\t')
            for k in range(6):
                try:
                    cols.append(a[3 + k * 2])
                except IndexError:
                    pass
    cols = [c for c in cols if c.startswith('#') and len(c) == 7]
    return cols


def grid_colors(cols, cw=48, ch=16):
    """色墙：48 列（色相）× 16 行（明度），每格取书里色值中最接近该格理想色相/明度的一个。
    色值全部来自 00_数据\\色卡.tsv 的 768 个真实值，与内页色条同源。"""
    data = []
    for hx in cols:
        rgb = hex2rgb(hx)
        h, s, l = rgb2hsl(rgb)
        data.append((rgb, h, s, l))
    cells = [None] * (cw * ch)
    for c in range(cw):
        th = (c + 0.5) * 360.0 / cw
        for r in range(ch):
            tl = 0.14 + r / (ch - 1) * 0.80
            best, bs = None, 1e9
            for rgb, h, s, l in data:
                dh = min(abs(h - th), 360 - abs(h - th)) / 45.0
                dl = (l - tl) * 3.0
                ds = (0.10 - s) * 0.6 if s < 0.10 else 0.0
                sc = dh * dh + dl * dl + ds * ds
                if sc < bs:
                    bs, best = sc, rgb
            cells[r * cw + c] = best
    return cells


def load_frames():
    out = []
    for n in range(1, 129):
        p = os.path.join(FRAMES, '%03d.jpg' % n)
        if os.path.exists(p):
            out.append(p)
    return out


# ---------------------------------------------------------------- 绘制

def wall_colors(im, d, w, wall_h, cols, rows):
    cells = grid_colors(load_colors(), cols, rows)
    cw, ch = w / float(cols), wall_h / float(rows)
    gap = max(2, int(w / 1450))
    for i, rgb in enumerate(cells):
        if rgb is None:
            continue
        c, r = i % cols, i // cols
        x0, y0 = c * cw, r * ch
        d.rectangle([x0, y0, x0 + cw - gap, y0 + ch - gap], fill=rgb)


def wall_frames(im, w, cols, rows, wall_h):
    """把 128 帧按 cols × rows 铺满墙区；每格中心裁到格子的长宽比。"""
    frames = load_frames()
    tile_w, tile_h = w / float(cols), wall_h / float(rows)
    gap = max(2, int(w / 1450))
    tw, th = int(tile_w - gap), int(tile_h - gap)
    ar = tw / float(th)
    for i, p in enumerate(frames):
        c, r = i % cols, i // cols
        try:
            t = Image.open(p).convert('RGB')
        except Exception:
            continue
        W, H = t.size
        if W / float(H) > ar:
            nw = int(H * ar)
            t = t.crop(((W - nw) // 2, 0, (W + nw) // 2, H))
        else:
            nh = int(W / ar)
            t = t.crop((0, (H - nh) // 2, W, (H + nh) // 2))
        t = t.resize((tw, th), Image.LANCZOS)
        im.paste(t, (int(c * tile_w), int(r * tile_h)))
    return len(frames)


def type_block(d, w, h, spec, bottom):
    """黑带排版：自下而上排，保证永不出血、行距按字号走。返回文字块顶端 y。"""
    pad = int(w * 0.10)
    f_cap = ImageFont.truetype(SANS, int(w * 0.0185))
    f_kicker = ImageFont.truetype(SANS, int(w * 0.026))
    f_title = ImageFont.truetype(SERIF_B, int(w * 0.150) if len(spec['title']) <= 5
                                 else int(w * 0.120))
    f_en = ImageFont.truetype(SERIF, int(w * 0.027))
    f_sub = ImageFont.truetype(SERIF, int(w * 0.038))
    f_kai = ImageFont.truetype(KAI, int(w * 0.027))

    rows = [
        (spec['cap'], f_cap, (118, 109, 100), 1.45),
        (spec['kicker'], f_kicker, MUTED, 0.52),
        (spec['title'], f_title, PAPER, 0.30),
        ('__RULE__', f_title, RULE, 0.36),
        (spec['en'], f_en, MUTED, 0.95),
        (spec['sub'], f_sub, PAPER, 0.62),
        (spec['kai'], f_kai, MUTED, 0.0),
    ]
    hts = []
    for txt, font, _, _ in rows:
        if txt == '__RULE__':
            hts.append(max(2, int(w / 900)))
        else:
            bb = d.textbbox((0, 0), txt, font=font, anchor='lt')
            hts.append(bb[3] - bb[1])
    ys = [0]
    for i, (_, font, _, g) in enumerate(rows):
        ys.append(ys[-1] + hts[i] + int(font.size * g))
    total = ys[-1]

    y = bottom - total
    for i, (txt, font, fill, _) in enumerate(rows):
        yy = y + ys[i]
        if txt == '__RULE__':
            d.line([pad, yy, w - pad, yy], fill=fill, width=hts[i])
        else:
            d.text((pad, yy), txt, font=font, fill=fill, anchor='lt')
    return y


def footer(d, w, h, left, right):
    pad = int(w * 0.10)
    f = ImageFont.truetype(SANS, int(w * 0.022))
    y = h - int(h * 0.045)
    d.text((pad, y), left, font=f, fill=MUTED)
    tw = d.textlength(right, font=f)
    d.text((w - pad - tw, y), right, font=f, fill=MUTED)
    return y


def say(out, im, wall_h, w, h):
    im.save(out, 'JPEG', quality=94, subsampling=1, optimize=True)
    print(os.path.basename(out), im.size, '墙 %.1f%%' % (100.0 * wall_h / h),
          '%.1f MB' % (os.path.getsize(out) / 1048576))


def make_color(w, h, out):
    im = Image.new('RGB', (w, h), BG)
    d = ImageDraw.Draw(im)
    fy = footer(d, w, h, 'v1.0　2026', '13 组 · 128 条 · 768 色')
    spec = dict(cap='上：全书 768 个真实色值 —— 48 列（色相）× 16 行（明度），每格取自书中的真实色值',
                kicker='视 觉 参 考 全 集   Ⅱ',
                title='色彩与影调',
                en='C O L O R   &   T O N A L I T Y',
                sub='128 组配色原理、影调与调色配方的逐条图释',
                kai='一条一页 · 六色色卡 · 四段释文 · 可复现配方')
    y = type_block(d, w, h, spec, fy - int(h * 0.030))
    wall_h = y - int(h * 0.038)
    wall_colors(im, d, w, wall_h, 48, 16)
    d.rectangle([0, wall_h - 3, w, wall_h], fill=(0, 0, 0))
    say(out, im, wall_h, w, h)


def make_film(w, h, out, cols=8):
    im = Image.new('RGB', (w, h), BG)
    d = ImageDraw.Draw(im)
    fy = footer(d, w, h, 'v1.0　2026', '13 组 · 128 部 · 256 参考')
    spec = dict(cap='',
                kicker='视 觉 参 考 全 集   Ⅱ　配 套 片 单',
                title='影片片单',
                en='1 2 8   F I L M S   I N   C O L O R',
                sub='与《色彩与影调》128 条对应的经典影片',
                kai='一条一部主片 · 页首原片画面 · 逐部介绍 · 同调参考')
    n = len(load_frames())
    rows = (n + cols - 1) // cols
    spec['cap'] = '上：%d 部主片的页首原片画面，%d 列 × %d 行，按书中条目顺序排列' % (n, cols, rows)
    y = type_block(d, w, h, spec, fy - int(h * 0.030))
    wall_h = y - int(h * 0.038)
    wall_frames(im, w, cols, rows, wall_h)
    d.rectangle([0, wall_h - 3, w, wall_h], fill=(0, 0, 0))
    say(out, im, wall_h, w, h)


def main():
    dc = os.path.join(BOOK_C, '03_图版')
    df = os.path.join(BOOK_F, '03_图版')
    make_color(2480, 3508, os.path.join(dc, '封面_A4.jpg'))
    make_color(1600, 2400, os.path.join(dc, '封面_2x3.jpg'))
    make_color(1200, 1200, os.path.join(dc, '封面_1x1.jpg'))
    make_film(2480, 3508, os.path.join(df, '封面_A4.jpg'))
    make_film(1600, 2400, os.path.join(df, '封面_2x3.jpg'))


if __name__ == '__main__':
    main()
