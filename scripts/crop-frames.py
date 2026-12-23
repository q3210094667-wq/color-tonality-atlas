# -*- coding: utf-8 -*-
"""把 _src 里的原帧裁成 17:5.4 页宽横幅，写入 画面/<no>.jpg，并报告等效印刷精度。

- 裁剪保留中偏上（人脸多在画面上部），纵向裁掉的部分上下按 0.42/0.58 分配。
- 宽度大于 1900 的缩到 1900（docx 里 17cm ≈ 284dpi，足够）。
- 低于 1200 宽的标 LOW，排版时可按需缩栏。
"""
import io, os, sys
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'film')
BASE = os.path.join(BOOK, '00_数据', '画面')
SRC = os.path.join(BASE, '_src')
R = 17 / 5.4


def crop_one(fp, out):
    im = Image.open(fp).convert('RGB')
    w, h = im.size
    nh = int(round(w / R))
    if nh < h:
        top = int((h - nh) * 0.42)
        im = im.crop((0, top, w, top + nh))
    else:
        nw = int(round(h * R))
        left = (w - nw) // 2
        im = im.crop((left, 0, left + nw, h))
    if im.width > 1900:
        im = im.resize((1900, int(round(1900 / R))), Image.LANCZOS)
    im.save(out, quality=90, optimize=True)
    return im.size


def main():
    only = sys.argv[1:]
    rows = []
    for f in sorted(os.listdir(SRC)):
        no, ext = os.path.splitext(f)
        if ext.lower() not in ('.jpg', '.jpeg', '.png'):
            continue
        if only and no not in only:
            continue
        out = os.path.join(BASE, no + '.jpg')
        try:
            size = crop_one(os.path.join(SRC, f), out)
        except Exception as e:
            print('%s 失败 %s' % (no, e))
            continue
        dpi = size[0] / (17 / 2.54)
        rows.append((no, size[0], size[1], dpi))
    for no, w, h, dpi in rows:
        flag = 'LOW' if w < 1200 else ('OK ' if dpi >= 200 else 'MID')
        print('%s  %4dx%-4d  %3.0f dpi  %s' % (no, w, h, dpi, flag))
    print('共 %d 张' % len(rows))


if __name__ == '__main__':
    main()
