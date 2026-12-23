# -*- coding: utf-8 -*-
"""生成画面取图清单，并统计进度。

清单：00_数据/画面_清单.json
每条：no / 条目 / 主片中文 / 主片英文 / 年份 / 检索式 / 状态
状态由磁盘决定：00_数据/画面/<no>.jpg 存在即 done。
"""
import glob, io, json, os

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'film')
DATA = os.path.join(BOOK, '00_数据')
FRAMES = os.path.join(DATA, '画面')
OUT = os.path.join(DATA, '画面_清单.json')

GROUPS = ['配色结构', '影调', '色温与白平衡', '电影调色', '经典配色', '季节与时间色',
          '色彩心理', '特殊色彩处理', '色彩理论', '地域色彩', '年代色彩',
          '配色比例与模板', '肤色与还原']


def load_items():
    items = []
    for fp in sorted(glob.glob(os.path.join(DATA, '影片数据_*.py'))):
        ns = {}
        with io.open(fp, encoding='utf-8') as f:
            exec(compile(f.read(), fp, 'exec'), ns)
        items.extend(ns['ITEMS'])
    return sorted(items, key=lambda x: x['no'])


def main():
    rows = []
    have = 0
    for it in load_items():
        f = it['film']
        q = '%s %s %s 电影 画面 剧照' % (f['cn'], f['en'], it['cn'])
        ok = os.path.exists(os.path.join(FRAMES, '%s.jpg' % it['no']))
        have += ok
        rows.append({'no': it['no'], 'theme': it['cn'], 'grp': it['grp'],
                     'film_cn': f['cn'], 'film_en': f['en'], 'year': f['year'],
                     'query': q, 'done': bool(ok)})
    json.dump(rows, io.open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

    miss = [r['no'] for r in rows if not r['done']]
    print('清单 %d 条，已有画面 %d，待取 %d' % (len(rows), have, len(miss)))
    # 按组打印待取
    for gi, g in enumerate(GROUPS, 1):
        m = [r for r in rows if r['grp'] == g and not r['done']]
        if m:
            print('  第%d组 %s：%s' % (gi, g, ' '.join(r['no'] for r in m)))


if __name__ == '__main__':
    main()
