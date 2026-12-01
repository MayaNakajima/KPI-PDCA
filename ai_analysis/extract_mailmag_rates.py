# -*- coding: utf-8 -*-
"""月次定例レポート（pptx。2025年版・2026年版）の「メルマガNo.○｜配信レポート」スライドから、
メルマガ1通ごとの 送信数・開封率・クリック率 を拾って、CSVにまとめる（読むだけ。pptxは書き換えない）。

・pptx は zip の中の XML を直接読む（python-pptx 不要）。表の「開封率 | 15.16%」のような行を拾う
・同じ号が複数の月次レポートに再掲されている場合は、1通として数える（事業・No・配信日時が同じもの）。
  「要更新：データ・コメントとも前月のまま」の付箋があるスライドは、前月の再掲なので、その号の最初の掲載を使う
・A/Bテスト（A/B・ABテスト）の号は、AとBを別々の行に出す（平均の計算では、号ごとにAとBの平均を1通として扱う）
・クリックスルー率＝クリックした人 ÷ 開封した人（レポートの定義）。表には無いので、クリック率 ÷ 開封率 で計算した値を入れる（※分母が送信数か到達数かの違いは無視した近似）
出力：data/kpi_review/メルマガ配信レポート_全号.csv（git管理外。個人情報は含まない。集計値だけ）
使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\extract_mailmag_rates.py
"""
import csv, os, re, sys, zipfile
import xml.etree.ElementTree as ET

BASE = r'C:\Users\612316\株式会社オンワードホールディングス\【外部】マーケティング｜FLUED様 - 一般｜FLUED様'
FILES = [('2025', 'FLUED｜2025｜月次定例レポート.pptx'), ('2026', 'FLUED｜2026｜月次定例レポート.pptx')]
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ配信レポート_全号.csv')
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'


def slides(path):
    z = zipfile.ZipFile(path)
    names = sorted([n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)], key=lambda n: int(re.search(r'(\d+)', n.split('/')[-1]).group(1)))
    for i, n in enumerate(names, 1):
        root = ET.fromstring(z.read(n))
        in_tbl = set()
        tbls = list(root.iter(A + 'tbl'))
        for t in tbls:
            for p in t.iter(A + 'p'):
                in_tbl.add(id(p))
        paras = []
        for p in root.iter(A + 'p'):
            if id(p) in in_tbl:
                continue
            s = ''.join(x.text or '' for x in p.iter(A + 't')).strip()
            if s:
                paras.append(s)
        rows = []
        for t in tbls:
            for tr in t.iter(A + 'tr'):
                cells = [' '.join(''.join(x.text or '' for x in p.iter(A + 't')).strip() for p in tc.iter(A + 'p')).strip() for tc in tr.iter(A + 'tc')]
                rows.append(cells)
        yield i, paras, rows


def num(s):
    m = re.search(r'([0-9][0-9,]*\.?[0-9]*)', str(s or ''))
    return float(m.group(1).replace(',', '')) if m else None


def main():
    recs = []
    for tag, nm in FILES:
        for i, paras, rows in slides(os.path.join(BASE, nm)):
            title = next((p for p in paras if '配信レポート' in p and '｜' in p), None)
            if not title or '年間まとめ' in title:
                continue
            m = re.match(r'^(UN|SCH|MED|IS)｜', title)
            mn = re.search(r'メルマガ\s*(?:No\.?\s*)?(\d+)', title)
            if not m or not mn:
                continue
            biz, no = m.group(1), mn.group(1)
            variant = []
            if '内製' in title: variant.append('内製')
            if 'リライト' in title: variant.append('リライト')
            if re.search(r'A/B|ABテスト', title): variant.append('ABテスト')
            when = next((re.search(r'(\d{4}/\d{1,2}/\d{1,2})', p).group(1) for p in paras if p.startswith('配信日時') and re.search(r'(\d{4}/\d{1,2}/\d{1,2})', p)), '')
            stale = any('前月のまま' in p for p in paras)
            vals = {}
            for r in rows:
                if len(r) >= 2 and r[0] in ('送信数', '送信成功数', '開封率', 'クリック率', 'CV数'):
                    vals[r[0]] = r[1:]
            if '開封率' not in vals:
                continue
            ncol = max(len(v) for v in vals.values())
            for c in range(ncol):
                def g(k):
                    v = vals.get(k, [])
                    return num(v[c]) if c < len(v) else None
                recs.append({'出典': '%s版 スライド%d' % (tag, i), '事業': biz, 'No': no, '種類': '・'.join(variant) or '通常', 'パターン': ('AB'[c] if ncol > 1 and c < 2 else ''),
                             '配信日': when, '送信数': g('送信数'), '開封率': g('開封率'), 'クリック率': g('クリック率'), 'CV数': g('CV数'), '前月のまま付箋': stale})
    # 同じ号の重複を除く（事業・No・種類・パターン・配信日）。付箋なしの掲載を優先
    best = {}
    for r in recs:
        key = (r['事業'], r['No'], r['種類'], r['パターン'], r['配信日'])
        cur = best.get(key)
        if cur is None or (cur['前月のまま付箋'] and not r['前月のまま付箋']):
            best[key] = r
    rows = sorted(best.values(), key=lambda r: (r['事業'], r['配信日'], int(r['No'])))
    for r in rows:
        r['クリックスルー率（計算）'] = round(r['クリック率'] / r['開封率'] * 100, 2) if r['開封率'] and r['クリック率'] is not None else ''
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    cols = ['事業', 'No', '種類', 'パターン', '配信日', '送信数', '開封率', 'クリック率', 'クリックスルー率（計算）', 'CV数', '出典', '前月のまま付箋']
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in rows:
            w.writerow([r[c] for c in cols])
    cnt = {}
    for r in rows:
        cnt[r['事業']] = cnt.get(r['事業'], 0) + 1
    sys.stdout.buffer.write(('出力：%s\n拾った行：%d（重複除去前 %d）／事業別：%s\n' % (OUT, len(rows), len(recs), cnt)).encode('utf-8'))


if __name__ == '__main__':
    main()
