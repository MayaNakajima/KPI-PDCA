# -*- coding: utf-8 -*-
"""Search Console の「ページ×検索語」（Apps Script が出す gsc_page_query_<事業>.json）から、
コラムのメインKWの候補を作り、URL・KW対応表（data/content_map/content_map.csv）へ書く。

- 入力：生成AI\\00_data\\gsc_page_query_{UN,SCH,MED,IS}.json（apps_script/dsp_dashboard_auto.gs の run_pageQuery_<事業> が出力）
        data/content_map/content_map.csv（中島さんが修正した版が正。build_content_map.py は再実行しない）
- 候補の選び方：指名検索（オンワード・ラフィーリア等。JSON の印）を除き、クリック数の多い順（同数なら表示回数の多い順）。
        期間は2つ：全期間（Search Consoleに残っている約16か月）と 直近90日。メインKWの候補には「全期間」の1位を使う。
- 書き込み：
  - 種類＝コラムで URL があり、**メインKWが空の行だけ**、メインKWに候補1位を入れ、KWの出典に「Search Console（上位の検索語）」を書く。
    すでにメインKW（KW設計・校了原稿・中島さんが入れたもの）がある行は変えない。
  - 列を右端に足す（既存の列の並びは変えない）：SC上位の検索語／SCクリック数／SC表示回数／SC平均順位／SC上位3語／SC直近90日の上位語／SC取得期間。
    URL が JSON にある全コラムの行に入れる（メインKWがある行は参考として）。再実行すると、この7列は作り直す。
- 書き換える前に、CSV の控えを backup/ に作る。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\fill_kw_from_gsc.py --dry-run   # 書かずに件数だけ
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\fill_kw_from_gsc.py             # 書く
"""
import os, sys, csv, json, shutil, datetime, argparse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSV_PATH = os.path.join(ROOT, 'data', 'content_map', 'content_map.csv')
GSC_DIR = os.path.join(os.path.expanduser('~'), 'Box', '事業推進Div□', 'DX推進課', '生成AI', '00_data')
NEW_COLS = ['SC上位の検索語', 'SCクリック数', 'SC表示回数', 'SC平均順位', 'SC上位3語', 'SC直近90日の上位語', 'SC取得期間']
SRC_LABEL = 'Search Console（上位の検索語）'


def norm(u):
    return (u or '').strip().replace('http://', 'https://').rstrip('/')


def rank(rows):
    """指名検索を除き、クリック数→表示回数の順に並べた [(検索語, クリック, 表示, 順位)]"""
    xs = [(r[1], r[2], r[3], r[4]) for r in rows if not r[5]]
    xs.sort(key=lambda x: (-x[1], -x[2]))
    return xs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()

    # 1) JSON を読む
    pages = {}  # norm(url) -> {'all': rows, 'recent': rows}
    period = {}
    for code in ('UN', 'SCH', 'MED', 'IS'):
        p = os.path.join(GSC_DIR, 'gsc_page_query_%s.json' % code)
        if not os.path.exists(p):
            raise SystemExit('見つかりません：' + p)
        j = json.load(open(p, encoding='utf-8'))
        for site, v in j['sites'].items():
            for w, x in v['windows'].items():
                period[w] = '%s〜%s' % (x['start'], x['end'])
                for r in x['rows']:
                    pages.setdefault(norm(r[0]), {}).setdefault(w, []).append(r)

    # 2) CSV を読む
    raw = open(CSV_PATH, 'rb').read()
    text = None
    for enc in ('utf-8-sig', 'cp932'):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            pass
    assert text is not None
    rd = list(csv.reader(text.splitlines(True)))
    head, body = rd[0], rd[1:]
    idx = {h: i for i, h in enumerate(head)}
    base_cols = [h for h in head if h not in NEW_COLS]
    keep = [head.index(h) for h in base_cols]
    new_head = base_cols + NEW_COLS
    cnt = {'コラムでURLあり': 0, 'SCに載っている': 0, 'メインKWを入れた': 0, 'メインKWが既にある（変更なし）': 0, 'SCに載っていない（KW空のまま）': 0}
    out_rows = []
    fill_log = []
    for r in body:
        r = r + [''] * (len(head) - len(r))
        row = [r[i] for i in keep] + [''] * len(NEW_COLS)
        d = dict(zip(new_head, row))
        if d['種類'] == 'コラム' and d['URL'].strip():
            cnt['コラムでURLあり'] += 1
            pg = pages.get(norm(d['URL']))
            kw_empty = not d['メインKW'].strip()
            if pg:
                cnt['SCに載っている'] += 1
                ra = rank(pg.get('all', []))
                rr = rank(pg.get('recent', []))
                if ra:
                    t = ra[0]
                    d['SC上位の検索語'], d['SCクリック数'], d['SC表示回数'], d['SC平均順位'] = t[0], t[1], t[2], t[3]
                    d['SC上位3語'] = ' / '.join('%s（クリック%d・表示%d・順位%.1f）' % x for x in ra[:3])
                    d['SC取得期間'] = '全期間 ' + period.get('all', '') + '／直近90日 ' + period.get('recent', '')
                    if rr:
                        d['SC直近90日の上位語'] = '%s（クリック%d・表示%d・順位%.1f）' % rr[0]
                    if kw_empty:
                        d['メインKW'] = t[0]
                        d['KWの出典'] = SRC_LABEL if not d['KWの出典'].strip() else d['KWの出典'] + '／' + SRC_LABEL
                        cnt['メインKWを入れた'] += 1
                        fill_log.append((d['事業'], d['コラムNo'], t[0]))
                    else:
                        cnt['メインKWが既にある（変更なし）'] += 1
                elif kw_empty:
                    cnt['SCに載っていない（KW空のまま）'] += 1  # 指名検索しか無い
            elif kw_empty:
                cnt['SCに載っていない（KW空のまま）'] += 1
        out_rows.append([d[h] for h in new_head])

    log = ['メインKWの補完%s' % ('（書き込まず確認のみ）' if a.dry_run else '')] + ['  %s：%d' % (k, v) for k, v in cnt.items()]
    if not a.dry_run:
        bdir = os.path.join(ROOT, 'backup')
        os.makedirs(bdir, exist_ok=True)
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        bp = os.path.join(bdir, 'content_map.before_sc_kw_%s.csv' % stamp)
        shutil.copy2(CSV_PATH, bp)
        with open(CSV_PATH, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.writer(f)
            w.writerow(new_head)
            w.writerows(out_rows)
        log.append('控え：' + os.path.relpath(bp, ROOT))
    sys.stdout.buffer.write(('\n'.join(log) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
