# -*- coding: utf-8 -*-
"""Search Console の「ページ×検索語」（Apps Script が出す gsc_page_query_<事業>.json）から、
コラムの「訪問KW」（実際に検索されて表示・クリックされた語）を、URL・KW対応表（data/content_map/content_map.csv）の右端の列へ書く。

【重要】訪問KWは、施策開始時に決める「設計KW」（メインKW・サブKW の列）とは別物。設計KWの列・KWの出典は、このスクリプトでは書き換えない。
        （2026-11-30 中島さんの指摘：設計KWと訪問KWが合うかを確認するため、列を分ける）

- 入力：生成AI\\00_data\\gsc_page_query_{UN,SCH,MED,IS}.json（apps_script/dsp_dashboard_auto.gs の run_pageQuery_<事業> が出力）
        data/content_map/content_map.csv（中島さんが修正した版が正。build_content_map.py は再実行しない）
- 訪問KWの選び方：指名検索（オンワード・ラフィーリア等。JSON の印）を除き、クリック数の多い順（同数なら表示回数の多い順）。
        期間は2つ：全期間（Search Consoleに残っている約16か月）と 直近90日。
- 書き込み：右端に7列を足す／作り直す（既存の列の並びは変えない）：
        訪問KW（SC上位1位）／訪問KWのクリック数／訪問KWの表示回数／訪問KWの平均順位／訪問KW上位3語／訪問KW直近90日の上位／SC取得期間。
        URL が JSON にある全コラムの行に入れる。再実行すると、この7列は作り直す。
- 書き換える前に、CSV の控えを backup/ に作る。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\fill_kw_from_gsc.py --dry-run   # 書かずに件数だけ
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\fill_kw_from_gsc.py             # 書く
  --restore-design-kw <控えのCSV>  最初の版（2026-11-30 20:21）が設計KWの列に入れてしまった検索語を、控えの値に戻す（1回だけ使う）
"""
import os, sys, csv, json, shutil, datetime, argparse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSV_PATH = os.path.join(ROOT, 'data', 'content_map', 'content_map.csv')
GSC_DIR = os.path.join(os.path.expanduser('~'), 'Box', '事業推進Div□', 'DX推進課', '生成AI', '00_data')
NEW_COLS = ['訪問KW（SC上位1位）', '訪問KWのクリック数', '訪問KWの表示回数', '訪問KWの平均順位', '訪問KW上位3語', '訪問KW直近90日の上位', 'SC取得期間']
OLD_COLS = ['SC上位の検索語', 'SCクリック数', 'SC表示回数', 'SC平均順位', 'SC上位3語', 'SC直近90日の上位語']  # 最初の版の列名（作り直すので消す）
OLD_SRC = 'Search Console（上位の検索語）'


def norm(u):
    return (u or '').strip().replace('http://', 'https://').rstrip('/')


def rank(rows):
    """指名検索を除き、クリック数→表示回数の順に並べた [(検索語, クリック, 表示, 順位)]"""
    xs = [(r[1], r[2], r[3], r[4]) for r in rows if not r[5]]
    xs.sort(key=lambda x: (-x[1], -x[2]))
    return xs


def read_csv(path):
    raw = open(path, 'rb').read()
    for enc in ('utf-8-sig', 'cp932'):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            text = None
    assert text is not None
    rd = list(csv.reader(text.splitlines(True)))
    return rd[0], rd[1:]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--restore-design-kw', default='')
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
    head, body = read_csv(CSV_PATH)
    base_cols = [h for h in head if h not in NEW_COLS and h not in OLD_COLS]
    keep = [head.index(h) for h in base_cols]
    new_head = base_cols + NEW_COLS
    restored = 0
    backup_rows = None
    if a.restore_design_kw:
        bh, bb = read_csv(a.restore_design_kw)
        assert len(bb) == len(body), '控えと行数が違います'
        backup_rows = [dict(zip(bh, r + [''] * (len(bh) - len(r)))) for r in bb]
    cnt = {'コラムでURLあり': 0, 'SCに載っている': 0, 'SCに載っていない': 0}
    out_rows = []
    for n, r in enumerate(body):
        r = r + [''] * (len(head) - len(r))
        row = [r[i] for i in keep] + [''] * len(NEW_COLS)
        d = dict(zip(new_head, row))
        if backup_rows is not None and OLD_SRC in d['KWの出典']:
            # 最初の版が設計KWの列へ入れた検索語を、控えの値（中島さんの修正版）に戻す
            d['メインKW'] = backup_rows[n]['メインKW']
            d['KWの出典'] = backup_rows[n]['KWの出典']
            restored += 1
        if d['種類'] == 'コラム' and d['URL'].strip():
            cnt['コラムでURLあり'] += 1
            pg = pages.get(norm(d['URL']))
            ra = rank(pg.get('all', [])) if pg else []
            rr = rank(pg.get('recent', [])) if pg else []
            if ra:
                cnt['SCに載っている'] += 1
                t = ra[0]
                d['訪問KW（SC上位1位）'], d['訪問KWのクリック数'], d['訪問KWの表示回数'], d['訪問KWの平均順位'] = t[0], t[1], t[2], t[3]
                d['訪問KW上位3語'] = ' / '.join('%s（クリック%d・表示%d・順位%.1f）' % x for x in ra[:3])
                d['SC取得期間'] = '全期間 ' + period.get('all', '') + '／直近90日 ' + period.get('recent', '')
                if rr:
                    d['訪問KW直近90日の上位'] = '%s（クリック%d・表示%d・順位%.1f）' % rr[0]
            else:
                cnt['SCに載っていない'] += 1
        out_rows.append([d[h] for h in new_head])

    log = ['訪問KWの書き込み%s' % ('（書き込まず確認のみ）' if a.dry_run else '')] + ['  %s：%d' % (k, v) for k, v in cnt.items()]
    if a.restore_design_kw:
        log.append('  設計KWの列を控えの値に戻した行：%d' % restored)
    if not a.dry_run:
        bdir = os.path.join(ROOT, 'backup')
        os.makedirs(bdir, exist_ok=True)
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        bp = os.path.join(bdir, 'content_map.before_visit_kw_%s.csv' % stamp)
        shutil.copy2(CSV_PATH, bp)
        with open(CSV_PATH, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.writer(f)
            w.writerow(new_head)
            w.writerows(out_rows)
        log.append('控え：' + os.path.relpath(bp, ROOT))
    sys.stdout.buffer.write(('\n'.join(log) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
