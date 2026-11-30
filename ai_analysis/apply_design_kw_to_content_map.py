# -*- coding: utf-8 -*-
"""設計KW表（data/content_map/design_kw.csv。build_design_kw.py が作る）の設計KWを、
URL・KW対応表（data/content_map/content_map.csv）の「メインKW」「サブKW」「KWの出典」へ書く。

- 種類＝コラムの行で、**メインKWが空の行だけ**。すでにあるKW（中島さんが入れたもの・KW設計由来）は変えない。
- 対応表の「施策No」（「,」区切りで複数可）で設計KW表の行を探す。確度が高・中のものだけ（推定は使わない）。
- KWの出典には、設計KW表の出典（校了原稿｜…／KW設計｜…）を書く。訪問KW（SC）の列は触らない。
- 書き換える前に、CSV の控えを backup/ に作る。何度実行しても同じ結果になる。

使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_design_kw_to_content_map.py [--dry-run]
"""
import os, sys, csv, re, shutil, datetime, argparse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CM = os.path.join(ROOT, 'data', 'content_map', 'content_map.csv')
DK = os.path.join(ROOT, 'data', 'content_map', 'design_kw.csv')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()
    dk = {}
    for r in csv.DictReader(open(DK, encoding='utf-8-sig')):
        if r['設計メインKW'].strip() and r['照合の確度'] in ('高', '中'):
            dk.setdefault((r['事業'], str(r['施策No']).strip()), r)
    rd = list(csv.reader(open(CM, encoding='utf-8-sig', newline='')))
    head, body = rd[0], rd[1:]
    ix = {h: i for i, h in enumerate(head)}
    filled, kept, nohit = [], 0, 0
    for r in body:
        r += [''] * (len(head) - len(r))
        if r[ix['種類']] != 'コラム' or not r[ix['URL']].strip():
            continue
        if r[ix['メインKW']].strip():
            kept += 1
            continue
        nos = [n for n in re.split(r'[,、\s]+', r[ix['施策No']].strip()) if n]
        hit = next((dk[(r[ix['事業']], n)] for n in nos if (r[ix['事業']], n) in dk), None)
        if not hit:
            nohit += 1
            continue
        r[ix['メインKW']] = hit['設計メインKW']
        if hit['設計サブKW'].strip() and not r[ix['サブKW']].strip():
            r[ix['サブKW']] = hit['設計サブKW']
        r[ix['KWの出典']] = hit['出典']
        filled.append((r[ix['事業']], r[ix['コラムNo']], hit['設計メインKW']))
    log = ['設計KWの書き込み%s' % ('（書き込まず確認のみ）' if a.dry_run else ''),
           '  メインKWを入れた：%d／すでにあって変更なし：%d／設計KWが見つからず空のまま：%d' % (len(filled), kept, nohit)]
    if not a.dry_run and filled:
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        bp = os.path.join(ROOT, 'backup', 'content_map.before_design_kw_%s.csv' % stamp)
        shutil.copy2(CM, bp)
        with open(CM, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.writer(f)
            w.writerow(head)
            w.writerows(body)
        log.append('控え：' + os.path.relpath(bp, ROOT))
    sys.stdout.buffer.write(('\n'.join(log) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
