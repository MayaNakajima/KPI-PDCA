# -*- coding: utf-8 -*-
"""WP施策の KPI①・④「ホワイトペーパーDL数」の実績を入れる（2026-12-01 中島さん確認済み）。

元：data/kpi_review/WP_DL数_入力案.csv（make_wp_dl_proposal.py が作る。4事業の実績ファイルのCVフラグ×CV年月）
期間：①＝公開日+1か月／④＝公開日+3か月の月初〜月末（④は 2026-12-25 追加）。まだ終わっていない月・公開日なしは空欄のまま。
確認済みの扱い：IS WP2〜4＝0件／MED WP2（No.217）＝0件（同じ月の「お役立ち資料DL」2件はWP1かWP2か不明だが0のまま）／UN WP4＝月が終わっていないので空欄
入れ方：指標名が「ホワイトペーパーDL数」で実績が空の組だけ。目標は触らない。
使い方：python -I fill_wp_dl.py（案だけ）／python -I fill_wp_dl.py --apply（控えを取って書き込み）
"""
import argparse, csv, json, os, shutil, sys, time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
SRC = os.path.join(ROOT, 'data', 'kpi_review', 'WP_DL数_入力案.csv')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    rows = list(csv.reader(open(SRC, encoding='utf-8-sig')))[1:]
    todo = {(r[0], r[1], int(r[9]) if len(r) > 9 and r[9] else 1): r for r in rows if r[5] != '' and r[7].startswith('入力案')}
    rep, n = [], 0
    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('deleteFlag') or s.get('cat') != 'WP':
                continue
            for pos in (1, 4):
                r = todo.get((b, str(s.get('no')), pos))
                if not r:
                    continue
                ks = s.get('kpiSets') or []
                k = ks[pos - 1] if len(ks) >= pos else None
                mark = '①' if pos == 1 else '④'
                if not k or (k.get('kpi') or '') != 'ホワイトペーパーDL数':
                    rep.append('  %s No.%s %s：指標名が「ホワイトペーパーDL数」ではない（入れない）' % (b, s['no'], mark)); continue
                if k.get('actual'):
                    rep.append('  %s No.%s %s：すでに実績あり（変えない）' % (b, s['no'], mark)); continue
                rep.append('  %s No.%s %s（WP%s・%s）→ %s件' % (b, s['no'], mark, r[2], r[4], r[5]))
                n += 1
                if a.apply:
                    k['actual'] = str(int(float(r[5])))
                    s['updatedAt'] = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
    head = ['入れる実績：%d 個' % n]
    if a.apply:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_wp_dl_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        # 控えは書き込み前の状態にしたいので、上でデータを変えた後ではなく、元のファイルをコピーしている（DATAはまだ未保存）
        for b in d['shisaku']:
            for s in d['shisaku'][b]:
                ks = s.get('kpiSets')
                if ks:
                    s['kpi'], s['goal'], s['actual'] = ks[0].get('kpi'), ks[0].get('goal'), ks[0].get('actual')
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep += ['書き込みました：' + DATA, '控え：' + bk]
    else:
        rep.append('（書き込みなし。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(head + rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
