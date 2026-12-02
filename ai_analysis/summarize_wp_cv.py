# -*- coding: utf-8 -*-
"""4事業の実績ファイル（社内ドキュメント｜マーケティング本部｜{UN,SCH,MED,IS}｜実績.xlsm）の「流入チャネル別顧客一覧」から、
CVフラグ（どのフォーム・メルマガのCTAでCVしたか）ごとの件数を、CV年月別に数える。個人情報（氏名・メール・会社名など）は読まない・出さない。
出力：data/kpi_review/WP_CVフラグ別件数.csv（事業, CVフラグ, CV年月, 件数）。WPのダウンロード数（KPI①ホワイトペーパーDL数）の元データ。
使い方：python -I summarize_wp_cv.py
"""
import csv, os, shutil, sys, tempfile
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOC = r'C:\Users\612316\Box\マーケティンググループ\デジタルマーケティングDiv\マーケティング本部\社内ドキュメント'
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'WP_CVフラグ別件数.csv')


def main():
    rows_out = [['事業', 'CVフラグ', 'CV年月', '件数']]
    rep = []
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        src = os.path.join(DOC, 'マーケティング本部｜%s｜実績.xlsm' % biz)
        tmp = os.path.join(tempfile.mkdtemp(), 'x.xlsm')
        shutil.copy2(src, tmp)
        wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True, keep_vba=False)
        ws = wb['流入チャネル別顧客一覧']
        it = ws.iter_rows(values_only=True)
        hdr = [str(v).strip() if v is not None else '' for v in next(it)]
        fi, yi = hdr.index('CVフラグ'), hdr.index('CV年月')
        cnt = {}
        for r in it:
            if not r or len(r) <= max(fi, yi):
                continue
            f = r[fi]
            if f in (None, ''):
                continue
            ym = str(r[yi])[:7] if r[yi] not in (None, '') else ''
            k = (str(f).strip(), ym)
            cnt[k] = cnt.get(k, 0) + 1
        wb.close()
        for (f, ym), n in sorted(cnt.items()):
            rows_out.append([biz, f, ym, n])
        rep.append('%s：CVあり %d 件／フラグ %d 種類' % (biz, sum(cnt.values()), len({k[0] for k in cnt})))
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows_out)
    rep.append('出力：' + OUT)
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
