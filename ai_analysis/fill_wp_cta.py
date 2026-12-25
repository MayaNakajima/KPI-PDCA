# -*- coding: utf-8 -*-
"""WP施策の KPI②・⑤「CTAクリック数」の実績を入れる（2026-12-25 確認済み）。

決まり：
  CTAクリック数 ＝ GA4 の cta_click のうち、その WP の印（cta_cv＝「wp＋WP番号」。例：wp5）が付いた回数。
                  数えるのは、コラム・実績事例・お知らせのページ（/column/・/case/・/news/）で押された分だけ（kpi_page_<事業>.json に入っている範囲）。
  期間：②＝公開日+1か月の月初〜月末／⑤＝公開日+3か月の月初〜月末。
  2026-04 以前の月は計測前なので空欄（0 にはしない）。番号なしの「wp」や「wp2wp3wp4」のような印は、どの WP か決められないので数えない。
  その WP の印が、どの月にも1回も記録されていないときは、印が付いていない可能性があるので入れない（0 にはしない）。
  kpi_page に入っていない月（コラム・実績事例の検証期間に当たらない月）は空欄のまま（一覧に理由を出す）。
入れ方：指標名が「CTAクリック数」で実績が空の組だけ。目標は触らない。
使い方：python -I fill_wp_cta.py（案だけ）／--apply（控えを取って書き込み）
出力：data/kpi_review/WP_CTAクリック数_入力案.csv
"""
import argparse, csv, datetime, json, os, shutil, sys, time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_kpi_page_targets import parse_date, month_window
import check_design_kw_match as dk

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'WP_CTAクリック数_入力案.csv')
CTA_START = '2026-05-01'
NAME = 'CTAクリック数'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    last_ok = (datetime.date.today() - datetime.timedelta(days=3)).isoformat()
    cv = {}   # 事業 → {年月: {印: 回数}}（年月のキーがあれば、その月は取得済み）
    for b in ('UN', 'SCH', 'MED', 'IS'):
        f = os.path.join(dk.DATA_DIR, 'kpi_page_%s.json' % b)
        if not os.path.exists(f):
            continue
        j = json.load(open(f, encoding='utf-8'))
        m = cv.setdefault(b, {})
        for site in j['sites'].values():
            for ym, rows in site['ga4'].items():
                if isinstance(rows, dict) and list(rows.keys()) == ['error']:
                    continue
                c = m.setdefault(ym, {})
                for v in rows.values():
                    if len(v) > 7 and isinstance(v[7], dict):
                        for k, n in v[7].items():
                            kk = str(k).strip().lower()
                            c[kk] = c.get(kk, 0) + n
    out = [['事業', '施策No', 'WP No.', '公開日', '位置', '対象の月', '入れる値', '状態']]
    writes, st = [], {}

    def note(k):
        st[k] = st.get(k, 0) + 1

    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag') or s.get('cat') != 'WP':
                continue
            ks = s.get('kpiSets') or []
            rel = parse_date(s.get('release'))
            try:
                wn = int(str(s.get('wpNo') or '').strip())
            except ValueError:
                wn = None
            for pos, plus in ((2, 1), (5, 3)):
                k = ks[pos - 1] if len(ks) >= pos else None
                if not k or (k.get('kpi') or '') != NAME:
                    continue
                lab = [b, s['no'], s.get('wpNo') or '', rel.isoformat() if rel else '', pos]
                if wn is None or not rel:
                    out.append(lab + ['', '', 'WP No. か公開日が無い']); note('WP No.・公開日なし'); continue
                w = month_window(rel, plus)
                ym = w[0][:7]
                if k.get('actual'):
                    out.append(lab + [ym, '', 'すでに実績あり（変えない）']); note('すでに入力あり'); continue
                if w[1] > last_ok:
                    out.append(lab + [ym, '', 'まだ終わっていない月']); note('月が未完了'); continue
                if w[0] < CTA_START:
                    out.append(lab + [ym, '', 'CTAクリックの計測が始まる前の月（2026-04以前。空欄のまま）']); note('計測前'); continue
                if ym not in cv.get(b, {}):
                    out.append(lab + [ym, '', 'この月は kpi_page に入っていない（空欄のまま）']); note('月が未取得'); continue
                tag = 'wp%d' % wn
                if not any(tag in c for c in cv[b].values()):
                    out.append(lab + [ym, '', '印「%s」の記録がどの月にも無い（ボタンに印が付いていない可能性。0 にはしない）' % tag]); note('印の記録なし'); continue
                n = cv[b][ym].get(tag, 0)
                out.append(lab + [ym, n, '入力案']); note('入力する')
                writes.append((s, pos - 1, str(int(n))))
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(out)
    rep = ['入力案：' + OUT, '入れる実績：%d 個' % len(writes)] + ['  %s｜%d' % (k, v) for k, v in sorted(st.items())]
    rep += ['  ' + ' | '.join(str(x) for x in r) for r in out[1:]]
    if a.apply and writes:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_wp_cta_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
        for s, i, val in writes:
            s['kpiSets'][i]['actual'] = val
            s['updatedAt'] = now
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep += ['書き込みました：' + DATA, '控え：' + bk]
    elif not a.apply:
        rep.append('（案だけ。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
