# -*- coding: utf-8 -*-
"""DSP（ADMATRIX DSP）の施策の KPI 実績を、クライドの広告レポートから入れる（2026-12-25）。

元：00_data の「クライド作成｜ADMATRIXDSP｜<年.月>.xlsx」と、社内の「月次レポート」フォルダの「クライド作成｜ADMATRIX DSP｜<年.月>.xlsx」のうち、
    すべて（月別の表を合わせて使う。同じ月は新しいレポートの値。2026-12-25 に 25.11〜26.11 の13冊で、同じ月の数字が一致することを確認）。
    シート「ディスプレイ広告月別」の月次の表（行の見出しが「2026/3-SCH」のように、年/月-事業。IS と SCH だけ配信している）。
    企業別のシートは読まない。
期間：公開日+1か月の月（その月の1日〜末日。事業全体の数値）。IS No.121 に人が入れていた実績（対象期間：公開の翌月）と同じ決まり。
対象：種類が DSP、状態が候補以外、公開日あり、事業が IS／SCH。
      指標名が下の NAMES にあり、実績が空の組だけ入れる。目標は触らない。レポートに無い月は入れない。
値の書き方：「0.048%（2026年3月・SCH全体。表示2,769,216／クリック1,322）」のように、数値のあとに月と内訳を添える。
使い方：python -I fill_dsp_actuals.py（案だけ）／--apply（控えを取って書き込み）
出力：data/kpi_review/DSP実績_入力案.csv
"""
import argparse, csv, glob, json, os, re, shutil, sys, tempfile, time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_kpi_page_targets import parse_date, month_window
import check_design_kw_match as dk
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'DSP実績_入力案.csv')
MONTHLY_DIR = os.path.join(os.path.expanduser('~'), 'Box', 'マーケティンググループ', 'デジタルマーケティングDiv', 'マーケティング本部', '月次レポート')
NAMES = ('クリック率 (CTR)', 'CPM (Cost per Mille)', 'インプレッション数 (Impressions)', 'クリック数 (Clicks)', 'CPC')


def report_key(p):
    m = re.search(r'(\d+)\.(\d+)\.xlsx$', p)
    return (int(m.group(1)), int(m.group(2))) if m else (0, 0)


def load_table():
    fs = glob.glob(os.path.join(dk.DATA_DIR, 'クライド作成｜ADMATRIXDSP｜*.xlsx'))
    fs += glob.glob(os.path.join(MONTHLY_DIR, 'クライド作成｜ADMATRIX DSP｜*.xlsx'))   # 過去分（毎月のレポート）
    fs = sorted(fs, key=report_key)
    if not fs:
        sys.exit('クライドの広告レポートが見つかりません')
    tbl = {}
    for n, f in enumerate(fs):      # 古いレポートから順に読み、同じ月は新しいレポートの値にする（新しいレポートには古い月が載っていないことがある）
        tmp = os.path.join(tempfile.mkdtemp(), 'copy%d.xlsx' % n)
        shutil.copy(f, tmp)
        wb = openpyxl.load_workbook(tmp, data_only=True, read_only=True)
        if 'ディスプレイ広告月別' not in wb.sheetnames:
            continue
        cols = None
        for r in wb['ディスプレイ広告月別'].iter_rows(values_only=True):
            v = [x for x in r if x is not None]
            if not v:
                continue
            if v[0] == '年/月':
                cols = list(v)
                continue
            m = re.fullmatch(r'(\d{4})/(\d{1,2})-(IS|SCH)', str(v[0]).strip())
            if cols and m:
                tbl[(m.group(3), '%s-%02d' % (m.group(1), int(m.group(2))))] = dict(zip(cols, v))
            elif cols and str(v[0]).startswith('前月比'):
                break
    return os.path.basename(fs[-1]), tbl


def value(name, row, biz, ym):
    imp, clk, cost = row['表示回数'], row['クリック数'], row['ご利用金額']
    tag = '%d年%d月・%s全体' % (int(ym[:4]), int(ym[5:]), biz)
    if name == 'クリック率 (CTR)':
        return '%.3f%%（%s。表示%s／クリック%s）' % (clk / imp * 100, tag, format(imp, ','), format(clk, ','))
    if name == 'CPM (Cost per Mille)':
        return '%d円（%s。ご利用金額%s円／表示%s）' % (round(cost / imp * 1000), tag, format(cost, ','), format(imp, ','))
    if name == 'インプレッション数 (Impressions)':
        return '%d（%s）' % (imp, tag)
    if name == 'クリック数 (Clicks)':
        return '%d（%s）' % (clk, tag)
    return '%d円（%s。ご利用金額%s円／クリック%s）' % (round(cost / clk), tag, format(cost, ','), format(clk, ','))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    src, tbl = load_table()
    d = json.load(open(DATA, encoding='utf-8'))
    out = [['事業', '施策No', '公開日', '対象の月', '位置', '指標名', '入れる値', '状態']]
    writes = []
    for b in ('IS', 'SCH'):
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag') or s.get('cat') != 'DSP' or s.get('status') == '候補':
                continue
            rel = parse_date(s.get('release'))
            for i, k in enumerate(s.get('kpiSets') or []):
                if not k or (k.get('kpi') or '') not in NAMES:
                    continue
                lab = [b, s['no'], rel.isoformat() if rel else '']
                if not rel:
                    out.append(lab + ['', i + 1, k['kpi'], '', '公開日なし']); continue
                ym = month_window(rel, 1)[0][:7]
                if k.get('actual'):
                    out.append(lab + [ym, i + 1, k['kpi'], '', 'すでに実績あり（変えない）']); continue
                row = tbl.get((b, ym))
                if not row or not row.get('表示回数'):
                    out.append(lab + [ym, i + 1, k['kpi'], '', 'レポートにこの月が無い']); continue
                val = value(k['kpi'], row, b, ym)
                out.append(lab + [ym, i + 1, k['kpi'], val, '入力案'])
                writes.append((s, i, val))
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(out)
    rep = ['いちばん新しいレポート：' + src, '月別の表：%d 行（事業×月）' % len(tbl), '入力案：' + OUT, '入れる実績：%d 個' % len(writes)]
    rep += ['  ' + ' | '.join(str(x) for x in r) for r in out[1:]]
    if a.apply and writes:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_dsp_actuals_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
        for s, i, val in writes:
            s['kpiSets'][i]['actual'] = val
            if i == 0:
                s['actual'] = val
            s['updatedAt'] = now
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep += ['書き込みました：' + DATA, '控え：' + bk]
    elif not a.apply:
        rep.append('（案だけ。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
