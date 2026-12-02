# -*- coding: utf-8 -*-
"""メルマガ1通ごとの配信実績（配信数・開封率・クリック率・クリックスルー率）の表を作る。個人情報は含まない（1通＝1行の集計値だけ）。

元データ（2026-12-01 中島さんが用意）
  ・HubSpot移行後（2025-07〜）… 00_data の hubspot-custom-report-{un,sch,med,is}-e-*.xlsx の「HubSpot Export Summary」シート
        開封率＝開封数÷配信済み／クリック率＝クリック数÷配信済み／クリックスルー率＝クリック数÷開封数（HubSpotの値そのまま）
  ・HubSpot移行前（〜2025-06）… 社内ドキュメント｜マーケティング本部｜b-dash｜移行データ｜BI の シナリオ_シナリオ配信実績の一覧_*.csv
        開封率＝開封数÷配信成功数／クリック率（CTR）＝クリック数÷配信成功数／クリックスルー率＝クリック数÷開封数（HubSpotと同じ式にそろえて計算）
        6ファイルは同じデータの粒度違いなので、いちばん行数の多い1つ（タスクIDつき）だけを使う
出力：data/kpi_review/メルマガ配信実績_通別.csv
      列：事業, メルマガNo, 版（A／B／re＝リライト／空）, 配信日, 配信数, 開封率, クリック率, クリックスルー率, 元, メール名
使い方：python -I build_mailmag_table.py
"""
import csv, glob, os, re, sys, datetime
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = r'C:\Users\612316\Box\事業推進Div□\DX推進課\生成AI\00_data'
BDASH = r'C:\Users\612316\Box\マーケティンググループ\デジタルマーケティングDiv\マーケティング本部\社内ドキュメント\マーケティング本部｜b-dash｜移行データ｜BI'
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ配信実績_通別.csv')

HS_RE = re.compile(r'^(?:\((a|b)\)\s*)?(un|sch|med|is)｜(?:定期|内製)?メルマガ\s*(?:no\.?)?\s*(\d+)\s*(リライト|a|b)?(.*)$')
BD_BIZ = [('企業UN', 'UN'), ('スクール', 'SCH'), ('メディカル', 'MED'), ('インサイトセールス', 'IS')]
BD_RE = re.compile(r'メルマガ\s*No\.?\s*(\d+)\s*(リライト|[ABab])?')


def kubun(text):
    """メールの区分。シナリオ／フォロー／特別配信（テレビ放映告知・取材告知など。展示会は定期）／定期（それ以外）。
    目標の計算では、定期だけで事業別の中央値を出し、シナリオはシナリオだけで出す。フォロー・特別配信は計算に入れない（2026-12-02 中島さん決定）"""
    t = (text or '').lower()
    if 'シナリオ' in t:
        return 'シナリオ'
    if re.search(r'(フォロー|未問合せ)', t):
        return 'フォロー'
    if re.search(r'(カンブリア|tv放映|テレビ|放映|取材告知|再配信告知|セミナー)', t):      # 展示会は定期として扱う（2026-12-02 中島さん決定）
        return '特別配信'
    return '定期'


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def hubspot():
    rows = []
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        fs = sorted(glob.glob(os.path.join(DATA_DIR, 'hubspot-custom-report-%s-e-*.xlsx' % biz.lower())))
        if not fs:
            continue
        wb = openpyxl.load_workbook(fs[-1], read_only=True, data_only=True)
        ws = wb['HubSpot Export Summary']
        ws.reset_dimensions()
        it = ws.iter_rows(values_only=True)
        hdr = [str(v).strip() if v is not None else '' for v in next(it)]
        ix = {h: i for i, h in enumerate(hdr)}
        for r in it:
            if not r or not r[0]:
                continue
            name = str(r[0]).strip()
            m = HS_RE.match(name)
            if not m or biz.lower() != m.group(2):
                continue
            if re.search(r'(確認用|テスト|検証)', name):
                continue
            ab, _, n, suf, rest = m.groups()
            if suf == 'リライト':
                var = 're'
            elif suf in ('a', 'b'):
                var = suf.upper()
            elif ab:
                var = ab.upper()
            elif re.match(r'\s*[｜|]\s*リライト', rest or ''):
                var = 're'
            else:
                var = ''
            dt = r[ix['公開／送信日 - 日次']]
            d = dt.date().isoformat() if isinstance(dt, datetime.datetime) else str(dt)[:10]
            rows.append([biz, n, var, d, num(r[ix['配信済み']]), num(r[ix['開封率']]), num(r[ix['クリック率']]), num(r[ix['クリックスルー率']]), 'HubSpot', name, kubun(name)])
        wb.close()
    return rows


def bdash():
    fs = sorted(glob.glob(os.path.join(BDASH, 'シナリオ_*.csv')))
    best, best_rows = None, None
    for f in fs:
        rows = None
        for enc in ('cp932', 'utf-8-sig'):
            try:
                rows = list(csv.DictReader(open(f, encoding=enc)))
                break
            except Exception:
                pass
        if rows and (best_rows is None or len(rows) > len(best_rows)):
            best, best_rows = f, rows
    res = {}
    for r in best_rows or []:
        nm = r['シナリオ配信設定名'] or ''
        biz = next((c for k, c in BD_BIZ if nm.startswith(k)), None)
        m = BD_RE.search(nm)
        if not biz or not m or '検証' in nm:
            continue
        var = {'リライト': 're'}.get(m.group(2) or '', (m.group(2) or '').upper())
        sent, ok = num(r['配信数']), num(r['配信成功数'])
        op, ck = num(r['開封数']), num(r['クリック数'])
        if not ok:
            continue
        d = r['配信開始日時'][:10].replace('/', '-')
        key = (biz, m.group(1), var)
        row = [biz, m.group(1), var, d, ok, op / ok, ck / ok, (ck / op) if op else None, 'b-dash', nm, kubun(nm + ' ' + (r.get('配信コンテンツ名') or ''))]
        if key not in res or ok > res[key][4]:
            res[key] = row
    return list(res.values())


def main():
    hs, bd = hubspot(), bdash()
    allrows = hs + bd
    allrows.sort(key=lambda r: (r[0], r[3]))
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(['事業', 'メルマガNo', '版', '配信日', '配信数', '開封率', 'クリック率', 'クリックスルー率', '元', 'メール名', '区分'])
        for r in allrows:
            w.writerow([r[0], r[1], r[2], r[3], '' if r[4] is None else int(r[4])] + ['' if v is None else round(v, 6) for v in r[5:8]] + r[8:])
    cnt = {}
    for r in allrows:
        cnt[(r[0], r[8])] = cnt.get((r[0], r[8]), 0) + 1
    rep = ['出力：' + OUT, '通数：HubSpot %d／b-dash %d' % (len(hs), len(bd))]
    rep += ['  %s %s %d通' % (k[0], k[1], v) for k, v in sorted(cnt.items())]
    kc = {}
    for r in allrows:
        kc[r[10]] = kc.get(r[10], 0) + 1
    rep.append('区分：' + '・'.join('%s %d通' % (k, v) for k, v in sorted(kc.items())))
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
