# -*- coding: utf-8 -*-
"""メルマガの 開封率・クリック率・クリックスルー率 の事業別の平均（目標を一括で決めるための材料）。読むだけ。

元の数字：
  ① 月次定例レポート（2025年版・2026年版）の配信レポート … ai_analysis/extract_mailmag_rates.py が作る CSV
  ② 施策管理表（取り込み済みデータ）のKPI欄で、メルマガの「実績」が数字だけのもの … ①に同じ号（事業＋メルマガNo.）があれば使わない
号の数え方：A/Bテストの号は、AとBの平均を1通として数える。
クリックスルー率＝クリックした人 ÷ 開封した人。月次レポートには無いので、クリック率 ÷ 開封率 で計算した値（②の実績にクリックスルー率が入っていればそれも使う）。
見せ方：全部／送信数500通以上（少数への配信を除く）／2026年版のみ（直近）の3通り。平均と中央値（外れ値に引っぱられにくい）を両方出す。
出力：data/kpi_review/メルマガ_事業別平均.csv（git管理外）
使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\summarize_mailmag_avg.py
"""
import csv, json, os, re, statistics, sys, unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REP = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ配信レポート_全号.csv')
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ_事業別平均.csv')
NUM = re.compile(r'^\s*([0-9]+(?:\.[0-9]+)?)\s*[%％]?\s*$')


def fnum(v):
    try:
        return float(v)
    except Exception:
        return None


def parse_num(v):
    if v is None:
        return None
    m = NUM.match(unicodedata.normalize('NFKC', str(v)).replace(',', ''))
    return float(m.group(1)) if m else None


def stat(vals):
    if not vals:
        return ['0', '', '', '', '']
    return [len(vals), round(sum(vals) / len(vals), 2), round(statistics.median(vals), 2), round(min(vals), 2), round(max(vals), 2)]


def main():
    # ① 月次レポート：号ごとに1通（A/Bは平均）
    rep = {}
    for r in csv.DictReader(open(REP, encoding='utf-8-sig')):
        key = (r['事業'], r['No'], r['種類'])
        rep.setdefault(key, []).append(r)
    issues = []   # {biz, no, src, sent, open, click, ctr, ver}
    for (biz, no, kind), lst in rep.items():
        def avg(k):
            v = [fnum(x[k]) for x in lst if fnum(x[k]) is not None]
            return sum(v) / len(v) if v else None
        o, c = avg('開封率'), avg('クリック率')
        t = avg('クリックスルー率（計算）')
        sent = avg('送信数')
        ver = '2026' if all(x['出典'].startswith('2026') for x in lst) else '2025'
        issues.append({'biz': biz, 'no': no, 'src': '月次レポート', 'sent': sent, 'open': o, 'click': c, 'ctr': t, 'ver': ver})
    have = {(i['biz'], i['no']) for i in issues}
    # ② 施策管理表：同じ号が①に無いものだけ
    d = json.load(open(DATA, encoding='utf-8'))
    extra = 0
    skipped_no = 0
    zero_skipped = 0
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'].get(biz, []):
            if s.get('deleteFlag') or s.get('status') == '候補' or s.get('cat') != 'メルマガ':
                continue
            vals = {}
            for k in (s.get('kpiSets') or []):
                if not (k and k.get('kpi')):
                    continue
                nm = re.sub(r'\s+', '', k['kpi'])
                a = parse_num(k.get('actual'))
                if a is None:
                    continue
                if '開封率' in nm:
                    vals['open'] = a
                elif nm in ('クリックスルー率',):
                    vals['ctr'] = a
                elif nm in ('クリック率(CTR)', 'CTR', 'メールクリック率(EmailCTR)', 'クリック率（CTR）'):
                    vals['click'] = a
            if not vals:
                continue
            if vals.get('open') == 0:
                zero_skipped += 1      # 開封率0％は実際にはありえない（未入力の「0」）ので、その号は使わない
                continue
            no = str(s.get('mailNo') or '').strip()
            if not re.fullmatch(r'\d+', no):
                skipped_no += 1
                continue
            if (biz, no) in have:
                continue
            extra += 1
            issues.append({'biz': biz, 'no': no, 'src': '施策管理表', 'sent': None, 'open': vals.get('open'), 'click': vals.get('click'), 'ctr': vals.get('ctr'), 'ver': ''})
            have.add((biz, no))
    for i in issues:   # クリックスルー率が無ければ計算
        if i['ctr'] is None and i['open'] and i['click'] is not None:
            i['ctr'] = i['click'] / i['open'] * 100

    bases = [('全部', lambda i: True), ('送信数500通以上', lambda i: i['sent'] is None or i['sent'] >= 500), ('2026年版のみ（直近）', lambda i: i['ver'] == '2026')]
    rows = [['事業', '集計の範囲', '指標', '号の数', '平均', '中央値', '最小', '最大']]
    lines = ['月次レポート %d 通＋施策管理表だけにある号 %d 通（番号が数字でなく除外：%d 行／開封率が未入力の0で除外：%d 行）' % (len(issues) - extra, extra, skipped_no, zero_skipped), '']
    for biz in ('UN', 'SCH', 'MED', 'IS', '全事業'):
        for bname, fn in bases:
            sel = [i for i in issues if (biz == '全事業' or i['biz'] == biz) and fn(i)]
            for lab, key in (('メール開封率（%）', 'open'), ('クリック率（%）', 'click'), ('クリックスルー率（%・計算）', 'ctr')):
                st = stat([i[key] for i in sel if i[key] is not None])
                rows.append([biz, bname, lab] + st)
                lines.append('%s｜%s｜%s｜n=%s 平均%s 中央値%s (%s〜%s)' % ((biz, bname, lab) + tuple(st)))
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows)
    lines.append('')
    lines.append('出力：' + OUT)
    sys.stdout.buffer.write(('\n'.join(lines) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
