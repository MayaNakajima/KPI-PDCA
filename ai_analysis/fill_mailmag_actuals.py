# -*- coding: utf-8 -*-
"""メルマガ施策のKPI欄の「実績」に、HubSpot（移行後）・b-dash（移行前）の配信実績を入れる（2026-12-01）。

元：data/kpi_review/メルマガ配信実績_通別.csv（build_mailmag_table.py が作る。1通＝1行の集計値）
位置：①メール開封率 ②クリックスルー率 ④クリック率 (CTR)（指標名が決まりの名前の組だけ。③「メインCTAのみのクリック率」は当面は空欄）
突き合わせ：施策のメルマガNo（mailNo）と、メール名のメルマガNo。「13re」「68A」のような版は、リライト／A・Bとして区別する。
            同じ番号が複数ある（シナリオの通数違いなど）ときは、施策の公開日にいちばん近い配信日のものを使う。
            配信日と公開日が45日以上離れているものは入れない（別のメールの可能性）。
入れ方：実績が空の組だけ。すでに実績がある組・目標は変えない。値の表記は「12.34%」
使い方：
  python -I fill_mailmag_actuals.py           … 入力案だけ（既定）。data/kpi_review/メルマガ実績_入力案.csv
  python -I fill_mailmag_actuals.py --apply   … 控えを backup/ に取ってから書き込む
"""
import argparse, csv, datetime, json, os, re, shutil, sys, time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_kpi_page_targets import parse_date

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
TBL = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ配信実績_通別.csv')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ実績_入力案.csv')
ALIAS = {'メール開封率': ('メール開封率', 'メール開封率 (Open Rate)')}   # アプリが読み込み時に「メール開封率」へ統一する旧名
SLOTS = [(0, 'メール開封率', '開封率'), (1, 'クリックスルー率', 'クリックスルー率'), (3, 'クリック率 (CTR)', 'クリック率')]   # 2026-12-25：③は「メインCTAのみのクリック率」（当面は空欄）。クリック率は④


def norm_mailno(v):
    t = str(v or '').strip()
    m = re.fullmatch(r'(\d+)\s*(re|リライト|[AaBb])?', t)
    if not m:
        return None
    n, s = m.group(1), (m.group(2) or '')
    var = 're' if s.lower() in ('re', 'リライト') else s.upper()
    return n, var


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    tbl = {}
    for r in csv.DictReader(open(TBL, encoding='utf-8-sig')):
        tbl.setdefault((r['事業'], r['メルマガNo'], r['版']), []).append(r)
    out = [['事業', '施策No', 'メルマガNo', '公開日', '使ったメール', '配信日', '位置', '指標名', '入れる値', '状態']]
    writes, st = [], {}

    def note(k):
        st[k] = st.get(k, 0) + 1

    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag') or s.get('cat') != 'メルマガ':
                continue
            mn = norm_mailno(s.get('mailNo'))
            rel = parse_date(s.get('release'))
            if not mn:
                note('メルマガNoなし（対象外）'); continue
            cands = tbl.get((b, mn[0], mn[1]), [])
            base = [b, s['no'], s.get('mailNo'), rel.isoformat() if rel else '']
            if not cands:
                out.append(base + ['', '', '', '', '', '配信実績の表に無い（まだ配信前か、名前が違う）']); note('表に無い'); continue
            if rel:
                cands = sorted(cands, key=lambda r: abs((datetime.date.fromisoformat(r['配信日']) - rel).days))
                gap = abs((datetime.date.fromisoformat(cands[0]['配信日']) - rel).days)
                if gap > 45:
                    out.append(base + [cands[0]['メール名'], cands[0]['配信日'], '', '', '', '配信日が公開日と%d日離れている（別のメールの可能性。入れない）' % gap]); note('配信日が離れている'); continue
            m = cands[0]
            ks = s.get('kpiSets') or []
            for slot, name, col in SLOTS:
                k = ks[slot] if slot < len(ks) else None
                lab = base + [m['メール名'], m['配信日'], slot + 1, name]
                if not k or (k.get('kpi') or '') not in ALIAS.get(name, (name,)):
                    out.append(lab + ['', '指標名が決まりの名前ではない／組が無い']); note('指標名が違う'); continue
                if k.get('actual'):
                    out.append(lab + ['', 'すでに実績あり（変えない）']); note('すでに入力あり'); continue
                if m[col] == '':
                    out.append(lab + ['', '元の値が空']); note('元の値なし'); continue
                val = '%.2f%%' % (float(m[col]) * 100)
                out.append(lab + [val, '入力案（%s）' % m['元']]); note('入力する')
                writes.append((s, slot, val))
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(out)
    rep = ['入力案：' + OUT, '入れる実績：%d 個（%d 施策）' % (len(writes), len({id(x[0]) for x in writes}))]
    rep += ['  %s｜%d' % (k, v) for k, v in sorted(st.items())]
    if a.apply:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_mailmag_actuals_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
        for s, slot, val in writes:
            s['kpiSets'][slot]['actual'] = val
            s['updatedAt'] = now
        for b in d['shisaku']:
            for s in d['shisaku'][b]:
                ks = s.get('kpiSets')
                if ks:
                    s['kpi'], s['goal'], s['actual'] = ks[0].get('kpi'), ks[0].get('goal'), ks[0].get('actual')
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep += ['書き込みました：' + DATA, '控え：' + bk]
    else:
        rep.append('（書き込みなし。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
