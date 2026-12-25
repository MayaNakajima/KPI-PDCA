# -*- coding: utf-8 -*-
"""KPI欄を、要件管理表の新フォーマット（2026-12）に合わせる。
  ・メルマガ：③「クリック率 (CTR)」を④へ移し（目標・実績ごと）、③を「メインCTAのみのクリック率」（空欄）にする。
  ・実績事例：①〜③が「CTAクリック率／セッション数／90％読了率」の施策に、④CTAクリック率 ⑤オーガニックセッション数 ⑥セッション数 の指標名を足す（値は空欄）。
  ・WP：①②が「ホワイトペーパーDL数／CTAクリック数」の施策に、④ホワイトペーパーDL数 ⑤CTAクリック数 の指標名を足す（③は空けたまま。値は空欄）。
  ・④以降にすでに何か入っている施策、①〜③が上の並びでない施策は変えない（一覧に理由を出す）。
  ・候補リストに「メインCTAのみのクリック率」を足す。
使い方（既定は案だけ。--apply で控えを取って書き込み）:
  python -I align_kpi_new_format.py [--apply]
出力：data/kpi_review/KPI新フォーマット_変更案.csv
"""
import argparse, csv, json, os, shutil, sys, time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'KPI新フォーマット_変更案.csv')
NEW_MAIL3 = 'メインCTAのみのクリック率'
OLD_MAIL3 = 'クリック率 (CTR)'
JIREI = ['CTAクリック率', 'セッション数', '90％読了率']
JIREI2 = ['CTAクリック率', 'オーガニックセッション数', 'セッション数']
WP = ['ホワイトペーパーDL数', 'CTAクリック数']
MARK = '①②③④⑤⑥⑦⑧'


def has(k):
    return bool(k and (k.get('kpi') or k.get('goal') or k.get('actual') or k.get('actualExtra')))


def blank(name=None):
    return {'kpi': name, 'goal': None, 'actual': None}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    rows = [['事業', '施策No', '種類', '変更', '内容']]
    st = {}
    todo = []

    def note(k):
        st[k] = st.get(k, 0) + 1

    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('deleteFlag'):
                continue
            ks = s.get('kpiSets') or []
            names = [(k or {}).get('kpi') for k in ks]
            cat = s.get('cat') or ''
            lab = [b, s.get('no') if s.get('no') is not None else ('候補 ' + str(s.get('originId') or '')), cat]
            tail = any(has(k) for k in ks[3:])
            if (cat == 'メルマガ' or s.get('mailNo')) and len(ks) >= 3 and names[2] == OLD_MAIL3:
                if tail:
                    rows.append(lab + ['変えない', '④以降にすでに入力がある']); note('メルマガ：変えない（④以降に入力あり）'); continue
                k = ks[2]
                rows.append(lab + ['③→④へ移す', 'クリック率 (CTR) 目標=%s 実績=%s' % (k.get('goal') or '', k.get('actual') or '')]); note('メルマガ：③を④へ移す')
                todo.append(('mail', s))
            elif cat in ('実績事例', '事例') and names[:3] == JIREI:
                if tail:
                    rows.append(lab + ['変えない', '④以降にすでに入力がある']); note('実績事例：変えない（④以降に入力あり）'); continue
                rows.append(lab + ['④⑤⑥の指標名を足す', '／'.join(JIREI2)]); note('実績事例：④〜⑥を足す')
                todo.append(('jirei', s))
            elif cat in ('実績事例', '事例'):
                rows.append(lab + ['変えない', '①〜③が決まりの並びではない：' + '／'.join(n or '' for n in names[:3])]); note('実績事例：変えない（並びが違う）')
            elif (cat == 'WP' or s.get('wpNo')) and [n for n in names if n] == WP and names[:2] == WP:
                if tail or (len(ks) >= 3 and has(ks[2])):
                    rows.append(lab + ['変えない', '③以降にすでに入力がある']); note('WP：変えない（③以降に入力あり）'); continue
                rows.append(lab + ['④⑤の指標名を足す', '／'.join(WP)]); note('WP：④⑤を足す')
                todo.append(('wp', s))
            elif cat == 'WP' or s.get('wpNo'):
                rows.append(lab + ['変えない', '①②が決まりの並びではない：' + '／'.join(n or '' for n in names[:4])]); note('WP：変えない（並びが違う）')
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows)
    rep = ['変更案：' + OUT] + ['  %s｜%d' % (k, v) for k, v in sorted(st.items())]
    if a.apply:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_kpi_new_format_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
        for kind, s in todo:
            ks = [dict(k) if k else blank() for k in (s.get('kpiSets') or [])]
            if kind == 'mail':
                old = ks[2]
                ks = ks[:2] + [blank(NEW_MAIL3), old]
                if s.get('mainKpi') == '③':
                    s['mainKpi'] = '④'
            elif kind == 'jirei':
                ks = ks[:3] + [blank(n) for n in JIREI2]
            else:
                ks = ks[:2] + [blank()] + [blank(n) for n in WP]
            s['kpiSets'] = ks
            s['updatedAt'] = now
        items = d.setdefault('shisakuMasters', {}).setdefault('kpiItems', [])
        if NEW_MAIL3 not in items:
            items.append(NEW_MAIL3)
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep += ['%d 施策を書き換えました：%s' % (len(todo), DATA), '控え：' + bk]
    else:
        rep.append('（案だけ。書き込んでいません。--apply で反映）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
