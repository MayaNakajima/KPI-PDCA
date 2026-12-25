# -*- coding: utf-8 -*-
"""KPI指標名の 3-D（13件。リスティング）を、決まった直し方で直す（2026-12-25 確認済み）。
  ・1セルに2つの指標 → ①②に分ける
  ・「-」 → 空にする（SCH No.41・42 は実績に文章があるので、指標名を「クリック数 (Clicks)」にする）
  ・SCH No.69：①の日付は消し、②の文章を①の実績へ移して、①の指標名を「CPC」にする
  今の値が下の「前」と同じときだけ直す（何度実行しても同じ結果）。目標・実績の値は消さない。
使い方：python -I fix_kpi_names_3d.py（案だけ）／--apply（控えを取って書き込み）
"""
import argparse, json, os, shutil, sys, time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
CTR, CVR, IMS = 'クリック率 (CTR)', 'コンバージョン率 (CVR)', 'インプレッションシェア'
SPLIT = {('UN', '68'): ('インプレッションシェア、CVR', IMS, CVR), ('UN', '69'): ('インプレッションシェア、CVR', IMS, CVR),
         ('UN', '72'): ('CTR、CVR向上', CTR, CVR), ('SCH', '51'): ('CTR/CVR', CTR, CVR),
         ('MED', '61'): ('CTR/CVR', CTR, CVR), ('IS', '62'): ('CTR/CVR', CTR, CVR)}
EMPTY = {('SCH', '39'), ('SCH', '40'), ('IS', '55')}
CLICKS = {('SCH', '41'), ('SCH', '42')}


def has(k):
    return bool(k and (k.get('kpi') or k.get('goal') or k.get('actual') or k.get('actualExtra')))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    rep, n = [], 0
    now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            key = (b, str(s.get('no')))
            if s.get('deleteFlag') or s.get('cat') != 'リスティング':
                continue
            ks = [dict(k) if k else {'kpi': None, 'goal': None, 'actual': None} for k in (s.get('kpiSets') or [])]
            k0 = ks[0] if ks else None
            done = None
            if key in SPLIT and k0 and k0.get('kpi') == SPLIT[key][0] and not any(has(k) for k in ks[1:]):
                ks = [dict(k0, kpi=SPLIT[key][1]), {'kpi': SPLIT[key][2], 'goal': None, 'actual': None}]
                done = '「%s」→ ①%s ②%s' % SPLIT[key]
            elif key in EMPTY and k0 and k0.get('kpi') == '-' and (k0.get('actual') in (None, '-')) and not k0.get('goal'):
                ks = ks[1:] if any(has(k) for k in ks[1:]) else []
                done = '「-」→ 空'
            elif key in CLICKS and k0 and k0.get('kpi') == '-':
                ks[0] = dict(k0, kpi='クリック数 (Clicks)')
                done = '「-」→ クリック数 (Clicks)（実績の文章はそのまま）'
            elif key == ('SCH', '69') and len(ks) == 2 and k0.get('kpi') == '11/28/25' and not k0.get('goal') and not k0.get('actual') and not ks[1].get('goal') and not ks[1].get('actual') and ks[1].get('kpi'):
                ks = [{'kpi': 'CPC', 'goal': None, 'actual': ks[1]['kpi']}]
                done = '①日付を消す・②の文章を①の実績へ・①の指標名を CPC'
            if not done:
                if key in SPLIT or key in EMPTY or key in CLICKS or key == ('SCH', '69'):
                    rep.append('  %s No.%s：今の値が想定と違う／すでに直してある（変えない）' % key)
                continue
            rep.append('  %s No.%s：%s' % (key[0], key[1], done))
            n += 1
            if a.apply:
                s['kpiSets'] = ks
                s['kpi'], s['goal'], s['actual'] = (ks[0].get('kpi'), ks[0].get('goal'), ks[0].get('actual')) if ks else (None, None, None)
                s['updatedAt'] = now
    head = ['直す施策：%d 件' % n]
    if a.apply and n:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_fix_3d_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        items = d.setdefault('shisakuMasters', {}).setdefault('kpiItems', [])
        if IMS not in items:
            items.append(IMS)
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep += ['書き込みました：' + DATA, '控え：' + bk]
    elif not a.apply:
        rep.append('（案だけ。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(head + rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
