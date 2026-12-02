# -*- coding: utf-8 -*-
"""
施策管理表（Excel）に増えた施策のうち、アプリのデータにまだ無いものだけを足す。
  ・既存の施策は書き換えない（足すだけ）。No. が同じ行がすでにあれば足さない。
  ・読み方はアプリの Excel 取込と同じ（見出しの位置は固定：A=No. … R=検証日）。日付は取込と同じ表記（月/日/年2桁）にそろえる。
  ・KPI欄は、Excelに値がなければ空のまま。
使い方（既定は案だけ。--apply で控えを取って書き込み）:
  python -I add_new_shisaku_from_excel.py --xlsx <施策管理表.xlsx> --json data/kpi_pdca_data.json [--apply]
"""
import argparse, datetime, json, shutil, sys, os
import openpyxl


def clean(v):
    if v is None:
        return None
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def to_s(v):
    v = clean(v)
    if v is None:
        return None
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v)


def dtxt(v):
    if isinstance(v, datetime.datetime):
        return '%d/%d/%02d' % (v.month, v.day, v.year % 100)
    return to_s(v)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', required=True)
    ap.add_argument('--json', required=True)
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()

    d = json.load(open(a.json, encoding='utf-8'))
    wb = openpyxl.load_workbook(a.xlsx, read_only=True, data_only=True)
    now = datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
    rep = []
    adds = {}
    for b in ['UN', 'SCH', 'MED', 'IS']:
        have = {}
        for s in d['shisaku'][b]:
            if s.get('no') is not None:
                have[str(s['no'])] = have.get(str(s['no']), 0) + 1
        seen = {}
        new = []
        for r in wb[b].iter_rows(min_row=3, values_only=True):
            r = list(r) + [None] * 20
            naiyo, mok = to_s(r[10]), to_s(r[2])
            if not naiyo and not mok:
                continue
            no = to_s(r[0])
            seen[no] = seen.get(no, 0) + 1
            if seen[no] <= have.get(no, 0):
                continue
            new.append({
                'no': no, 'daibunrui': to_s(r[1]), 'mokuteki': mok, 'kanren': to_s(r[3]), 'method': to_s(r[4]),
                'cat': to_s(r[5]), 'columnNo': to_s(r[6]), 'mailNo': to_s(r[7]), 'wpNo': to_s(r[8]),
                'jireiCompany': to_s(r[9]), 'naiyo': naiyo, 'tanto': to_s(r[11]), 'backlog': to_s(r[12]),
                'priority': to_s(r[13]), 'status': to_s(r[14]), 'startDate': dtxt(r[15]), 'release': dtxt(r[16]),
                'check': dtxt(r[17]), 'kpiSets': [], 'kpi': None, 'goal': None, 'actual': None,
                'source': 'excel', 'updatedAt': now,
            })
        adds[b] = new
        rep.append('%s: 足す施策 %d件 %s' % (b, len(new), [x['no'] for x in new]))
        for x in new:
            rep.append('   No.%s｜%s｜%s｜状態=%s' % (x['no'], x['cat'], (x['naiyo'] or '')[:30], x['status']))
    if a.apply:
        bk = a.json.replace('.json', '.before_add_shisaku_%s.json' % datetime.datetime.now().strftime('%Y%m%d-%H%M%S'))
        bk = os.path.join(os.path.dirname(os.path.abspath(a.json)), '..', 'backup', os.path.basename(bk))
        shutil.copy2(a.json, bk)
        for b, new in adds.items():
            lst = d['shisaku'][b]
            for x in new:
                # Excelの順番に合わせ、直前のNo.の施策の後ろに入れる（無ければ最後）
                pos = len(lst)
                try:
                    prev = str(int(x['no']) - 1)
                    idx = [i for i, s in enumerate(lst) if str(s.get('no')) == prev]
                    if idx:
                        pos = idx[-1] + 1
                except (TypeError, ValueError):
                    pass
                lst.insert(pos, x)
        json.dump(d, open(a.json, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep.append('書き込みました。控え: ' + os.path.normpath(bk))
    else:
        rep.append('（案だけ。書き込んでいません）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
