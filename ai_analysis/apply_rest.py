# -*- coding: utf-8 -*-
"""残りの施策の案（propose_rest.py が出した Excel）を、データへ反映する。

- 「つなぐ」：案の No を前の施策の後ろに足す（入力済みは消さない）。「（次の施策：No.X）」は、X の前の施策にこの施策を足す
  （X が単発で決定済みのときは足さない）。輪になる線は入れない。
- 「単発にする」：前後のつながりがない施策だけ、単発完了型・終わり方・確認済みを書く。
- 「確認が必要」と、採否の列が × の行は書かない。決定済みの施策の「単発／続きもの」は変えない。
- 「つなぐ」の施策を「続きもの」で決定済みにするのは、このあと auto_decide.py で行う。
- 渡したファイルをその場で書き換える（運用データではなく、手元のコピーに対して使う）。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_rest.py --data <手元の kpi_pdca_data.json> --plan <案.xlsx> --by <名前>
"""
import sys, json, re, argparse, datetime, collections, unicodedata

import openpyxl

BIZ = ['UN', 'SCH', 'MED', 'IS']


def v(x):
    return x not in (None, '', [], {})


def parse_nos(txt, own, known):
    nos = []
    for d in re.findall(r'\d+', str(txt or '')):
        parts = [d]
        if len(d) > 3:
            parts = re.findall(r'\d{3}', d) if len(d) % 3 == 0 else None
            if not parts or not all(str(int(p)) in known for p in parts):
                return None
        for p in parts:
            n = str(int(p))
            if n != str(own).strip() and n not in nos:
                nos.append(n)
    return nos


def short(s, n=70):
    t = unicodedata.normalize('NFKC', str(s.get('naiyo') or '')).replace('\n', ' / ')
    return t if len(t) <= n else t[:n] + '…'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--data', required=True)
    ap.add_argument('--plan', required=True)
    ap.add_argument('--by', default='')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    d = json.load(open(a.data, encoding='utf-8'))
    wb = openpyxl.load_workbook(a.plan, data_only=True)
    now = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    c = collections.Counter()
    info = {}
    for biz in BIZ:
        live = [s for s in d['shisaku'][biz] if not s.get('deleteFlag') and s.get('status') != '候補' and v(s.get('no'))]
        byno = collections.defaultdict(list)
        for s in live:
            byno[str(s['no']).strip()].append(s)
        info[biz] = (live, byno, set(byno))

    def parents(biz, s):
        return parse_nos(s.get('kanren') if v(s.get('kanren')) else s.get('parentNo'), s['no'], info[biz][2])

    def ancestors(biz, no, seen):
        for x in info[biz][1].get(no, []):
            for p in parents(biz, x) or []:
                if p not in seen:
                    seen.add(p)
                    ancestors(biz, p, seen)
        return seen

    def add_parent(biz, s, add, sheet):
        cur = parents(biz, s)
        if cur is None:
            c[sheet + ':見送り（今の値が読めない）'] += 1
            return 0
        ok = []
        for n in add:
            if n in cur or n in ok or n not in info[biz][2] or n == str(s['no']).strip():
                continue
            if str(s['no']).strip() in ancestors(biz, n, set()):
                c[sheet + ':外した線（輪になる）'] += 1
                print('  ! %s No.%s ← No.%s は輪になるため外した' % (biz, s['no'], n))
                continue
            ok.append(n)
        if not ok:
            return 0
        val = ','.join(cur + ok)
        s['kanren'] = val
        s['parentNo'] = val
        mx = 1
        for n in cur + ok:
            for x in info[biz][1].get(n, []):
                try:
                    mx = max(mx, int(str(x.get('cycleNo') or '1')))
                except ValueError:
                    pass
        if not v(s.get('cycleNo')) or int(str(s.get('cycleNo'))) <= mx:
            s['cycleNo'] = str(mx + 1)
        s['updatedAt'] = now
        return len(ok)

    def is_decided(s):
        return s.get('tsunagiChk') == '確認済み' and v(s.get('endKind')) and v(s.get('shisakuType'))

    # 1 回目：つなぐ（リスティングは日付の順に上から処理される）
    singles = []
    for ws in wb:
        sheet = ws.title
        for r in ws.iter_rows(min_row=2, values_only=True):
            biz, no, naiyo, act, par, end, mark = r[0], str(r[1]), str(r[5] or ''), r[7], str(r[8] or ''), r[10], str(r[13] or '').strip()
            if act not in ('つなぐ', '単発にする'):
                continue
            if mark in ('×', 'x', 'X', '✕', '✖'):
                c[sheet + ':見送り（×）'] += 1
                continue
            cand = [s for s in info[biz][1].get(no, []) if short(s) == naiyo]
            if len(cand) != 1:
                c[sheet + ':見送り（行を特定できない）'] += 1
                print('  ! %s %s No.%s 行を特定できない（%d 行）' % (sheet, biz, no, len(cand)))
                continue
            s = cand[0]
            if act == '単発にする':
                singles.append((sheet, biz, s, end))
                continue
            if is_decided(s):
                c[sheet + ':見送り（決定済みになった）'] += 1
                continue
            m = re.match(r'（次の施策：No\.(\d+)）', par)
            if m:
                tg = info[biz][1].get(m.group(1), [])
                if len(tg) == 1 and tg[0].get('shisakuType') != '単発完了型':
                    k = add_parent(biz, tg[0], [str(s['no']).strip()], sheet)
                    c[sheet + ':足した線'] += k
                    c[sheet + ':つないだ施策'] += 1 if k else 0
                else:
                    c[sheet + ':見送り（移管先が単発・特定できない）'] += 1
                continue
            if par.startswith('（'):
                c[sheet + ':起点・入力済み（線は足さない）'] += 1
                continue
            k = add_parent(biz, s, [x.strip() for x in par.split(',') if x.strip()], sheet)
            c[sheet + ':足した線'] += k
            c[sheet + ':つないだ施策'] += 1 if k else 0
    # 2 回目：単発（つないだ結果、つながりができた施策は単発にしない）
    for sheet, biz, s, end in singles:
        live = info[biz][0]
        no = str(s['no']).strip()
        has_kid = any(no in (parents(biz, x) or []) for x in live if x is not s)
        if is_decided(s) or parents(biz, s) or has_kid:
            c[sheet + ':見送り（決定済み・つながりあり）'] += 1
            continue
        s['shisakuType'] = '単発完了型'
        s['endKind'] = end
        s['tsunagiChk'] = '確認済み'
        ks = s.get('kpiSets') or []
        if any(k and (k.get('kpi') or k.get('goal') or k.get('actual')) for k in ks) and not v(s.get('mainKpi')):
            s['mainKpi'] = '①'
        s['seiriBy'] = a.by or None
        s['seiriAt'] = now
        s['updatedAt'] = now
        c[sheet + ':単発にした施策'] += 1
    d['savedAt'] = now
    json.dump(d, open(a.data, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    for k in sorted(c):
        print(' ', k, c[k])


if __name__ == '__main__':
    main()
