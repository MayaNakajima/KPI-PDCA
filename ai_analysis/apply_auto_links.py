# -*- coding: utf-8 -*-
"""前の施策の自動入力の案（propose_auto_links.py が出した Excel）を、アプリ用データへ反映する。

- 反映するのは、区分が「新しく入れる」「入力済みに足す」で、確度が --levels に入り、採否の列が × でない行。
- 入力済みの前の施策は消さない（案の No を後ろに足すだけ）。
- かんたん整理で決定済みの施策・削除候補・候補は変えない。
- つながりが輪になる案は入れない。
- 書くのは kanren・parentNo（「,」区切り）・cycleNo（空のときだけ。前の施策の最大+1）・updatedAt と、末尾の savedAt。
- --apply を付けないと書かない（変更内容を出すだけ）。--apply のときは、先に --backup へ控えを取る。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_auto_links.py --data <kpi_pdca_data.json> --plan <案.xlsx> [--levels 高,中] [--apply --backup <控え.json>]
"""
import sys, json, re, argparse, datetime, hashlib, shutil, unicodedata, collections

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
                return None   # 読めない値が入っている施策は触らない
        for p in parts:
            n = str(int(p))
            if n != str(own).strip() and n not in nos:
                nos.append(n)
    return nos


def short(s, n=60):
    t = unicodedata.normalize('NFKC', str(s.get('naiyo') or '')).replace('\n', ' / ')
    return t if len(t) <= n else t[:n] + '…'


def md5(path):
    return hashlib.md5(open(path, 'rb').read()).hexdigest()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--data', required=True)
    ap.add_argument('--plan', required=True)
    ap.add_argument('--levels', default='高,中')
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--backup')
    ap.add_argument('--expect-md5')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    levels = set(a.levels.split(','))
    raw = open(a.data, 'rb').read()
    before = hashlib.md5(raw).hexdigest()
    if a.expect_md5 and a.expect_md5 != before:
        sys.exit('データが確認時から変わっています（%s）。中止します。' % before)
    d = json.loads(raw.decode('utf-8'))
    same = json.dumps(d, ensure_ascii=False, separators=(',', ':')).encode('utf-8') == raw
    print('読み書きで中身が変わらないか:', '変わらない' if same else '変わる')
    if not same:
        sys.exit('書き出しの形が元と一致しないため中止します。')
    wb = openpyxl.load_workbook(a.plan, data_only=True)
    now = datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
    total = collections.Counter()
    changes = []
    for biz in BIZ:
        rows = d['shisaku'][biz]
        live = [s for s in rows if not s.get('deleteFlag') and s.get('status') != '候補' and v(s.get('no'))]
        known = set(str(s['no']).strip() for s in live)
        byno = collections.defaultdict(list)
        for s in live:
            byno[str(s['no']).strip()].append(s)

        def parents(s):
            return parse_nos(s.get('kanren') if v(s.get('kanren')) else s.get('parentNo'), s['no'], known) or []

        def ancestors(no, seen):
            for x in byno.get(no, []):
                for p in parents(x):
                    if p not in seen:
                        seen.add(p)
                        ancestors(p, seen)
            return seen

        for r in wb[biz].iter_rows(min_row=2, values_only=True):
            no, naiyo, prop, conf, kind, mark = str(r[1]), str(r[4] or ''), str(r[6] or ''), r[9], str(r[10] or ''), str(r[13] or '').strip()
            if not kind.startswith(('新しく入れる', '入力済みに足す')):
                continue
            total['案'] += 1
            if conf not in levels:
                total['見送り（確度）'] += 1
                continue
            if mark in ('×', 'x', 'X', '✕', '✖'):
                total['見送り（×）'] += 1
                continue
            cand = [s for s in byno.get(no, []) if short(s) == naiyo]
            if len(cand) != 1:
                total['見送り（行を特定できない）'] += 1
                print('  ! %s No.%s 行を特定できない（%d 行）' % (biz, no, len(cand)))
                continue
            s = cand[0]
            if v(s.get('seiriAt')) or s.get('tsunagiChk') == '確認済み':
                total['見送り（決定済みになった）'] += 1
                continue
            cur = parse_nos(s.get('kanren') if v(s.get('kanren')) else s.get('parentNo'), s['no'], known)
            if cur is None:
                total['見送り（今の値が読めない）'] += 1
                continue
            add = []
            for n in prop.split(','):
                n = n.strip()
                if not n or n in cur or n in add or n not in known or n == no:
                    continue
                if no in ancestors(n, set()):
                    total['外した線（輪になる）'] += 1
                    print('  ! %s No.%s ← No.%s は輪になるため外した' % (biz, no, n))
                    continue
                add.append(n)
            if not add:
                total['変更なし'] += 1
                continue
            newv = ','.join(cur + add)
            old = {k: s.get(k) for k in ('kanren', 'parentNo', 'cycleNo')}
            s['kanren'] = newv
            s['parentNo'] = newv
            if not v(s.get('cycleNo')):
                mx = 1
                for n in cur + add:
                    for x in byno.get(n, []):
                        try:
                            mx = max(mx, int(str(x.get('cycleNo') or '1')))
                        except ValueError:
                            pass
                s['cycleNo'] = str(mx + 1)
            s['updatedAt'] = now
            total['反映'] += 1
            total['反映:' + biz] += 1
            total['足した線'] += len(add)
            changes.append((biz, no, s.get('cat'), old['kanren'] or old['parentNo'] or '', newv, old['cycleNo'], s['cycleNo']))
    for c in changes:
        print('  %s No.%s %s | %s → %s | サイクル %s → %s' % c)
    print(dict(total))
    if not a.apply:
        print('（書き込みなし）データの md5:', before)
        return
    if not a.backup:
        sys.exit('--apply には --backup が必要です。')
    if md5(a.data) != before:
        sys.exit('読み込み後にデータが変わりました。中止します。')
    shutil.copy2(a.data, a.backup)
    if md5(a.backup) != before:
        sys.exit('控えが元と一致しません。中止します。')
    d['savedAt'] = now
    out = json.dumps(d, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    open(a.data, 'wb').write(out)
    print('書き込み済み。前:', before, '後:', md5(a.data), '控え:', a.backup)


if __name__ == '__main__':
    main()
