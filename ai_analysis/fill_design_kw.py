# -*- coding: utf-8 -*-
"""設計KW（コンテンツKW・URL対応表のメインKW）を、アプリのデータの各施策に designKw として写す。

アプリの「KPIの検討が必要」は、メインKWの指標については設計KWのある施策だけに出す。
その判定に使う。対応表（Box上のExcel）が正。読むだけで、書き換えない。

  既定は案だけ（何も書かない）。--apply を付けると data/kpi_pdca_data.json に書く（先に backup/ へ控えを取る）。
  対応表が変わったら、もう一度実行する（対応表から消えた施策の designKw は消す）。
"""
import argparse, json, os, shutil, sys, tempfile, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import check_design_kw_match as dk
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(dk.XLSX, tmp)
    ws = openpyxl.load_workbook(tmp, data_only=True, read_only=True)['URL・KW対応表']
    rx = list(ws.iter_rows(values_only=True))
    ix = {h: i for i, h in enumerate(rx[0]) if h}
    design = {}
    for r in rx[1:]:
        kw = str(r[ix['メインKW']] or '').strip()
        if kw and r[ix['施策No']] is not None:
            design[(str(r[ix['事業']]), str(r[ix['施策No']]).strip())] = kw
    d = json.load(open(DATA, encoding='utf-8'))
    now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
    found, changes = set(), []
    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag'):
                continue
            key = (b, str(s['no']).strip())
            new = design.get(key)
            if new:
                found.add(key)
            if (s.get('designKw') or None) != new:
                changes.append((b, s['no'], s.get('designKw'), new))
                if new:
                    s['designKw'] = new
                else:
                    s.pop('designKw', None)
                s['updatedAt'] = now
    print('対応表の設計KW：%d 施策／データにある施策：%d／変える：%d' % (len(design), len(found), len(changes)))
    for k in sorted(set(design) - found):
        print('  データに見つからない：%s No.%s' % k)
    for b, no, old, new in changes:
        print('  %s No.%s：%s → %s' % (b, no, old or '（空）', new or '（空）'))
    if not a.apply:
        print('案だけ（書いていません）。書くときは --apply')
        return
    if not changes:
        print('変えるものがないので、書いていません')
        return
    bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_design_kw_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
    shutil.copy2(DATA, bk)
    d['savedAt'] = now
    json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    print('書きました。控え：' + bk)


if __name__ == '__main__':
    main()
