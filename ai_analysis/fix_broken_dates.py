# -*- coding: utf-8 -*-
"""アプリのデータで日付が壊れている施策（着手日・公開/実施日・検証日が「上午/下午 00時0」のような文字）を、施策管理表（Excel）の元の値から直す（2026-12-03 中島さん依頼）。

原因：施策管理表の該当セルが「日付の書式」ではなく数値（日付のシリアル値。例：46143）で入っていて、アプリの取込が文字として読み違えた。
直し方：Excel の同じ施策No.・同じ見出し（着手日／公開/配信/実施日／検証日）のセルの値を日付に直し、アプリの表記（月/日/年2桁。例：5/5/26）で入れる。
  ・Excel は読むだけ（【外部】の施策管理表の複製を読む。書き戻さない）。Excel が日付として読めない・空のときは、直さずに報告する。
  ・壊れていない値は触らない。
注意：Excel のセルは数値のままなので、Excel を取り込み直すと同じ壊れ方をする。Excel 側で、該当セルの書式を「日付」に直すのが根本対策（報告に一覧を出す）。
使い方：
  python -I fix_broken_dates.py [--xlsx <施策管理表.xlsx>]            … 案だけ
  python -I fix_broken_dates.py [--xlsx <施策管理表.xlsx>] --apply    … 控えを backup/ に取ってから書き込み
"""
import argparse, datetime, json, os, re, shutil, sys, tempfile, time
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
XLSX = r'C:\Users\612316\Box\【外部】マーケティング本部\施策管理表.xlsx'
FIELDS = [('startDate', '着手日'), ('release', '公開'), ('check', '検証日')]
BROKEN = re.compile(r'上午|下午')


def to_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, (int, float)) and 30000 < v < 60000:
        return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(v))).date()
    return None


def fmt(dt):
    return '%d/%d/%02d' % (dt.month, dt.day, dt.year % 100)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', default=XLSX)
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(a.xlsx, tmp)
    wb = openpyxl.load_workbook(tmp, data_only=True)
    rep, fixes, left = [], [], []
    for b in ('UN', 'SCH', 'MED', 'IS'):
        ws = wb[b]
        hdr = [str(c.value or '').replace('\n', '') for c in ws[2]]
        col = {}
        for f, key in FIELDS:
            for i, h in enumerate(hdr):
                if h.startswith(key):
                    col[f] = i
                    break
        rows = {}
        for r in ws.iter_rows(min_row=3):
            if r[0].value is not None:
                rows.setdefault(str(r[0].value).strip(), r)
        for s in d['shisaku'][b]:
            if s.get('no') is None:
                continue
            for f, label in FIELDS:
                if not BROKEN.search(str(s.get(f) or '')):
                    continue
                r = rows.get(str(s['no']).strip())
                c = r[col[f]] if r is not None and f in col else None
                dt = to_date(c.value) if c is not None else None
                if dt is None:
                    left.append('%s No.%s %s：Excel の値 %r が日付として読めない（直さない）' % (b, s['no'], label, c.value if c is not None else None))
                    continue
                fixes.append((s, f, fmt(dt)))
                rep.append('%s No.%s %s：%s → %s（Excel %s=%r）' % (b, s['no'], label, s[f], fmt(dt), c.coordinate, c.value))
    out = ['直せる：%d 件／直せない：%d 件' % (len(fixes), len(left))] + rep + left
    if a.apply and fixes:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_fix_dates_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
        for s, f, v in fixes:
            s[f] = v
            s['updatedAt'] = now
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        out += ['書き込みました：' + DATA, '控え：' + bk]
    elif not a.apply:
        out.append('（書き込みなし。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(out) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
