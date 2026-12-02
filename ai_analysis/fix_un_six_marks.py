# -*- coding: utf-8 -*-
"""
施策管理表.xlsx の UN シートで、半角の「4」が「⑥」に置き換わってしまった箇所を元に戻す。

  ・見出しの「KPI⑥」「目標⑥」「実績⑥」はそのまま（本物）。
  ・日付の列（P・Q・R）は、元は日付の値だったので、日付の値（シリアル値）に戻す。
  ・施策No.の列（A）は、元は数字だったので、数字に戻す。
  ・それ以外の文字は、⑥ を 4 に置き換える。
  ・Excel の中身（コメント・入力規則・書式など）は触らず、UN シートの XML と共有文字列だけを書き換える
    （openpyxl で保存すると入力規則やコメントが落ちるので使わない）。

使い方（既定は案だけ。ファイルは書かない）:
  python -I fix_un_six_marks.py --src <元のxlsx> --out <直した後のxlsx>   ← 直した版を --out に作る
"""
import argparse, re, sys, zipfile, datetime, collections

HDR_OK = re.compile(r'^(KPI|目標|実績)⑥$')
DATE_COLS = {'P', 'Q', 'R'}
NUM_COLS = {'A'}


def serial(y, m, d):
    return (datetime.date(y, m, d) - datetime.date(1899, 12, 30)).days


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--sheet', default='xl/worksheets/sheet2.xml')  # UN
    a = ap.parse_args()

    zin = zipfile.ZipFile(a.src)
    ss = zin.read('xl/sharedStrings.xml').decode('utf-8')
    sh = zin.read(a.sheet).decode('utf-8')

    # 共有文字列を <si> ごとに分ける（順番＝番号）
    si_iter = list(re.finditer(r'<si>.*?</si>', ss, flags=re.S))

    def si_text(x):
        return ''.join(re.findall(r'<t[^>]*>(.*?)</t>', x, flags=re.S))
    texts = [si_text(m.group(0)) for m in si_iter]

    stats = collections.Counter()
    problems = []

    # --- シート側：日付列・No.列のセルを値に戻す ---
    def fix_cell(m):
        whole = m.group(0)
        col, row, attrs, inner = m.group(1), m.group(2), m.group(3), m.group(4)
        if inner is None or 't="s"' not in attrs:
            return whole
        v = re.search(r'<v>(\d+)</v>', inner)
        if not v:
            return whole
        t = texts[int(v.group(1))]
        if '⑥' not in t or HDR_OK.match(t):
            return whole
        fixed = t.replace('⑥', '4')
        if col in DATE_COLS:
            md = re.fullmatch(r'(\d{4})/(\d{1,2})/(\d{1,2})', fixed)
            if md:
                try:
                    sv = serial(int(md.group(1)), int(md.group(2)), int(md.group(3)))
                except ValueError:
                    problems.append((col, row, t, fixed, '日付として不正'))
                    return whole
                stats['日付に戻した'] += 1
                new_attrs = attrs.replace(' t="s"', '')
                return '<c r="%s%s"%s><v>%d</v></c>' % (col, row, new_attrs, sv)
            problems.append((col, row, t, fixed, '日付の形ではない（文字のまま ⑥→4）'))
            return whole
        if col in NUM_COLS and re.fullmatch(r'\d+', fixed):
            stats['No.を数字に戻した'] += 1
            new_attrs = attrs.replace(' t="s"', '')
            return '<c r="%s%s"%s><v>%s</v></c>' % (col, row, new_attrs, fixed)
        return whole

    sh2 = re.sub(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', fix_cell, sh, flags=re.S)

    # --- 共有文字列：残っている ⑥ を 4 に（見出しの完全一致は除く） ---
    out_parts = []
    last = 0
    for m, t in zip(si_iter, texts):
        out_parts.append(ss[last:m.start()])
        blk = m.group(0)
        if '⑥' in blk and not HDR_OK.match(t):
            stats['文字を直した（共有文字列）'] += 1
            blk = blk.replace('⑥', '4')
        out_parts.append(blk)
        last = m.end()
    out_parts.append(ss[last:])
    ss2 = ''.join(out_parts)

    # --- 書き出し：他のファイルはそのまま写す ---
    zout = zipfile.ZipFile(a.out, 'w', zipfile.ZIP_DEFLATED)
    for info in zin.infolist():
        data = zin.read(info.filename)
        if info.filename == a.sheet:
            data = sh2.encode('utf-8')
        elif info.filename == 'xl/sharedStrings.xml':
            data = ss2.encode('utf-8')
        zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
        zi.compress_type = zipfile.ZIP_DEFLATED
        zi.external_attr = info.external_attr
        zout.writestr(zi, data)
    zout.close()

    rep = ['結果: ' + repr(dict(stats))]
    rep.append('残った ⑥（見出し以外）: sheet=%d  共有文字列=%d' % (
        len([1 for x in re.findall(r'<v>', sh2)]) * 0,
        sum(1 for t in [si_text(m.group(0)) for m in re.finditer(r'<si>.*?</si>', ss2, flags=re.S)]
            if '⑥' in t and not HDR_OK.match(t))))
    for p in problems:
        rep.append('要確認: %r' % (p,))
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
