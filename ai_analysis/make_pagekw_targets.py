# -*- coding: utf-8 -*-
"""対応表Excel（正）から「設計KW（メインKW）が入っているページのURL」を拾い、
apps_script/dsp_dashboard_auto.gs の PAGEKW_TARGETS（▼ PAGEKW_TARGETS ▼ 〜 ▲ の間）を書き換える。

・Excel は読むだけ（複製を読む。元のファイルは触らない）
・.gs は書き換える前に backup/ へ控えを取る（既定。--dry-run なら何も書かず、件数だけ表示）
・サブKWだけが入っていてメインKWが空のページは対象にしない（設計KWが無いとチェックできないため）
使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\make_pagekw_targets.py [--dry-run]
"""
import json, os, re, shutil, sys, tempfile, time
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# 対応表Excelは Box 上のものが「正」（部内で編集される。手元の data/content_map/ の複製は古くなる）
XLSX = r'C:\Users\612316\Box\事業推進Div□\DX推進課\生成AI\KPI-PDCA\data\content_map\マーケティング本部｜コンテンツKW・URL対応表.xlsx'
if not os.path.exists(XLSX):
    XLSX = os.path.join(ROOT, 'data', 'content_map', 'マーケティング本部｜コンテンツKW・URL対応表.xlsx')
GS = os.path.join(ROOT, 'apps_script', 'dsp_dashboard_auto.gs')
SHEET = 'URL・KW対応表'


def main():
    dry = '--dry-run' in sys.argv
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(XLSX, tmp)
    ws = openpyxl.load_workbook(tmp, data_only=True)[SHEET]
    hdr = [c.value for c in ws[1]]
    ix = {h: i for i, h in enumerate(hdr) if h}
    targets = {'UN': [], 'SCH': [], 'MED': [], 'IS': []}
    no_url = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        kw = str(row[ix['メインKW']] or '').strip()
        url = str(row[ix['URL']] or '').strip()
        biz = str(row[ix['事業']] or '').strip()
        if not kw or biz not in targets:
            continue
        if not url:
            no_url += 1
            continue
        if url not in targets[biz]:
            targets[biz].append(url)
    block = 'var PAGEKW_TARGETS = ' + json.dumps(targets, ensure_ascii=False, indent=1).replace('\n ', '\n  ') + ';'
    raw = open(GS, 'rb').read().decode('utf-8')
    nl = '\r\n' if '\r\n' in raw else '\n'
    pat = re.compile(r'(// ▼ PAGEKW_TARGETS ▼[^\r\n]*\r?\n)(.*?)(// ▲ PAGEKW_TARGETS ▲)', re.S)
    if not pat.search(raw):
        sys.exit('PAGEKW_TARGETS の目印が .gs に見つかりません')
    new = pat.sub(lambda m: m.group(1) + block.replace('\n', nl) + nl + m.group(3), raw)
    msg = '対象ページ：UN %d・SCH %d・MED %d・IS %d（計 %d）／メインKWはあるがURLが空のため対象外：%d 件' % (
        len(targets['UN']), len(targets['SCH']), len(targets['MED']), len(targets['IS']), sum(len(v) for v in targets.values()), no_url)
    if dry:
        sys.stdout.buffer.write((msg + '\n（--dry-run：書き込みなし）\n').encode('utf-8'))
        return
    bdir = os.path.join(ROOT, 'backup')
    os.makedirs(bdir, exist_ok=True)
    bk = os.path.join(bdir, 'dsp_dashboard_auto.before_pagekw_%s.gs' % time.strftime('%Y%m%d-%H%M%S'))
    shutil.copy(GS, bk)
    with open(GS, 'wb') as f:
        f.write(new.encode('utf-8'))
    sys.stdout.buffer.write((msg + '\n書き込みました：' + GS + '\n控え：' + bk + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
