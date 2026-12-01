# -*- coding: utf-8 -*-
"""設計KW（対応表のメインKW）と、Search Console の実際の検索語（訪問KW）の合致チェック。結果はCSVに出すだけ（Excelには書かない）。

入力：
  ・対応表Excel（Box上が正）… 事業・施策No・URL・メインKW など（読むだけ。複製を読む）
  ・00_data の gsc_page_kw_<事業>.json … Apps Script `run_pageKw_<事業>` の出力（ページ別の検索語を全部。全期間 all／直近90日 recent）
出力：data/kpi_review/設計KW合致チェック_結果.csv（git管理外）

照合（機械は候補。最終判断は人）：
  1) 完全一致 … スペース・全角半角・大文字小文字・「作業着／作業服」の違いを無視して、検索語が設計KWと同じ
  2) 全語を含む … 設計KWをスペースなどで分けた語が、すべて検索語に入っている（完全一致が無いときだけ。合計して見る）
判定（中島さん承認の基準 2026-12-01。期間ごと）：
  合致   … 設計KWが、訪問KW（指名検索を除く）のクリック上位3語に入る、または 平均順位10位以内でクリックあり
  表示のみ … 設計KWで表示はあるが、クリックなし または 順位10位より下
  不一致 … 設計KWの表示がほとんどない（期間内に NEAR_ZERO 回以下。Search Console は少ない検索語を匿名化するため「表示ゼロ」とは言い切れない）
  未設定 … 設計KWが空（この表には出ない。対応表側で空のものはチェック対象外）
使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\check_design_kw_match.py
"""
import csv, glob, json, os, re, shutil, sys, tempfile, unicodedata
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = r'C:\Users\612316\Box\事業推進Div□\DX推進課\生成AI\KPI-PDCA\data\content_map\マーケティング本部｜コンテンツKW・URL対応表.xlsx'
if not os.path.exists(XLSX):
    XLSX = os.path.join(ROOT, 'data', 'content_map', 'マーケティング本部｜コンテンツKW・URL対応表.xlsx')
DATA_DIR = r'C:\Users\612316\Box\事業推進Div□\DX推進課\生成AI\00_data'
OUT = os.path.join(ROOT, 'data', 'kpi_review', '設計KW合致チェック_結果.csv')
NEAR_ZERO = 5
BRAND = re.compile(r'(オンワード|onward|raffiria|ラフィーリア|インサイトセールス|insight)', re.I)


def norm(s):
    """比較用に正規化：全角半角・大文字小文字・スペース・作業着/作業服の違いを無視"""
    s = unicodedata.normalize('NFKC', str(s or '')).lower()
    s = s.replace('作業着', '作業服')
    return re.sub(r'[\s　、,・]+', '', s)


def tokens(kw):
    s = unicodedata.normalize('NFKC', str(kw or '')).lower().replace('作業着', '作業服')
    return [t for t in re.split(r'[\s　、,・/／]+', s) if t]


def agg(rows):
    """[(検索語, クリック, 表示, 順位)] を合計。順位は表示回数で重みづけ"""
    c = sum(r[1] for r in rows)
    i = sum(r[2] for r in rows)
    p = (sum(r[3] * r[2] for r in rows) / i) if i else None
    return c, i, p


def judge(kw, rows):
    """1つの期間の結果を返す：(照合方法, 一致した検索語, クリック, 表示, 順位, 判定, 上位3語)"""
    nk = norm(kw)
    toks = tokens(kw)
    exact = [r for r in rows if norm(r[0]) == nk]
    method, hit = '', []
    if exact:
        method, hit = '完全一致', exact
    elif toks:
        part = [r for r in rows if all(t.replace(' ', '') in norm(r[0]) for t in toks)]
        if part:
            method, hit = '全語を含む（%d語を合計）' % len(part), part
    c, i, p = agg(hit)
    nonbrand = [r for r in rows if not BRAND.search(r[0])]
    top3 = sorted(nonbrand, key=lambda r: (-r[1], -r[2]))[:3]
    top3n = {norm(r[0]) for r in top3}
    in_top3 = any(norm(r[0]) in top3n for r in hit) if hit else False
    if i <= NEAR_ZERO:
        v = '不一致（ほぼ表示なし）'
    elif in_top3 or (p is not None and p <= 10 and c > 0):
        v = '合致'
    else:
        v = '表示のみ'
    names = ' / '.join(r[0] for r in sorted(hit, key=lambda r: (-r[2]))[:3])
    t3 = ' / '.join('%s（ク%d・表%d・順%.1f）' % (r[0], r[1], r[2], r[3]) for r in top3)
    return method, names, c, i, p, v, t3


RANK = {'合致': 0, '表示のみ': 1}


def split_kws(kw_field):
    """設計KWの欄を、KWごとに分ける。区切りは「 / ／ , ， 、」。KWの中のスペースは、語の区切り"""
    parts = [p.strip() for p in re.split(r'[/／,，、]', unicodedata.normalize('NFKC', str(kw_field or '')).replace('／', '/'))]
    return [p for p in parts if p]


def judge_multi(kw_field, rows):
    """設計KWが複数あるときは、KWごとに判定して、いちばん良いものを行の結果にする。戻り値は judge と同じ形＋KWごとの要約と注記"""
    kws = split_kws(kw_field) or [str(kw_field)]
    res = [(k, judge(k, rows)) for k in kws]
    best = sorted(res, key=lambda x: (RANK.get(x[1][5], 2), -x[1][3]))[0]
    detail = ' ／ '.join('%s＝%s' % (k, (r[0] + '・' if r[0] else '') + '表%d ク%d 順%s → %s' % (r[3], r[2], '-' if r[4] is None else round(r[4], 1), r[5])) for k, r in res)
    note = ''
    r = best[1]
    if r[5] == '合致' and r[2] == 0 and (r[4] is None or r[4] > 10):
        note = '要確認：上位3語に入るがクリック0・順位が10位より下'
    return best[0], r, detail, note


def main():
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(XLSX, tmp)
    ws = openpyxl.load_workbook(tmp, data_only=True)['URL・KW対応表']
    hdr = [c.value for c in ws[1]]
    ix = {h: i for i, h in enumerate(hdr) if h}
    pages = {}
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        f = os.path.join(DATA_DIR, 'gsc_page_kw_%s.json' % biz)
        if not os.path.exists(f):
            continue
        d = json.load(open(f, encoding='utf-8'))
        for site in d['sites'].values():
            pages.update(site['pages'])
    out = [['事業', '施策No', 'コラムNo', 'ページのタイトル', 'URL', '設計メインKW', '設計サブKW',
            '照合方法（全期間）', '一致した検索語（全期間）', '全期間 クリック', '全期間 表示回数', '全期間 平均順位', '判定（全期間）',
            '照合方法（直近90日）', '直近90日 クリック', '直近90日 表示回数', '直近90日 平均順位', '判定（直近90日）',
            '訪問KW上位3語（全期間・指名除く）', '取得の状態', '判定に使った設計KW（複数あるときは最良の1つ）', '設計KWごとの結果（全期間）', '注記']]
    summary = {}
    missing = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        kw = str(row[ix['メインKW']] or '').strip()
        if not kw:
            continue
        biz = str(row[ix['事業']] or '')
        url = str(row[ix['URL']] or '').strip()
        base = [biz, row[ix['施策No']], row[ix['コラムNo']], row[ix['ページのタイトル']], url, kw, row[ix['サブKW']] or '']
        if not url:
            out.append(base + [''] * 12 + ['URLなし（チェックできない）', '', '', ''])
            summary[(biz, 'URLなし')] = summary.get((biz, 'URLなし'), 0) + 1
            continue
        p = pages.get(url)
        if not p or not p.get('all') or 'rows' not in p['all']:
            missing.append(url)
            out.append(base + [''] * 12 + ['JSONに無い／取得失敗', '', '', ''])
            summary[(biz, '取得できず')] = summary.get((biz, '取得できず'), 0) + 1
            continue
        fm = lambda x: '' if x is None else round(x, 1)
        status = '取得済み' + ('（途中まで）' if p['all'].get('truncated') else '')
        if not p['all']['rows']:
            # このページの検索語が1件も返らなかった（URLの違い・検索で一度も表示されていない等）。「不一致」とは分けて扱う
            out.append(base + [''] * 4 + ['', 'ページの検索データなし'] + [''] * 6 + [status + '（検索語0件）', '', '', '要確認：URLの違い（末尾スラッシュ等）か、検索に一度も出ていない'])
            summary[(biz, 'ページの検索データなし')] = summary.get((biz, 'ページの検索データなし'), 0) + 1
            continue
        usedkw, a, detail, note = judge_multi(kw, p['all']['rows'])
        if p.get('recent') and 'rows' in p['recent']:
            r = judge(usedkw, p['recent']['rows'])
        else:
            r = ('', '', '', '', None, '', '')
        out.append(base + [a[0], a[1], a[2], a[3], fm(a[4]), a[5], r[0], r[2], r[3], fm(r[4]), r[5], a[6], status, usedkw, detail, note])
        summary[(biz, a[5] + ('（要確認）' if note else ''))] = summary.get((biz, a[5] + ('（要確認）' if note else '')), 0) + 1
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(out)
    lines = ['出力：' + OUT, '行数（設計KWあり）：%d' % (len(out) - 1), '']
    for k in sorted(summary):
        lines.append('%s｜%s｜%d' % (k[0], k[1], summary[k]))
    tot = {}
    for (b, v), n in summary.items():
        tot[v] = tot.get(v, 0) + n
    lines.append('合計：' + '・'.join('%s %d' % (k, v) for k, v in tot.items()))
    if missing:
        lines.append('JSONに無いURL：%d 件' % len(missing))
    sys.stdout.buffer.write(('\n'.join(lines) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
