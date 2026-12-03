# -*- coding: utf-8 -*-
"""施策管理表（Excel）とアプリのデータを比べて、①Excelにだけある行 ②アプリにだけある行 ③同じNo.の行で値が違う項目 を出す（読むだけ。何も書き込まない）。

  ・Excel は複製を読む。読み方は add_new_shisaku_from_excel.py と同じ（見出し位置は固定：A=No. … R=検証日）。
  ・日付は M/D/YY の表記にそろえて比べる。数値の日付（Excelのセルが日付の書式でないもの。例：46143）も日付として読む。
  ・比べる項目：アプリの Excel取込と同じ SHISAKU_MERGE_KEYS（大分類・課題/目的・関連施策No.・手法・種類・コラムNo・メルマガNo・WP No・事例会社・施策内容・担当・backlog・優先度・状態・着手日・公開日・検証日）。
    KPI欄（指標名・目標・実績）はアプリが正本なので比べない。
  ・改行コード・前後の空白の違いは「同じ」とみなす。
出力：data/kpi_review/Excelとアプリの差.csv（事業, 施策No, 項目, Excelの値, アプリの値, 分類）と、画面に件数の要約
3方向の比較（--base を渡したとき）：前回アプリと同期したころの Excel（基準）と比べて、誰が変えたかを分ける。
  ・Excelが新しい＝アプリの値は基準のまま、Excelだけ変わった → 反映してよい（--apply で反映）
  ・アプリで変更済み＝Excelの値は基準のまま、アプリだけ変わった → アプリを残す（反映しない）
  ・アプリが空欄（Excelに値あり）＝アプリは変えたのではなく取り込めていないだけ → Excelの値で埋める（--apply で反映）
  ・Excelが空欄（アプリに値あり）＝アプリの値を残す（Excelで消えた値をアプリでは消さない）
  ・両方変更／基準なし＝人が判断する → 反映しない（CSVに残す）
  基準の Excel の UN シートは「⑥」の文字化け（4→⑥）があるので、比べる前に ⑥ を 4 に戻す。
使い方：
  python -I diff_excel_vs_app.py [--xlsx <施策管理表.xlsx>] [--base <基準のxlsx>]            … 案だけ
  python -I diff_excel_vs_app.py [--xlsx …] --base <基準のxlsx> --apply                    … 控えを backup/ に取り、「Excelが新しい」項目だけアプリに反映（Excelだけの行の追加は add_new_shisaku_from_excel.py）
"""
import argparse, csv, datetime, json, os, re, shutil, sys, tempfile, collections
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
XLSX = r'C:\Users\612316\Box\【外部】マーケティング本部\施策管理表.xlsx'
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'Excelとアプリの差.csv')
COLS = [(1, 'daibunrui', '大分類'), (2, 'mokuteki', '課題・施策目的'), (3, 'kanren', '関連施策No.'), (4, 'method', '手法'), (5, 'cat', '施策種類'),
        (6, 'columnNo', 'コラムNo.'), (7, 'mailNo', 'メルマガNo.'), (8, 'wpNo', 'WPNo.'), (9, 'jireiCompany', '事例会社'), (10, 'naiyo', '施策内容'),
        (11, 'tanto', '担当者'), (12, 'backlog', 'backlog'), (13, 'priority', '優先順位'), (14, 'status', 'ステータス'),
        (15, 'startDate', '着手日'), (16, 'release', '公開/配信/実施日'), (17, 'check', '検証日')]
DATE_F = {'startDate', 'release', 'check'}


def norm(v):
    if v is None:
        return None
    if isinstance(v, float) and v == int(v):
        v = int(v)
    s = str(v).replace('\r\n', '\n').replace('\r', '\n').strip()
    return s or None


def xl_date(v):
    if isinstance(v, datetime.datetime):
        v = v.date()
    if isinstance(v, (int, float)) and 30000 < v < 60000:
        v = (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(v))).date()
    if isinstance(v, datetime.date):
        return '%d/%d/%02d' % (v.month, v.day, v.year % 100)
    return norm(v)


def app_date(s):
    """アプリの日付の表記ゆれ（YYYY-MM-DD・MM/DD/YY など）を M/D/YY にそろえる"""
    s = norm(s)
    if not s:
        return None
    m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if m:
        return '%d/%d/%02d' % (int(m.group(2)), int(m.group(3)), int(m.group(1)) % 100)
    m = re.fullmatch(r'(\d{4})/(\d{1,2})/(\d{1,2})', s)
    if m:
        return '%d/%d/%02d' % (int(m.group(2)), int(m.group(3)), int(m.group(1)) % 100)
    m = re.fullmatch(r'(\d{1,2})/(\d{1,2})/(\d{2,4})', s)
    if m:
        return '%d/%d/%02d' % (int(m.group(1)), int(m.group(2)), int(m.group(3)) % 100)
    return s


def read_xlsx(path, fix_six=False):
    """{事業: {No: [行の値の辞書, ...]}}。fix_six＝文字の ⑥ を 4 に戻して読む（基準の Excel の UN 用）"""
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(path, tmp)
    wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
    res = {}
    for b in ('UN', 'SCH', 'MED', 'IS'):
        xs = collections.defaultdict(list)
        for r in wb[b].iter_rows(min_row=3, values_only=True):
            r = list(r) + [None] * 20
            if fix_six:
                r = [v.replace('⑥', '4') if isinstance(v, str) else v for v in r]
            if not norm(r[10]) and not norm(r[2]):
                continue
            row = {}
            for ci, f, label in COLS:
                row[f] = xl_date(r[ci]) if f in DATE_F else norm(r[ci])
            row['_cat'] = norm(r[5])
            row['_naiyo'] = norm(r[10])
            xs[norm(r[0])].append(row)
        res[b] = xs
    return res


def same(f, x, y):
    """同じ値か。関連施策No.は区切り（, 、 空白）の違いを無視する"""
    if f == 'kanren':
        x = re.sub(r'[,、，\s]', '', x or '')
        y = re.sub(r'[,、，\s]', '', y or '')
    return (x or None) == (y or None)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', default=XLSX)
    ap.add_argument('--base', help='前回アプリと同期したころの Excel（3方向の比較の基準）')
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    cur = read_xlsx(a.xlsx)
    base = read_xlsx(a.base, fix_six=True) if a.base else None
    rows = [['事業', '施策No', '項目', 'Excelの値', 'アプリの値', '基準（前回のExcel）', '分類']]
    rep, todo = [], []
    summ = collections.Counter()
    for b in ('UN', 'SCH', 'MED', 'IS'):
        xs = cur[b]
        ap_ = collections.defaultdict(list)
        for s in d['shisaku'][b]:
            if s.get('no') is not None:
                ap_[norm(s['no'])].append(s)
        only_x = [(n, len(v) - len(ap_.get(n, []))) for n, v in xs.items() if len(v) > len(ap_.get(n, []))]
        only_a = [(n, len(v) - len(xs.get(n, []))) for n, v in ap_.items() if len(v) > len(xs.get(n, []))]
        for n, v in xs.items():
            for i, r in enumerate(v):
                if i >= len(ap_.get(n, [])):
                    continue
                s = ap_[n][i]
                brs = base[b].get(n, []) if base else []
                bv_row = brs[i] if len(brs) > i else None
                for ci, f, label in COLS:
                    xv = r[f]
                    av = app_date(s.get(f)) if f in DATE_F else norm(s.get(f))
                    if same(f, xv, av):
                        continue
                    bv = bv_row[f] if bv_row else None
                    if bv_row is None:
                        kind = '基準なし（要判断）'
                    elif same(f, av, bv):
                        kind = 'Excelが新しい'
                    elif same(f, xv, bv):
                        kind = 'アプリで変更済み'
                    else:
                        kind = '両方変更（要判断）'
                    if xv and not av and kind in ('アプリで変更済み', '基準なし（要判断）'):
                        kind = 'アプリが空欄（Excelで埋める）'   # アプリは変えたのではなく、まだ取り込めていない
                    if not xv and av and kind == 'Excelが新しい':
                        kind = 'Excelが空欄（アプリの値を残す）'   # Excelで消された値は、アプリでは消さない（人が見て決める）
                    broken = f in DATE_F and re.search(r'上午|下午', str(s.get(f) or ''))
                    summ[(b, kind)] += 1
                    rows.append([b, n, label, xv or '', av or '', (bv or '') if bv_row else '（なし）', kind + ('（アプリの日付が壊れている）' if broken else '')])
                    if kind in ('Excelが新しい', 'アプリが空欄（Excelで埋める）'):
                        todo.append((s, f, xv))
        for n, c in only_x:
            x = xs[n][-1]
            rows.append([b, n, '（行ごと）', 'Excelにある：%s｜%s' % (x['_cat'] or '', (x['_naiyo'] or '')[:40]), '', '', 'Excelだけ（追加する）'])
        for n, c in only_a:
            s = ap_[n][-1]
            rows.append([b, n, '（行ごと）', '', 'アプリにある：%s｜%s（出所 %s）' % (s.get('cat') or '', (s.get('naiyo') or '')[:40], s.get('source') or ''), '', 'アプリだけ（残す）'])
        rep.append('%s：Excelだけ %d行 %s／アプリだけ %d行 %s' % (b, sum(c for _, c in only_x), [n for n, _ in only_x][:20], sum(c for _, c in only_a), [n for n, _ in only_a][:20]))
    for (b, k), v in sorted(summ.items()):
        rep.append('  %s｜%s：%d項目' % (b, k, v))
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows)
    rep.insert(0, '出力：' + OUT + '（%d件）' % (len(rows) - 1))
    if a.apply:
        if not base:
            rep.append('--apply には --base が必要です。何も書いていません。')
        else:
            import time
            bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_excel_sync_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
            shutil.copy2(DATA, bk)
            now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
            for s, f, xv in todo:
                s[f] = xv
                s['updatedAt'] = now
            json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
            rep += ['「Excelが新しい」%d項目をアプリに反映しました：' % len(todo) + DATA, '控え：' + bk]
    else:
        rep.append('（案だけ。書き込んでいません。--base と --apply で反映）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
