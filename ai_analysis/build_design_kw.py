# -*- coding: utf-8 -*-
"""施策ごとの「設計KW」（施策開始時に決める狙いの検索語：メインKW・サブKW）を、既存の資料から拾って表にする。
訪問KW（Search Consoleの実績）とは別物（訪問KWは fill_kw_from_gsc.py が content_map.csv の右端の列へ書く）。

情報源（すべて読むだけ。【外部】・社内ドキュメントには書き戻さない）：
  A. コンテンツKW設計（社内ドキュメント）：<事業>｜コンテンツKW設計.xlsx/.xlsm ―― 種別・正規No・メインKW・サブKW・展開月・（UN/ISは）タイトル
  B. 校了原稿の docx（data/content_map/draft_kw_raw.json。extract_kw_from_drafts.py が作る）―― 「メインKW／サブKW」「＜キーワード＞」「SEO対策KW」
  C. 対応表 content_map.csv のメインKW（中島さんが入れたもの・KW設計由来）
対象の施策：種類（cat）が コラム／メルマガ／実績事例／WP のもの（施策管理表のデータ data/kpi_pdca_data.json。候補・Noなしは除く）。
照合（確度）：
  高 ＝ 事業＋種類＋No（コラムNo／メルマガNo／WPNo）が一致し、タイトルが分かる資料ではタイトルも似ている（またはタイトル不明）
  中 ＝ タイトルがよく似ている（Noは違う。KW設計の「正規No」と施策のNoがずれている場合）
  低 ＝ Noもタイトルも合わず、内容（概要案）と時期（展開月が施策の公開日の前後2か月）から推定。設計KWの列には入れず「推定候補」の列に出す
  要確認 ＝ No一致だがタイトルが違う。自動では採用しない
採用の優先：校了原稿（B）→ KW設計（A）→ 対応表（C）。他の資料の値が違うときは「他の資料のKW」に残す。
出力：data/content_map/design_kw.csv（UTF-8 BOM付き。git管理外）

使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\build_design_kw.py   （先に extract_kw_from_drafts.py を実行）
"""
import os, re, sys, csv, json, difflib, unicodedata, datetime
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HOME = os.path.expanduser('~')
DOC = os.path.join(HOME, 'Box', 'マーケティンググループ', 'デジタルマーケティングDiv', 'マーケティング本部', '社内ドキュメント')
OUT = os.path.join(ROOT, 'data', 'content_map', 'design_kw.csv')
KINDS = {'コラム': 'コラム', 'メルマガ': 'メルマガ', '実績事例': '実績事例', '事例': '実績事例', 'WP': 'WP', 'ホワイトペーパー': 'WP'}
VOL = re.compile(r'（[\d,]+(?:/月)?）')


def nz(s):
    s = unicodedata.normalize('NFKC', str(s or ''))
    return re.sub(r'[\s\u3000「」『』【】\[\]（）()、。，,.!！?？・:：#＃\-－―～~"“”]', '', s).lower()


def sim(a, b):
    a, b = nz(a), nz(b)
    if not a or not b:
        return None
    if a in b or b in a:
        return 1.0
    return difflib.SequenceMatcher(None, a, b).ratio()


def bigrams(s):
    s = nz(s)
    return {s[i:i + 2] for i in range(len(s) - 1)}


def cover(title, text):
    """title の2文字ずつの並びのうち、text にも出てくる割合"""
    bt = bigrams(title)
    return len(bt & bigrams(text)) / len(bt) if bt else 0.0


def cell(row, i):
    return '' if i is None or i >= len(row) or row[i] is None else str(row[i]).replace('\r', ' ').replace('\n', ' ').strip()


def num(v):
    m = re.match(r'^\s*(\d+)', unicodedata.normalize('NFKC', str(v or '')))
    return str(int(m.group(1))) if m else None


def to_date(v):
    """セルの値（日付・エクセルの通し番号・'2026-04-01'など）→ date。分からなければ None"""
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    try:
        f = float(v)
        if 30000 < f < 60000:
            return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=f)).date()
    except (TypeError, ValueError):
        pass
    m = re.match(r'^(\d{4})[-/](\d{1,2})', str(v or ''))
    if m:
        return datetime.date(int(m.group(1)), int(m.group(2)), 1)
    return None


def months_between(a, b):
    return abs((a.year - b.year) * 12 + a.month - b.month)


# ---------- A. コンテンツKW設計 ----------
def load_a():
    recs = []
    spec = [
        # (事業, ファイル, シート, 種別の列, No列, メインKW列, サブ列, タイトル列, 展開月列, 内容文の列（推定用）)
        ('UN', 'オリジナルユニフォーム｜コンテンツKW設計.xlsx', 'KWと導線', 5, 9, 12, 13, 11, 6, None),
        ('UN', 'オリジナルユニフォーム｜コンテンツKW設計.xlsx', 'old_コンテンツ', 0, 1, 3, 4, 2, None, None),
        ('IS', 'インサイトセールス｜コンテンツKW設計.xlsx', 'KWと導線', 4, 7, 10, 11, None, 5, 12),
        ('SCH', '学生服｜コンテンツKW設計.xlsm', 'コンテンツKW設計', 1, 3, 9, 10, None, 13, 11),
        ('MED', 'メディカルウェア｜コンテンツKW設計.xlsm', 'コンテンツKW設計', 1, 2, 8, 9, None, 12, 10),
    ]
    for biz, fn, sh, ck, cn, cm, cs, ct, cd, ctx in spec:
        wb = openpyxl.load_workbook(os.path.join(DOC, fn), read_only=True, data_only=True)
        ws = wb[sh]
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            kind = KINDS.get(cell(row, ck))
            if not kind:
                continue
            main = cell(row, cm)
            if not main:
                continue
            sub = cell(row, cs)  # ISは「サブKW例（CV目的に最適化）、タイトル案など」の列。メルマガではタイトル案が入っている
            title = cell(row, ct) if ct is not None else ''
            if biz == 'IS' and kind == 'メルマガ':
                title = sub  # ISのメルマガは、この列がタイトル案
            text = ' '.join(x for x in (title, sub, cell(row, ctx) if ctx is not None else '') if x)
            recs.append({'biz': biz, 'kind': kind, 'no': num(cell(row, cn)), 'title': title, 'main': main, 'sub': sub, 'text': text,
                         'src': 'KW設計｜%s｜%s 行%d' % (fn.split('｜')[0], sh, r), 'date': to_date(row[cd]) if cd is not None and cd < len(row) else None})
        wb.close()
    return recs


# ---------- B. 校了原稿 ----------
LABELS = re.compile(r'^(メインKW|サブKW|＜.+＞|目的|区分|狙い|備考|検索ユーザー像|導入検討フェーズ|共起語|想定文字数|参考)')


def split_terms(s):
    s = s.strip()
    if VOL.search(s):
        parts = [p.strip() for p in VOL.split(s) if p.strip()]
        return ' / '.join(parts)
    return re.sub(r'^[#＃]\s*', '', s)


def parse_ctx(kwctx):
    main, sub = '', ''
    for c in kwctx:
        lab, nxt = c[0].strip(), [x.strip() for x in c[1:]]
        m = re.search(r'メインKW[：:]\s*(.+)', lab)
        if m and not main:
            main = split_terms(m.group(1)); continue
        m = re.search(r'サブKW[：:]\s*(.+)', lab)
        if m and not sub:
            sub = split_terms(m.group(1)); continue
        if re.fullmatch(r'(＜?メイン(KW|キーワード)＞?)', lab) and not main:
            main = ' / '.join(split_terms(x) for x in nxt[:1] if x and not LABELS.match(x))
        elif re.fullmatch(r'(＜?サブ(KW|キーワード)＞?)', lab) and not sub:
            sub = ' / '.join(split_terms(x) for x in nxt[:1] if x and not LABELS.match(x))
        elif re.fullmatch(r'＜キーワード＞', lab) and not main:
            tags = []
            for x in nxt:
                if re.match(r'^[#＃]', x):
                    tags.append(split_terms(x))
                else:
                    break
            main = ' / '.join(tags)
        elif lab == 'SEO対策KW' and not main:
            tags = []
            for x in nxt:
                if VOL.search(x):
                    tags.append(split_terms(x))
                else:
                    break
            main = ' / '.join(tags)
    return main, sub


def load_b():
    recs = []
    p = os.path.join(ROOT, 'data', 'content_map', 'draft_kw_raw.json')
    for x in json.load(open(p, encoding='utf-8')):
        if x.get('error') or not x.get('kwCtx'):
            continue
        main, sub = parse_ctx(x['kwCtx'])
        if not main and not sub:
            continue
        recs.append({'biz': x['biz'], 'kind': KINDS.get(x['kind']), 'no': num(x.get('no')), 'title': x.get('title') or '', 'main': main, 'sub': sub,
                     'text': x.get('title') or '', 'src': '校了原稿｜' + x['file'], 'date': None})
    return recs


# ---------- C. 対応表 ----------
def load_c():
    recs = []
    p = os.path.join(ROOT, 'data', 'content_map', 'content_map.csv')
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        if (r.get('メインKW') or '').strip() and r['種類'] == 'コラム':
            recs.append({'biz': r['事業'], 'kind': 'コラム', 'no': num(r['コラムNo']), 'title': r.get('校了原稿のタイトル') or '', 'main': r['メインKW'].strip(),
                         'sub': (r.get('サブKW') or '').strip(), 'text': r.get('校了原稿のタイトル') or '',
                         'src': '対応表｜' + (r.get('KWの出典') or ''), 'date': None})
    return recs


def main():
    d = json.load(open(os.path.join(ROOT, 'data', 'kpi_pdca_data.json'), encoding='utf-8'))
    A, B, C = load_a(), load_b(), load_c()
    sys.stdout.buffer.write(('資料から拾ったKW：KW設計%d件／校了原稿%d件／対応表%d件\n' % (len(A), len(B), len(C))).encode('utf-8'))
    allrecs = B + A + C  # 採用の優先順
    out = []
    stat = {}
    used = set()
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][biz]:
            cat = s.get('cat')
            kind = KINDS.get(cat or '')
            if not kind or s.get('status') == '候補' or s.get('no') in (None, ''):
                continue
            no = num({'コラム': s.get('columnNo'), 'メルマガ': s.get('mailNo'), 'WP': s.get('wpNo')}.get(kind))
            title = s.get('naiyo') or ''
            rel = to_date(s.get('release'))
            cands = []  # (確度, 順位, rec, 理由)
            review = []
            for ri, r in enumerate(allrecs):
                if r['biz'] != biz or r['kind'] != kind:
                    continue
                tsim = sim(title, r['title']) if r['title'] else None
                if no and r['no'] == no:
                    if tsim is not None and tsim < 0.45:
                        review.append((tsim, r))
                    else:
                        cands.append(('高', ri, r, 'No一致' + ('・タイトル一致%.2f' % tsim if tsim is not None else '・タイトル不明')))
                    continue
                if tsim is not None and tsim >= 0.75 and r['no'] != no:
                    cands.append(('中', ri, r, 'タイトル一致%.2f（No違い：施策%s／資料%s）' % (tsim, no or '空', r['no'] or '空')))
                    continue
                if r['text'] and rel and r['date'] and months_between(rel, r['date']) <= 2:
                    cv = cover(title, r['text'])
                    m1 = re.split(r'[、,/／\s]+', r['main'])[0]
                    if cv >= 0.3 or (len(nz(m1)) >= 2 and nz(m1) in nz(title)):
                        cands.append(('低', ri, r, '内容%.2f・時期近い%s' % (cv, '・施策名にKWを含む' if nz(m1) in nz(title) else '')))
            row = {'事業': biz, '施策No': s.get('no'), '種類': cat, 'No（コラム／メルマガ／WP）': no or '', '施策内容': title.replace('\r', ' ').replace('\n', ' ')[:60],
                   '公開日': s.get('release') or '', '状態': s.get('status') or '', '設計メインKW': '', '設計サブKW': '', '出典': '', '照合の確度': '', '照合の根拠': '',
                   '他の資料のKW': '', '推定候補のKW（確度低）': '', '要確認': ''}
            good = sorted([c for c in cands if c[0] in ('高', '中')], key=lambda c: ({'高': 0, '中': 1}[c[0]], c[1]))
            low = sorted([c for c in cands if c[0] == '低'], key=lambda c: c[1])
            if good:
                lv, _, r, why = good[0]
                row['設計メインKW'], row['設計サブKW'], row['出典'], row['照合の確度'], row['照合の根拠'] = r['main'], r['sub'], r['src'], lv, why
                oth = [c for c in good[1:] if nz(c[2]['main']) != nz(r['main'])]
                if oth:
                    row['他の資料のKW'] = ' ／ '.join('%s：%s' % (c[2]['src'].split('｜')[0], c[2]['main']) for c in oth)
                used.add(id(r))
            elif low:
                row['推定候補のKW（確度低）'] = ' ／ '.join('%s：%s（%s）' % (c[2]['src'], c[2]['main'], c[3]) for c in low[:2])
            if review:
                row['要確認'] = ' ／ '.join('No一致だがタイトルが違う（%.2f）：%s｜%s' % (t, r['src'], r['main']) for t, r in review)
            out.append(row)
            st = stat.setdefault((biz, cat), {'n': 0, '高': 0, '中': 0, '推定のみ': 0, '要確認のみ': 0, 'No空': 0})
            st['n'] += 1
            if row['照合の確度']:
                st[row['照合の確度']] += 1
            elif row['推定候補のKW（確度低）']:
                st['推定のみ'] += 1
            elif review:
                st['要確認のみ'] += 1
            if not no and kind != '実績事例':
                st['No空'] += 1
    cols = list(out[0].keys())
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(out)
    lines = ['事業／種類：施策数｜設計KWあり（高・中）｜推定のみ｜要確認のみ｜No欄が空']
    tot = {'n': 0, '高': 0, '中': 0, '推定のみ': 0, '要確認のみ': 0, 'No空': 0}
    for k in sorted(stat):
        st = stat[k]
        lines.append('  %s %s：%d｜%d（高%d・中%d）｜%d｜%d｜%d' % (k[0], k[1], st['n'], st['高'] + st['中'], st['高'], st['中'], st['推定のみ'], st['要確認のみ'], st['No空']))
        for kk in tot:
            tot[kk] += st[kk]
    lines.append('合計：%d｜%d（高%d・中%d）｜%d｜%d｜%d → %s' % (tot['n'], tot['高'] + tot['中'], tot['高'], tot['中'], tot['推定のみ'], tot['要確認のみ'], tot['No空'], os.path.relpath(OUT, ROOT)))
    # 資料のKWのうち、どの施策にも採用されなかったもの
    unused = [r for r in allrecs if id(r) not in used]
    lines.append('どの施策にも採用されなかった資料のKW：%d件（A:%d／B:%d／C:%d）' % (len(unused), sum(1 for r in unused if r in A), sum(1 for r in unused if r in B), sum(1 for r in unused if r in C)))
    sys.stdout.buffer.write(('\n'.join(lines) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
