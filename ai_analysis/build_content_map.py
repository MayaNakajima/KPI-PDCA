# -*- coding: utf-8 -*-
"""コラム・事例の「URL・KW対応表」を作る（過去施策の振り返り＝KPIの自動入力の準備）。

入力（すべて読むだけ。Boxの【外部】・社内ドキュメントには書き戻さない）
- 施策：data/kpi_pdca_data.json（取り込み済みデータ。施策種類が「コラム」「実績事例」の行）
- 公開ページ：各サイトの WordPress の記事一覧（/wp-json/wp/v2/column ・ /case。認証不要）
- 校了原稿：Box\\【外部】マーケティング本部\\校了原稿\\<事業>\\コラム（「コラム｜No｜タイトル」）
- KW：Box\\…\\社内ドキュメント\\<事業>｜コンテンツKW設計.xlsx/.xlsm（コラムのメインKW・サブKW）

出力（git管理外）：data/content_map/content_map.json ・ content_map.csv（Excelで開ける）
照合は機械の推定。「確度」が「高」以外の行は、人が確かめる。

使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\build_content_map.py [--refetch]
"""
import os, re, sys, json, csv, glob, shutil, zipfile, html, datetime, argparse, tempfile, urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(ROOT, 'data', 'content_map')
DATA_JSON = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
BOX = r'C:\Users\612316\Box'
GENKO = os.path.join(BOX, '【外部】マーケティング本部', '校了原稿')
SHANAI = os.path.join(BOX, 'マーケティンググループ', 'デジタルマーケティングDiv', 'マーケティング本部', '社内ドキュメント')

BIZ = {  # 事業: (サイト, 校了原稿フォルダ, KW設計ファイル名の頭)
    'UN': ('uniform', '企業ユニフォーム', 'オリジナルユニフォーム'),
    'SCH': ('school', '学生服', '学生服'),
    'MED': ('medical', 'メディカル', 'メディカルウェア'),
    'IS': ('solution', 'インサイトセールス', 'インサイトセールス'),
}
KINDS = {'コラム': 'column', '実績事例': 'case'}


# ---------------------------------------------------------------- 共通
def clean(t):
    t = html.unescape(re.sub(r'<[^>]+>', ' ', str(t or '')))
    return re.sub(r'\s+', ' ', t).strip()


def norm(t):
    t = clean(t)
    t = re.sub(r'(コラム|メルマガ|WP|事例)\s*(No|NO|№)?\.?\s*\d+', '', t)
    return re.sub(r'[\s　「」『』（）()【】\[\]、。,.・:：/／\-_※！!？?｜|“”"\'〜～—―<>＜＞]', '', t)


def bigrams(t):
    x = norm(t)
    return {x[i:i + 2] for i in range(len(x) - 1)}


def dice(a, b):
    A, B = bigrams(a), bigrams(b)
    return 2 * len(A & B) / (len(A) + len(B)) if A and B else 0.0


def cover(text, title):
    """title の2文字の組のうち、text に含まれる割合"""
    A, B = bigrams(text), bigrams(title)
    return len(A & B) / len(B) if A and B else 0.0


def pdate(s):
    s = str(s or '').strip()
    m = re.match(r'(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})', s)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.match(r'(\d{1,2})/(\d{1,2})/(\d{2,4})$', s)
        if not m:
            return None
        mo, d, y = map(int, m.groups())
        y = y + 2000 if y < 100 else y
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None


def days(a, b):
    return abs((a - b).days) if a and b else None


def comp_norm(c):
    c = clean(c)
    c = re.sub(r'(株式会社|有限会社|学校法人|医療法人|社会福祉法人|一般財団法人|公益財団法人|独立行政法人|\(株\)|（株）|㈱|様|さま|御中)', '', c)
    return re.sub(r'[\s　・]', '', c)


def comp_variants(c):
    """会社名・学校名の言い方の違いに備えた候補（長い順）"""
    c = comp_norm(c)
    vs = {c}
    short = re.sub(r'(ホールディングス|ジャパン|相互会社|保険|連合会|中学校高等学校|中学校|高等学校|高校|附属病院|病院|大学)$', '', c)
    vs.add(short)
    vs.add(re.sub(r'(中学校高等学校|中学校|高等学校|高校)', '', c))
    return sorted((v for v in vs if len(v) >= 2), key=len, reverse=True)


# ---------------------------------------------------------------- 公開ページ（WordPress）
def page_text(url):
    """ページ本体（<main> か <article>）の文字。ヘッダー・フッター・一覧の部分は除く"""
    try:
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (content-map)'})
        with urllib.request.urlopen(req, timeout=60) as r:
            h = r.read().decode('utf-8', 'replace')
    except Exception:
        return ''
    h = re.sub(r'(?is)<(script|style|noscript|header|footer|nav|aside)\b.*?</\1>', ' ', h)
    m = re.search(r'(?is)<main\b.*?</main>', h) or re.search(r'(?is)<article\b.*?</article>', h)
    return clean(m.group(0) if m else h)[:6000]


def fetch_wp(refetch):
    cache = os.path.join(OUT_DIR, 'wp_cache.json')
    if os.path.exists(cache) and not refetch:
        return json.load(open(cache, encoding='utf-8'))
    res = {}
    for biz, (site, _, _) in BIZ.items():
        for kind in ('column', 'case'):
            rows, page = [], 1
            fields = 'id,date,link,slug,title' + (',content' if kind == 'case' else '')
            while True:
                url = 'https://%s.onward-cd.co.jp/wp-json/wp/v2/%s?per_page=100&page=%d&_fields=%s' % (site, kind, page, fields)
                req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (content-map)'})
                with urllib.request.urlopen(req, timeout=60) as r:
                    tp = int(r.headers.get('X-WP-TotalPages') or 1)
                    data = json.loads(r.read().decode('utf-8'))
                for p in data:
                    o = {'date': p['date'][:10], 'url': p['link'], 'slug': p.get('slug', ''), 'title': clean(p['title']['rendered'])}
                    if kind == 'case':
                        o['text'] = page_text(p['link'])  # 事例の会社名は本文にある（記事一覧の本文欄は空のことがある）
                    rows.append(o)
                if page >= tp:
                    break
                page += 1
            res['%s_%s' % (biz, kind)] = rows
    with open(cache, 'w', encoding='utf-8') as f:
        json.dump(res, f, ensure_ascii=False)
    return res


# ---------------------------------------------------------------- 校了原稿
def docx_text(p):
    try:
        with zipfile.ZipFile(p) as z:
            x = z.read('word/document.xml').decode('utf-8', 'replace')
    except Exception:
        return ''
    paras = []
    for para in re.findall(r'<w:p[ >].*?</w:p>', x, re.S):
        paras.append(html.unescape(''.join(re.findall(r'<w:t(?:\s[^>]*)?>([^<]*)</w:t>', para))))
    return '\n'.join(paras)


KW_LINE = re.compile(r'(ターゲットキーワード|対策キーワード|メインキーワード|メインKW|狙うキーワード|KW)[^：:\n]{0,16}[：:]\s*([^\n]{2,90})')


def genko(biz):
    """{コラムNo: {'title':…, 'kw':[…]}}"""
    base = os.path.join(GENKO, BIZ[biz][1], 'コラム')
    pat = re.compile(r'コラム(?:No\.?|№)?\s*[｜|]?\s*(\d+)(?:re)?\s*[｜|]\s*(.*)$')
    out = {}
    for p in glob.glob(os.path.join(base, '**', '*'), recursive=True):
        name = os.path.splitext(os.path.basename(p))[0] if os.path.isfile(p) else os.path.basename(p)
        m = pat.search(name)
        rel_dir = os.path.relpath(os.path.dirname(p), base)
        if not m and os.path.isfile(p) and rel_dir != '.':
            m = pat.search(os.path.basename(os.path.dirname(p)))
        if not m:
            continue
        no = int(m.group(1))
        t = re.sub(r'(構成案|コメント済|確認用|初稿|修正|_\S*構成案.*)', '', m.group(2)).strip(' ｜|_')
        d = out.setdefault(no, {'title': '', 'kw': []})
        if os.path.isdir(p) or (rel_dir == '.' and os.path.isfile(p)):
            if len(t) > len(d['title']):
                d['title'] = t
        elif not d['title'] and len(t) > 8:
            d['title'] = t
        if os.path.isfile(p) and p.lower().endswith('.docx'):
            for mm in KW_LINE.finditer(docx_text(p)):
                v = mm.group(2).strip()
                if v and v not in d['kw'] and not re.search(r'(http|CTA|なし|不要)', v):
                    d['kw'].append(v)
    return out


# ---------------------------------------------------------------- KW設計
def kw_design(biz):
    """[{'kind','seiki','text','kw','sub'}]（コラム・実績事例の行）"""
    import openpyxl
    files = [p for p in glob.glob(os.path.join(SHANAI, BIZ[biz][2] + '｜コンテンツKW設計.xls*'))]
    if not files:
        return []
    tmpd = tempfile.mkdtemp()
    dst = os.path.join(tmpd, 'kw' + os.path.splitext(files[0])[1])
    shutil.copy(files[0], dst)
    rows_out = []
    try:
        wb = openpyxl.load_workbook(dst, read_only=True, data_only=True)
        for ws in wb.worksheets:
            if ws.title not in ('KWと導線', 'コンテンツKW設計'):
                continue
            rows = list(ws.iter_rows(max_col=24, values_only=True))
            hi = None
            for i, r in enumerate(rows):
                hs = [str(c).strip() if c is not None else '' for c in r]
                if any(h in ('キーワード', 'メインKW') for h in hs):
                    hi, head = i, hs
                    break
            if hi is None:
                continue
            def idx(*names, starts=False):
                for j, h in enumerate(head):
                    if (starts and any(h.startswith(n) for n in names)) or (not starts and h in names):
                        return j
                return None
            ik = idx('コンテンツ種別', 'カテゴリ'); isei = idx('正規No', '正規No.'); ikw = idx('メインKW', 'キーワード')
            isub = idx('サブKW', starts=True); iti = idx('タイトル'); igai = idx('概要案', starts=True); ithe = idx('テーマ案')
            for r in rows[hi + 1:]:
                if not r:
                    continue
                # 行によって列が1つずれている（例：UNの事例の行はターゲット欄が無い）。種別の位置からずれを求める
                pos = next((j for j in range(min(len(r), (ik or 0) + 3)) if str(r[j] or '').strip() in ('コラム', '実績事例', 'メルマガ', 'WP')), ik)
                sh = (pos - ik) if (ik is not None and pos is not None) else 0
                g = lambda j: (str(r[j + sh]).strip() if j is not None and 0 <= j + sh < len(r) and r[j + sh] not in (None, '') else '')
                kind = g(ik)
                if kind not in ('コラム', '実績事例'):
                    continue
                kw = g(ikw).replace('\u3000', ' ').strip()
                if not kw:
                    continue
                seiki = g(isei)
                seiki = int(float(seiki)) if re.fullmatch(r'\d+(\.0)?', seiki or '') else None
                rows_out.append({'kind': kind, 'seiki': seiki, 'kw': kw, 'sub': g(isub).replace('\n', ' '),
                                 'text': ' '.join(x for x in (g(iti), g(isub), g(igai), g(ithe)) if x)})
        wb.close()
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)
    return rows_out


# ---------------------------------------------------------------- 施策
def shisaku(biz, data):
    rows = []
    for r in data['shisaku'].get(biz, []):
        if r.get('deleteFlag') or r.get('status') == '候補' or r.get('cat') not in KINDS:
            continue
        rows.append(r)
    return rows


def group_columns(rows):
    """コラムNoごとにまとめる。コラムNo欄が空なら、施策内容の「コラムNo.○」から読む（リライトの施策など）"""
    g = {}
    for r in rows:
        cn = str(r.get('columnNo') or '').strip()
        if not re.fullmatch(r'\d+', cn):
            m = re.search(r'コラム\s*(?:No|NO|№)\s*\.?\s*(\d+)', str(r.get('naiyo') or ''))
            cn = m.group(1) if m else ''
        key = ('no', int(cn)) if re.fullmatch(r'\d+', cn) else ('row', str(r.get('no')))
        g.setdefault(key, []).append(r)
    return g


def group_cases(rows):
    """会社ごとにまとめる。同じ会社でも公開日が1か月以上離れた施策は、別の事例として分ける（例：ファンケルの事例が3つ）"""
    by = {}
    for r in rows:
        c = comp_norm(r.get('jireiCompany') or '')
        by.setdefault(c or ('#' + str(r.get('no'))), []).append(r)
    g = {}
    for c, rs in by.items():
        if c.startswith('#'):
            g[('row', c[1:])] = rs
            continue
        dated = sorted((r for r in rs if pdate(r.get('release'))), key=lambda r: pdate(r.get('release')))
        clusters = []
        for r in dated:
            if clusters and (pdate(r.get('release')) - pdate(clusters[-1][-1].get('release'))).days <= 31:
                clusters[-1].append(r)
            else:
                clusters.append([r])
        if not clusters:
            clusters = [[]]
        clusters[-1].extend(r for r in rs if not pdate(r.get('release')))  # 公開日のない行は、いちばん新しい事例に入れる
        for i, cl in enumerate(clusters):
            g[('co', c, i)] = cl
    return g


def rel_date(rs):
    ds = [pdate(r.get('release')) for r in rs]
    ds = [d for d in ds if d]
    return max(ds) if ds else None


# ---------------------------------------------------------------- 照合
def assign(groups, pages, scorer):
    pairs = []
    for gk, rs in groups.items():
        for pi, p in enumerate(pages):
            s, why = scorer(gk, rs, p)
            if s > 0:
                pairs.append((s, gk, pi, why))
    pairs.sort(key=lambda x: -x[0])
    used_g, used_p, res = set(), set(), {}
    for s, gk, pi, why in pairs:
        if gk in used_g or pi in used_p:
            continue
        used_g.add(gk); used_p.add(pi)
        res[gk] = (pi, s, why)
    return res


def date_fallback(groups, pages, m):
    """会社名・タイトルで決まらなかったもの：公開日の差が1日以内の未使用ページが、お互いに1つずつしかないときだけ結ぶ"""
    used = {v[0] for v in m.values()}
    cand = {}
    for gk, rs in groups.items():
        if gk in m or not rel_date(rs):
            continue
        cs = [pi for pi, p in enumerate(pages) if pi not in used and (days(rel_date(rs), pdate(p['date'])) or 0) <= 1
              and days(rel_date(rs), pdate(p['date'])) is not None]
        if len(cs) == 1:
            cand[gk] = cs[0]
    cnt = {}
    for pi in cand.values():
        cnt[pi] = cnt.get(pi, 0) + 1
    for gk, pi in cand.items():
        if cnt[pi] == 1:
            m[gk] = (pi, 0.7, '公開日が同じ（会社名・タイトルでは確かめられず）')


TODAY = datetime.date.today()


def why_unmatched(key, rs, kind):
    rd = rel_date(rs)
    if kind == 'コラム' and key[0] == 'row':
        return 'コラムNoがない施策（企画・分析・お知らせなど、ページではない可能性）'
    if not rd or rd > TODAY:
        return '未公開、または公開日が未定'
    return '公開ページが見つからない（削除・URL変更・施策の記入違いの可能性）'


def kakudo(s):
    return '高' if s >= 1.0 else ('中' if s >= 0.7 else '要確認')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--refetch', action='store_true', help='公開ページの一覧を取り直す')
    a = ap.parse_args()
    os.makedirs(OUT_DIR, exist_ok=True)
    data = json.load(open(DATA_JSON, encoding='utf-8'))
    wp = fetch_wp(a.refetch)
    out_rows, log = [], []
    for biz in BIZ:
        sh = shisaku(biz, data)
        gk = genko(biz)
        kwd = kw_design(biz)
        # ---- コラム
        cols = [r for r in sh if r.get('cat') == 'コラム']
        groups = group_columns(cols)
        pages = wp['%s_column' % biz]

        def sc_col(key, rs, p):
            title_g = gk.get(key[1], {}).get('title', '') if key[0] == 'no' else ''
            s1 = dice(title_g, p['title']) if title_g else 0.0
            s2 = max([cover(r.get('naiyo') or '', p['title']) for r in rs] + [0])
            d = days(rel_date(rs), pdate(p['date']))
            sd = 0.5 if d is not None and d <= 3 else (0.2 if d is not None and d <= 31 else 0.0)
            s = max(s1 * 1.2, s2 * 0.9) + sd
            why = []
            if s1 >= 0.35: why.append('原稿タイトル一致%.0f%%' % (s1 * 100))
            if s2 >= 0.35: why.append('施策内容と一致%.0f%%' % (s2 * 100))
            if sd: why.append('公開日の差%d日' % d)
            return (s, '・'.join(why)) if s >= 0.45 and (s1 >= 0.3 or s2 >= 0.3) else (0, '')
        m = assign(groups, pages, sc_col)
        for key, rs in groups.items():
            no = key[1] if key[0] == 'no' else None
            g = gk.get(no, {}) if no else {}
            row = {'biz': biz, 'kind': 'コラム', 'contentNo': no, 'company': '',
                   'shisakuNos': ','.join(str(r.get('no')) for r in rs), 'naiyo': clean(rs[0].get('naiyo'))[:60],
                   'release': (rel_date(rs).isoformat() if rel_date(rs) else ''), 'genkoTitle': g.get('title', ''),
                   'backlog': next((r.get('backlog') for r in rs if str(r.get('backlog') or '').startswith('http')), '')}
            if key in m:
                pi, s, why = m[key]
                p = pages[pi]
                row.update({'pageTitle': p['title'], 'url': p['url'], 'pageDate': p['date'], 'kakudo': kakudo(s), 'why': why})
            else:
                row.update({'pageTitle': '', 'url': '', 'pageDate': '', 'kakudo': '未照合', 'why': why_unmatched(key, rs, 'コラム')})
            # KW
            kw, sub, src = '', '', ''
            if no:
                # KW設計の「正規No」はコラムNoと合わないことがある（特にIS）。KWがタイトルに含まれるか、内容が近いときだけ使う
                hit = [k for k in kwd if k['kind'] == 'コラム' and k['seiki'] == no]
                tt = row['pageTitle'] or row['genkoTitle']
                if len(hit) == 1 and tt:
                    toks = [norm(t).lower() for t in re.split(r'[\s　、,/／]+', hit[0]['kw']) if len(norm(t)) >= 2]
                    if any(t in norm(tt).lower() for t in toks) or cover(hit[0]['text'], tt) >= 0.3:
                        kw, sub, src = hit[0]['kw'], hit[0]['sub'], 'KW設計（正規No一致）'
            if not kw and g.get('kw'):
                kw, src = ' / '.join(g['kw'][:2]), '校了原稿'
            if not kw and (row['pageTitle'] or row['genkoTitle']):
                best = max(((cover(k['text'], row['pageTitle'] or row['genkoTitle']), k) for k in kwd if k['kind'] == 'コラム'), key=lambda x: x[0], default=(0, None))
                if best[1] and best[0] >= 0.6:
                    kw, sub, src = best[1]['kw'], best[1]['sub'], 'KW設計（タイトルが近い・要確認）'
            row.update({'mainKw': kw, 'subKw': sub[:120], 'kwSrc': src})
            out_rows.append(row)
        for pi, p in enumerate(pages):
            if pi not in {v[0] for v in m.values()}:
                out_rows.append({'biz': biz, 'kind': 'コラム', 'contentNo': None, 'company': '', 'shisakuNos': '', 'naiyo': '', 'release': '',
                                 'genkoTitle': '', 'backlog': '', 'pageTitle': p['title'], 'url': p['url'], 'pageDate': p['date'],
                                 'kakudo': '施策なし', 'why': '施策管理表に対応する施策が見つからない', 'mainKw': '', 'subKw': '', 'kwSrc': ''})
        nm = sum(1 for k in groups if k in m)
        log.append('%s コラム：施策のまとまり%d（うち照合%d）／公開ページ%d' % (biz, len(groups), nm, len(pages)))
        # ---- 事例
        cases = [r for r in sh if r.get('cat') == '実績事例']
        groups = group_cases(cases)
        pages = wp['%s_case' % biz]

        def sc_case(key, rs, p):
            body = comp_norm(p['title'] + ' ' + p.get('text', ''))
            co_raw = rs[0].get('jireiCompany') or ''
            hit = key[0] == 'co' and (any(v in body for v in comp_variants(co_raw))
                                      or any(a.lower() in p.get('slug', '').lower() for a in re.findall(r'[A-Za-z]{2,}', co_raw)))
            d = days(rel_date(rs), pdate(p['date']))
            sd = 0.5 if d is not None and d <= 3 else (0.2 if d is not None and d <= 31 else 0.0)
            s2 = max([cover(r.get('naiyo') or '', p['title']) for r in rs] + [0])
            s = (1.0 if hit else 0) + sd + (0.3 if s2 >= 0.5 else 0)
            why = (['会社名がページにある'] if hit else []) + (['公開日の差%d日' % d] if sd else []) + (['施策内容と一致'] if s2 >= 0.5 else [])
            return (s, '・'.join(why)) if (hit or (sd >= 0.5 and s2 >= 0.5)) else (0, '')
        m = assign(groups, pages, sc_case)
        date_fallback(groups, pages, m)
        for key, rs in groups.items():
            row = {'biz': biz, 'kind': '事例', 'contentNo': None, 'company': clean(rs[0].get('jireiCompany') or ''),
                   'shisakuNos': ','.join(str(r.get('no')) for r in rs), 'naiyo': clean(rs[0].get('naiyo'))[:60],
                   'release': (rel_date(rs).isoformat() if rel_date(rs) else ''), 'genkoTitle': '',
                   'backlog': next((r.get('backlog') for r in rs if str(r.get('backlog') or '').startswith('http')), '')}
            if key in m:
                pi, s, why = m[key]
                p = pages[pi]
                row.update({'pageTitle': p['title'], 'url': p['url'], 'pageDate': p['date'], 'kakudo': kakudo(s), 'why': why})
            else:
                row.update({'pageTitle': '', 'url': '', 'pageDate': '', 'kakudo': '未照合', 'why': why_unmatched(key, rs, '事例')})
            # 事例のKPIにメインKWは使わない（KPI設定ルール：メインKWはコラムの検証期間【2】だけ）
            row.update({'mainKw': '', 'subKw': '', 'kwSrc': ''})
            out_rows.append(row)
        for pi, p in enumerate(pages):
            if pi not in {v[0] for v in m.values()}:
                out_rows.append({'biz': biz, 'kind': '事例', 'contentNo': None, 'company': '', 'shisakuNos': '', 'naiyo': '', 'release': '',
                                 'genkoTitle': '', 'backlog': '', 'pageTitle': p['title'], 'url': p['url'], 'pageDate': p['date'],
                                 'kakudo': '施策なし', 'why': '施策管理表に対応する施策が見つからない', 'mainKw': '', 'subKw': '', 'kwSrc': ''})
        nm = sum(1 for k in groups if k in m)
        log.append('%s 事例：施策のまとまり%d（うち照合%d）／公開ページ%d' % (biz, len(groups), nm, len(pages)))

    order = {'UN': 0, 'SCH': 1, 'MED': 2, 'IS': 3}
    out_rows.sort(key=lambda r: (order[r['biz']], r['kind'], r['contentNo'] if r['contentNo'] is not None else 9999, r['pageDate'] or r['release'] or ''))
    now = datetime.datetime.now().astimezone().isoformat(timespec='seconds')
    with open(os.path.join(OUT_DIR, 'content_map.json'), 'w', encoding='utf-8') as f:
        json.dump({'generatedAt': now, 'note': '照合は機械の推定。確度が「高」以外は人が確かめる。', 'rows': out_rows}, f, ensure_ascii=False, indent=1)
    cols = [('biz', '事業'), ('kind', '種類'), ('contentNo', 'コラムNo'), ('company', '事例の会社'), ('shisakuNos', '施策No'),
            ('naiyo', '施策の内容'), ('release', '施策の公開日'), ('genkoTitle', '校了原稿のタイトル'), ('pageTitle', 'ページのタイトル'),
            ('url', 'URL'), ('pageDate', 'ページの公開日'), ('kakudo', '照合の確度'), ('why', '照合の根拠'),
            ('mainKw', 'メインKW'), ('subKw', 'サブKW'), ('kwSrc', 'KWの出典'), ('backlog', 'Backlog')]
    with open(os.path.join(OUT_DIR, 'content_map.csv'), 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow([c[1] for c in cols])
        for r in out_rows:
            w.writerow(['' if r.get(k) is None else r.get(k) for k, _ in cols])
    from collections import Counter
    c = Counter((r['biz'], r['kind'], r['kakudo']) for r in out_rows)
    kwc = Counter((r['biz'], r['kind'], r['kwSrc'].split('（')[0] if r['kwSrc'] else 'なし') for r in out_rows if r['url'])
    log.append('確度：' + json.dumps({'%s/%s/%s' % k: v for k, v in sorted(c.items())}, ensure_ascii=False))
    log.append('KWの出典（URLのある行）：' + json.dumps({'%s/%s/%s' % k: v for k, v in sorted(kwc.items())}, ensure_ascii=False))
    sys.stdout.buffer.write(('\n'.join(log) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
