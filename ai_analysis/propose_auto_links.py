# -*- coding: utf-8 -*-
"""前の施策（元施策）の自動入力の案を、4事業ぶん Excel に出す。データには書き込まない。

決まり（2026-12-28）：
- リライト（コラム・メルマガ）→ 前の施策は、元の公開の施策。
- メルマガ → 前の施策は、紹介しているコラム・実績事例・WP。
  根拠：パラメータ管理表のリンク先、内容欄の「WP○」「コラムNo.○」、題名の一致、題が近い（確度 低）。
- お知らせ → 前の施策は、紹介しているコラム・実績事例。
- 並びは コラム・実績事例 → お知らせ → メルマガ で統一（配信日の前後は見ない）。メルマガの前の施策に、紹介先のお知らせも入れる。
- リライトのお知らせ・メルマガは、元のコラムではなくリライトの行につなぐ。
- 人が入れたつながり（整理済みの施策・関連施策No.欄）は変えない。違いは参考として一覧に出すだけ。

入力：アプリ用データ（kpi_pdca_data.json）、パラメータ管理表（読むだけ）
出力：Excel（事業ごとのシート・判定できなかった施策・まとめ）

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\propose_auto_links.py --data <kpi_pdca_data.json> --param <パラメータ管理.xlsx> --out <出力.xlsx>
"""
import sys, json, re, argparse, collections, datetime, difflib, unicodedata, urllib.parse, warnings

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings('ignore')
BIZ = ['UN', 'SCH', 'MED', 'IS']
CONTENT = ('コラム', '実績事例', 'WP')


def v(x):
    return x not in (None, '', [], {})


def nk(s):
    return unicodedata.normalize('NFKC', str(s or ''))


def nrm(s):
    return re.sub(r"[\s　「」『』【】（）()｜|/／・:：,、。!！?？\"“”'’‘\-－—―~～<>＜＞]", '', nk(s)).lower()


def numkey(x):
    """番号欄の値 → '12' や '6re'"""
    m = re.search(r'(\d+)\s*(re|リライト)?', nk(x).lower().replace('.0', ''))
    return (m.group(1) + ('re' if m.group(2) else '')) if m else ''


def url_path(u):
    u = urllib.parse.unquote(str(u or '')).split('?')[0].split('#')[0].lower()
    m = re.search(r'https?://[^/]+(/.*)?$', u)
    return ((m.group(1) or '/') if m else u).rstrip('/')


def to_date(x):
    x = str(x or '')
    m = re.match(r'(\d{4})-(\d{1,2})-(\d{1,2})', x)
    if m:
        y, mo, da = map(int, m.groups())
    else:
        m = re.match(r'(\d{1,2})/(\d{1,2})/(\d{2,4})', x)
        if not m:
            return None
        mo, da, y = map(int, m.groups())
        y = y + 2000 if y < 100 else y
    try:
        return datetime.date(y, mo, da)
    except ValueError:
        return None


def parse_nos(txt, own, known):
    """アプリの seiriParse と同じ読み方（区切りなしの3桁×n は、その事業にある No のときだけ分ける）"""
    nos = []
    for d in re.findall(r'\d+', str(txt or '')):
        parts = [d]
        if len(d) > 3:
            parts = re.findall(r'\d{3}', d) if len(d) % 3 == 0 else None
            if not parts or not all(str(int(p)) in known for p in parts):
                continue
        for p in parts:
            n = str(int(p))
            if n != str(own).strip() and n not in nos:
                nos.append(n)
    return nos


def title_of(s):
    """内容欄から題名らしい行を取り出す"""
    best = ''
    for ln in nk(s.get('naiyo')).split('\n'):
        ln = ln.strip()
        if not ln or ln.startswith('※') or ln.startswith('➡'):
            continue
        ln = re.sub(r'^(定期|内製)?(メルマガ|コラム|WP)\s*No\.?\s*\d+\s*(リライト|re)?[｜|:：/／\s]*', '', ln)
        ln = re.sub(r'^仮題[:：]\s*', '', ln)
        if len(nrm(ln)) > len(nrm(best)):
            best = ln
    return best


def short(s, n=60):
    t = nk(s.get('naiyo')).replace('\n', ' / ')
    return t if len(t) <= n else t[:n] + '…'


def load_param_links(path):
    """{事業: {メルマガNo: [(パス, 位置)]}}"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {b: collections.defaultdict(list) for b in BIZ}
    for biz in BIZ:
        if biz not in wb.sheetnames:
            continue
        for r in wb[biz].iter_rows(values_only=True):
            c = ['' if x is None else str(x).strip() for x in r]
            if 'メルマガ' not in c:
                continue
            i = c.index('メルマガ')
            no = numkey(c[i + 1]) if i + 1 < len(c) else ''
            pos = next((x for x in c if re.fullmatch(r'(cta|footer)\d+', x)), '')
            for x in c:
                if x.startswith('http') and no:
                    out[biz][no].append((url_path(x), pos))
    return out


class Biz:
    def __init__(self, biz, rows, plinks):
        self.biz = biz
        self.rows = [s for s in rows if not s.get('deleteFlag') and s.get('status') != '候補' and v(s.get('no'))]
        self.known = set(str(s['no']).strip() for s in self.rows)
        self.byno = collections.defaultdict(list)
        for s in self.rows:
            self.byno[str(s['no']).strip()].append(s)
        self.plinks = plinks
        self.cur = {id(s): parse_nos(s.get('kanren') if v(s.get('kanren')) else s.get('parentNo'), s['no'], self.known) for s in self.rows}
        self.prop = collections.OrderedDict()   # id(child) -> [(親の行, 根拠, 確度)]
        self.shape = {}                         # id(お知らせ) -> 形
        self.memo = collections.defaultdict(list)
        self.cols = [s for s in self.rows if s.get('cat') == 'コラム']
        self.cases = [s for s in self.rows if s.get('cat') == '実績事例']
        self.wps = [s for s in self.rows if s.get('cat') == 'WP']
        self.mails = [s for s in self.rows if s.get('cat') == 'メルマガ']
        self.bycol = collections.defaultdict(list)
        for s in self.cols:
            if numkey(s.get('columnNo')):
                self.bycol[numkey(s.get('columnNo'))].append(s)
        self.bywp = collections.defaultdict(list)
        for s in self.wps:
            if numkey(s.get('wpNo')):
                self.bywp[numkey(s.get('wpNo'))].append(s)
        self.byurl = collections.defaultdict(list)
        for s in self.cols + self.cases:
            if v(s.get('targetUrl')):
                self.byurl[url_path(s['targetUrl'])].append(s)

    # ---- 共通 ----
    def date(self, s):
        return to_date(s.get('release'))

    def pick(self, cands, child):
        """pick0 で選んだあと、コラムにリライトの行があり、その公開が子の日付以前なら、一番新しいリライトの行に替える"""
        res, amb = self.pick0(cands, child)
        cd = self.date(child)
        out = []
        for t in res:
            k = numkey(t.get('columnNo'))
            if t.get('cat') == 'コラム' and k and cd:
                newer = [x for x in self.bycol.get(k[:-2] + 're' if k.endswith('re') else k + 're', [])
                         if x is not child and x is not t and '中止' not in str(x.get('status')) and self.date(x) and self.date(x) <= cd
                         and (not self.date(t) or self.date(x) > self.date(t))]
                if newer:
                    t = max(newer, key=lambda x: self.date(x))
                    amb = True
            if all(t is not u for u in out):
                out.append(t)
        return out, amb

    def pick0(self, cands, child):
        """同じ番号・URL・会社名の行が複数あるとき、中止を外し、子より前で一番近い公開日の行を選ぶ。戻り値 (行のリスト, あいまいだったか)"""
        cands = [x for x in cands if x is not child]
        if len(cands) <= 1:
            return cands, False
        live = [x for x in cands if '中止' not in str(x.get('status'))] or cands
        if len(live) == 1:
            return live, True
        cd = self.date(child)
        if cd:
            before = [x for x in live if self.date(x) and self.date(x) <= cd]
            if before:
                return [max(before, key=lambda x: self.date(x))], True
        dated = [x for x in live if self.date(x)]
        if dated:
            return [min(dated, key=lambda x: self.date(x))], True
        return live, True

    def ancestors(self, s, seen=None):
        """今のつながり＋案から、s の先祖の No を集める"""
        seen = seen if seen is not None else set()
        nos = list(self.cur.get(id(s), [])) + [str(p['no']).strip() for p, _, _ in self.prop.get(id(s), [])]
        for n in nos:
            if n in seen:
                continue
            seen.add(n)
            for x in self.byno.get(n, []):
                self.ancestors(x, seen)
        return seen

    def add(self, child, parent, why, conf):
        if parent is child:
            return False
        if str(child['no']).strip() in self.ancestors(parent) or str(parent['no']).strip() == str(child['no']).strip():
            self.memo[id(child)].append('No.%s は、この施策の次の施策としてすでにつながっているため外した' % parent['no'])
            return False
        lst = self.prop.setdefault(id(child), [])
        for i, (p, w, c) in enumerate(lst):
            if p is parent:
                if why not in w:
                    lst[i] = (p, w + '／' + why, min(c, conf, key=lambda z: '高中低'.index(z)))
                return True
        lst.append((parent, why, conf))
        return True

    # ---- 決まり ----
    def rule_rewrite(self):
        for s in self.cols:
            k = numkey(s.get('columnNo'))
            if k.endswith('re'):
                base, amb = self.pick(self.bycol.get(k[:-2], []), s)
                for b in base:
                    self.add(s, b, 'リライトの元のコラム（コラムNo.%s）' % k[:-2], '中' if amb else '高')
        for s in self.mails:
            k = numkey(s.get('mailNo'))
            if k.endswith('re'):
                base = [x for x in self.rows if x is not s and numkey(x.get('mailNo')) == k[:-2] and x.get('cat') in ('メルマガ', None, '')]
                base, amb = self.pick(base, s)
                for b in base:
                    self.add(s, b, 'リライトの元のメルマガ（メルマガNo.%s）' % k[:-2], '中' if amb else '高')

    def rule_mail(self):
        self.mail_main = {}   # id(メルマガ) -> 主題として紹介しているコラム・実績事例・WP
        self.osh_of = collections.defaultdict(list)   # id(コラム・実績事例) -> [お知らせ]
        for s in self.mails:
            k = numkey(s.get('mailNo'))
            txt = nk(s.get('naiyo'))
            hits = []
            seen_paths = {}
            for p, pos in self.plinks.get(k, []):
                if p in self.byurl:
                    seen_paths.setdefault(p, []).append(pos)
            # コラムへのリンクがあるメルマガでは、コラムが主題。事例へのリンクは本文中の関連リンクとして確度を下げる
            has_col = any(x.get('cat') == 'コラム' for p in seen_paths for x in self.byurl[p])
            sub = []
            for p, poss in seen_paths.items():
                tg, amb = self.pick(self.byurl[p], s)
                for t in tg:
                    pos = '・'.join(dict.fromkeys(x for x in poss if x))
                    if has_col and t.get('cat') != 'コラム':
                        if self.add(s, t, '本文中の関連リンク（パラメータ管理表%s）。主題ではない可能性' % ((' ' + pos) if pos else ''), '低'):
                            sub.append(t)
                    elif self.add(s, t, 'メルマガのリンク先（パラメータ管理表%s）' % ((' ' + pos) if pos else ''), '中' if amb else '高'):
                        hits.append(t)
            for m in re.finditer(r'WP\s*(?:No\.?)?\s*(\d+)', txt):
                tg, amb = self.pick(self.bywp.get(m.group(1), []), s)
                for t in tg:
                    if self.add(s, t, '内容欄に「WP%s」' % m.group(1), '中' if amb else '高'):
                        hits.append(t)
            for m in re.finditer(r'コラム\s*No\.?\s*(\d+)\s*(リライト|re)?', txt):
                key = m.group(1) + ('re' if m.group(2) else '')
                tg, amb = self.pick(self.bycol.get(key) or self.bycol.get(m.group(1)) or self.bycol.get(m.group(1) + 're') or [], s)
                for t in tg:
                    if self.add(s, t, '内容欄に「コラムNo.%s」' % m.group(1), '中' if amb else '高'):
                        hits.append(t)
            # 題名の一致・題が近い（コラムにまだつながっていないメルマガだけ）
            if not any(t.get('cat') == 'コラム' for t in hits):
                mt = nrm(title_of(s))
                if len(mt) >= 10:
                    best = None
                    for c in self.cols:
                        ct = nrm(title_of(c))
                        if len(ct) < 10:
                            continue
                        if ct in mt or mt in ct:
                            best = (c, 1.0)
                            break
                        r = difflib.SequenceMatcher(None, mt, ct).ratio()
                        try:
                            near_no = abs(int(str(s['no'])) - int(str(c['no']))) <= 5
                        except ValueError:
                            near_no = False
                        sd, cd = to_date(s.get('startDate')), to_date(c.get('startDate'))
                        near_dt = bool(sd and cd and abs((sd - cd).days) <= 30)
                        if r >= 0.45 and (near_no or near_dt) and (best is None or r > best[1]):
                            best = (c, r)
                    if best:
                        c, r = best
                        if r >= 1.0:
                            ok = self.add(s, c, '題名がコラムと同じ（リンクはなし）', '中')
                        else:
                            ok = self.add(s, c, '題がコラムと近い（%.0f%%）。番号か着手日も近い' % (r * 100), '低')
                        if ok:
                            hits.append(c)
            uniq = []
            for t in hits:
                if all(t is not u for u in uniq):
                    uniq.append(t)
            self.mail_main[id(s)] = uniq

    def rule_oshirase(self):
        for s in self.rows:
            if s.get('cat') != 'お知らせ':
                continue
            txt = nk(s.get('naiyo'))
            n = nrm(txt)
            targets = []
            m = re.search(r'コラム\s*No\.?\s*(\d+)\s*(リライト|re)?', txt)
            if m:
                k = m.group(1)
                cand = (self.bycol.get(k + 're') if (m.group(2) or 'リライト' in txt) else None) or self.bycol.get(k) or self.bycol.get(k + 're') or []
                tg, amb = self.pick(cand, s)
                for t in tg:
                    if self.add(s, t, '内容欄に「コラムNo.%s」' % k, '中' if amb else '高'):
                        targets.append(t)
            if not targets:
                def comp(x):
                    return re.sub(r'株式会社|\(株\)|有限会社|様', '', nrm(x.get('jireiCompany')))
                cand = [x for x in self.cases if len(comp(x)) >= 2 and comp(x) in n]
                if cand:
                    longest = max(len(comp(x)) for x in cand)
                    cand = [x for x in cand if len(comp(x)) == longest]
                    tg, amb = self.pick(cand, s)
                    for t in tg:
                        if self.add(s, t, '内容欄に事例の会社名「%s」' % nk(t.get('jireiCompany')), '中' if amb else '高'):
                            targets.append(t)
            if not targets:
                cand = [x for x in self.cols + self.cases if len(nrm(title_of(x))) >= 12 and nrm(title_of(x)) in n]
                tg, amb = self.pick(cand, s)
                for t in tg:
                    if self.add(s, t, '題名が一致', '中'):
                        targets.append(t)
            for t in targets:
                self.osh_of[id(t)].append(s)

    def rule_mail_after_oshirase(self):
        """並びは コラム・実績事例 → お知らせ → メルマガ。メルマガの前の施策に、紹介先のお知らせも入れる"""
        for s in self.mails:
            for t in self.mail_main.get(id(s), []):
                for o in self.osh_of.get(id(t), []):
                    self.add(s, o, 'No.%s のお知らせ（お知らせ→メルマガの順）' % t['no'], '中' if len(self.osh_of[id(t)]) > 1 else '高')

    def run(self):
        self.rule_rewrite()
        self.rule_mail()
        self.rule_oshirase()
        self.rule_mail_after_oshirase()
        return self

    # ---- 一覧 ----
    def records(self):
        recs, none = [], []
        for s in self.rows:
            cur = self.cur.get(id(s), [])
            prop = self.prop.get(id(s), [])
            manual = v(s.get('seiriAt')) or s.get('tsunagiChk') == '確認済み'
            if not prop:
                is_re = numkey(s.get('columnNo')).endswith('re') or numkey(s.get('mailNo')).endswith('re')
                if s.get('cat') in ('お知らせ', 'メルマガ') or is_re:
                    if not cur:
                        k = numkey(s.get('mailNo'))
                        if s.get('cat') == 'メルマガ':
                            if not k:
                                why = 'メルマガNo.欄が空'
                            elif not self.plinks.get(k):
                                why = 'パラメータ管理表にこのメルマガNo.の登録がない'
                            else:
                                why = 'リンク先がコラム・事例の個別ページではない（一覧・資料・フォームなど）、または URL 未登録の施策'
                        elif s.get('cat') == 'お知らせ':
                            why = 'コラムNo.・事例の会社名・題名のどれとも結びつかない（休業・告知などの可能性）'
                        else:
                            why = 'リライトの元の行が見つからない'
                        none.append((s, why))
                continue
            pnos = [str(p['no']).strip() for p, _, _ in prop]
            newnos = [x for x in pnos if x not in cur]
            if not cur:
                kind = '新しく入れる'
            elif not newnos:
                kind = '入力済みと同じ（変更なし）'
            elif manual:
                kind = '参考：整理済みと違う（変更しない）'
            else:
                kind = '入力済みに足す'
            if kind.startswith('参考'):
                continue   # 決定済みの施策は、違いがあっても一覧に出さない
            confs = [c for p, _, c in prop if str(p['no']).strip() in (newnos or pnos)]
            conf = max(confs, key=lambda z: '高中低'.index(z)) if confs else ''
            recs.append({
                's': s, 'cur': cur, 'prop': prop, 'pnos': pnos, 'newnos': newnos, 'kind': kind, 'conf': conf,
                'shape': self.shape.get(id(s), ''), 'memo': '／'.join(dict.fromkeys(self.memo.get(id(s), []))),
            })
        return recs, none


HEAD = ['事業', '施策No', '施策種類', '公開・配信日', '内容', '今の前の施策', '案：前の施策No', '案：前の施策の内容', '根拠', '確度', '区分', 'リライトか', 'メモ', '採否（Maya 記入）']
WIDTH = [6, 8, 10, 12, 46, 14, 14, 50, 50, 6, 24, 36, 30, 14]
NAVY, TEXT, BG = '1D2088', '344549', 'EEF1F5'
THIN = Side(style='thin', color='C9D1DA')


def write_sheet(ws, head, width, rows):
    ws.append(head)
    for i, w in enumerate(width, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.font = Font(name='Meiryo', bold=True, color='FFFFFF', size=10)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.alignment = Alignment(vertical='center', horizontal='center', wrap_text=True)
        c.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name='Meiryo', color=TEXT, size=10)
            c.alignment = Alignment(vertical='top', wrap_text=True)
            c.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    ws.freeze_panes = 'A2'
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--data', required=True)
    ap.add_argument('--param', required=True)
    ap.add_argument('--out', required=True)
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    d = json.load(open(a.data, encoding='utf-8'))
    plinks = load_param_links(a.param)
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = 'まとめ'
    summ, none_all, stats = [], [], {}
    order = {'新しく入れる': 0, '入力済みに足す': 1, '参考：整理済みと違う（変更しない）': 2, '入力済みと同じ（変更なし）': 3}
    for biz in BIZ:
        b = Biz(biz, d['shisaku'].get(biz, []), plinks.get(biz, {})).run()
        recs, none = b.records()
        recs.sort(key=lambda r: (order[r['kind']], '高中低'.index(r['conf']) if r['conf'] else 9, int(re.sub(r'\D', '', str(r['s']['no'])) or 0)))
        rows = []
        for r in recs:
            s = r['s']
            show = r['prop']
            rows.append([
                biz, str(s['no']), s.get('cat') or '', (to_date(s.get('release')).isoformat() if to_date(s.get('release')) else ''), short(s),
                ','.join(r['cur']), ','.join(r['pnos']),
                '\n'.join('No.%s（%s）%s' % (p['no'], p.get('cat') or '', short(p, 34)) for p, _, _ in show),
                '\n'.join('No.%s：%s' % (p['no'], w) for p, w, _ in show),
                r['conf'], r['kind'] + (('（足す分：%s）' % ','.join(r['newnos'])) if r['kind'] == '入力済みに足す' else ''),
                ('リライト' if (numkey(s.get('columnNo')).endswith('re') or numkey(s.get('mailNo')).endswith('re')) else ('リライトの次' if any(numkey(p.get('columnNo')).endswith('re') for p, _, _ in show) else '')), r['memo'], '',
            ])
        write_sheet(wb.create_sheet(biz), HEAD, WIDTH, rows)
        for s, why in none:
            none_all.append([biz, str(s['no']), s.get('cat') or '', (to_date(s.get('release')).isoformat() if to_date(s.get('release')) else ''), short(s, 70), why])
        k = collections.Counter(r['kind'] for r in recs)
        cf = collections.Counter(r['conf'] for r in recs if r['kind'] in ('新しく入れる', '入力済みに足す'))
        cat = collections.Counter((r['s'].get('cat') or '') for r in recs if r['kind'] in ('新しく入れる', '入力済みに足す'))
        stats[biz] = {'recs': recs, 'none': none, 'obj': b}
        summ.append([biz, len(b.rows), k['新しく入れる'], k['入力済みに足す'], cf['高'], cf['中'], cf['低'],
                     cat['お知らせ'], cat['メルマガ'], cat['コラム'], k['入力済みと同じ（変更なし）'], len(none)])
    tot = ['合計'] + [sum(r[i] for r in summ) for i in range(1, len(summ[0]))]
    write_sheet(ws0, ['事業', '対象の施策', '新しく入れる', '入力済みに足す', '確度 高', '確度 中', '確度 低', 'うち お知らせ', 'うち メルマガ', 'うち コラム（リライト）', '入力済みと同じ', '判定できず'],
                [8, 12, 12, 14, 9, 9, 9, 12, 12, 16, 14, 12], summ + [tot])
    notes = [
        '',
        '見方',
        '・「新しく入れる」「入力済みに足す」が、反映の対象になる案です。確度は、足す分のうち一番低いものを出しています。',
        '・かんたん整理で決定済みの施策は、違いがあっても変更せず、この一覧にも出していません。',
        '・リライトのお知らせ・メルマガは、元のコラムではなく、その時点で一番新しいリライトの行につないでいます。',
        '・確度 高＝番号・会社名・リンク先で一致。中＝同じ番号や URL の行が複数あり日付で選んだ／題名の一致／お知らせが複数ある。低＝題が近いだけ／コラムが主題のメルマガの、本文中の事例リンク。',
        '・並びは コラム・実績事例 → お知らせ → メルマガ で統一しています。メルマガの前の施策には、紹介先の本体と、そのお知らせの両方を入れています。',
        '・「採否」の列に × を入れた行は反映しません。空欄は採用として扱います（反映の前にもう一度確認します）。',
        '・この一覧を作った時点のデータ：' + str(d.get('savedAt')),
    ]
    for t in notes:
        ws0.append([t])
    for row in ws0.iter_rows(min_row=len(summ) + 3):
        for c in row:
            c.font = Font(name='Meiryo', color=TEXT, size=10)
    write_sheet(wb.create_sheet('判定できず'), ['事業', '施策No', '施策種類', '公開・配信日', '内容', '判定できなかった理由'], [6, 8, 10, 12, 70, 60], none_all)
    wb.properties.creator = ''
    wb.properties.lastModifiedBy = ''
    wb.save(a.out)
    print('出力:', a.out)
    for r in summ + [tot]:
        print(r)
    return stats


if __name__ == '__main__':
    main()
