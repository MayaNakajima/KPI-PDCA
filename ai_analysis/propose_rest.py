# -*- coding: utf-8 -*-
"""未決定で残っている施策について、つながりと「単発／続きもの」の案を Excel に出す。データには書き込まない。

決まり（2026-12-28）：
- リスティング：事業ごとに、日付の順につなぐ（連続した施策）。特別な施策に関連した出稿は単発（一覧で × を付けて外す）。
- サイト改善：単発。実績あり＝完了／KPI なし＝検証不要／KPI のみ＝検証待ち。
- テレビ・他媒体掲載のメルマガ：単発・完了。展示会のメルマガは、お知らせや LP とつなぐ（候補を出す）。
- 事例紹介メルマガ：事例の後の施策。事例もコラムもない定期メルマガだけ単発（実績あり＝完了）。
  単発にするのは、リンク先（パラメータ管理表か校了原稿）を確かめられたものだけ。
- お知らせもメルマガもない実績事例・コラム：単発。実績あり＝完了／実績なし＝検証待ち。
- 月次レポートの行：同じ題の行どうしをつなぐ（グルーピングの行 → 月ごとの行 → 次の月の行。移管でクローズした行 → グルーピングの行）。
- 進行中・未公開・未配信は対象にしない。決定済みの施策は変えない。

出力の列「処理」：つなぐ／単発にする／確認が必要（書き込まない）
使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\propose_rest.py --data <kpi_pdca_data.json> --param <パラメータ管理.xlsx> --drafts <校了原稿フォルダ> --out <出力.xlsx>
"""
import sys, os, json, re, argparse, collections, difflib, glob, zipfile, urllib.parse

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import propose_auto_links as P

BIZ = P.BIZ
import datetime
TODAY = datetime.date.today()
DRAFT_DIR = {'UN': '企業ユニフォーム', 'SCH': '学生服', 'MED': 'メディカル', 'IS': 'インサイトセールス'}
v, nk, nrm, numkey, to_date, short, url_path = P.v, P.nk, P.nrm, P.numkey, P.to_date, P.short, P.url_path


def decided(s):
    return s.get('tsunagiChk') == '確認済み' and v(s.get('endKind')) and v(s.get('shisakuType'))


def ksets(s):
    if isinstance(s.get('kpiSets'), list) and s['kpiSets']:
        return [k for k in s['kpiSets'] if k]
    return [{'kpi': s.get('kpi'), 'goal': s.get('goal'), 'actual': s.get('actual')}] if (s.get('kpi') or s.get('goal') or s.get('actual')) else []


def end_single(s):
    """単発のときの終わり方：実績あり＝完了／KPI なし＝検証不要／KPI のみ＝検証待ち"""
    ks = ksets(s)
    if any(k.get('actual') or k.get('actualExtra') for k in ks):
        return '完了'
    if any(k.get('kpi') or k.get('goal') for k in ks):
        return '検証待ち'
    return '検証不要'


def draft_links(folder):
    """校了原稿（docx）のメルマガNo → リンク先のパスの集合"""
    out = {}
    for f in glob.glob(os.path.join(folder, 'メルマガ', '*.docx')):
        m = re.search(r'メルマガ[｜|_\s]*0*(\d+)\s*(re|リライト)?', nk(os.path.basename(f)))
        if not m:
            continue
        key = m.group(1) + ('re' if m.group(2) or 'リライト' in nk(os.path.basename(f)) else '')
        links = set()
        try:
            z = zipfile.ZipFile(f)
            for n in z.namelist():
                if n.startswith('word/') and n.endswith('.rels'):
                    for u in re.findall(r'Target="(https?://[^"]+)"', z.read(n).decode('utf-8', 'ignore')):
                        links.add(url_path(u.replace('&amp;', '&')))
            body = z.read('word/document.xml').decode('utf-8', 'ignore')
            for u in re.findall(r'https?://[A-Za-z0-9_\-./%]+', re.sub(r'<[^>]+>', '', body)):
                links.add(url_path(u))
        except Exception:
            continue
        out.setdefault(key, set()).update(links)
    return out


def bracket(s):
    """月次レポートの行の【題】"""
    t = nk(s.get('naiyo'))
    m = re.search(r'【([^】]{6,})】', t)
    if m and '月次レポート施策のグルーピング施策' not in m.group(1):
        return m.group(1)
    m = re.search(r'施策内容[:：]\s*([^\n]{6,})', t)
    if m:
        return m.group(1)
    lines = [x.strip() for x in t.split('\n') if x.strip() and not x.strip().startswith('➡') and '月次レポート' not in x]
    return lines[0] if lines else ''


def month_of(s):
    m = re.search(r'(20\d\d)[./年](\d{1,2})', nk(s.get('naiyo')))
    return (int(m.group(1)), int(m.group(2))) if m else (9999, 99)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--data', required=True)
    ap.add_argument('--param', required=True)
    ap.add_argument('--drafts', required=True)
    ap.add_argument('--out', required=True)
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    d = json.load(open(a.data, encoding='utf-8'))
    plinks = P.load_param_links(a.param)
    sheets = collections.OrderedDict((k, []) for k in ['リスティング', 'サイト改善', 'メルマガ', '実績事例・コラム', '月次レポート'])
    cnt = collections.Counter()

    def row(sheet, biz, s, act, par, typ, end, why, memo=''):
        cnt[(sheet, act)] += 1
        dt = to_date(s.get('release'))
        sheets[sheet].append([biz, str(s['no']), s.get('cat') or '', s.get('status') or '', dt.isoformat() if dt else '', short(s, 70),
                              s.get('kanren') or s.get('parentNo') or '', act, par, typ, end, why, memo, ''])

    for biz in BIZ:
        b = P.Biz(biz, d['shisaku'].get(biz, []), plinks.get(biz, {}))
        rows = b.rows
        kids = collections.defaultdict(list)
        for s in rows:
            for n in b.cur[id(s)]:
                kids[n].append(s)

        def linked(s):
            return bool(b.cur[id(s)]) or bool(kids.get(str(s['no']).strip()))

        def is_monthly(s):
            return '月次レポート' in nk(s.get('naiyo'))[:14]

        def done_status(s):
            return '完了' in str(s.get('status') or '')

        # ---- リスティング：日付の順につなぐ ----
        ls = [s for s in rows if s.get('cat') == 'リスティング' and not is_monthly(s) and done_status(s) and b.date(s)]
        ls.sort(key=lambda s: (b.date(s), int(re.sub(r'\D', '', str(s['no'])) or 0)))
        prev = None
        for s in ls:
            special = re.search(r'展示会|DM|テレビ|TV|周年|セミナー|キャンペーンLP|専用LP', nk(s.get('naiyo')))
            if decided(s):
                prev = s
                continue
            memo = '特別な施策に関連する出稿の可能性（単発なら × を）' if special else ''
            if prev is None:
                row('リスティング', biz, s, 'つなぐ', '（起点：前の施策なし）', '続きもの', '', 'この事業でいちばん古いリスティング', memo)
            elif str(prev['no']).strip() in b.cur[id(s)]:
                row('リスティング', biz, s, 'つなぐ', '（入力済み）', '続きもの', '', '日付の順でひとつ前：No.%s（%s）' % (prev['no'], b.date(prev)), memo)
            else:
                row('リスティング', biz, s, 'つなぐ', str(prev['no']).strip(), '続きもの', '', '日付の順でひとつ前：No.%s（%s）%s' % (prev['no'], b.date(prev), short(prev, 24)), memo)
            prev = s
        for s in rows:
            if s.get('cat') == 'リスティング' and not is_monthly(s) and not decided(s) and s not in ls:
                row('リスティング', biz, s, '確認が必要', '', '', '', '公開日が空、または完了ではない（%s）' % (s.get('status') or ''), '')

        # ---- サイト改善：単発 ----
        for s in rows:
            if s.get('cat') != 'サイト改善' or decided(s) or is_monthly(s):
                continue
            if linked(s):
                row('サイト改善', biz, s, '確認が必要', '', '', '', '前後のつながりが入っている', '')
            elif done_status(s) or '中止' in str(s.get('status')):
                row('サイト改善', biz, s, '単発にする', '', '単発', end_single(s), '決まり：サイト改善は単発', '')
            else:
                row('サイト改善', biz, s, '確認が必要', '', '', '', '進行中（残す）', '')

        # ---- メルマガ ----
        dl = draft_links(os.path.join(a.drafts, DRAFT_DIR[biz]))
        cases = b.cases
        ex_rows = [s for s in rows if s.get('cat') in ('LP', 'お知らせ') and re.search(r'展示', nk(s.get('naiyo')))]
        for s in rows:
            if s.get('cat') != 'メルマガ' or decided(s) or is_monthly(s) or linked(s):
                continue
            t = nk(s.get('naiyo'))
            if not done_status(s) or not b.date(s) or b.date(s) > TODAY:
                row('メルマガ', biz, s, '確認が必要', '', '', '', '未配信・進行中・配信日なし（残す）', '')
                continue
            if re.search(r'展示', t):
                yr = b.date(s).year
                c = [x for x in ex_rows if b.date(x) and b.date(x).year == yr and b.date(x) <= b.date(s)]
                c.sort(key=lambda x: (0 if x.get('cat') == 'LP' else 1, b.date(x)))
                if c:
                    row('メルマガ', biz, s, 'つなぐ', ','.join(dict.fromkeys(str(x['no']).strip() for x in c)), '続きもの', '', '同じ年の展示会の LP・お知らせ', '展示会')
                else:
                    row('メルマガ', biz, s, '確認が必要', '', '', '', '展示会のメルマガ。同じ年の LP・お知らせの行が見つからない', '展示会')
                continue
            if re.search(r'テレビ|TV|放映|放送|カンブリア|取材|新聞|掲載|雑誌|メディア', t):
                row('メルマガ', biz, s, '単発にする', '', '単発', '完了', '決まり：テレビ・他媒体掲載のメルマガは単発・完了', '')
                continue
            # 事例紹介：会社名で事例を探す
            def comp(x):
                return re.sub(r'株式会社|\(株\)|有限会社|様|医療法人|社会医療法人|学校法人', '', nrm(x.get('jireiCompany')))
            hit = [x for x in cases if len(comp(x)) >= 3 and comp(x) in nrm(t)]
            k = numkey(s.get('mailNo')) or (re.search(r'メルマガ\s*No\.?\s*(\d+)', t).group(1) if re.search(r'メルマガ\s*No\.?\s*(\d+)', t) else '')
            links = set(p for p, _ in b.plinks.get(k, [])) | dl.get(k, set()) if k else set()
            src = []
            if k and b.plinks.get(k):
                src.append('パラメータ管理表')
            if k and k in dl:
                src.append('校了原稿')
            for p in links:
                for x in b.byurl.get(p, []):
                    if x not in hit and b.date(x) and b.date(x) <= b.date(s):
                        hit.append(x)
            if hit:
                hit = [x for x in hit if '中止' not in str(x.get('status'))] or hit
                row('メルマガ', biz, s, 'つなぐ', ','.join(dict.fromkeys(str(x['no']).strip() for x in hit)), '続きもの', '',
                    '紹介している実績事例・コラム（会社名／リンク先）：' + '、'.join('No.%s %s' % (x['no'], nk(x.get('jireiCompany') or short(x, 16))) for x in hit[:6]), '')
            elif src:
                row('メルマガ', biz, s, '単発にする', '', '単発', end_single(s), '%s のリンク先に、コラム・実績事例の個別ページがない' % '・'.join(src), 'メルマガNo.%s' % k)
            else:
                row('メルマガ', biz, s, '確認が必要', '', '', '', 'リンク先を確かめる資料がない（パラメータ管理表にも校了原稿にもない）', ('メルマガNo.%s' % k) if k else 'メルマガNo. なし')

        # ---- お知らせもメルマガもない実績事例・コラム：単発 ----
        for s in rows:
            if s.get('cat') not in ('実績事例', 'コラム') or decided(s) or is_monthly(s) or linked(s):
                continue
            nm = re.sub(r'株式会社|\(株\)|有限会社|様|医療法人|社会医療法人|学校法人', '', nrm(s.get('jireiCompany'))) if s.get('cat') == '実績事例' else ''
            oth = [x for x in rows if x.get('cat') in ('お知らせ', 'メルマガ') and len(nm) >= 3 and nm in nrm(x.get('naiyo'))]
            if oth:
                row('実績事例・コラム', biz, s, '確認が必要', '', '', '', 'この事例の会社名が出てくるお知らせ・メルマガがある（つながりは未入力）：No.' + ','.join(str(x['no']) for x in oth[:6]), '')
            elif done_status(s) and b.date(s) and b.date(s) <= TODAY:
                e = '完了' if end_single(s) == '完了' else '検証待ち'
                row('実績事例・コラム', biz, s, '単発にする', '', '単発', e, '決まり：お知らせもメルマガもない%sは単発' % s.get('cat'), '')
            else:
                row('実績事例・コラム', biz, s, '確認が必要', '', '', '', '進行中・未公開・中止・公開日なし（残す）：%s' % (s.get('status') or ''), '')

        # ---- 月次レポートの行 ----
        ms = [s for s in rows if is_monthly(s)]
        grp = [s for s in ms if nk(s.get('naiyo')).strip().startswith('月次レポート施策のグルーピング') and '移管したためクローズ' not in nk(s.get('naiyo'))]
        closed = [s for s in ms if '移管したためクローズ' in nk(s.get('naiyo'))]
        detail = [s for s in ms if s not in grp and s not in closed]

        def sim(x, y):
            x, y = nrm(x), nrm(y)
            if not x or not y:
                return 0
            if x in y or y in x:
                return 1.0
            return difflib.SequenceMatcher(None, x, y).ratio()

        fam = collections.defaultdict(list)   # グルーピングの行 → 月ごとの行
        for s in detail:
            best = max(grp, key=lambda g: sim(bracket(g), bracket(s)), default=None)
            sc = sim(bracket(best), bracket(s)) if best else 0
            if best and sc >= 0.6:
                fam[id(best)].append((s, sc))
            elif not decided(s) and not linked(s):
                row('月次レポート', biz, s, '確認が必要', '', '', '', '同じ題のグルーピングの行が見つからない', bracket(s)[:40])
        for g in grp:
            mem = sorted(fam.get(id(g), []), key=lambda x: (month_of(x[0]), int(re.sub(r'\D', '', str(x[0]['no'])) or 0)))
            prev = g
            for s, sc in mem:
                if not decided(s):
                    want = [str(g['no']).strip()] + ([str(prev['no']).strip()] if prev is not g else [])
                    add = [n for n in want if n not in b.cur[id(s)]]
                    if add:
                        row('月次レポート', biz, s, 'つなぐ', ','.join(add), '続きもの', '', 'グルーピングの行 No.%s と同じ題（一致 %.0f%%）%s' % (g['no'], sc * 100, '。前の月の行 No.%s' % prev['no'] if prev is not g else ''), bracket(s)[:40])
                    else:
                        row('月次レポート', biz, s, 'つなぐ', '（入力済み）', '続きもの', '', 'グルーピングの行 No.%s と同じ題' % g['no'], bracket(s)[:40])
                prev = s
            # クローズした行 → グルーピングの行
            best = max(closed, key=lambda c: sim(bracket(c), bracket(g)), default=None)
            sc = sim(bracket(best), bracket(g)) if best else 0
            if not decided(g):
                if best and sc >= 0.45 and str(best['no']).strip() not in b.cur[id(g)]:
                    row('月次レポート', biz, g, 'つなぐ', str(best['no']).strip(), '続きもの', '', '移管でクローズした行 No.%s と題が近い（%.0f%%）：%s' % (best['no'], sc * 100, bracket(best)[:30]), bracket(g)[:40])
                elif mem or linked(g):
                    row('月次レポート', biz, g, 'つなぐ', '（起点：前の施策なし）', '続きもの', '', '月ごとの行 %d 件の元になる行' % len(mem), bracket(g)[:40])
                else:
                    row('月次レポート', biz, g, '確認が必要', '', '', '', '同じ題の月ごとの行も、移管元の行も見つからない', bracket(g)[:40])
        for c in closed:
            if decided(c):
                continue
            cand = sorted(((sim(bracket(c), bracket(g)), g) for g in grp + detail), key=lambda x: -x[0])[:2]
            if cand and cand[0][0] >= 0.45:
                row('月次レポート', biz, c, 'つなぐ', '（次の施策：No.%s）' % cand[0][1]['no'], '続きもの', '', '移管先の候補 No.%s（題の一致 %.0f%%）：%s' % (cand[0][1]['no'], cand[0][0] * 100, bracket(cand[0][1])[:30]), bracket(c)[:40])
            else:
                row('月次レポート', biz, c, '確認が必要', '', '', '', '移管先が見つからない。近い行：' + '／'.join('No.%s（%.0f%%）%s' % (g['no'], sc * 100, bracket(g)[:18]) for sc, g in cand), bracket(c)[:40])

    head = ['事業', '施策No', '施策種類', '状態', '公開・配信日', '内容', '今の前の施策', '処理', '案：足す前の施策', '案：単発か続きものか', '案：終わり方', '根拠', 'メモ', '採否（Maya 記入）']
    width = [6, 8, 10, 8, 12, 52, 14, 14, 20, 12, 10, 56, 30, 12]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rs in sheets.items():
        ws = wb.create_sheet(name)
        P.write_sheet(ws, head, width, rs)
    wb.properties.creator = ''
    wb.properties.lastModifiedBy = ''
    wb.save(a.out)
    print('出力:', a.out)
    for name in sheets:
        print(name, {k[1]: n for k, n in cnt.items() if k[0] == name}, '計', len(sheets[name]))


if __name__ == '__main__':
    main()
