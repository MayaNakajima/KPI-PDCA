# -*- coding: utf-8 -*-
"""コラム・実績事例の KPI欄の「実績」を、GA4・Search Console のページ別データから入れる（2026-12-01 中島さん決定）。

入力：00_data の kpi_page_<事業>.json（Apps Script run_kpiPage_*）／アプリのデータ data/kpi_pdca_data.json／対応表Excel（設計KW。読むだけ）
決まり（部内のKPI設定ルール＋中島さん承認）：
  コラム    【1】公開日+1か月の月初〜月末：①セッション数 ②90％読了率 ③CTAクリック率
            【2】公開日+3か月の月初〜月末：④オーガニックセッション数 ⑤セッション数 ⑥メインKWクリック数 ⑦メインKW表示順位 ⑧メインKW表示回数
  実績事例  【1】公開日+1か月の月初〜月末：①CTAクリック率 ②セッション数 ③90％読了率
            【2】公開日+3か月の月初〜月末：④CTAクリック率 ⑤オーガニックセッション数 ⑥セッション数（2026-12-25 追加：要件管理表の新フォーマット）
  90％読了率   ＝ 90％スクロール（scroll）したユーザー数 ÷ そのページのユーザー数
  CTAクリック率 ＝ cta_click の回数 ÷ そのページのセッション数
  メインKW     ＝ 設計KWがあれば設計KW、なければ検索語の上位1位（クリック数が最大の語）。上位10語に設計KWが無いときは入れない（CSVに残す）
入れ方：
  ・入れるのは、その位置の「指標名が決まりの名前」で「実績が空」の組だけ。すでに実績がある組は変えない。目標は触らない
  ・まだ終わっていない月（月末が3日以内）・GA4が無い月（2024-09以前）・Search Consoleが残していない月は、空のまま（CSVに理由を残す）
  ・値の表記：率は「12.34%」、数は整数、順位は小数1桁
使い方：
  python -I fill_kpi_actuals.py            … 入力案を作るだけ（既定）。data/kpi_review/KPI実績_入力案.csv
  python -I fill_kpi_actuals.py --apply    … 控えを backup/ に取ってから、データに書き込む
"""
import argparse, csv, json, os, re, shutil, sys, tempfile, time, datetime, unicodedata
from urllib.parse import urlparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import check_design_kw_match as dk          # 設計KWの照合（表記ゆれの吸収）を再利用
from make_kpi_page_targets import parse_date, month_window
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'KPI実績_入力案.csv')
PAGE_DIR = dk.DATA_DIR
# cta_click の記録は 2026-05 から（CTA class の付与が2026-05。4事業とも 2026-04 までは0件＝未計測）。それ以前の月の CTAクリック率は「0%」ではなく空にする
CTA_START = '2026-05-01'
KW_NAMES = ('メインKWクリック数', 'メインKW表示順位', 'メインKW表示回数')

TEMPLATE = {
    'コラム': [(0, 0, 'セッション数'), (0, 1, '90％読了率'), (0, 2, 'CTAクリック率'),
              (1, 3, 'オーガニックセッション数'), (1, 4, 'セッション数'), (1, 5, 'メインKWクリック数'), (1, 6, 'メインKW表示順位'), (1, 7, 'メインKW表示回数')],
    '実績事例': [(0, 0, 'CTAクリック率'), (0, 1, 'セッション数'), (0, 2, '90％読了率'),
                (1, 3, 'CTAクリック率'), (1, 4, 'オーガニックセッション数'), (1, 5, 'セッション数')],
}


def npath(u):
    p = urlparse(u).path if '://' in u else u.split('?')[0]
    p = p.split('?')[0].split('#')[0]
    return p.rstrip('/') or '/'


def pct(v):
    return '%.2f%%' % (v * 100)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    today = datetime.date.today()
    last_ok = (today - datetime.timedelta(days=3)).isoformat()
    gsc_min = (today - datetime.timedelta(days=480)).isoformat()

    d = json.load(open(DATA, encoding='utf-8'))
    # ページ別データ
    pages = {}
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        f = os.path.join(PAGE_DIR, 'kpi_page_%s.json' % biz)
        if not os.path.exists(f):
            continue
        j = json.load(open(f, encoding='utf-8'))
        for site in j['sites'].values():
            ga = {}
            for ym, rows in site['ga4'].items():
                if isinstance(rows, dict) and 'error' in rows and len(rows) == 1:
                    continue
                m = {}
                for p, v in rows.items():
                    q = m.setdefault(npath(p), [0, 0, 0, 0, 0, 0, 0])
                    for i in range(7):
                        q[i] += v[i]
                ga[ym] = m
            pages[biz] = {'ga4': ga, 'gsc': site['gsc']}
    # 設計KW（対応表Excel。Box上が正。読むだけ）
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(dk.XLSX, tmp)
    ws = openpyxl.load_workbook(tmp, data_only=True, read_only=True)['URL・KW対応表']
    rows_x = list(ws.iter_rows(values_only=True))
    hdr = rows_x[0]
    ix = {h: i for i, h in enumerate(hdr) if h}
    design = {}
    for r in rows_x[1:]:
        kw = str(r[ix['メインKW']] or '').strip()
        if kw and r[ix['施策No']] is not None:
            design[(str(r[ix['事業']]), str(r[ix['施策No']]).strip())] = kw

    out = [['事業', '施策No', '種類', 'URL', '位置', '指標名', '期間', '入れる値', '内訳（元の数）', '状態']]
    stats = {}
    writes = []   # (施策, 位置, 値)

    def note(b, cat, slot, status):
        stats[(cat, slot, status)] = stats.get((cat, slot, status), 0) + 1

    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag') or s.get('cat') not in TEMPLATE:
                continue
            cat = s['cat']
            url = (s.get('targetUrl') or '').strip()
            rel = parse_date(s.get('release'))
            if not url or not rel:
                continue
            wins = [month_window(rel, 1), month_window(rel, 3)]
            ks = s.get('kpiSets') or []
            pg = pages.get(b)
            for wi, slot, name in TEMPLATE[cat]:
                w = wins[wi]
                base = [b, s['no'], cat, url, slot + 1, name, w[0][:7]]
                k = ks[slot] if slot < len(ks) else None
                if not k or (k.get('kpi') or '') != name:
                    out.append(base + ['', '', '指標名が決まりの名前ではない／組が無い（入れない）']); note(b, cat, slot, '指標名が違う'); continue
                # メインKWの3つは、機械が入れた値（数字だけ／KW名つき）は、取得し直したデータで入れ直す。人が書いた文章は変えない
                redo = name in KW_NAMES and (re.fullmatch(r'-?[\d.]+', str(k.get('actual') or '').strip() or 'x') is not None or '設計KW：' in str(k.get('actual') or '') or '検索上位KW：' in str(k.get('actual') or ''))
                if k.get('actual') and not redo:
                    out.append(base + ['', '', 'すでに実績あり（変えない）']); note(b, cat, slot, 'すでに入力あり'); continue
                if not pg:
                    out.append(base + ['', '', 'kpi_page の JSON が無い']); note(b, cat, slot, 'JSONなし'); continue
                if w[1] > last_ok:
                    out.append(base + ['', '', 'まだ終わっていない月']); note(b, cat, slot, '月が未完了'); continue
                if w[0] < '2024-10-01' and name not in ('メインKWクリック数', 'メインKW表示順位', 'メインKW表示回数'):
                    out.append(base + ['', '', 'GA4のデータが無い月（2024-09以前）']); note(b, cat, slot, 'GA4なし（古い）'); continue
                val, detail, status = None, '', ''
                if name in ('メインKWクリック数', 'メインKW表示順位', 'メインKW表示回数'):
                    key = '%s|%s|%s' % (url, w[0], w[1])
                    g = pg['gsc'].get(key)
                    if w[0] < gsc_min:
                        status = 'Search Consoleが残していない古い月'
                    elif not g or 'error' in g:
                        status = 'Search Consoleのデータ無し／取得失敗'
                    else:
                        top = [(r[0], r[1], r[2], r[3]) for r in g['top']]
                        kwd = design.get((b, str(s['no'])))
                        use, src, tag = None, '', ''
                        all_saved = len(top) >= g.get('n', 0)    # その月の検索語を全部保存できているか（300語まで）
                        if kwd:
                            # 設計KWあり：設計KWの数値（設計KWが検索語に無ければ、表示0・クリック0）
                            kws = dk.split_kws(kwd) or [kwd]
                            best = None
                            for kw in kws:
                                nk = dk.norm(kw)
                                hit = [r for r in top if dk.norm(r[0]) == nk]
                                if not hit:
                                    toks = dk.tokens(kw)
                                    hit = [r for r in top if toks and all(t.replace(' ', '') in dk.norm(r[0]) for t in toks)]
                                if hit:
                                    c, i, p = dk.agg(hit)
                                    if best is None or i > best[1]:
                                        best = (kw, i, c, p)
                            if best:
                                use, src, tag = best, '設計KW「%s」' % best[0], '設計KW：%s' % best[0]
                            elif all_saved:
                                k0 = (dk.split_kws(kwd) or [kwd])[0]
                                use, src, tag = (k0, 0, 0, None), '設計KW「%s」は検索語に無い（表示0）' % k0, '設計KW：%s' % k0
                            else:
                                status = '設計KW「%s」が保存した検索語（上位300語）に無く、全部は保存できていない（入れない）' % kwd
                        else:
                            # 設計KWなし：その月、そのページでクリックが最も多かった検索語の数値（ページ単体の分析用。設計KWとの比較はできない）
                            if top:
                                r = top[0]
                                use, src, tag = (r[0], r[2], r[1], r[3]), '検索上位1位「%s」' % r[0], '検索上位KW：%s' % r[0]
                            else:
                                use, src = (None, 0, 0, None), '検索語なし'
                        if use is not None:
                            kw, i, c, p = use
                            sfx = '（%s）' % tag if tag else ''
                            if name == 'メインKWクリック数':
                                val = str(int(c)) + sfx
                            elif name == 'メインKW表示回数':
                                val = str(int(i)) + sfx
                            else:
                                val = ('%.1f' % p + sfx) if p is not None and i > 0 else None
                                if val is None:
                                    status = 'このページ・月は検索に表示なし（順位は入れない）'
                            detail = '%s：クリック%d 表示%d 順位%s' % (src, c, i, '-' if p is None else round(p, 1))
                else:
                    m = pg['ga4'].get(w[0][:7])
                    r = m.get(npath(url)) if m is not None else None
                    if m is None:
                        status = 'GA4のこの月が未取得'
                    elif r is None:
                        status = 'GA4にこのページが無い（URLの違いか、閲覧なし。入れない）'
                    else:
                        sess, usr, org, scu, sce, cta, ctau = r
                        if name == 'セッション数':
                            val, detail = str(int(sess)), 'セッション%d' % sess
                        elif name == 'オーガニックセッション数':
                            val, detail = str(int(org)), 'オーガニックのセッション%d' % org
                        elif name == '90％読了率':
                            if usr:
                                val, detail = pct(scu / usr), '90％スクロールのユーザー%d ÷ ユーザー%d' % (scu, usr)
                            else:
                                status = 'ユーザー0のため率を出せない'
                        elif name == 'CTAクリック率':
                            if w[0] < CTA_START:
                                status = 'CTAクリックの計測が始まる前の月（%s以前は未計測。0%%にはしない）' % CTA_START[:7]
                            elif sess:
                                val, detail = pct(cta / sess), 'cta_click %d回 ÷ セッション%d' % (cta, sess)
                            else:
                                status = 'セッション0のため率を出せない'
                if val is None:
                    out.append(base + ['', detail, status or '値なし']); note(b, cat, slot, '入れない') if not status else note(b, cat, slot, status.split('（')[0]); continue
                out.append(base + [val, detail, '入力案'])
                note(b, cat, slot, '入力する')
                writes.append((s, slot, val))

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(out)
    rep = ['入力案：' + OUT, '入れる実績：%d 個（%d 施策）' % (len(writes), len({id(x[0]) for x in writes}))]
    tot = {}
    for (cat, slot, st), n in stats.items():
        tot[(cat, st)] = tot.get((cat, st), 0) + n
    for (cat, st), n in sorted(tot.items()):
        rep.append('  %s｜%s｜%d' % (cat, st, n))
    if a.apply:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_kpi_actuals_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        now = datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')
        for s, slot, val in writes:
            s['kpiSets'][slot]['actual'] = val
            s['updatedAt'] = now
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep.append('書き込みました：' + DATA)
        rep.append('控え：' + bk)
    else:
        rep.append('（書き込みなし。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
