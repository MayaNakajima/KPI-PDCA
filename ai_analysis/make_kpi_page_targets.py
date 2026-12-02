# -*- coding: utf-8 -*-
"""
コラム・実績事例の「ページ別の実績」を取る Apps Script（apps_script/dsp_dashboard_auto.gs の run_kpiPage_*）の対象を作る。

  対象：削除していない施策のうち、種類がコラム／実績事例で、「対象URL」と「公開日」があるもの
  期間：検証期間【1】＝公開日+1か月の月初〜月末（コラム・実績事例）／【2】＝公開日+3か月の月初〜月末（コラムだけ）
        （2026-11-30 に中島さんが共有したKPI設定ルール。past-shisaku-kpi-rule）
  使い方：
    python -I make_kpi_page_targets.py             … 案だけ（件数・書き出す内容の要約。.gs は書き換えない）
    python -I make_kpi_page_targets.py --apply     … 控えを backup/ に取って、.gs の「▼ KPIPAGE_TARGETS ▼」の間を書き換える
  対象URLや公開日が増えたら、もう一度これを実行して、.gs を貼り替える。
"""
import argparse, calendar, datetime, json, os, re, shutil, sys, time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
GS = os.path.join(ROOT, 'apps_script', 'dsp_dashboard_auto.gs')
BEGIN = '// ▼ KPIPAGE_TARGETS ▼'
END = '// ▲ KPIPAGE_TARGETS ▲'


def parse_date(s):
    if not s:
        return None
    s = str(s).strip()
    m = re.match(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})', s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = re.fullmatch(r'(\d{1,2})/(\d{1,2})/(\d{2})', s)  # 月/日/年（2桁）
        if not m:
            return None
        mo, d, y = int(m.group(1)), int(m.group(2)), 2000 + int(m.group(3))
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None


def month_window(d, plus):
    y, m = d.year, d.month + plus
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    last = calendar.monthrange(y, m)[1]
    return ['%04d-%02d-01' % (y, m), '%04d-%02d-%02d' % (y, m, last)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    a = ap.parse_args()
    d = json.load(open(DATA, encoding='utf-8'))
    targets = {}
    skip = {}
    for b in ['UN', 'SCH', 'MED', 'IS']:
        targets[b] = []
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag'):
                continue
            cat = s.get('cat')
            if cat not in ('コラム', '実績事例'):
                continue
            url = (s.get('targetUrl') or '').strip()
            rel = parse_date(s.get('release'))
            if not url or not rel:
                k = '%s %s：%s' % (b, cat, 'URLなし' if not url else '公開日なし')
                skip[k] = skip.get(k, 0) + 1
                continue
            w = [month_window(rel, 1)]
            if cat == 'コラム':
                w.append(month_window(rel, 3))
            targets[b].append({'no': str(s['no']), 'cat': cat, 'url': url, 'w': w})
    rep = []
    for b, lst in targets.items():
        months = sorted({x[0][:7] for t in lst for x in t['w']})
        rep.append('%s：対象 %d 施策／集計する月 %d か月（%s〜%s）' % (b, len(lst), len(months), months[0] if months else '-', months[-1] if months else '-'))
    for k, v in sorted(skip.items()):
        rep.append('  除外 %s %d件' % (k, v))
    if a.apply:
        txt = open(GS, 'rb').read().decode('utf-8')
        i, j = txt.find(BEGIN), txt.find(END)
        if i < 0 or j < 0:
            sys.exit('.gs に %s が見つかりません' % BEGIN)
        bk = os.path.join(ROOT, 'backup', 'dsp_dashboard_auto.before_kpipage_%s.gs' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(GS, bk)
        body = 'var KPIPAGE_TARGETS = ' + json.dumps(targets, ensure_ascii=False, separators=(',', ':')) + ';'
        new = txt[:i + len(BEGIN)] + '（ここは自動で書き換わる。手で直さない：python ai_analysis/make_kpi_page_targets.py --apply）\r\n' + body.replace('\n', '\r\n') + '\r\n' + txt[j:]
        open(GS, 'wb').write(new.encode('utf-8'))
        rep.append('書き込みました。控え：' + bk)
    else:
        rep.append('（案だけ。.gs は書き換えていません）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
