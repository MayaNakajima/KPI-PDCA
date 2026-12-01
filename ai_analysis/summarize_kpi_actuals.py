# -*- coding: utf-8 -*-
"""施策管理表のKPI欄（取り込み済みデータ）から、種類×指標×事業ごとの「実績の平均」をまとめる（読むだけ。データは書き換えない）。

目的：目標数値を一括ルールで設定するための材料（2026-12-01 部内の依頼）。
  ・指標名は、部内で決めた表記（KPI_NAME_MAP と同じ）にそろえて数える
  ・「実績」欄が数字だけのもの（例 17.21%・16.38）を平均に使う。文章が入っているものは件数だけ数えて平均に入れない
  ・目標欄の数字も同じ形でまとめる（いま入っている目標の目安）
出力：data/kpi_review/KPI実績の平均_事業別.csv（git管理外）と、標準出力の要約
使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\summarize_kpi_actuals.py
"""
import csv, json, os, re, statistics, sys, unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'KPI実績の平均_事業別.csv')

# 部内で決めた表記（アプリの KPI_NAME_MAP と同じ。空白・全角半角カッコは無視して照合）
NAME_MAP = {
    'CVR': 'コンバージョン率 (CVR)', 'コンバージョン率(CVR)': 'コンバージョン率 (CVR)',
    'CV数': 'コンバージョン数 (CV)', 'コンバージョン数(CV)': 'コンバージョン数 (CV)',
    'CTR': 'クリック率 (CTR)', 'クリック率(CTR)': 'クリック率 (CTR)',
    '90%読了率': '90％読了率',
    '開封率': 'メール開封率', 'メール開封率(OpenRate)': 'メール開封率',
    'SQL数(SalesQualifiedLeads)': 'SQL数', 'MQL数(MarketingQualifiedLeads)': 'MQL数', 'CPC(CostperClick)': 'CPC',
}

# 依頼の一覧：(種類, 依頼書の指標名, [いまのKPI欄の名前…])
WANTED = [
    ('メルマガ', 'メール開封率', ['メール開封率']),
    ('メルマガ', 'クリックスルー率', ['クリックスルー率']),
    ('メルマガ', 'クリック率', ['クリック率 (CTR)', 'メールクリック率 (Email CTR)']),
    ('コラム', '【1】セッション数', ['セッション数']),
    ('コラム', '【1】90％読了率', ['90％読了率']),
    ('コラム', '【1】ページ内CTAクリック率', ['CTAクリック率']),
    ('コラム', '【2】オーガニック流入セッション数', ['オーガニックセッション数']),
    ('コラム', '【2】セッション数', ['セッション数']),
    ('コラム', '【2】メインKWクリック数', ['メインKWクリック数']),
    ('コラム', '【2】表示順位', ['メインKW表示順位', '検索順位 (Keyword Ranking)']),
    ('コラム', '【2】表示回数', ['メインKW表示回数']),
    ('実績事例', '【1】ページ内CTAクリック率', ['CTAクリック率']),
    ('実績事例', '【1】セッション数', ['セッション数']),
    ('実績事例', '【1】90％読了率', ['90％読了率']),
    ('WP', '【1】DL数', ['ホワイトペーパーDL数']),
    ('WP', '【1】WP内のCTAクリック数', ['CTAクリック数']),
]


def canon(v):
    k = re.sub(r'\s+', '', str(v)).replace('（', '(').replace('）', ')')
    return NAME_MAP.get(k, str(v))


NUM = re.compile(r'^\s*([0-9]+(?:\.[0-9]+)?)\s*[%％]?\s*$')


def parse_num(v):
    """数字だけの値を返す（%は外す）。文章・空欄・「-」は None"""
    if v is None:
        return None
    s = unicodedata.normalize('NFKC', str(v)).replace(',', '')
    m = NUM.match(s)
    return float(m.group(1)) if m else None


def stats(vals):
    if not vals:
        return ('', '', '', '')
    return (round(sum(vals) / len(vals), 2), round(statistics.median(vals), 2), min(vals), max(vals))


def main():
    d = json.load(open(DATA, encoding='utf-8'))
    # (種類, 名前) → 事業 → {'n':指標あり, 'act':[数字の実績], 'goal':[数字の目標], 'text':文章の実績の件数}
    cells = {}
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'].get(biz, []):
            if s.get('deleteFlag') or s.get('status') == '候補':
                continue
            for k in (s.get('kpiSets') or []):
                if not (k and k.get('kpi')):
                    continue
                c = cells.setdefault((s.get('cat'), canon(k['kpi'])), {}).setdefault(biz, {'n': 0, 'act': [], 'goal': [], 'text': 0})
                c['n'] += 1
                a = parse_num(k.get('actual'))
                if a is not None:
                    c['act'].append(a)
                elif k.get('actual') not in (None, '', '-'):
                    c['text'] += 1
                g = parse_num(k.get('goal'))
                if g is not None:
                    c['goal'].append(g)

    rows = [['種類', '依頼書の指標名', 'いまのKPI欄の名前', '事業', '指標が入っている施策数', '数字の実績の件数', '実績の平均', '実績の中央値', '実績の最小', '実績の最大', '文章の実績（平均に入れず）', '数字の目標の件数', '目標の平均']]
    for cat, label, names in WANTED:
        for biz in ('UN', 'SCH', 'MED', 'IS'):
            n = text = 0
            act, goal = [], []
            for nm in names:
                c = cells.get((cat, nm), {}).get(biz)
                if c:
                    n += c['n']; text += c['text']; act += c['act']; goal += c['goal']
            mean, med, mn, mx = stats(act)
            rows.append([cat, label, ' / '.join(names), biz, n, len(act), mean, med, mn, mx, text, len(goal), stats(goal)[0]])
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows)

    lines = ['出力：' + OUT, '']
    for r in rows[1:]:
        lines.append('%s｜%s｜%s｜指標あり%s 数字の実績%s 平均%s 中央値%s (%s〜%s) 文章%s｜目標%s件 平均%s' % (r[0], r[1], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12]))
    sys.stdout.buffer.write(('\n'.join(lines) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
