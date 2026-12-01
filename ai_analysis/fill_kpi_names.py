# -*- coding: utf-8 -*-
"""施策のKPI欄（kpiSets ①〜⑧）の「指標名が空のところ」に、種類ごとの指標名を入れる（2026-12-01 中島さん決定）。

決まり：
  ・KPIの正本はアプリ（Excelに値を入れる運用が始まるまで）。この入力もアプリのデータ（data/kpi_pdca_data.json）に入れる
  ・入れるのは「指標名が空の組」だけ。すでに指標名がある組は、中身がどうであれ変えない（上書き・並べ替えはしない）
  ・数値（目標・実績）が入っているのに指標名が無い組にも、同じ位置の指標名を入れる（別の入力案CSVに載せて、人が確認できるようにする）
  ・対象は、削除していない全施策（状態は問わない）。ただし、指標の決まりがある種類（メルマガ・コラム・実績事例・WP）だけ。
    決まりのない種類（リスティング・DSP・サイト改善など）は何も入れず、「数値はあるが指標名が無い組」を件数で報告する
  ・候補（状態＝候補。採用前の案）は施策ではないので対象外
  ・目標・実績の数値は触らない（目標は、事業別の実績平均が出てから別に入れる）
位置と指標名（部内で決まった表記）：
  メルマガ  ①メール開封率 ②クリックスルー率 ③クリック率 (CTR)
  コラム    【1】①セッション数 ②90％読了率 ③CTAクリック率 ／【2】④オーガニックセッション数 ⑤セッション数 ⑥メインKWクリック数 ⑦メインKW表示順位 ⑧メインKW表示回数
  実績事例  【1】①CTAクリック率 ②セッション数 ③90％読了率
  WP        【1】①ホワイトペーパーDL数 ②CTAクリック数
使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\fill_kpi_names.py            … 入力案を作るだけ（既定。データは書き換えない）
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\fill_kpi_names.py --apply    … 控えを backup/ に取ってから、データに書き込む
出力：data/kpi_review/KPI指標名_入力案.csv（git管理外）
"""
import csv, json, os, shutil, sys, time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'KPI指標名_入力案.csv')

TEMPLATE = {
    'メルマガ': ['メール開封率', 'クリックスルー率', 'クリック率 (CTR)'],
    'コラム': ['セッション数', '90％読了率', 'CTAクリック率', 'オーガニックセッション数', 'セッション数', 'メインKWクリック数', 'メインKW表示順位', 'メインKW表示回数'],
    '実績事例': ['CTAクリック率', 'セッション数', '90％読了率'],
    'WP': ['ホワイトペーパーDL数', 'CTAクリック数'],
}


def has_name(k):
    return bool(k and str(k.get('kpi') or '').strip())


def has_value(k):
    return bool(k and (str(k.get('goal') or '').strip() or str(k.get('actual') or '').strip() or str(k.get('actualExtra') or '').strip()))


def main():
    apply = '--apply' in sys.argv
    d = json.load(open(DATA, encoding='utf-8'))
    rows = [['事業', '施策No', '種類', '状態', '組', '入れる指標名', 'きっかけ', '目標', '実績（先頭40字）']]
    stat = {}
    other = {}
    changed_rows = 0
    for biz in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'].get(biz, []):
            if s.get('deleteFlag') or s.get('status') == '候補':
                continue
            cat = s.get('cat')
            sets = s.get('kpiSets')
            if sets is None:
                sets = []
            if cat not in TEMPLATE:
                # 決まりのない種類：数値があって指標名が無い組を数えるだけ
                for i, k in enumerate(sets):
                    if has_value(k) and not has_name(k):
                        other[(cat, biz)] = other.get((cat, biz), 0) + 1
                continue
            tpl = TEMPLATE[cat]
            row_changed = False
            for i, name in enumerate(tpl):
                k = sets[i] if i < len(sets) else None
                if has_name(k):
                    continue
                why = '数値あり・指標名なし' if has_value(k) else '空の組'
                rows.append([biz, s.get('no'), cat, s.get('status') or '', '①②③④⑤⑥⑦⑧'[i], name, why,
                             (k or {}).get('goal') or '', str((k or {}).get('actual') or '').replace('\r\n', ' ').replace('\n', ' ')[:40]])
                key = (cat, biz, why)
                stat[key] = stat.get(key, 0) + 1
                row_changed = True
                if apply:
                    while len(sets) <= i:
                        sets.append({'kpi': None, 'goal': None, 'actual': None})
                    sets[i] = dict(sets[i] or {})
                    sets[i]['kpi'] = name
            if apply and row_changed:
                s['kpiSets'] = sets
                k0 = sets[0] if sets else {}
                s['kpi'] = k0.get('kpi') or None       # 先頭の組と同じ内容を持つ従来の項目
                changed_rows += 1
            changed_rows += 0 if apply else (1 if row_changed else 0)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows)
    lines = ['入力案：' + OUT, '入れる指標名：%d 個（%d 施策）' % (len(rows) - 1, changed_rows)]
    tot = {}
    for (cat, biz, why), n in sorted(stat.items()):
        lines.append('%s｜%s｜%s｜%d' % (cat, biz, why, n))
        tot[why] = tot.get(why, 0) + n
    lines.append('合計：' + '・'.join('%s %d' % (k, v) for k, v in tot.items()))
    if other:
        lines.append('--- 決まりのない種類で、数値はあるが指標名が無い組（入れない）')
        for (cat, biz), n in sorted(other.items(), key=lambda x: (str(x[0][0]), x[0][1])):
            lines.append('%s｜%s｜%d' % (cat, biz, n))
    if apply:
        bdir = os.path.join(ROOT, 'backup')
        os.makedirs(bdir, exist_ok=True)
        bk = os.path.join(bdir, 'kpi_pdca_data.before_kpi_names_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy(DATA, bk)
        with open(DATA, 'w', encoding='utf-8') as f:
            json.dump(d, f, ensure_ascii=False, separators=(',', ':'))   # アプリの JSON.stringify と同じ詰めた形
        lines.append('書き込みました：' + DATA + '\n控え：' + bk)
    else:
        lines.append('（書き込みなし。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(lines) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
