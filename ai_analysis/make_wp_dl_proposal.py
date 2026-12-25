# -*- coding: utf-8 -*-
"""WP施策の KPI①・④「ホワイトペーパーDL数」の入力案を作る（確認用のCSVだけ。データには書かない）。

元：data/kpi_review/WP_CVフラグ別件数.csv（summarize_wp_cv.py が、4事業の実績ファイルの「CVフラグ」×「CV年月」を数えたもの）
期間：①＝公開日+1か月の月初〜月末（2026-12-01 中島さん決定）／④＝公開日+3か月の月初〜月末（2026-12-25 追加：要件管理表の新フォーマット）。CV年月はその月に入る件数。
どのWPのDLか（CVフラグの読み方）：
  ・フラグに WP番号（「WP2」など）が入っている → その番号のWP
  ・フラグにWPのタイトルの一部が入っている → そのWP（下の TITLES）
  ・上のどちらでもない「お役立ち資料DL」「WPダウンロードフォーム」「…｜WP」などの総称 → どのWPか決められない（同じ月に複数のWPがあり得る）。別の列に件数を出す
出力：data/kpi_review/WP_DL数_入力案.csv
"""
import csv, json, os, re, sys, datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_kpi_page_targets import parse_date, month_window

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
CV = os.path.join(ROOT, 'data', 'kpi_review', 'WP_CVフラグ別件数.csv')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'WP_DL数_入力案.csv')

# WPのタイトルの一部（CVフラグに入っていれば、そのWPとみなす）。CTA対応管理テンプレートのURL対応表・フラグ名から
TITLES = {
    'UN': {1: ['導入推進ガイド'], 2: ['事前準備チェックシート'], 3: ['ユニフォームデザイン戦略'], 4: ['標準スケジュール']},
    'SCH': {1: ['導入推進ガイド']},
    'MED': {1: ['辞めない', '職場づくりのアイデア'], 2: ['心躍る服選び', '白衣選び'], 3: ['導入事例集']},
    'IS': {1: ['セールスプロモーション戦略ガイド'], 2: ['ステークホルダー'], 3: ['ブランドガバナンス'], 4: ['リスク'], 5: ['ブランディング再設計'], 6: ['棚卸']},
}
GENERIC = re.compile(r'(お役立ち資料|WPダウンロードフォーム|WP_|WP\b|ホワイトペーパー)')
NOT_WP = re.compile(r'(サービス資料|会社案内|カタログ|お問合せ|お問い合わせ|問合せ|展示会|研究会|電話|ベル)')


def which_wp(biz, flag):
    """戻り値：('確定', WP番号) ／ ('総称', None) ／ (None, None)＝WPではない"""
    m = re.search(r'WP\s*(\d+)', flag)
    if m and not NOT_WP.search(flag.split('｜')[-1] if '｜' in flag else flag):
        return '確定', int(m.group(1))
    for n, keys in TITLES.get(biz, {}).items():
        if any(k in flag for k in keys):
            return '確定', n
    if GENERIC.search(flag) and not NOT_WP.search(flag):
        return '総称', None
    return None, None


def main():
    cv = {}      # (事業, 'WP番号' or '総称', CV年月) → 件数
    detail = {}  # 同上 → フラグ名の内訳
    for r in csv.DictReader(open(CV, encoding='utf-8-sig')):
        kind, n = which_wp(r['事業'], r['CVフラグ'])
        if not kind:
            continue
        k = (r['事業'], n if kind == '確定' else '総称', r['CV年月'])
        cv[k] = cv.get(k, 0) + int(r['件数'])
        detail.setdefault(k, []).append('%s×%s' % (r['CVフラグ'][:30], r['件数']))
    d = json.load(open(DATA, encoding='utf-8'))
    last_ok = (datetime.date.today() - datetime.timedelta(days=3)).isoformat()
    out = [['事業', '施策No', 'WP No.', '公開日', '対象の月', 'DL数（WP番号・タイトルで特定できた件数）', '同じ月の「総称」フラグの件数（どのWPか不明）', '状態', '内訳', '位置']]
    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag') or s.get('cat') != 'WP' or not s.get('wpNo'):
                continue
            rel = parse_date(s.get('release'))
            if not rel:
                out.append([b, s['no'], s['wpNo'], s.get('release') or '', '', '', '', '公開日なし', '', 1]); continue
            try:
                wn = int(str(s['wpNo']).strip())
            except ValueError:
                continue
            for pos, plus in ((1, 1), (4, 3)):
                w = month_window(rel, plus)
                ym = w[0][:7]
                if w[1] > last_ok:
                    out.append([b, s['no'], wn, rel.isoformat(), ym, '', '', 'まだ終わっていない月', '', pos]); continue
                n = cv.get((b, wn, ym), 0)
                g = cv.get((b, '総称', ym), 0)
                st = '入力案' if not g else ('入力案（同じ月に総称フラグ%d件あり：どのWPか不明）' % g)
                out.append([b, s['no'], wn, rel.isoformat(), ym, n, g, st, ' / '.join(detail.get((b, wn, ym), []) + ['総称:' + x for x in detail.get((b, '総称', ym), [])]), pos])
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(out)
    rep = ['出力：' + OUT]
    for r in out[1:]:
        rep.append(' | '.join(str(x) for x in r))
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
