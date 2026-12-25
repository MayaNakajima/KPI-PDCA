# -*- coding: utf-8 -*-
"""KPI欄の「目標」が空のところへ、事業ごとの実績の平均（全期間）を一括で入れる（2026-12-01 中島さん決定）。

決まり：
  ・目標は全期間：公開日・状態を問わず、削除していない全施策の「目標が空の組」に入れる（実績は2026-05以降のCTA等でも、平均の元にできる範囲の全期間）
  ・元になる値
      メルマガ（①メール開封率 ②クリックスルー率 ③クリック率 (CTR)）… HubSpot（2025-07〜）と b-dash（〜2025-06）の1通ごとの実績の、事業別・全期間の中央値（data/kpi_review/メルマガ配信実績_通別.csv。build_mailmag_table.py が作る）
          ・定期メルマガの目標＝区分「定期」だけの中央値。フォローメール・特別配信（テレビ放映告知など）は計算に入れない
          ・シナリオメールの目標＝区分「シナリオ」だけの中央値（シナリオの施策には、これを入れる）
          ・フォローメール・特別配信の施策には、定期メルマガの目標を入れる（2026-12-02 中島さん決定）
      コラム・実績事例 … アプリのデータに入っている実績（fill_kpi_actuals.py が入れたもの＋もともとの数値）の、事業×種類×位置ごとの平均
      WP（ホワイトペーパーDL数）… まだ実績が無いので入れない
  ・件数が少ない（既定：3件未満）ところは入れない
  ・すでに目標が入っている組は変えない。実績・指標名は触らない
  ・値の表記：率は「12.34%」、数は整数、順位は小数1桁
使い方：
  python -I fill_kpi_goals.py                 … 案だけ（既定は中央値）。data/kpi_review/KPI目標_入力案.csv と、事業別の値の一覧
  python -I fill_kpi_goals.py --stat mean     … 中央値のかわりに平均で案を作る
  python -I fill_kpi_goals.py --apply         … 控えを backup/ に取ってから、データに書き込む
"""
import argparse, csv, json, os, re, shutil, statistics, sys, tempfile, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import check_design_kw_match as dk
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
OUT = os.path.join(ROOT, 'data', 'kpi_review', 'KPI目標_入力案.csv')
MAIL = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ_事業別平均.csv')           # 旧：月次レポート由来（前に入れた目標の判定用）
MAIL_TBL = os.path.join(ROOT, 'data', 'kpi_review', 'メルマガ配信実績_通別.csv')    # 新：HubSpot＋b-dash
MIN_N = 3
KW_NAMES = ('メインKWクリック数', 'メインKW表示順位', 'メインKW表示回数')

TEMPLATE = {
    'メルマガ': ['メール開封率', 'クリックスルー率', 'メインCTAのみのクリック率', 'クリック率 (CTR)'],   # ③は元データが無いので目標は入らない（当面は空欄）
    'コラム': ['セッション数', '90％読了率', 'CTAクリック率', 'オーガニックセッション数', 'セッション数', 'メインKWクリック数', 'メインKW表示順位', 'メインKW表示回数'],
    '実績事例': ['CTAクリック率', 'セッション数', '90％読了率', 'CTAクリック率', 'オーガニックセッション数', 'セッション数'],
}
RATE = {'メール開封率', 'クリックスルー率', 'クリック率 (CTR)', '90％読了率', 'CTAクリック率'}
MAIL_COL = {'メール開封率': '開封率', 'クリックスルー率': 'クリックスルー率', 'クリック率 (CTR)': 'クリック率'}
MAIL_METRIC = {'メール開封率': 'メール開封率（%）', 'クリックスルー率': 'クリックスルー率（%・計算）', 'クリック率 (CTR)': 'クリック率（%）'}


def num(s):
    """実績の文字列を数値に。『12.34%』→12.34（％単位のまま）。数でなければ None"""
    t = str(s or '').strip().replace(',', '')
    t = re.split(r'[（(]', t)[0].strip()      # 「3（設計KW：○○）」→「3」
    m = re.fullmatch(r'(-?\d+(?:\.\d+)?)(%?)', t)
    return float(m.group(1)) if m else None


def fmt(name, v):
    if name in RATE:
        return '%.2f%%' % v
    if name == 'メインKW表示順位':
        return '%.1f' % v
    return str(int(round(v)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--stat', choices=['mean', 'median'], default='median')
    ap.add_argument('--redo-mail', action='store_true', help='メルマガの目標のうち、前に月次レポートの中央値で機械が入れたものを、新しい実績表の値に入れ直す')
    ap.add_argument('--old-mail-csv', help='--redo-mail と合わせて使う。区分の決まりを変える前のメール表（CSV）。その「定期」の中央値と同じ目標も、機械が入れた値として入れ直す')
    ap.add_argument('--skip-kw', action='store_true', help='メインKW（⑥〜⑧）の目標は入れない（設計KWの実績がそろってから入れるとき用）')
    a = ap.parse_args()
    stat = (lambda xs: sum(xs) / len(xs)) if a.stat == 'mean' else statistics.median
    d = json.load(open(DATA, encoding='utf-8'))
    # 設計KWがある施策（対応表Excel。Box上が正。読むだけ）。メインKWの目標は「設計KWがある施策」だけに入れる（設計KWなしは目標を空欄にする。2026-12-01 中島さん決定）
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(dk.XLSX, tmp)
    wsx = openpyxl.load_workbook(tmp, data_only=True, read_only=True)['URL・KW対応表']
    rx = list(wsx.iter_rows(values_only=True))
    ix = {h: i for i, h in enumerate(rx[0]) if h}
    design = {(str(r[ix['事業']]), str(r[ix['施策No']]).strip()) for r in rx[1:] if str(r[ix['メインKW']] or '').strip() and r[ix['施策No']] is not None}

    # 値の元：(事業, 種類, 位置, 指標名) → (値の表記, 元の件数, 平均, 中央値)
    ref = {}
    mail = {}
    for r in csv.DictReader(open(MAIL, encoding='utf-8-sig')):
        if r['集計の範囲'] == '全部' and r['事業'] in ('UN', 'SCH', 'MED', 'IS'):
            mail[(r['事業'], r['指標'])] = (int(r['号の数']), float(r['平均']), float(r['中央値']))
    mv, mv_sc, mv_all = {}, {}, {}
    for r in csv.DictReader(open(MAIL_TBL, encoding='utf-8-sig')):
        for name, col in MAIL_COL.items():
            if r[col] == '':
                continue
            v = float(r[col]) * 100
            mv_all.setdefault((r['事業'], name), []).append(v)            # 全部（前に入れた目標の判定用）
            if r['区分'] == '定期':
                mv.setdefault((r['事業'], name), []).append(v)
            elif r['区分'] == 'シナリオ':
                mv_sc.setdefault((r['事業'], name), []).append(v)
    old_mail = {}   # 機械が前に入れた目標の文字（月次レポートの中央値／全部の中央値）。入れ直しのとき「機械が入れた値」の見分けに使う
    for (b, met), (n0, mean0, med0) in mail.items():
        for name, m2 in MAIL_METRIC.items():
            if m2 == met:
                old_mail.setdefault((b, name), set()).add('%.2f%%' % med0)
    for (b, name), xs in mv_all.items():
        old_mail.setdefault((b, name), set()).add('%.2f%%' % statistics.median(xs))
    if a.old_mail_csv:    # 区分の決まりを変える前の表（backup/）から、前に機械が入れた「定期」の中央値も、入れ直しの対象に加える
        olds = {}
        for r in csv.DictReader(open(a.old_mail_csv, encoding='utf-8-sig')):
            if r['区分'] != '定期':
                continue
            for name, col in MAIL_COL.items():
                if r[col] != '':
                    olds.setdefault((r['事業'], name), []).append(float(r[col]) * 100)
        for (b, name), xs in olds.items():
            old_mail.setdefault((b, name), set()).add(fmt(name, statistics.median(xs)))
    sc_ref = {}
    for b in ('UN', 'SCH', 'MED', 'IS'):
        for slot, name in enumerate(TEMPLATE['メルマガ']):
            xs = mv.get((b, name))
            if xs:
                ref[(b, 'メルマガ', slot, name)] = (len(xs), sum(xs) / len(xs), statistics.median(xs), '定期メルマガ（HubSpot＋b-dash）')
            ys = mv_sc.get((b, name))
            if ys:
                sc_ref[(b, slot, name)] = (len(ys), sum(ys) / len(ys), statistics.median(ys), 'シナリオメール（HubSpot）')
                old_mail.setdefault((b, name), set()).add(fmt(name, statistics.median(ys)))
        for cat in ('コラム', '実績事例'):
            vals = {}
            for s in d['shisaku'][b]:
                if s.get('no') is None or s.get('deleteFlag') or s.get('cat') != cat:
                    continue
                for slot, k in enumerate(s.get('kpiSets') or []):
                    if slot >= len(TEMPLATE[cat]) or not k or (k.get('kpi') or '') != TEMPLATE[cat][slot]:
                        continue
                    if TEMPLATE[cat][slot] in KW_NAMES and '設計KW：' not in str(k.get('actual') or ''):
                        continue      # メインKWの目標の元は、設計KWの実績だけ（検索上位KWの実績は使わない）
                    v = num(k.get('actual'))
                    if v is not None:
                        vals.setdefault(slot, []).append(v)
            for slot, xs in vals.items():
                ref[(b, cat, slot, TEMPLATE[cat][slot])] = (len(xs), sum(xs) / len(xs), statistics.median(xs), 'アプリの実績')
    # 入れる値
    pick = {}
    for key, (n, mean, med, src) in ref.items():
        v = mean if a.stat == 'mean' else med
        pick[key] = (n, v, src)

    rows = [['事業', '種類', '位置', '指標名', '元の件数', '平均', '中央値', '入れる値（%s）' % ('平均' if a.stat == 'mean' else '中央値'), '元', '目標が空の組の数', '状態']]
    writes = []
    empty = {}
    for b in ('UN', 'SCH', 'MED', 'IS'):
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag') or s.get('cat') not in TEMPLATE:
                continue
            cat = s['cat']
            for slot, k in enumerate(s.get('kpiSets') or []):
                if slot >= len(TEMPLATE[cat]) or not k or (k.get('kpi') or '') != TEMPLATE[cat][slot]:
                    continue
                name_ = TEMPLATE[cat][slot]
                sc = cat == 'メルマガ' and 'シナリオ' in str(s.get('naiyo') or '') and s.get('mailNo') and not str(s.get('naiyo') or '').startswith('月次レポート')   # シナリオメールを配信する施策（メルマガNoあり）は、シナリオだけの目標。「月次レポート…シナリオ設計」の施策は対象外
                key = (b, cat, slot, name_)
                p = (lambda r_: (r_[0], r_[2], r_[3]) if r_ else None)(sc_ref.get((b, slot, name_))) if sc else pick.get(key)
                if k.get('goal'):
                    # 目標がある組は変えない。ただし --redo-mail のとき、メルマガで「機械が前に入れた値」と同じ文字のものだけは入れ直す
                    if not (a.redo_mail and cat == 'メルマガ' and k.get('goal') in old_mail.get((b, name_), set())):
                        continue
                if name_ in KW_NAMES and ((b, str(s['no'])) not in design or a.skip_kw):
                    continue      # 設計KWなしのコラムは、メインKWの目標を空欄のままにする
                ek = (b, 'メルマガ(シナリオ)' if sc else cat, slot)
                empty[ek] = empty.get(ek, 0) + 1
                if p and p[0] >= MIN_N and not (name_ not in RATE and fmt(name_, p[1]) == '0'):   # 数の目標が「0」になるものは入れない（目標にならない）
                    writes.append((s, slot, fmt(name_, p[1])))
                elif sc and k.get('goal') and a.redo_mail:
                    writes.append((s, slot, None))      # シナリオだけの目標が出せない事業（元データなし）では、前に機械が入れた定期メルマガの目標を消す（空欄にする）
    allref = dict(ref)
    for (b, slot, name), v in sc_ref.items():
        allref[(b, 'メルマガ(シナリオ)', slot, name)] = v
    CATS = ['メルマガ', 'メルマガ(シナリオ)', 'コラム', '実績事例']
    TPL = dict(TEMPLATE)
    TPL['メルマガ(シナリオ)'] = TEMPLATE['メルマガ']
    for key in sorted(set(list(allref) + [(b, c, sl, TPL[c][sl]) for (b, c, sl) in empty]), key=lambda k: (k[0], CATS.index(k[1]), k[2])):
        b, cat, slot, name = key
        n, mean, med, src = allref.get(key, (0, None, None, ''))
        ne = empty.get((b, cat, slot), 0)
        ok = key in allref and (n >= MIN_N)
        val = None
        if ok:
            val = mean if a.stat == 'mean' else med
        rows.append([b, cat, slot + 1, name, n, '' if mean is None else fmt(name, mean), '' if med is None else fmt(name, med),
                     fmt(name, val) if ok else '', src, ne,
                     ('入力案' if ok else ('元の件数が%d件未満のため入れない' % MIN_N if n else '元になる値がまだ無い')) if ne else '目標が空の組なし'])
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows)
    rep = ['入力案：' + OUT, '入れる目標：%d 個（%d 施策）／うち空欄に戻す %d 個' % (len(writes), len({id(x[0]) for x in writes}), sum(1 for x in writes if x[2] is None))]
    for r in rows[1:]:
        if r[9]:
            rep.append('  %s｜%s｜%s｜%s｜元%s件 平均%s 中央値%s → %s｜空の組%s｜%s' % (r[0], r[1], r[2], r[3], r[4], r[5] or '-', r[6] or '-', r[7] or '-', r[9], r[10]))
    if a.apply:
        bk = os.path.join(ROOT, 'backup', 'kpi_pdca_data.before_kpi_goals_%s.json' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(DATA, bk)
        now = time.strftime('%Y-%m-%dT%H:%M:%S.000Z', time.gmtime())
        for s, slot, val in writes:
            if s['kpiSets'][slot].get('goal') == val:
                continue      # すでに同じ値（入れ直しで変わらないもの）は触らない
            s['kpiSets'][slot]['goal'] = val      # None は空欄に戻す
            s['updatedAt'] = now
        for b in d['shisaku']:
            for s in d['shisaku'][b]:
                ks = s.get('kpiSets')
                if ks:   # アプリの保存と同じ：1つ目の組を、昔の項目（kpi・goal・actual）にも写す
                    s['kpi'], s['goal'], s['actual'] = ks[0].get('kpi'), ks[0].get('goal'), ks[0].get('actual')
        json.dump(d, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        rep += ['書き込みました：' + DATA, '控え：' + bk]
    else:
        rep.append('（書き込みなし。--apply で書き込みます）')
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
