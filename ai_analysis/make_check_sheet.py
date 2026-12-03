# -*- coding: utf-8 -*-
"""施策全チェック：Claude に依頼した作業のうち、「確認が必要なもの」と「自動では対応できなかったもの」を、1つのCSVにまとめる（2026-12-03 中島さん確認済みの形）。

出力：data/kpi_review/施策全チェック.csv（git管理外。Excelで開ける UTF-8・BOMつき）
元にするもの（読むだけ）：
  data/kpi_review/ の各入力案・結果CSV（KPI実績・メルマガ実績・WP・KPI目標・3-D・設計KW合致チェック）
  対応表Excel（Box上が正。複製を読む。「設計KW表」シートの「要確認」「推定候補のKW」）
  アプリのデータ data/kpi_pdca_data.json（公開日などの壊れ・IS No.190）
列：
  通し番号／優先（1＝人が判断する／2＝確認／3＝時間が経てば入る・再実行／4＝対応不要（確認のみ））／区分／チェックの種類／事業／施策No・対象／内容／何が問題か／対応案／対応する人／
  状態（記入）／対応内容（記入）／確認日（記入）／元の資料
  「状態」以降の3列は人が記入する列。**再実行しても、同じ項目（チェックの種類＋事業＋施策No・対象＋内容）の記入は引き継ぐ**（前のファイルは backup/ に控えを取る）。
使い方：python -I make_check_sheet.py
"""
import csv, json, os, re, shutil, sys, tempfile, time, collections

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KR = os.path.join(ROOT, 'data', 'kpi_review')
OUT = os.path.join(KR, '施策全チェック.csv')
DATA = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')
XLSX = r'C:\Users\612316\Box\事業推進Div□\DX推進課\生成AI\KPI-PDCA\data\content_map\マーケティング本部｜コンテンツKW・URL対応表.xlsx'
HDR = ['通し番号', '優先', '区分', 'チェックの種類', '事業', '施策No・対象', '内容', '何が問題か', '対応案', '対応する人', '状態（記入）', '対応内容（記入）', '確認日（記入）', '元の資料']
BIZ = ['UN', 'SCH', 'MED', 'IS']
K_CONFIRM, K_AUTO, K_WAIT = '確認が必要', '自動では対応できなかった', '時間が経てば入る'
rows = []


def add(pri, kubun, kind, biz, target, content, problem, action, who, src):
    rows.append([None, pri, kubun, kind, biz, target, content, problem, action, who, '', '', '', src])


def rd(name):
    return list(csv.DictReader(open(os.path.join(KR, name), encoding='utf-8-sig')))


def nos(xs, limit=25):
    xs = sorted(set(xs), key=lambda v: (len(str(v)), str(v)))
    return '、'.join(xs[:limit]) + ('、ほか%d件' % (len(xs) - limit) if len(xs) > limit else '')


def short(s, n=40):
    s = re.sub(r'\s+', ' ', str(s or '')).strip()
    return s[:n] + ('…' if len(s) > n else '')


def main():
    # 1) 設計KW表（対応表Excel）の「要確認」「推定候補」
    import openpyxl
    tmp = os.path.join(tempfile.mkdtemp(), 'copy.xlsx')
    shutil.copy(XLSX, tmp)
    ws = openpyxl.load_workbook(tmp, data_only=True, read_only=True)['設計KW表']
    ws.reset_dimensions()
    xr = list(ws.iter_rows(values_only=True))
    ix = {str(h): i for i, h in enumerate(xr[0]) if h}
    for r in xr[1:]:
        biz, no, kind, num_, naiyo = r[ix['事業']], r[ix['施策No']], r[ix['種類']], r[ix['No（コラム／メルマガ／WP）']], r[ix['施策内容']]
        chk, cand = r[ix['要確認']], r[ix['推定候補のKW（確度低）']]
        tgt = '施策No.%s（%s No.%s）' % (no, kind, num_)
        if chk not in (None, ''):
            add(1, K_CONFIRM, '設計KW表：要確認', biz, tgt, short(naiyo), '施策とKWの対応が確かでない：' + short(chk, 120),
                '設計KW表（Excel）の該当行を見て、メインKW・サブKWがこの施策のものか確認。合っていれば「要確認」欄を空にする。違えば直す', '中島さん', '対応表Excel「設計KW表」シート')
        if cand not in (None, ''):
            add(1, K_CONFIRM, '設計KW表：推定候補', biz, tgt, short(naiyo), '機械が推定したKW候補（確度低）：' + short(cand, 120),
                '採用するなら「設計メインKW」に入れる。違えば候補欄を空にする', '中島さん', '対応表Excel「設計KW表」シート')

    # 2) 設計KW合致チェック
    for r in rd('設計KW合致チェック_結果.csv'):
        note, st = r['注記'], r['取得の状態']
        tgt = '施策No.%s（コラムNo.%s）' % (r['施策No'], r['コラムNo'])
        if note.startswith('要確認：上位3語'):
            add(2, K_CONFIRM, '合致チェック：合致（要確認）', r['事業'], tgt, short(r['ページのタイトル']), '設計KWは上位3語に入るが、クリックが0で順位が10位より下',
                '設計KWが本当に狙いの語か確認し、リライトか設計KWの見直しを判断', '中島さん', '設計KW合致チェック_結果.csv')
        elif note.startswith('要確認：URLの違い'):
            add(2, K_CONFIRM, '合致チェック：ページの検索データなし', r['事業'], tgt, short(r['ページのタイトル']), 'Search Console にこのページの検索データがない（URLの違い、または一度も検索に出ていない）',
                '対応表のURL（末尾のスラッシュなど）が正しいか確認。正しければ「検索に出ていない」記事として扱う', '中島さん', '設計KW合致チェック_結果.csv')
        if st.startswith('URLなし'):
            add(2, K_CONFIRM, '合致チェック：URLなし', r['事業'], tgt, short(r['ページのタイトル']) or short(r['設計メインKW']), 'URLが対応表に無く、チェックできない',
                '公開URLを調べて対応表に入れる（公開前なら対応不要）', '中島さん', '設計KW合致チェック_結果.csv')

    # 3) 3-D（指標欄に指標名でないものが入っている13件）
    for r in rd('3D_指標名の確認表.csv'):
        add(2, K_CONFIRM, 'KPI指標名 3-D', r['事業'], '施策No.%s（%s・%s）' % (r['施策No'], r['施策種類'], r['セット']), '指標欄の値：' + short(r['指標欄の値'], 50),
            r['何が問題か'], '部内で直し方を決める（2つに分ける／空にする／日付やメモは別の欄へ）。決まったらClaudeが反映する', '部内（中島さん取りまとめ）', '3D_指標名の確認表.csv')

    # 4) アプリのデータ：IS No.190・公開日などの壊れ
    d = json.load(open(DATA, encoding='utf-8'))
    for s in d['shisaku']['IS']:
        if str(s.get('no')) == '190':
            ks = s.get('kpiSets') or []
            add(2, K_CONFIRM, '実績が「0」のメルマガ', 'IS', '施策No.190', short(s.get('naiyo'), 50),
                '研究会の案内メール。開封率・クリックスルー率・クリック率の実績がすべて「0」（人が入れた値）。目標には定期メルマガの値が入っている',
                '実際に0なのか（HubSpotの配信実績を確認）、研究会はメルマガではないので指標を入れない扱いにするかを決める', '中島さん', 'アプリのデータ')
    bad = collections.defaultdict(list)
    for b in BIZ:
        for s in d['shisaku'][b]:
            if s.get('no') is None or s.get('deleteFlag'):
                continue
            for f in ('startDate', 'release', 'check'):
                if re.search(r'上午|下午', str(s.get(f) or '')):
                    bad[(b, f)].append(str(s['no']))
    FN = {'startDate': '着手日', 'release': '公開/実施日', 'check': '検証日'}
    for (b, f), v in sorted(bad.items()):
        add(2, K_CONFIRM, '日付が壊れている', b, '施策No.' + nos(v, 15), FN[f] + 'が「上午/下午 00時0」のような文字になっている（%d件）' % len(set(v)),
            '日付として読めないため、公開日を使う自動入力（実績・WP）の対象にならない', '施策管理表（Excel）で日付を正しく入れ直し、アプリに取り込み直す', '中島さん（元の表の修正）', 'アプリのデータ')

    # 5) WP
    for r in rd('WP_DL数_入力案.csv'):
        st = r['状態']
        tgt = '施策No.%s（WP%s）' % (r['施策No'], r['WP No.'])
        if st == '公開日なし':
            add(2, K_CONFIRM, 'WP：公開日なし', r['事業'], tgt, 'WPのDL数', '公開日が空（または壊れている）ため、DL数を数える月が決められない', '公開日を施策管理表に入れる（未公開なら対応不要）', '中島さん', 'WP_DL数_入力案.csv')
        elif st == 'まだ終わっていない月':
            add(3, K_WAIT, 'WP：まだ終わっていない月', r['事業'], tgt, 'WPのDL数（対象の月 %s）' % r['対象の月'], '対象の月がまだ終わっていない', '月が終わって3日後以降に、WP入力のスクリプトを再実行（月次手順）', 'Claude', 'WP_DL数_入力案.csv')
        elif '総称' in st:
            add(2, K_CONFIRM, 'WP：どのWPか不明', r['事業'], tgt, 'WPのDL数＝%s件で入力済み' % r['DL数（WP番号・タイトルで特定できた件数）'], '同じ月に「お役立ち資料DL」という総称のCVが%s件あり、WP1かWP2か決められない（0のまま入れている）' % r['同じ月の「総称」フラグの件数（どのWPか不明）'],
                '0のままでよいか確認。実績ファイルのCVフラグの付け方が分かれば直す', '中島さん', 'WP_DL数_入力案.csv')
    add(2, K_CONFIRM, 'WP：②CTAクリック数', '全事業', 'WPの指標②', 'WPのKPI②「CTAクリック数」', '入れる元データ・期間の決まりが資料に無く、未入力のまま', '入れるか決める。入れるなら、GA4の cta_click を使うか、期間を公開日+1か月でよいか決める', '中島さん', '引継ぎ資料')

    # 6) メルマガ
    seen = set()
    groups = collections.defaultdict(list)
    for r in rd('メルマガ実績_入力案.csv'):
        st = r['状態']
        if st.startswith('入力案') or st.startswith('すでに'):
            continue
        if st.startswith('指標名が決まりの名前ではない'):
            groups[r['事業']].append(r['施策No'])
            continue
        key = (r['事業'], r['施策No'], st[:8])
        if key in seen:
            continue
        seen.add(key)
        tgt = '施策No.%s（メルマガNo.%s）' % (r['施策No'], r['メルマガNo'])
        if st.startswith('配信実績の表に無い'):
            add(2, K_CONFIRM, 'メルマガ：配信実績の表に無い', r['事業'], tgt, '公開日 %s' % r['公開日'], '配信実績の表に該当するメールがない（まだ配信前か、メール名の番号が違う）',
                '配信済みか確認。配信済みなら HubSpot のレポートを書き出し直して 00_data に置く／未配信なら配信後に再実行', '中島さん', 'メルマガ実績_入力案.csv')
        elif st.startswith('配信日が公開日'):
            add(2, K_CONFIRM, 'メルマガ：配信日が離れている', r['事業'], tgt, '公開日 %s／使ったメール：%s（配信日 %s）' % (r['公開日'], r['使ったメール'], r['配信日']), st,
                '同じメルマガNoの別のメールの可能性。正しいメールなら、実績を手で入れる', '中島さん', 'メルマガ実績_入力案.csv')
        elif st.startswith('元の値が空'):
            add(2, K_CONFIRM, 'メルマガ：元の値が空', r['事業'], tgt, '使ったメール：%s' % r['使ったメール'], 'HubSpot／b-dash の元の値が空', '元の資料に値があるか確認', '中島さん', 'メルマガ実績_入力案.csv')
    for b in BIZ:
        if groups.get(b):
            add(4, K_AUTO, 'メルマガ：指標名が決まりの名前ではない', b, '施策No.' + nos(groups[b]), 'メルマガ施策のKPI欄（%d施策）' % len(set(groups[b])),
                '指標名が「メール開封率／クリックスルー率／クリック率 (CTR)」ではない（月次レポート・フォームの自動返信など、定期メルマガではないもの）か、組が無いため、実績を入れていない',
                '定期メルマガなのに該当するなら、指標名を直して再実行。そうでなければ対応不要', 'Claude（該当があれば）', 'メルマガ実績_入力案.csv')

    # 7) コラム・実績事例の実績（理由ごとにまとめる）
    kp = collections.defaultdict(lambda: [0, []])
    idx = {(b, str(s.get('no'))): s for b in BIZ for s in d['shisaku'][b] if s.get('no') is not None}
    for r in rd('KPI実績_入力案.csv'):
        st = r['状態']
        if st == '入力案':
            s = idx.get((r['事業'], r['施策No']))
            ks = (s.get('kpiSets') or []) if s else []
            k = ks[int(r['位置']) - 1] if len(ks) >= int(r['位置']) else {}
            if not (k or {}).get('actual'):      # 入力案があるのに、まだ入っていないもの（指標名の統一などで、あとから入れられるようになった）
                add(2, '入力案あり（未入力）', '実績：入力案があるが未入力', r['事業'], '施策No.%s（%s）位置%s' % (r['施策No'], r['種類'], r['位置']), '%s＝%s（期間 %s）' % (r['指標名'], r['入れる値'], r['期間']),
                    '入れられる実績があるが、まだアプリに入っていない（指標名の表記をそろえた結果、決まりの名前になったため）', '実績の入力スクリプトを実行して入れる（控えは自動）。入れたあと Box に反映', 'Claude', 'KPI実績_入力案.csv')
            continue
        if st.startswith('すでに'):
            continue
        if st.startswith('GA4にこのページが無い'):
            add(2, K_CONFIRM, '実績：GA4にページが無い', r['事業'], '施策No.%s（%s）' % (r['施策No'], r['種類']), r['URL'], 'GA4にこのページが無い（URLの違い、または閲覧なし）。実績を入れていない', 'URLが正しいか確認（対象URL）。正しければ閲覧なしとして空欄のまま', '中島さん', 'KPI実績_入力案.csv')
            continue
        k = (r['事業'], r['種類'], st)
        kp[k][0] += 1
        kp[k][1].append(r['施策No'])
    META = [
        ('まだ終わっていない月', 3, K_WAIT, 'Claude', '月が終わって3日後以降に、実績の入力スクリプトを再実行（月次手順）'),
        ('GA4のデータが無い月', 4, K_AUTO, '中島さん（確認のみ）', 'GA4の記録は2024-09から。それ以前の月は取れないので空欄のまま。これでよいか確認'),
        ('CTAクリックの計測が始まる前の月', 4, K_AUTO, '対応不要（決定済み）', '2026-05より前のCTAクリック率は空欄（0%にしない。中島さん決定）'),
        ('Search Consoleが残していない古い月', 4, K_AUTO, '中島さん（確認のみ）', 'Search Console は約16か月前までしか取れない。古い月のメインKWの実績は空欄のまま。これでよいか確認'),
        ('このページ・月は検索に表示なし', 4, K_AUTO, '対応不要（決定済み）', '検索に表示がない月は、順位を入れない（クリック数・表示回数は0）'),
        ('指標名が決まりの名前ではない', 4, K_AUTO, 'Claude（該当があれば）', '指標名が決まりの名前でない／組が無い。コラム・実績事例なら指標名を直して再実行'),
    ]
    for (b, cat, st), (n, v) in sorted(kp.items(), key=lambda x: (x[0][2], BIZ.index(x[0][0]), x[0][1])):
        m = next((m for m in META if st.startswith(m[0])), None)
        if not m:
            m = (st, 2, K_CONFIRM, '中島さん', '内容を確認')
        add(m[1], m[2], '実績：' + m[0], b, '施策No.' + nos(v, 20), '%s（%d組・%d施策）' % (cat, n, len(set(v))), st, m[4], m[3], 'KPI実績_入力案.csv')

    # 8) 目標が空のまま残るもの
    for r in rd('KPI目標_入力案.csv'):
        if r['目標が空の組の数'] in ('', '0'):
            continue
        st = r['状態']
        if st.startswith('元の件数が') or st.startswith('元になる値がまだ無い') or r['入れる値（中央値）'] == '0':
            why = {'元の件数': '元の実績が3件未満のため入れない', '元になる値': '元になる実績がまだ無い'}
            w = next((v for k, v in why.items() if st.startswith(k)), '中央値が0になるため入れない（目標にならない）')
            add(3, K_WAIT, '目標が空のまま', r['事業'], '%s 位置%s' % (r['種類'], r['位置']), '%s（目標が空の組 %s）' % (r['指標名'], r['目標が空の組の数']), w,
                '元の実績が増えたら目標入力のスクリプトを再実行（空欄にだけ入る）。待たずに決めるなら、中島さんが目標を決めて入れる', 'Claude（再実行）／中島さん（手で決める場合）', 'KPI目標_入力案.csv')

    # 9) そのほか（引継ぎ資料の確認待ち）
    add(1, K_CONFIRM, '部内への周知', 'UN', '施策管理表（【外部】）UNシート', '「4」が「⑥」に置き換わっていた242セルを修正済み', '部内で同じ置換が起きると、また「⑥」が入る', 'UN シートに「⑥」が戻っていないか、部内に周知する', '中島さん', '引継ぎ資料')
    add(2, K_CONFIRM, '採否の判断', '全事業', '要件管理表', '「メインKW／サブKW」の項目を足す案', '設計KWが記録に残らない問題への対策案。採否が未決', '採否を決める', '中島さん', '引継ぎ資料')
    add(2, K_CONFIRM, '採否の判断', '全事業', '施策なしの古い公開記事', '施策に足すかの判断（rev.7 の残り）', '施策が無いのに公開されている古い記事がある', '施策に足すか決める', '中島さん', '引継ぎ資料')
    add(2, K_CONFIRM, '公開の確認', 'SCH', 'コラム No.22', '公開するかの確認（rev.7 の残り）', '公開状況が未確認', '公開するか確認する', '中島さん', '引継ぎ資料')
    add(2, K_AUTO, 'Excelへの書き込み', '全事業', '対応表Excel「URL・KW対応表」', '合致チェックの結果（設計KWの表示回数・クリック数・順位・判定）を右端に書く', '部内が編集中のことがあるため、まだ書いていない', '編集を止められる時間帯を決めてもらい、控えを取ってからClaudeが書く（W7）', 'Claude（編集停止の確認は中島さん）', '引継ぎ資料')

    # 並べ替え：優先 → 事業 → 種類。通し番号を付ける
    rows.sort(key=lambda r: (r[1], r[2] != K_CONFIRM, str(r[3]), BIZ.index(r[4]) if r[4] in BIZ else 9, str(r[5])))
    for i, r in enumerate(rows, 1):
        r[0] = i

    # 前のファイルの記入を引き継ぐ
    def key(r):
        return (r[3], r[4], r[5], short(r[6], 30))
    old = {}
    if os.path.exists(OUT):
        bk = os.path.join(ROOT, 'backup', '施策全チェック.before_%s.csv' % time.strftime('%Y%m%d-%H%M%S'))
        shutil.copy2(OUT, bk)
        for r in list(csv.reader(open(OUT, encoding='utf-8-sig')))[1:]:
            if len(r) >= 13 and any(r[10:13]):
                old[(r[3], r[4], r[5], short(r[6], 30))] = r[10:13]
    kept = 0
    for r in rows:
        if key(r) in old:
            r[10:13] = old[key(r)]
            kept += 1
    with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(HDR)
        w.writerows(rows)
    c = collections.Counter((r[1], r[2]) for r in rows)
    who = collections.Counter(r[9].split('（')[0] for r in rows)
    rep = ['出力：' + OUT, '項目数：%d（前の記入を引き継いだもの %d）' % (len(rows), kept)]
    for k, v in sorted(c.items()):
        rep.append('  優先%s｜%s：%d' % (k[0], k[1], v))
    rep.append('対応する人：' + '・'.join('%s %d' % (k, v) for k, v in who.most_common()))
    sys.stdout.buffer.write(('\n'.join(rep) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
