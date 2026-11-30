# -*- coding: utf-8 -*-
"""URL・KW対応表（data/content_map/content_map.csv）の URL を、施策の「対象URL」（targetUrl）へ入れる。

- 入力：data/content_map/content_map.csv（中島さんが修正した版が正。このスクリプトは CSV を書き換えない）
- 出力：data/kpi_pdca_data.json（git管理外）の shisaku[事業] の行の targetUrl。
        書き換える前に、控えを backup/kpi_pdca_data.before_target_urls_<日時>.json に作る。
- 入れ方：
  - CSV の「事業」＋「施策No」（「,」区切りで複数可）で行を探す。複数の施策があるときは全部に同じURLを入れる。
  - URL が空／施策No が空の行は入れない。
  - すでに targetUrl が入っている行は上書きしない（同じURLならそのまま・違うURLなら報告）。
  - データ側で施策Noが重複している（行が2つ以上ある）場合は、施策種類（cat）が CSV の種類と合う行が1つだけならそこへ。決められなければ入れず報告。
  - 同じ施策に、CSV の別の行から違うURLが来る場合も、入れず報告。
  - 入れた行は updatedAt を更新（アプリの変更検知・取り込みの対象にするため）。
- 何度実行しても同じ結果になる（入れ済みの行は触らない）。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_target_urls.py --dry-run   # 書かずに件数と内訳だけ
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_target_urls.py             # 実際に書く（控えを backup/ に作る）
  --report <ファイル>  内訳（行ごとの理由）をUTF-8のテキストに書く
"""
import os, sys, csv, json, re, datetime, argparse, collections

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSV_PATH = os.path.join(ROOT, 'data', 'content_map', 'content_map.csv')
DATA_JSON = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')


def read_csv():
    raw = open(CSV_PATH, 'rb').read()
    for enc in ('utf-8-sig', 'cp932'):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise SystemExit('CSV の文字コードを判別できません')
    return list(csv.DictReader(text.splitlines(True)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--report', default='')
    a = ap.parse_args()

    rows = read_csv()
    raw = open(DATA_JSON, encoding='utf-8').read()
    d = json.loads(raw)
    sh = d.get('shisaku') or {}

    # 1) CSV から {(事業, 施策No): [(URL, 種類, CSV行番号)]} を作る
    want = collections.OrderedDict()
    cnt = collections.Counter()
    notes = []
    for i, r in enumerate(rows, start=2):  # 見出しが1行目
        url = (r.get('URL') or '').strip()
        nos = [n for n in re.split(r'[,、\s]+', (r.get('施策No') or '').strip()) if n]
        if not url:
            cnt['URLなし（対象外）'] += 1
            continue
        if not nos:
            cnt['施策Noなし（対象外）'] += 1
            continue
        for n in nos:
            want.setdefault((r['事業'].strip(), n), []).append((url, (r.get('種類') or '').strip(), i))

    # 2) データ側の行を探して入れる
    now_ms = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%S.') + '%03dZ' % (datetime.datetime.now().microsecond // 1000)
    for (biz, no), items in want.items():
        urls = []
        for u, _, _ in items:
            if u not in urls:
                urls.append(u)
        label = '%s No.%s（CSV %s行目）' % (biz, no, '・'.join(str(x[2]) for x in items))
        if len(urls) > 1:
            cnt['見送り：CSVの別の行から違うURLが来る'] += 1
            notes.append('見送り（違うURLが複数）：%s ／ %s' % (label, ' | '.join(urls)))
            continue
        url = urls[0]
        kinds = {'実績事例' if x[1] == '事例' else x[1] for x in items}  # 施策管理表の種類名は「実績事例」
        cands = [r for r in sh.get(biz, []) if str(r.get('no')) == no]
        if not cands:
            cnt['見送り：データに施策Noなし'] += 1
            notes.append('見送り（データに施策Noなし）：%s' % label)
            continue
        if len(cands) > 1:
            same = [r for r in cands if (r.get('cat') or '') in kinds]
            if len(same) != 1:
                cnt['見送り：施策Noが重複していて決められない'] += 1
                notes.append('見送り（Noが重複・決められない）：%s ／ データ側 %d行 ／ %s' % (label, len(cands), ' | '.join('%s:%s' % (r.get('cat'), (r.get('naiyo') or '')[:20]) for r in cands)))
                continue
            cands = same
        r = cands[0]
        cur = (r.get('targetUrl') or '').strip()
        if cur:
            if cur == url:
                cnt['入力済み（同じURL）'] += 1
            else:
                cnt['見送り：すでに別のURLが入っている'] += 1
                notes.append('見送り（別のURLが入っている）：%s ／ 現在 %s ／ CSV %s' % (label, cur, url))
            continue
        if (r.get('cat') or '') not in kinds:
            notes.append('注意（種類がCSVと違うが入れた）：%s ／ データ=%s ／ CSV=%s' % (label, r.get('cat'), '・'.join(sorted(kinds))))
        r['targetUrl'] = url
        r['updatedAt'] = now_ms
        cnt['入れた'] += 1
        cnt['入れた：' + biz] += 1

    log = ['対象URLの入力%s' % ('（書き込まず確認のみ）' if a.dry_run else '')]
    for k in sorted(cnt, key=lambda x: (not x.startswith('入れた'), x)):
        log.append('  %s：%d' % (k, cnt[k]))
    if not a.dry_run and cnt['入れた']:
        bdir = os.path.join(ROOT, 'backup')
        os.makedirs(bdir, exist_ok=True)
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        bpath = os.path.join(bdir, 'kpi_pdca_data.before_target_urls_%s.json' % stamp)
        with open(bpath, 'w', encoding='utf-8', newline='') as f:
            f.write(raw)
        with open(DATA_JSON, 'w', encoding='utf-8', newline='') as f:
            f.write(json.dumps(d, ensure_ascii=False, separators=(',', ':')))
        log.append('控え：' + os.path.relpath(bpath, ROOT))
    if a.report:
        with open(a.report, 'w', encoding='utf-8') as f:
            f.write('\n'.join(log + [''] + notes) + '\n')
    sys.stdout.buffer.write(('\n'.join(log + ['  内訳の行：%d（--report で出力）' % len(notes)]) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
