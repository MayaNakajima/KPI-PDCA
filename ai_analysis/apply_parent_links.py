# -*- coding: utf-8 -*-
"""候補の元施策（洗い出し結果）を、候補ファイルへ反映する。

- 入力：ai_analysis/parent_links/proposals_<事業>.json（洗い出し結果。強・中の線を持つ）
- 出力：data/candidates/candidates_<事業>_*.json の parentNo・kanren（「,」区切り）・cycleNo を書き換え、
        generatedAt を現在時刻に更新（アプリは版が変わると、人が手を付けていない候補を最新に更新する）。
        最後に candidates.js（索引）を作り直す。
- 何度実行しても同じ結果になる（反映の範囲に入らない線は消える。起点の候補は3項目とも消える）。
- make_candidates*.py で候補ファイルを作り直したら、このスクリプトを必ずもう一度実行する（元施策が消えるため）。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_parent_links.py            # 強と中の両方
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_parent_links.py --levels 強  # 強だけ
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\apply_parent_links.py --dry-run    # 書かずに件数だけ
"""
import os, sys, json, glob, datetime, argparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import candidates_lib as L

ROOT = L.ROOT
PL_DIR = os.path.join(ROOT, 'ai_analysis', 'parent_links')
DATA_JSON = os.path.join(ROOT, 'data', 'kpi_pdca_data.json')  # git管理外。あれば、元施策のサイクル数を調べるのに使う
KEYS = ('parentNo', 'kanren', 'cycleNo')


def load_cycle_map():
    """{事業: {No: サイクル数}}。取り込み済みデータが無ければ空（すべて1サイクル目として扱う）"""
    m = {}
    if not os.path.exists(DATA_JSON):
        return m
    try:
        d = json.load(open(DATA_JSON, encoding='utf-8'))
        for biz, rows in (d.get('shisaku') or {}).items():
            for r in rows:
                n = r.get('no')
                if n in (None, ''):
                    continue
                try:
                    cy = int(str(r.get('cycleNo') or '1'))
                except ValueError:
                    cy = 1
                m.setdefault(biz, {})[str(n)] = cy
    except Exception:
        return {}
    return m


HUMAN_KEYS = ('adopt', 'adoptReason', 'adoptDate', 'adoptBy', 'deleteFlag', 'endKind', 'tsunagiChk', 'noFixed')


def update_data_json(docs, now_ms, dry_run):
    """取り込み済みのデータ（data/kpi_pdca_data.json）の候補の行にも、元施策を反映する。

    アプリは、更新日時が候補の読込日時とずれた行を「人が手を付けた候補」とみなして自動更新しないため、
    データ側は直接書き換える。人が手を付けた行（採否・削除・終わり方・つながり確認あり／状態が候補でない）は変えない。
    書き換える前に、控えを backup/ に作る。戻り値：(更新, 手を付けた行で見送り, 行なし)"""
    if not os.path.exists(DATA_JSON):
        return None
    raw = open(DATA_JSON, encoding='utf-8').read()
    d = json.loads(raw)
    upd = skipped = missing = 0
    for doc in docs:
        biz = doc['biz']
        rows = {r.get('originId'): r for r in (d.get('shisaku') or {}).get(biz, []) if r.get('originId')}
        for c in doc['candidates']:
            r = rows.get(c['originId'])
            if r is None:
                missing += 1
                continue
            if r.get('status') != '候補' or any(r.get(k) for k in HUMAN_KEYS):
                skipped += 1
                continue
            for k in KEYS:
                r.pop(k, None)
                if c.get(k):
                    r[k] = c[k]
            r['candVer'] = doc['generatedAt']
            r['updatedAt'] = r['candAt'] = now_ms  # 人が手を付けていない候補のまま（次のAI分析のやり直しで更新される）
            upd += 1
    if not dry_run:
        bdir = os.path.join(ROOT, 'backup')
        os.makedirs(bdir, exist_ok=True)
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        with open(os.path.join(bdir, 'kpi_pdca_data.before_parent_links_%s.json' % stamp), 'w', encoding='utf-8', newline='') as f:
            f.write(raw)
        with open(DATA_JSON, 'w', encoding='utf-8', newline='') as f:
            f.write(json.dumps(d, ensure_ascii=False, separators=(',', ':')))
    return upd, skipped, missing


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--levels', default='強,中', help='反映する線の強さ（「,」区切り。例：強,中）')
    ap.add_argument('--update-data', action='store_true', help='取り込み済みのデータ（data/kpi_pdca_data.json）の候補の行にも反映する（控えを backup/ に作る）')
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()
    levels = [x.strip() for x in a.levels.split(',') if x.strip()]
    assert levels and all(x in ('強', '中') for x in levels), '--levels は 強 / 中 / 強,中'
    cyc = load_cycle_map()
    now = datetime.datetime.now().astimezone().isoformat(timespec='seconds')
    total = {'with': 0, 'start': 0, 'multi': 0}
    log = []
    docs_done = []
    for pp in sorted(glob.glob(os.path.join(PL_DIR, 'proposals_*.json'))):
        pr = json.load(open(pp, encoding='utf-8'))
        biz = pr['biz']
        cfs = sorted(glob.glob(os.path.join(L.CAND_DIR, 'candidates_%s_*.json' % biz)))
        assert len(cfs) == 1, '%s の候補ファイルが1つではありません：%s' % (biz, cfs)
        cf = cfs[0]
        doc = json.load(open(cf, encoding='utf-8'))
        byid = {x['originId']: x for x in pr['results']}
        assert set(byid) == {c['originId'] for c in doc['candidates']}, '%s：洗い出し結果と候補ファイルの候補が一致しません' % biz
        n_with = n_start = n_multi = 0
        for c in doc['candidates']:
            x = byid[c['originId']]
            nos = []
            for l in x['links']:
                if l['strength'] in levels and l['no'] not in nos:
                    nos.append(l['no'])
            for k in KEYS:
                c.pop(k, None)
            if x['verdict'] == '元施策あり' and nos:
                v = ','.join(nos)
                c['parentNo'] = v
                c['kanren'] = v
                mx = max(cyc.get(biz, {}).get(n, 1) for n in nos)
                c['cycleNo'] = str(mx + 1)
                n_with += 1
                if len(nos) > 1:
                    n_multi += 1
            else:
                n_start += 1
        doc['parentLinks'] = {'appliedAt': now, 'levels': levels, 'source': 'ai_analysis/parent_links/proposals_%s.json' % biz}
        doc['generatedAt'] = now
        log.append('%s：候補%d件 → 元施策あり%d（うち複数%d）／起点%d' % (biz, len(doc['candidates']), n_with, n_multi, n_start))
        total['with'] += n_with
        total['start'] += n_start
        total['multi'] += n_multi
        docs_done.append(doc)
        if not a.dry_run:
            with open(cf, 'w', encoding='utf-8', newline='\n') as f:
                json.dump(doc, f, ensure_ascii=False, indent=1)
    # 洗い出し結果が無い事業（SC）の候補ファイルは、そのまま（元施策なし＝起点）
    if not a.dry_run:
        L.rebuild_index()
    if a.update_data:
        now_ms = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%S.') + '%03dZ' % (datetime.datetime.now().microsecond // 1000)
        r = update_data_json(docs_done, now_ms, a.dry_run)
        log.append('取り込み済みデータ（data/kpi_pdca_data.json）：' + ('なし（見送り）' if r is None else '更新%d行／手を付けた行で見送り%d行／行なし%d行%s' % (r[0], r[1], r[2], '（書き込まず確認のみ）' if a.dry_run else '。控えを backup/ に作成')))
    log.append('合計：元施策あり%d（複数%d）／起点%d　反映の範囲＝%s%s' % (total['with'], total['multi'], total['start'], '・'.join(levels), '（書き込まず確認のみ）' if a.dry_run else ''))
    sys.stdout.buffer.write(('\n'.join(log) + '\n').encode('utf-8'))  # -I では日本語が化けるので、バイトのまま出す


if __name__ == '__main__':
    main()
