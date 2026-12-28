# -*- coding: utf-8 -*-
"""前後のつながりが入っている未決定の施策を、かんたん整理の「続きもの」で決定済みにする。

アプリの「決定して次へ」（ksDecide）と同じ項目を書く：
  shisakuType＝継続改善型／endKind（終わり方。アプリの ksAutoEnd と同じ決まり）／tsunagiChk＝確認済み／
  mainKpi（KPI があるときだけ。入力済みの値、なければ ①）／seiriBy・seiriAt・updatedAt
終わり方の決まり：次の施策がある→「次の施策へ」。ない場合は、進行中・検証中→「検証待ち」、
  完了で KPI か検証日があり実績が空→「検証待ち」、それ以外（完了で実績あり・中止・KPI なし）→「次の施策へ」。
対象：削除候補・候補・No なしを除く、未決定の施策のうち
  A＝前の施策が入っている施策／B＝前の施策はなく、次の施策だけがある施策（起点）
決定済みの施策は変えない。つながりのない施策は対象にしない。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\auto_decide.py --data <kpi_pdca_data.json> --out <案.xlsx>
  … --groups A,B --by <名前> --apply --backup <控え.json> [--expect-md5 <md5>]   # 書き込み
"""
import sys, json, re, argparse, datetime, hashlib, shutil, unicodedata, collections

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BIZ = ['UN', 'SCH', 'MED', 'IS']


def v(x):
    return x not in (None, '', [], {})


def parse_nos(txt, own, known):
    nos = []
    for d in re.findall(r'\d+', str(txt or '')):
        parts = [d]
        if len(d) > 3:
            parts = re.findall(r'\d{3}', d) if len(d) % 3 == 0 else None
            if not parts or not all(str(int(p)) in known for p in parts):
                continue
        for p in parts:
            n = str(int(p))
            if n != str(own).strip() and n not in nos:
                nos.append(n)
    return nos


def ksets(s):
    if isinstance(s.get('kpiSets'), list) and s['kpiSets']:
        return s['kpiSets']
    return [{'kpi': s.get('kpi'), 'goal': s.get('goal'), 'actual': s.get('actual')}] if (s.get('kpi') or s.get('goal') or s.get('actual')) else []


def short(s, n=60):
    t = unicodedata.normalize('NFKC', str(s.get('naiyo') or '')).replace('\n', ' / ')
    return t if len(t) <= n else t[:n] + '…'


def plan(d):
    out = []
    for biz in BIZ:
        rows = [s for s in d['shisaku'][biz] if not s.get('deleteFlag')]
        known = set(str(s.get('no')).strip() for s in rows if v(s.get('no')))
        par, kids = {}, collections.defaultdict(list)
        for s in rows:
            raw = s.get('kanren') if v(s.get('kanren')) and str(s.get('kanren')).strip() else s.get('parentNo')
            p = parse_nos(raw, s.get('no'), known)
            par[id(s)] = p
            for n in p:
                kids[n].append(s)
        for s in rows:
            if s.get('status') == '候補' or not v(s.get('no')) or not str(s.get('no')).strip():
                continue
            if s.get('tsunagiChk') == '確認済み' and v(s.get('endKind')) and v(s.get('shisakuType')):
                continue
            p = par[id(s)]
            k = [x for x in kids.get(str(s['no']).strip(), []) if x is not s]
            if not p and not k:
                continue
            st = str(s.get('status') or '')
            ks = ksets(s)
            has_act = any(x and (x.get('actual') or x.get('actualExtra')) for x in ks) or bool(s.get('actual'))
            if k:
                end, why = '次の施策へ', '次の施策がある'
            elif re.search(r'検証中|確認中|進行', st):
                end, why = '検証待ち', '状態が「%s」' % st
            elif '完了' in st and not has_act and (any(x and (x.get('kpi') or x.get('goal')) for x in ks) or s.get('check')):
                end, why = '検証待ち', 'KPI か検証日はあるが、実績が空'
            elif '完了' in st or '中止' in st:
                end, why = '次の施策へ', '次の施策はまだない（完了・中止）'
            else:
                end, why = '検証待ち', '状態が「%s」' % st
            has_k = any(x and (x.get('kpi') or x.get('goal') or x.get('actual') or x.get('actualExtra')) for x in ks)
            out.append({'biz': biz, 's': s, 'group': 'A' if p else 'B', 'par': p, 'kids': [str(x.get('no') or '候補') for x in k],
                        'end': end, 'why': why, 'main': (s.get('mainKpi') or '①') if has_k else (s.get('mainKpi') or '')})
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--data', required=True)
    ap.add_argument('--out')
    ap.add_argument('--groups', default='A,B')
    ap.add_argument('--by', default='')
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--backup')
    ap.add_argument('--expect-md5')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    raw = open(a.data, 'rb').read()
    before = hashlib.md5(raw).hexdigest()
    if a.expect_md5 and a.expect_md5 != before:
        sys.exit('データが確認時から変わっています（%s）。中止します。' % before)
    d = json.loads(raw.decode('utf-8'))
    if json.dumps(d, ensure_ascii=False, separators=(',', ':')).encode('utf-8') != raw:
        sys.exit('書き出しの形が元と一致しないため中止します。')
    recs = plan(d)
    c = collections.Counter((r['biz'], r['group']) for r in recs)
    e = collections.Counter((r['group'], r['end']) for r in recs)
    t = collections.Counter((r['group'], r['s'].get('cat') or '（種類なし）') for r in recs)
    for biz in BIZ:
        print(biz, 'A（前の施策あり）', c[(biz, 'A')], '／B（起点）', c[(biz, 'B')])
    print('終わり方:', dict(e))
    print('種類:', dict(t))
    if a.out:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '決定済みにする案'
        head = ['事業', '施策No', '施策種類', '状態', '内容', '区分', '前の施策', '次の施策', '案：単発か続きものか', '案：終わり方', '終わり方の理由', '案：主KPI']
        ws.append(head)
        for r in sorted(recs, key=lambda r: (BIZ.index(r['biz']), r['group'], int(re.sub(r'\D', '', str(r['s']['no'])) or 0))):
            s = r['s']
            ws.append([r['biz'], str(s['no']), s.get('cat') or '', s.get('status') or '', short(s),
                       'A：前の施策あり' if r['group'] == 'A' else 'B：起点（前の施策なし・次の施策あり）',
                       ','.join(r['par']), ','.join(r['kids']), '続きもの', r['end'], r['why'], r['main']])
        for i, w in enumerate([6, 8, 10, 10, 50, 30, 18, 18, 14, 12, 30, 8], 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for cell in ws[1]:
            cell.font = Font(name='Meiryo', bold=True, color='FFFFFF', size=10)
            cell.fill = PatternFill('solid', fgColor='1D2088')
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = Font(name='Meiryo', color='344549', size=10)
                cell.alignment = Alignment(vertical='top', wrap_text=True)
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        wb.properties.creator = ''
        wb.properties.lastModifiedBy = ''
        wb.save(a.out)
        print('出力:', a.out)
    if not a.apply:
        print('（書き込みなし）データの md5:', before)
        return
    if not a.backup:
        sys.exit('--apply には --backup が必要です。')
    groups = set(a.groups.split(','))
    now = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    n = 0
    for r in recs:
        if r['group'] not in groups:
            continue
        s = r['s']
        s['shisakuType'] = '継続改善型'
        s['endKind'] = r['end']
        s['tsunagiChk'] = '確認済み'
        if r['main']:
            s['mainKpi'] = r['main']
        s['seiriBy'] = a.by or None
        s['seiriAt'] = now
        s['updatedAt'] = now
        n += 1
    shutil.copy2(a.data, a.backup)
    if hashlib.md5(open(a.backup, 'rb').read()).hexdigest() != before:
        sys.exit('控えが元と一致しません。中止します。')
    d['savedAt'] = now
    open(a.data, 'wb').write(json.dumps(d, ensure_ascii=False, separators=(',', ':')).encode('utf-8'))
    print('決定済みにした施策:', n, '後の md5:', hashlib.md5(open(a.data, 'rb').read()).hexdigest())


if __name__ == '__main__':
    main()
