# -*- coding: utf-8 -*-
"""入力データの2つの置き場（生成AI\\00_data と 個人 10_data）を、どちらも最新の状態にそろえる。

手順（片方向の上書きはしない。新しい方を、古い方・無い方へ写す）：
  A. 元の置き場（社内ドキュメント・【外部】マーケティング本部）にある最新版を、両方のフォルダへ写す
     （施策管理表・事業別実績×4・本数管理・予実管理・KPIツリー・施策評価・ROI の新しい日付のJSON）
  B. 00_data と 10_data を突き合わせ、片方にしかないファイル・更新日の新しい方を、もう片方へ写す
     （サブフォルダも対象。README.md はフォルダごとの説明なので触らない）
- 上書きする（同じ名前で中身が古い）ファイルは、先に backup/data_sync_<日時>/ へ控えを取る。削除はしない。
- 個人情報を含む作業用ファイルのうち、00_data の README に載っていないもの（SA｜得意先担当者リスト｜NN…）は
  共有の置き場に増やさないよう、既定では 00_data へ写さない（--include-sa-work で写す）。
- 更新日時は元のまま引き継ぐ（shutil.copy2）。

使い方：
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\sync_data_folders.py            # 計画だけ表示（書かない）
  C:\\work\\anaconda_install\\python.exe -I ai_analysis\\sync_data_folders.py --apply    # 実行
  --report <ファイル>  計画／結果を UTF-8 で書き出す
"""
import os, sys, re, shutil, datetime, argparse

HOME = os.path.expanduser('~')
D00 = os.path.join(HOME, 'Box', '事業推進Div□', 'DX推進課', '生成AI', '00_data')
D10 = os.path.join(HOME, 'Box', '【個人】612316_中島　麻耶', '10_data')
DOC = os.path.join(HOME, 'Box', 'マーケティンググループ', 'デジタルマーケティングDiv', 'マーケティング本部', '社内ドキュメント')
EXT = os.path.join(HOME, 'Box', '【外部】マーケティング本部')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 元の置き場 → 置く名前（両フォルダ共通）。None は「その場所の中で最新の日付のもの」を探す
UPSTREAM = [
    (os.path.join(EXT, '施策管理表.xlsx'), '施策管理表.xlsx'),
    (os.path.join(DOC, 'マーケティング本部｜UN｜実績.xlsm'), None),
    (os.path.join(DOC, 'マーケティング本部｜SCH｜実績.xlsm'), None),
    (os.path.join(DOC, 'マーケティング本部｜MED｜実績.xlsm'), None),
    (os.path.join(DOC, 'マーケティング本部｜IS｜実績.xlsm'), None),
    (os.path.join(DOC, 'マーケティング本部｜コンテンツ制作｜本数管理.xlsx'), None),
    (os.path.join(DOC, 'マーケティング本部｜予実管理.xlsx'), None),
    (os.path.join(DOC, 'マーケティング本部｜KPIツリー・施策評価.xlsx'), None),
]
SA_WORK = re.compile(r'^SA｜得意先担当者リスト｜(\d\d)(｜LBC付与作業)?\.xlsx$')


def mt(p):
    return os.path.getmtime(p)


def fmt(t):
    return datetime.datetime.fromtimestamp(t).strftime('%Y-%m-%d %H:%M')


def same(a, b):
    return os.path.getsize(a) == os.path.getsize(b) and abs(mt(a) - mt(b)) < 2


def plan(include_sa):
    acts = []  # (種別, 元, 先, 先の既存を控えるか, メモ)
    # A. 元の置き場の最新版
    for src, name in UPSTREAM:
        if not os.path.exists(src):
            acts.append(('ERR', src, '', False, '元のファイルが見つからない'))
            continue
        nm = name or os.path.basename(src)
        for d in (D00, D10):
            dst = os.path.join(d, nm)
            if os.path.exists(dst):
                if same(src, dst):
                    continue
                if mt(src) > mt(dst) + 1:
                    acts.append(('UPDATE', src, dst, True, '元の置き場の方が新しい（%s → %s）' % (fmt(mt(dst)), fmt(mt(src)))))
                else:
                    acts.append(('SKIP', src, dst, False, '置き場の方が新しいので写さない（%s）' % fmt(mt(dst))))
            else:
                acts.append(('NEW', src, dst, False, '新規'))
    # ROI：社内ドキュメントの marketing_roi_*_YYYY-MM-DD.json のうち、両方に無い日付を足す
    for f in sorted(os.listdir(DOC)):
        if re.match(r'^marketing_roi_\d{4}_\d{4}-\d\d-\d\d\.json$', f):
            for d in (D00, D10):
                dst = os.path.join(d, f)
                if not os.path.exists(dst):
                    acts.append(('NEW', os.path.join(DOC, f), dst, False, 'ROI 保存データ（新しい日付）'))
    # B. 2つのフォルダを突き合わせ
    def walk(base):
        out = {}
        for dp, dn, fn in os.walk(base):
            for f in fn:
                if f.startswith('~$') or f in ('Thumbs.db', 'Desktop.ini'):
                    continue
                p = os.path.join(dp, f)
                out[os.path.relpath(p, base)] = p
        return out
    a_files, b_files = walk(D00), walk(D10)
    planned = {(x[2]) for x in acts}
    for rel in sorted(set(a_files) | set(b_files)):
        if rel == 'README.md':
            continue
        pa, pb = a_files.get(rel), b_files.get(rel)
        for src, dst_dir, dst_exists, dst in ((pa, D10, pb is not None, os.path.join(D10, rel)), (pb, D00, pa is not None, os.path.join(D00, rel))):
            pass
        if pa and not pb:
            acts.append(('NEW', pa, os.path.join(D10, rel), False, '00_dataだけにある'))
        elif pb and not pa:
            if (not include_sa) and SA_WORK.match(os.path.basename(rel)):
                acts.append(('HOLD', pb, os.path.join(D00, rel), False, '個人情報を含む作業用ファイル。00_dataのREADMEに載っていないため写さない'))
            else:
                acts.append(('NEW', pb, os.path.join(D00, rel), False, '10_dataだけにある'))
        elif pa and pb and not same(pa, pb):
            if os.path.join(D00, rel) in planned or os.path.join(D10, rel) in planned:
                continue  # Aで扱い済み
            if mt(pa) > mt(pb) + 1:
                acts.append(('UPDATE', pa, pb, True, '00_dataの方が新しい（10_data %s → 00_data %s）' % (fmt(mt(pb)), fmt(mt(pa)))))
            elif mt(pb) > mt(pa) + 1:
                acts.append(('UPDATE', pb, pa, True, '10_dataの方が新しい（00_data %s → 10_data %s）' % (fmt(mt(pa)), fmt(mt(pb)))))
            else:
                acts.append(('CONFLICT', pa, pb, False, '更新日が同じなのに中身（サイズ）が違う'))
    return acts


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--include-sa-work', action='store_true')
    ap.add_argument('--report', default='')
    a = ap.parse_args()
    acts = plan(a.include_sa_work)
    stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
    bdir = os.path.join(ROOT, 'backup', 'data_sync_' + stamp)
    lines = []
    cnt = {}
    size = 0
    for kind, src, dst, bk, memo in acts:
        cnt[kind] = cnt.get(kind, 0) + 1
        if kind in ('NEW', 'UPDATE'):
            size += os.path.getsize(src)
        where = '00_data' if dst.startswith(D00) else ('10_data' if dst.startswith(D10) else '')
        lines.append('%-8s → %-7s %s　［%s］' % (kind, where, os.path.basename(dst or src), memo))
        if a.apply and kind in ('NEW', 'UPDATE'):
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            if bk and os.path.exists(dst):
                tag = '00_data' if dst.startswith(D00) else '10_data'
                bp = os.path.join(bdir, tag, os.path.relpath(dst, D00 if dst.startswith(D00) else D10))
                os.makedirs(os.path.dirname(bp), exist_ok=True)
                shutil.copy2(dst, bp)
            shutil.copy2(src, dst)
            if not same(src, dst):
                lines.append('  ！コピー後のサイズ・更新日が一致しない：' + dst)
    head = ['%s　件数：%s　写す容量：%.1f MB%s' % ('実行しました' if a.apply else '計画（書き込んでいません）', cnt, size / 1048576, '　控え：' + os.path.relpath(bdir, ROOT) if a.apply and cnt.get('UPDATE') else '')]
    text = '\n'.join(head + lines) + '\n'
    if a.report:
        open(a.report, 'w', encoding='utf-8').write(text)
    sys.stdout.buffer.write((head[0] + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
