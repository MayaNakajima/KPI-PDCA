# -*- coding: utf-8 -*-
"""校了原稿（Box\\【外部】マーケティング本部\\校了原稿）の docx から、「キーワード」「KW」を含む行を拾って JSON に書く（読むだけ）。

- 対象：<事業>\\コラム／メルマガ／事例（実績事例）の .docx（事例の .rtf は文字だけ取り出す）。ファイル名は「<種類>｜<No>｜<タイトル>」。
- 出力：data/content_map/draft_kw_raw.json（git管理外）。ファイル名・No・タイトル・KWらしい行・冒頭の本文（確認用）。
- 【外部】フォルダには書き戻さない。個人情報は取らない（KWを含む行と冒頭だけ）。
使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\extract_kw_from_drafts.py
"""
import os, re, sys, json, zipfile
import xml.etree.ElementTree as ET

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE = os.path.join(os.path.expanduser('~'), 'Box', '【外部】マーケティング本部', '校了原稿')
OUT = os.path.join(ROOT, 'data', 'content_map', 'draft_kw_raw.json')
BIZ = {'企業ユニフォーム': 'UN', '学生服': 'SCH', 'メディカル': 'MED', 'インサイトセールス': 'IS'}
KINDS = ['コラム', 'メルマガ', '事例', '実績事例']
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
KWPAT = re.compile(r'(キーワード|KW|ＫＷ|検索ワード|検索クエリ|狙い)', re.I)


def docx_lines(path):
    """docx の本文を段落ごとの文字列にする（表のセルも含む）"""
    try:
        z = zipfile.ZipFile(path)
        root = ET.fromstring(z.read('word/document.xml'))
    except Exception as e:
        return None
    lines = []
    for p in root.iter(W + 'p'):
        t = ''.join(x.text or '' for x in p.iter(W + 't')).strip()
        if t:
            lines.append(t)
    return lines


def rtf_lines(path):
    raw = open(path, 'rb').read()
    for enc in ('cp932', 'utf-8'):
        try:
            s = raw.decode(enc, errors='ignore')
            break
        except Exception:
            s = ''
    s = re.sub(r"\\'([0-9a-f]{2})", lambda m: bytes([int(m.group(1), 16)]).decode('cp932', errors='ignore'), s)
    s = re.sub(r'\\u(-?\d+)\??', lambda m: chr(int(m.group(1)) % 65536), s)
    s = re.sub(r'\\par[d]?', '\n', s)
    s = re.sub(r'\\[a-z]+-?\d* ?|[{}]', '', s)
    return [x.strip() for x in s.split('\n') if x.strip()]


def main():
    out = []
    for bdir, biz in BIZ.items():
        for kind in KINDS:
            d = os.path.join(BASE, bdir, kind)
            if not os.path.isdir(d):
                continue
            for f in sorted(os.listdir(d)):
                p = os.path.join(d, f)
                if not os.path.isfile(p) or f.startswith('~$'):
                    continue
                ext = f.rsplit('.', 1)[-1].lower()
                if ext not in ('docx', 'rtf'):
                    continue
                m = re.match(r'^(.+?)[｜|](\d+)[｜|](.*)\.\w+$', f)
                lines = docx_lines(p) if ext == 'docx' else rtf_lines(p)
                if lines is None:
                    out.append({'biz': biz, 'kind': kind, 'file': f, 'error': '読めない'})
                    continue
                kwl = [l[:300] for l in lines if KWPAT.search(l)]
                ctx = [[lines[i][:200]] + [x[:200] for x in lines[i + 1:i + 5]] for i in range(len(lines)) if KWPAT.search(lines[i])][:12]
                out.append({'biz': biz, 'kind': kind, 'file': f, 'no': m.group(2) if m else None,
                            'title': m.group(3) if m else f, 'kwLines': kwl[:12], 'kwCtx': ctx, 'head': [l[:120] for l in lines[:6]], 'nLines': len(lines)})
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    json.dump(out, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    n = len(out)
    withkw = sum(1 for x in out if x.get('kwLines'))
    sys.stdout.buffer.write(('原稿 %d 件／KWらしい行あり %d 件 → %s\n' % (n, withkw, os.path.relpath(OUT, ROOT))).encode('utf-8'))


if __name__ == '__main__':
    main()
