# -*- coding: utf-8 -*-
r"""候補の「元施策」の洗い出し結果をWordにまとめる（確認資料）。
入力：ai_analysis/parent_links/proposals_<事業>.json（洗い出し結果）、data/candidates/candidates_*.json（候補）、
      施策の内容は --shisaku-dir（in_<事業>.json のあるフォルダ。作業用。個人名・顧客名・URLなし）から読む
使い方：C:\work\anaconda_install\python.exe -I ai_analysis\make_parent_links_docx.py <in_*.json のフォルダ> <出力.docx>
標準ライブラリだけで .docx を組み立てる。体裁は make_result_docx.py と同じ。
"""
import sys, os, json, glob, zipfile, re
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
FONT = 'Meiryo'
TITLE_TEXT = '候補の元施策 確認資料'
SRC_DIR = sys.argv[1]
OUT = sys.argv[2]


def rpr(size=21, bold=False, color=None):
    s = f'<w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:eastAsia="{FONT}" w:cs="{FONT}"/>'
    if bold:
        s += '<w:b/>'
    if color:
        s += f'<w:color w:val="{color}"/>'
    return s + f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr>'


def runs(text, size=21, color=None, bold=False):
    out = ''
    for part in re.split(r'(\*\*[^*]+\*\*)', text):
        if not part:
            continue
        b = bold
        if part.startswith('**'):
            part, b = part[2:-2], True
        out += f'<w:r>{rpr(size, b, color)}<w:t xml:space="preserve">{escape(part)}</w:t></w:r>'
    return out


def P(text, size=21, color=None, after=100, bold=False):
    return f'<w:p><w:pPr><w:spacing w:after="{after}"/></w:pPr>{runs(text, size, color, bold)}</w:p>'


def H(level, text):
    return f'<w:p><w:pPr><w:pStyle w:val="Heading{level}"/></w:pPr><w:r>{rpr(30 if level == 1 else 24, True, "1F3A5F" if level == 1 else "2F5597")}<w:t>{escape(text)}</w:t></w:r></w:p>'


def TITLE(text):
    return f'<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r>{rpr(40, True, "1F3A5F")}<w:t>{escape(text)}</w:t></w:r></w:p>'


def B(text):
    return f'<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:after="60"/></w:pPr>{runs(text, 21)}</w:p>'


def cell(text, w, head=False, fill=None, size=18):
    shd = ''
    if head:
        shd = '<w:shd w:val="clear" w:color="auto" w:fill="1F3A5F"/>'
    elif fill:
        shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>'
    paras = ''.join(f'<w:p><w:pPr><w:spacing w:after="30"/></w:pPr>{runs(l, size, "FFFFFF" if head else None, head)}</w:p>' for l in str(text).split('\n'))
    return (f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{shd}'
            f'<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar></w:tcPr>{paras}</w:tc>')


def table(widths, head, rows, size=18, fills=None):
    tw = sum(widths)
    b = ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>' for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    x = (f'<w:tbl><w:tblPr><w:tblW w:w="{tw}" w:type="dxa"/><w:tblBorders>{b}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>'
         '<w:tblGrid>' + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>')
    x += '<w:tr><w:trPr><w:tblHeader/></w:trPr>' + ''.join(cell(h, widths[i], head=True, size=size) for i, h in enumerate(head)) + '</w:tr>'
    for ri, r in enumerate(rows):
        f0 = fills[ri] if fills else None
        x += '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + ''.join(cell(c, widths[i], fill=(f0 if i == 2 else None), size=size) for i, c in enumerate(r)) + '</w:tr>'
    return x + '</w:tbl>' + '<w:p><w:pPr><w:spacing w:after="120"/></w:pPr></w:p>'


def trunc(t, n):
    t = re.sub(r'\s+', ' ', str(t or '')).strip()
    return t if len(t) <= n else t[:n] + '…'


# ---------------------------------------------------------------- 読み込み
cands = {}
for f in sorted(glob.glob(os.path.join(ROOT, 'data', 'candidates', 'candidates_*.json'))):
    for c in json.load(open(f, encoding='utf-8'))['candidates']:
        cands[c['originId']] = c
props = {}
for f in sorted(glob.glob(os.path.join(HERE, 'parent_links', 'proposals_*.json'))):
    j = json.load(open(f, encoding='utf-8'))
    props[j['biz']] = j['results']
shisaku = {}
for biz in ['UN', 'SCH', 'MED', 'IS']:
    p = os.path.join(SRC_DIR, 'in_%s.json' % biz)
    if os.path.exists(p):
        d = json.load(open(p, encoding='utf-8'))
        m = {}
        for s in d['shisaku']:
            m.setdefault(s['no'], []).append(s)
        shisaku[biz] = m

ORDER = ['IS', 'SCH', 'MED', 'UN', 'SC']
NAMES = {'IS': 'IS（インサイトセールス）', 'SCH': 'SCH（スクール・学生服）', 'MED': 'MED（メディカルウェア）', 'UN': 'UN（企業ユニフォーム）', 'SC': 'SC（スペースクリエイト）'}
FILL = {'元施策あり': 'E2F0D9', '起点': 'FFF2CC'}

stat = {}
for biz, rs in props.items():
    ok = [r for r in rs if r['verdict'] == '元施策あり']
    stat[biz] = {'n': len(rs), 'link': len(ok), 'start': len(rs) - len(ok),
                 'multi': sum(1 for r in ok if len(r.get('links', [])) >= 2),
                 'strong': sum(1 for r in ok if any(l['strength'] == '強' for l in r.get('links', [])))}
sc_n = sum(1 for c in cands.values() if c['biz'] == 'SC')
tot = sum(v['n'] for v in stat.values()) + sc_n

body = []
a = body.append
a(TITLE(TITLE_TEXT))
a(P('作成：2026-11-26 ／ 状態：AI（Claude）が、候補ごとに過去の施策から「元施策」を洗い出した結果です。**反映は未実施。中島さんの確認待ちです。**', color='555555'))

a(H(1, '1. 結論'))
a(P(f'候補{tot}件を、過去の施策（施策管理表の正本・本日時点）と突き合わせました。'))
rows = []
for biz in ORDER:
    if biz == 'SC':
        rows.append([NAMES['SC'], str(sc_n), '0', str(sc_n), '—', 'SCは施策管理表にシートがなく、過去の施策がありません。全件が起点です。'])
    elif biz in stat:
        s = stat[biz]
        rows.append([NAMES[biz], str(s['n']), str(s['link']), str(s['start']), str(s['multi']), '元施策が2件以上ある候補：%d件／「強」を含む候補：%d件' % (s['multi'], s['strong'])])
a(table([2900, 1200, 1500, 1200, 1700, 6070], ['事業', '候補', '元施策あり', '起点', '元施策が複数', '補足'], rows))

a(H(1, '2. 見方'))
for t in [
    '**元施策**：候補が、過去の施策の結果を見て「続き・改善・横展開・次のステップ」として出てきたとき、その過去の施策。複数あってもよい（複数の施策の結果が1つの候補につながる場合）。',
    '**強**：候補の文中に「施策No.xxxの次のステップ」などと明記されている、または同じコンテンツ・シリーズの続きとして明確につながる。 **中**：同じ対象・テーマで、候補が過去施策の改善・続きと読める。',
    '**起点**：元施策が見つからない候補。新しく始めるPDCAとして扱います（探して見つからなかったことを理由に書いています）。',
    '**注意**：元施策に選べるのは、施策Noのある過去の施策だけです。状態「中止」の施策は元施策にしていません。',
]:
    a(B(t))

for i, biz in enumerate(ORDER):
    a(H(1, f'{3 + i}. {NAMES[biz]}'))
    if biz == 'SC':
        a(P(f'SCの候補{sc_n}件は、過去の施策がないため、すべて「起点」です（サイトが制作中で未公開のため）。'))
        continue
    rs = props.get(biz)
    if not rs:
        a(P('洗い出し結果がありません。'))
        continue
    rows, fills = [], []
    for r in rs:
        c = cands.get(r['originId'], {})
        lk = r.get('links', [])
        if lk:
            # 元施策の状態・公開日（正本の記載）を、1件ずつ添える。見つからない番号は注意に出す
            parts, extra = [], []
            for l in lk:
                m = shisaku.get(biz, {}).get(str(l['no']))
                t = '**No.%s**（%s）%s' % (l['no'], l['strength'], l.get('srcSummary', ''))
                if not m:
                    extra.append('No.%s は施策管理表に見つかりません' % l['no'])
                else:
                    s0 = m[0]
                    t += '\n　状態：%s／公開日：%s' % (s0.get('状態') or '（空）', s0.get('公開日') or '—')
                parts.append(t)
            ltxt = '\n'.join(parts)
            rtxt = '\n'.join('・' + l.get('reason', '') for l in lk)
            if extra:
                r['caution'] = '\n'.join([r.get('caution', '')] + extra).strip()
        else:
            ltxt = '（元施策なし）'
            rtxt = r.get('startReason', '')
        refs = r.get('refs', [])
        if refs:
            rtxt += ('\n' if rtxt else '') + '参考：' + '／'.join('No.%s %s' % (x['no'], x.get('note', '')) for x in refs)
        note = '\n'.join(x for x in [('既存の入力：' + r['existingCheck']) if r.get('existingCheck') else '', r.get('caution', '')] if x)
        rows.append([r['originId'].replace('AI-%s-20261125-' % biz, ''), trunc(c.get('naiyo'), 60), r['verdict'], ltxt, rtxt, note or '—'])
        fills.append(FILL.get(r['verdict']))
    a(table([900, 3400, 1100, 3300, 4100, 1770], ['候補', '候補の内容', '判定', '元施策', '理由', '注意・既存の確認'], rows, fills=fills))

n = 3 + len(ORDER)
a(H(1, f'{n}. 確認したいこと・次の手順'))
a(table([6200, 8370], ['確認していただきたいこと', '補足'], [
    ['各候補の判定（元施策あり／起点）と、元施策の選び方が合っているか', '表の「元施策」を見て、違うものは教えてください。アプリの「🔗 PDCA整理」でも、1件ずつ付け替えられます。'],
    ['「強」「中」の線引き', '「中」は同じテーマの続きと読める程度です。反映するのを「強」だけにするか、「中」も含めるかを決めてください。'],
]))
a(P('次の手順：承認をいただいたら、候補ファイル（data/candidates）の「元施策No」に反映します（人が手を付けていない候補は、アプリを開いたときに自動で更新されます）。反映後も、元施策の「確認済み」は、中島さんがアプリの「🔗 PDCA整理」で付けます。'))

footer_xml = (f'<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
              f'<w:r>{rpr(16, False, "777777")}<w:t xml:space="preserve">{TITLE_TEXT}　</w:t></w:r>'
              f'<w:r>{rpr(16, False, "777777")}<w:fldChar w:fldCharType="begin"/></w:r><w:r>{rpr(16, False, "777777")}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
              f'<w:r>{rpr(16, False, "777777")}<w:fldChar w:fldCharType="separate"/></w:r><w:r>{rpr(16, False, "777777")}<w:t>1</w:t></w:r><w:r>{rpr(16, False, "777777")}<w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>' + ''.join(body) +
            '<w:sectPr><w:footerReference w:type="default" r:id="rId3"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
            '<w:pgMar w:top="1000" w:right="1134" w:bottom="1000" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>')

styles = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:eastAsia="{FONT}" w:cs="{FONT}"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="ja-JP" w:eastAsia="ja-JP"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3A5F"/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="320" w:after="140"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3A5F"/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="220" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5597"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
</w:styles>'''

numbering = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="540" w:hanging="270"/></w:pPr></w:lvl></w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'''

content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'''
rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'''
doc_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>'''
core = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>{TITLE_TEXT}</dc:title><dc:creator>KPI-PDCA</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">2026-11-26T00:00:00Z</dcterms:created></cp:coreProperties>'''

with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', content_types)
    z.writestr('_rels/.rels', rels)
    z.writestr('word/document.xml', document)
    z.writestr('word/styles.xml', styles)
    z.writestr('word/numbering.xml', numbering)
    z.writestr('word/footer1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + footer_xml)
    z.writestr('word/_rels/document.xml.rels', doc_rels)
    z.writestr('docProps/core.xml', core)
print('written', OUT)
