# -*- coding: utf-8 -*-
"""URL・KW対応表（content_map.csv）と設計KW表（design_kw.csv）を、1つのExcelにまとめる（Excelのオンライン版で複数人が編集する用）。

- 出力：data/content_map/マーケティング本部｜コンテンツKW・URL対応表.xlsx
  シート：説明／URL・KW対応表（コラム・事例のページ別）／設計KW表（施策別）
- 見た目：見出しの固定・フィルタ・列幅・折り返し。人が書く列（メインKW・サブKW など）は薄い黄色、訪問KW（Search Console）の列は薄い青。
- 数式・マクロは使わない（オンライン版で開ける形）。URLはクリックで開く。
- 注意：このExcelを作った後は、Excelが「正」。CSVを再生成するスクリプト（build_*.py・fill_kw_from_gsc.py）を再実行すると、Excelでの修正とずれる。

使い方：C:\\work\\anaconda_install\\python.exe -I ai_analysis\\export_content_xlsx.py
"""
import os, sys, csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
D = os.path.join(ROOT, 'data', 'content_map')
OUT = os.path.join(D, 'マーケティング本部｜コンテンツKW・URL対応表.xlsx')

HEAD = PatternFill('solid', fgColor='358E94')
EDIT = PatternFill('solid', fgColor='FFF4CC')   # 人が書く列
VISIT = PatternFill('solid', fgColor='DDEBF7')  # 訪問KW（Search Console）
HEAD_EDIT = PatternFill('solid', fgColor='B8860B')
HEAD_VISIT = PatternFill('solid', fgColor='2F6EA5')
THIN = Side(style='thin', color='D0D0D0')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WIDTH = {'事業': 7, '種類': 9, 'コラムNo': 8, '事例の会社': 18, '施策No': 12, '施策の内容': 42, '施策の公開日': 12, '校了原稿のタイトル': 36, 'ページのタイトル': 36,
         'URL': 46, 'ページの公開日': 12, '照合の確度': 9, '照合の根拠': 30, 'メインKW': 22, 'サブKW': 24, 'KWの出典': 30, 'Backlog': 14, 'チェック': 7,
         '訪問KW（SC上位1位）': 22, '訪問KWのクリック数': 10, '訪問KWの表示回数': 10, '訪問KWの平均順位': 10, '訪問KW上位3語': 50, '訪問KW直近90日の上位': 34, 'SC取得期間': 34,
         '施策内容': 42, '公開日': 11, '状態': 8, 'No（コラム／メルマガ／WP）': 10, '設計メインKW': 24, '設計サブKW': 30, '出典': 36, '他の資料のKW': 30,
         '推定候補のKW（確度低）': 36, '要確認': 36}
EDIT_COLS = {'メインKW', 'サブKW', 'KWの出典', 'チェック', '設計メインKW', '設計サブKW'}
LONG = {'施策の内容', '校了原稿のタイトル', 'ページのタイトル', '照合の根拠', 'KWの出典', '訪問KW上位3語', '訪問KW直近90日の上位', 'SC取得期間', '施策内容', '出典',
        '他の資料のKW', '推定候補のKW（確度低）', '要確認', 'メインKW', 'サブKW', '設計メインKW', '設計サブKW'}
NUMERIC = {'訪問KWのクリック数', '訪問KWの表示回数', '訪問KWの平均順位'}


def read(name):
    raw = open(os.path.join(D, name), 'rb').read().decode('utf-8-sig')
    rd = list(csv.reader(raw.splitlines(True)))
    return rd[0], rd[1:]


def sheet(wb, title, head, body, freeze_cols, url_col=None):
    ws = wb.create_sheet(title)
    ws.append(head)
    for r in body:
        r = r + [''] * (len(head) - len(r))
        row = []
        for h, v in zip(head, r):
            if h in NUMERIC and v.strip():
                try:
                    v = float(v) if '.' in v else int(v)
                except ValueError:
                    pass
            row.append(v)
        ws.append(row)
    for ci, h in enumerate(head, 1):
        c = ws.cell(row=1, column=ci)
        is_visit = h.startswith('訪問KW') or h == 'SC取得期間'
        c.fill = HEAD_VISIT if is_visit else (HEAD_EDIT if h in EDIT_COLS else HEAD)
        c.font = Font(bold=True, color='FFFFFF')
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        c.border = BORDER
        ws.column_dimensions[get_column_letter(ci)].width = WIDTH.get(h, 14)
    ws.row_dimensions[1].height = 34
    for ri in range(2, ws.max_row + 1):
        for ci, h in enumerate(head, 1):
            c = ws.cell(row=ri, column=ci)
            c.border = BORDER
            c.alignment = Alignment(wrap_text=h in LONG, vertical='top')
            if h in EDIT_COLS:
                c.fill = EDIT
            elif h.startswith('訪問KW') or h == 'SC取得期間':
                c.fill = VISIT
            if h == 'URL' and isinstance(c.value, str) and c.value.startswith('http'):
                c.hyperlink = c.value
                c.font = Font(color='0563C1', underline='single')
    ws.freeze_panes = ws.cell(row=2, column=freeze_cols + 1)
    ws.auto_filter.ref = 'A1:%s%d' % (get_column_letter(len(head)), ws.max_row)
    return ws


def main():
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = '説明'
    lines = [
        ('マーケティング本部｜コンテンツKW・URL対応表', True),
        ('作成：2026-12-01（Claude Code が、対応表 content_map.csv と設計KW表 design_kw.csv から作成）。Excelのオンライン版で、複数人で編集する用。', False),
        ('', False),
        ('■ シート', True),
        ('・URL・KW対応表：コラム・事例のページ別（URL・公開日・設計KW・訪問KW）。1行＝1ページ。', False),
        ('・設計KW表：施策別（コラム・メルマガ・実績事例・WP）の設計KW。1行＝1施策（施策管理表の施策No）。', False),
        ('', False),
        ('■ 設計KWと訪問KW（別のもの）', True),
        ('・設計KW（黄色の列）＝施策を始めるときに「この語で見つけてほしい」と決めた狙いの検索語。人が書く／KW設計の資料・校了原稿から転記。', False),
        ('・訪問KW（青色の列）＝実際にその語で表示・クリックされた結果。Search Console の実績（2025-08〜2026-11）から機械が出したもの。指名検索（オンワード・ラフィーリア等）は除く。', False),
        ('・本来は、設計KWと訪問KWが合っているかを見る（合わなければ、本文やKWの見直し）。訪問KWを設計KWの欄に入れない。', False),
        ('', False),
        ('■ 設計KWの出どころ・注意', True),
        ('・出典：校了原稿（docx）／コンテンツKW設計（Excel）／対応表。2026年度のメルマガ・事例は、設計KWの記録がほとんど見つかっていない（空欄は「未設定」または「記録が見つからない」）。', False),
        ('・設計KW表の「照合の確度」：高＝番号とタイトルが一致／中＝タイトルが似ている／空欄＝設計KWなし。「推定候補のKW（確度低）」と「要確認」は、確認してから設計KWの欄に移す。', False),
        ('・URL・KW対応表の「照合の確度」は、施策とページの対応の確かさ（高・中・施策なし・未照合）。「チェック」列の★は部内MTG用の目印。', False),
        ('', False),
        ('■ 編集のしかた', True),
        ('・同時に編集してよい。同じ行を同時に直さない（先に直した人を優先）。黄色の列と「チェック」を直す。URL・公開日・訪問KWは、機械が出した値なので原則直さない。', False),
        ('・行の追加・並べ替え・フィルタは自由。ただし見出しの名前と列の順番は変えない（後でClaude Codeが読み込む）。', False),
        ('・このExcelが「正」。元のCSV（手元・Box の data\\content_map）は、これ以降は更新しない。', False),
    ]
    for i, (t, b) in enumerate(lines, 1):
        c = ws0.cell(row=i, column=1, value=t)
        c.font = Font(bold=b, size=14 if i == 1 else 11)
        c.alignment = Alignment(wrap_text=True, vertical='top')
    ws0.column_dimensions['A'].width = 120
    h1, b1 = read('content_map.csv')
    sheet(wb, 'URL・KW対応表', h1, b1, 5, 'URL')
    h2, b2 = read('design_kw.csv')
    sheet(wb, '設計KW表', h2, b2, 3)
    wb.save(OUT)
    sys.stdout.buffer.write(('保存：%s（対応表%d行／設計KW表%d行）\n' % (os.path.relpath(OUT, ROOT), len(b1), len(b2))).encode('utf-8'))


if __name__ == '__main__':
    main()
