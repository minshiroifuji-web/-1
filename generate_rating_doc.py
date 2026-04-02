"""
在宅専門薬局 評価制度ドキュメント生成スクリプト
YOIファーマシー株式会社 みんなの薬局 白井冨士店
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy


# ===== カラー定数 =====
GREEN_DARK  = RGBColor(0x2d, 0x6e, 0x2d)
GREEN_LIGHT = RGBColor(0xe8, 0xf5, 0xe9)
ORANGE      = RGBColor(0xe8, 0x92, 0x0a)
WHITE       = RGBColor(0xff, 0xff, 0xff)
GRAY_LIGHT  = RGBColor(0xf5, 0xf5, 0xf5)
GRAY_MID    = RGBColor(0xcc, 0xcc, 0xcc)
TEXT_DARK   = RGBColor(0x1a, 0x1a, 0x1a)


def set_cell_bg(cell, color: RGBColor):
    """セルの背景色を設定する"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    hex_color = f"{color[0]:02X}{color[1]:02X}{color[2]:02X}"
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)


def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    """セルのボーダーを設定する"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if val:
            el = OxmlElement(f'w:{side}')
            el.set(qn('w:val'), val.get('val', 'single'))
            el.set(qn('w:sz'), str(val.get('sz', 4)))
            el.set(qn('w:color'), val.get('color', '000000'))
            tcBorders.append(el)
    tcPr.append(tcBorders)


def add_run(para, text, bold=False, size=10.5, color=None, italic=False):
    run = para.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    return run


def set_para_space(para, before=0, after=0):
    para.paragraph_format.space_before = Pt(before)
    para.paragraph_format.space_after = Pt(after)


# ===== ドキュメント生成 =====
doc = Document()

# ページ設定
section = doc.sections[0]
section.page_width  = Cm(21.0)
section.page_height = Cm(29.7)
section.top_margin    = Cm(2.0)
section.bottom_margin = Cm(2.0)
section.left_margin   = Cm(2.5)
section.right_margin  = Cm(2.5)


# --------- ヘッダー部：タイトル ---------
header_table = doc.add_table(rows=1, cols=1)
header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr_cell = header_table.cell(0, 0)
set_cell_bg(hdr_cell, GREEN_DARK)

hdr_p = hdr_cell.paragraphs[0]
hdr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_para_space(hdr_p, before=6, after=2)
add_run(hdr_p, "YOIファーマシー株式会社　みんなの薬局 白井冨士店", bold=False, size=9, color=WHITE)
hdr_p2 = hdr_cell.add_paragraph()
hdr_p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_para_space(hdr_p2, before=2, after=6)
add_run(hdr_p2, "在宅専門薬局　サービス評価シート", bold=True, size=18, color=WHITE)

# オレンジ区切りライン
accent_table = doc.add_table(rows=1, cols=1)
accent_cell = accent_table.cell(0, 0)
set_cell_bg(accent_cell, ORANGE)
accent_cell.paragraphs[0].paragraph_format.space_before = Pt(3)
accent_cell.paragraphs[0].paragraph_format.space_after = Pt(3)

doc.add_paragraph()

# --------- 基本情報 ---------
info_heading = doc.add_paragraph()
set_para_space(info_heading, before=4, after=4)
add_run(info_heading, "■ 基本情報", bold=True, size=12, color=GREEN_DARK)

info_table = doc.add_table(rows=3, cols=4)
info_table.style = 'Table Grid'
labels = [
    ("評価日",       "　　　年　　月　　日"),
    ("評価者（施設名）", ""),
    ("担当薬剤師名",   ""),
    ("利用者数（概算）", "　　　名"),
    ("評価期間",      "　　　年　　月　～　　　年　　月"),
    ("次回評価予定日", "　　　年　　月　　日"),
]
row_idx = 0
col_idx = 0
for i, (lbl, val) in enumerate(labels):
    row = info_table.rows[row_idx]
    lbl_cell = row.cells[col_idx]
    val_cell = row.cells[col_idx + 1]
    set_cell_bg(lbl_cell, GREEN_LIGHT)

    lbl_p = lbl_cell.paragraphs[0]
    lbl_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_run(lbl_p, lbl, bold=True, size=9.5, color=GREEN_DARK)

    val_p = val_cell.paragraphs[0]
    add_run(val_p, val, size=9.5)

    col_idx += 2
    if col_idx >= 4:
        col_idx = 0
        row_idx += 1

doc.add_paragraph()

# --------- 評価基準の説明 ---------
scale_heading = doc.add_paragraph()
set_para_space(scale_heading, before=4, after=4)
add_run(scale_heading, "■ 評価基準", bold=True, size=12, color=GREEN_DARK)

scale_table = doc.add_table(rows=2, cols=5)
scale_table.style = 'Table Grid'
scale_table.alignment = WD_TABLE_ALIGNMENT.CENTER

scores  = ["5", "4", "3", "2", "1"]
descs   = ["非常に満足", "満足", "普通", "やや不満", "不満"]
colors  = [
    RGBColor(0x1b, 0x5e, 0x20),
    GREEN_DARK,
    RGBColor(0x55, 0x8b, 0x2f),
    RGBColor(0xe6, 0x5c, 0x00),
    RGBColor(0xc6, 0x28, 0x28),
]

for i, (s, d, c) in enumerate(zip(scores, descs, colors)):
    sc = scale_table.cell(0, i)
    dc = scale_table.cell(1, i)
    set_cell_bg(sc, c)
    sp = sc.paragraphs[0]
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(sp, s, bold=True, size=14, color=WHITE)

    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(dp, d, size=9)

doc.add_paragraph()

# --------- 評価カテゴリ（メインテーブル） ---------
eval_heading = doc.add_paragraph()
set_para_space(eval_heading, before=4, after=4)
add_run(eval_heading, "■ サービス評価項目", bold=True, size=12, color=GREEN_DARK)

categories = [
    {
        "no": "Ⅰ",
        "title": "調剤・薬剤管理の正確性",
        "items": [
            ("調剤ミス・誤薬の発生が少ない",),
            ("服薬時点毎・フロア毎の仕分けが正確である",),
            ("頓服薬・麻薬・冷所保管薬の管理が適切である",),
            ("一包化・粉砕等の特殊調剤に適切に対応している",),
        ],
    },
    {
        "no": "Ⅱ",
        "title": "納品・配送サービス",
        "items": [
            ("決められた時間・曜日に安定して納品される",),
            ("緊急時・休日・夜間の対応が迅速である",),
            ("納品書・管理記録の書類が分かりやすい",),
            ("薬の不足・過剰発生時に速やかに対応する",),
        ],
    },
    {
        "no": "Ⅲ",
        "title": "医療・介護スタッフとの連携",
        "items": [
            ("医師・看護師との処方調整がスムーズである",),
            ("ケアマネージャー・介護職員との情報共有が適切である",),
            ("カンファレンス・担当者会議への参加・協力がある",),
            ("副作用・相互作用の情報提供が迅速・丁寧である",),
        ],
    },
    {
        "no": "Ⅳ",
        "title": "在宅訪問・薬剤師業務",
        "items": [
            ("薬剤師による定期的な在宅訪問が実施されている",),
            ("服薬指導・服薬管理の指導が分かりやすい",),
            ("残薬確認・整理が適切に行われている",),
            ("在宅患者の状態変化に気づき報告している",),
        ],
    },
    {
        "no": "Ⅴ",
        "title": "患者・家族への対応",
        "items": [
            ("患者様・ご家族への説明が丁寧である",),
            ("患者様・ご家族の相談・質問に親切に対応している",),
            ("薬代の請求・引き落とし手続きが分かりやすい",),
        ],
    },
    {
        "no": "Ⅵ",
        "title": "総合・その他",
        "items": [
            ("スタッフの接遇・言葉遣いが適切である",),
            ("苦情・要望への対応が迅速・誠実である",),
            ("感染対策・衛生管理が徹底されている",),
        ],
    },
]

# テーブルヘッダー
num_score_cols = 5
eval_table = doc.add_table(
    rows=1 + sum(1 + len(c["items"]) for c in categories),
    cols=4 + num_score_cols + 1
)
eval_table.style = 'Table Grid'

# 列幅設定（大まかな割合）
col_widths = [Cm(0.8), Cm(4.5), Cm(7.5), Cm(0.6),
              Cm(0.6), Cm(0.6), Cm(0.6), Cm(0.6),
              Cm(3.5)]
for i, w in enumerate(col_widths):
    for row in eval_table.rows:
        row.cells[i].width = w

# ヘッダー行
header_cells = eval_table.rows[0].cells
header_data = [
    ("No.", GREEN_DARK, WHITE),
    ("カテゴリ", GREEN_DARK, WHITE),
    ("評価項目", GREEN_DARK, WHITE),
    ("重", GREEN_DARK, WHITE),
    ("5", GREEN_DARK, WHITE),
    ("4", GREEN_DARK, WHITE),
    ("3", GREEN_DARK, WHITE),
    ("2", GREEN_DARK, WHITE),
    ("1", GREEN_DARK, WHITE),
    ("コメント・特記事項", GREEN_DARK, WHITE),
]
for i, (txt, bg, fg) in enumerate(header_data):
    c = header_cells[i]
    set_cell_bg(c, bg)
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, txt, bold=True, size=9, color=fg)

# データ行
row_i = 1
for cat in categories:
    # カテゴリ行（見出し）
    cat_cells = eval_table.rows[row_i].cells
    set_cell_bg(cat_cells[0], GREEN_LIGHT)
    set_cell_bg(cat_cells[1], GREEN_LIGHT)
    # No列とカテゴリ列を結合
    merged = cat_cells[0].merge(cat_cells[1])
    mp = merged.paragraphs[0]
    mp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_run(mp, f"{cat['no']}　{cat['title']}", bold=True, size=10, color=GREEN_DARK)
    # 残りのセルも色付け
    for ci in range(2, 10):
        set_cell_bg(cat_cells[ci], GREEN_LIGHT)
    row_i += 1

    # 項目行
    for item in cat["items"]:
        item_cells = eval_table.rows[row_i].cells
        # No（空）
        # カテゴリ（空）
        # 項目名
        ip = item_cells[2].paragraphs[0]
        add_run(ip, item[0], size=9)
        # 重要度（空欄）
        item_cells[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(item_cells[3].paragraphs[0], "", size=9)
        # スコア列（チェック欄）
        for ci in range(4, 9):
            cp = item_cells[ci].paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_run(cp, "☐", size=9)
        # コメント列（空）
        row_i += 1

doc.add_paragraph()

# --------- 重要度の凡例 ---------
legend_p = doc.add_paragraph()
set_para_space(legend_p, before=2, after=2)
add_run(legend_p, "※ 重要度：", bold=True, size=9, color=GREEN_DARK)
add_run(legend_p, "◎ = 特に重要　○ = 重要　△ = 参考", size=9)

doc.add_paragraph()

# --------- 総合評価 ---------
sum_heading = doc.add_paragraph()
set_para_space(sum_heading, before=6, after=4)
add_run(sum_heading, "■ 総合評価・総括コメント", bold=True, size=12, color=GREEN_DARK)

sum_table = doc.add_table(rows=4, cols=2)
sum_table.style = 'Table Grid'
sum_labels = [
    ("総合スコア（合計点 / 満点）",  "　　　点 ／　　　点"),
    ("総合評価（A～E）",            "　　　（A:優秀 B:良好 C:標準 D:要改善 E:不可）"),
    ("施設側の総括コメント",          "\n\n\n"),
    ("薬局側の改善アクション",        "\n\n\n"),
]
for i, (lbl, val) in enumerate(sum_labels):
    lc = sum_table.cell(i, 0)
    vc = sum_table.cell(i, 1)
    set_cell_bg(lc, GREEN_LIGHT)
    lp = lc.paragraphs[0]
    add_run(lp, lbl, bold=True, size=9.5, color=GREEN_DARK)
    vp = vc.paragraphs[0]
    add_run(vp, val, size=9.5)

doc.add_paragraph()

# --------- 改善計画 ---------
action_heading = doc.add_paragraph()
set_para_space(action_heading, before=6, after=4)
add_run(action_heading, "■ 改善計画・アクションプラン", bold=True, size=12, color=GREEN_DARK)

action_table = doc.add_table(rows=6, cols=5)
action_table.style = 'Table Grid'
action_headers = ["No.", "課題・改善点", "具体的対策", "担当者", "完了期限"]
action_widths  = [Cm(0.8), Cm(5.0), Cm(6.0), Cm(2.5), Cm(2.5)]

for i, (h, w) in enumerate(zip(action_headers, action_widths)):
    c = action_table.cell(0, i)
    set_cell_bg(c, GREEN_DARK)
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, h, bold=True, size=9, color=WHITE)
    for row in action_table.rows:
        row.cells[i].width = w

for r in range(1, 6):
    action_table.cell(r, 0).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(action_table.cell(r, 0).paragraphs[0], str(r), size=9)

doc.add_paragraph()

# --------- 署名欄 ---------
sign_heading = doc.add_paragraph()
set_para_space(sign_heading, before=6, after=4)
add_run(sign_heading, "■ 確認署名", bold=True, size=12, color=GREEN_DARK)

sign_table = doc.add_table(rows=2, cols=4)
sign_table.style = 'Table Grid'
sign_headers = ["施設責任者", "施設担当者", "担当薬剤師", "薬局管理者"]
for i, h in enumerate(sign_headers):
    hc = sign_table.cell(0, i)
    set_cell_bg(hc, GREEN_LIGHT)
    hp = hc.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(hp, h, bold=True, size=9.5, color=GREEN_DARK)
    vc = sign_table.cell(1, i)
    vp = vc.paragraphs[0]
    vp.paragraph_format.space_before = Pt(24)
    vp.paragraph_format.space_after  = Pt(4)

doc.add_paragraph()

# --------- フッター ---------
footer_table = doc.add_table(rows=1, cols=1)
footer_cell = footer_table.cell(0, 0)
set_cell_bg(footer_cell, GREEN_DARK)
fp = footer_cell.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_para_space(fp, before=4, after=4)
add_run(fp, "YOIファーマシー株式会社　みんなの薬局 白井冨士店　｜　〒270-1415 千葉県白井市冨士118-4　｜　TEL: 047-497-8744",
        size=8, color=WHITE)

# ===== 保存 =====
output_path = "/home/user/-1/在宅専門薬局_サービス評価シート.docx"
doc.save(output_path)
print(f"✅ ドキュメントを生成しました: {output_path}")
