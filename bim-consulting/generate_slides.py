"""BIM 0-1導入コンサルティング提案スライド生成スクリプト。
05_提案書テンプレート.md の内容をベースにPowerPointを生成する。
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---- カラーパレット（joint tech ブランドに合わせる） ----
NAVY_DARK = RGBColor(0x0F, 0x20, 0x35)
NAVY_MID = RGBColor(0x1A, 0x33, 0x52)
TEAL = RGBColor(0x0D, 0x94, 0x88)
TEAL_LIGHT = RGBColor(0x14, 0xB8, 0xA6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SLATE_800 = RGBColor(0x1E, 0x29, 0x3B)
SLATE_500 = RGBColor(0x64, 0x74, 0x8B)
SLATE_300 = RGBColor(0xCB, 0xD5, 0xE1)
BG_LIGHT = RGBColor(0xF8, 0xFA, 0xFC)
AMBER = RGBColor(0xF5, 0x9E, 0x0B)

FONT = "Yu Gothic"

CLIENT_NAME = "［クライアント名］"
COMPANY_NAME = "joint tech株式会社"
DATE_STR = "20XX年XX月XX日"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

SW, SH = prs.slide_width, prs.slide_height


def add_slide():
    return prs.slides.add_slide(BLANK)


def set_bg(slide, color):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = color


def add_rect(slide, l, t, w, h, color, line=False):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    if line:
        shp.line.color.rgb = color
        shp.line.width = Pt(0.5)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_text(slide, l, t, w, h, text, size=18, color=SLATE_800, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font=FONT, line_spacing=1.15,
             italic=False):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.line_spacing = line_spacing
        for run in p.runs:
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.italic = italic
            run.font.color.rgb = color
            run.font.name = font
    return tb


def add_bullets(slide, l, t, w, h, items, size=15, color=SLATE_800, bullet_color=TEAL,
                 gap=6, font=FONT):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        if isinstance(item, tuple):
            text, level = item
        else:
            text, level = item, 0
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        prefix = "●  " if level == 0 else "―  "
        p.text = prefix + text
        p.level = 0
        p.space_after = Pt(gap)
        p.line_spacing = 1.25
        for run in p.runs:
            run.font.size = Pt(size if level == 0 else size - 1)
            run.font.color.rgb = color if level == 0 else SLATE_500
            run.font.name = font
            run.font.bold = level == 0
    return tb


def add_footer(slide, page_no, title=""):
    add_rect(slide, 0, SH - Inches(0.35), SW, Inches(0.35), NAVY_DARK)
    add_text(slide, Inches(0.5), SH - Inches(0.38), Inches(6), Inches(0.35),
              f"{COMPANY_NAME}｜BIM導入コンサルティングご提案", size=9, color=SLATE_300,
              anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, SW - Inches(1.3), SH - Inches(0.38), Inches(0.9), Inches(0.35),
              str(page_no), size=9, color=SLATE_300, align=PP_ALIGN.RIGHT,
              anchor=MSO_ANCHOR.MIDDLE)


def add_header(slide, title, subtitle=""):
    add_rect(slide, 0, 0, SW, Inches(1.15), NAVY_DARK)
    add_rect(slide, 0, Inches(1.15), SW, Pt(3), TEAL_LIGHT)
    add_rect(slide, Inches(0.5), Inches(0.32), Inches(0.12), Inches(0.5), TEAL_LIGHT)
    add_text(slide, Inches(0.75), Inches(0.18), Inches(11.5), Inches(0.6), title,
              size=26, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    if subtitle:
        add_text(slide, Inches(0.75), Inches(0.68), Inches(11.5), Inches(0.4), subtitle,
                  size=12, color=TEAL_LIGHT, anchor=MSO_ANCHOR.MIDDLE)


def style_table(table, header_bg=TEAL, header_color=WHITE, body_size=12,
                 header_size=12, zebra=BG_LIGHT):
    for c_idx, cell in enumerate(table.rows[0].cells):
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_bg
        for p in cell.text_frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER
            for run in p.runs:
                run.font.bold = True
                run.font.size = Pt(header_size)
                run.font.color.rgb = header_color
                run.font.name = FONT
    for r_idx in range(1, len(table.rows)):
        for cell in table.rows[r_idx].cells:
            cell.fill.solid()
            cell.fill.fore_color.rgb = zebra if r_idx % 2 == 0 else WHITE
            cell.margin_left = Pt(6)
            cell.margin_right = Pt(6)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(body_size)
                    run.font.color.rgb = SLATE_800
                    run.font.name = FONT


# ============================================================
# Slide 1: 表紙
# ============================================================
s = add_slide()
set_bg(s, NAVY_DARK)
add_rect(s, 0, Inches(4.9), SW, Pt(3), TEAL_LIGHT)
add_rect(s, Inches(0.9), Inches(2.55), Inches(0.15), Inches(1.0), TEAL_LIGHT)
add_text(s, Inches(1.2), Inches(2.4), Inches(11), Inches(0.5), "BIM導入コンサルティングのご提案",
          size=16, color=TEAL_LIGHT, bold=True)
add_text(s, Inches(1.15), Inches(2.85), Inches(11), Inches(1.5), f"{CLIENT_NAME} 様",
          size=44, color=WHITE, bold=True)
add_text(s, Inches(1.15), Inches(5.15), Inches(6), Inches(0.4), DATE_STR, size=14,
          color=SLATE_300)
add_text(s, Inches(1.15), Inches(5.55), Inches(6), Inches(0.4), COMPANY_NAME, size=16,
          color=WHITE, bold=True)
add_text(s, Inches(0.9), Inches(0.6), Inches(6), Inches(0.4), "⚡ joint tech", size=14,
          color=TEAL_LIGHT, bold=True)

# ============================================================
# Slide 2: 目次
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "本日のご説明内容")
agenda = [
    "1. ご提案の背景・課題認識",
    "2. ご提案の目的・ゴール",
    "3. ご提案内容（0-1導入ロードマップ）",
    "4. 推進体制（案）",
    "5. スケジュール（全体像）",
    "6. 費用概算",
    "7. 想定される効果（KPI）",
    "8. 弊社の強み・選定理由",
    "9. 会社概要／お問い合わせ",
]
for i, item in enumerate(agenda):
    y = Inches(1.6) + Inches(0.58) * i
    add_rect(s, Inches(0.9), y + Inches(0.06), Inches(0.35), Inches(0.35), TEAL)
    add_text(s, Inches(0.9), y + Inches(0.06), Inches(0.35), Inches(0.35),
              str(i + 1), size=13, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
              anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(1.45), y, Inches(10.5), Inches(0.5), item.split(". ", 1)[1],
              size=16, color=SLATE_800, anchor=MSO_ANCHOR.MIDDLE)
add_footer(s, 2)

# ============================================================
# Slide 3: 背景・課題認識
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "1. ご提案の背景・課題認識")
add_text(s, Inches(0.75), Inches(1.4), Inches(11.8), Inches(0.6),
          "建設業界の生産性向上・担い手不足への対応として、国もBIM/CIM活用を後押ししています。",
          size=13, color=SLATE_500)
add_rect(s, Inches(0.75), Inches(2.1), Inches(11.8), Inches(0.5), NAVY_MID)
add_text(s, Inches(1.0), Inches(2.1), Inches(11.3), Inches(0.5),
          f"{CLIENT_NAME} 様が抱えていると想定される課題", size=15, color=WHITE, bold=True,
          anchor=MSO_ANCHOR.MIDDLE)
issues = [
    "設計変更や施工調整における手戻り・二重作業の発生",
    "若手人材への技術継承がしにくい（属人的な2D図面ベースの業務）",
    "発注者からのBIM対応要求（官公庁案件・大手デベロッパー案件等）への対応力不足",
    "BIM導入の必要性は感じているが、何から着手すべきか判断できていない",
]
box_w = Inches(5.6)
box_h = Inches(1.05)
positions = [(Inches(0.75), Inches(2.85)), (Inches(6.55), Inches(2.85)),
             (Inches(0.75), Inches(4.05)), (Inches(6.55), Inches(4.05))]
for (l, t), text in zip(positions, issues):
    add_rect(s, l, t, box_w, box_h, BG_LIGHT)
    add_rect(s, l, t, Pt(4), box_h, AMBER)
    add_text(s, l + Inches(0.25), t, box_w - Inches(0.4), box_h, text, size=13,
              color=SLATE_800, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
add_text(s, Inches(0.75), Inches(5.35), Inches(11.8), Inches(0.9),
          "※ ヒアリング内容に応じて、具体的な案件名・数値を反映すると説得力が高まります",
          size=11, color=SLATE_500, italic=True)
add_footer(s, 3)

# ============================================================
# Slide 4: 目的・ゴール
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "2. ご提案の目的・ゴール")
add_text(s, Inches(0.75), Inches(1.4), Inches(11.8), Inches(0.9),
          "BIMを「3Dモデリングツール」ではなく、設計〜施工〜維持管理をつなぐ情報マネジメントの\n"
          "仕組みとして、貴社の身の丈に合った形で段階的に導入します。",
          size=14, color=SLATE_800, line_spacing=1.3)
goals = [
    ("① 手戻り削減", "パイロットプロジェクトを通じて\n干渉是正コストを\nXX％削減する"),
    ("② 標準化", "貴社独自のBIM標準\nマニュアル（BEP）を整備し\n属人化を解消する"),
    ("③ 定着・拡大", "1年以内に対象案件の\nXX％でBIM活用を\n定着させる"),
]
gw = Inches(3.7)
gh = Inches(2.6)
gx0 = Inches(0.9)
gap = Inches(0.35)
for i, (title, body) in enumerate(goals):
    l = gx0 + (gw + gap) * i
    t = Inches(2.7)
    add_rect(s, l, t, gw, gh, NAVY_MID)
    add_rect(s, l, t, gw, Inches(0.7), TEAL)
    add_text(s, l, t, gw, Inches(0.7), title, size=16, color=WHITE, bold=True,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, l + Inches(0.25), t + Inches(0.9), gw - Inches(0.5), Inches(1.5), body,
              size=14, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
              line_spacing=1.3)
add_footer(s, 4)

# ============================================================
# Slide 5: ロードマップ（フェーズ図）
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "3. ご提案内容（0-1導入ロードマップ）")
phases = [
    ("Phase 0", "現状診断", "2-3週"),
    ("Phase 1", "方針策定", "2-3週"),
    ("Phase 2", "体制構築", "3-4週"),
    ("Phase 3", "環境整備", "4-6週"),
    ("Phase 4", "パイロット", "2-4ヶ月"),
    ("Phase 5", "定着化", "継続"),
]
n = len(phases)
margin = Inches(0.6)
gap = Inches(0.18)
box_w = (SW - margin * 2 - gap * (n - 1)) / n
box_h = Inches(1.5)
top = Inches(1.6)
colors = [NAVY_MID, NAVY_MID, TEAL, TEAL, TEAL_LIGHT, TEAL_LIGHT]
for i, (ph, name, dur) in enumerate(phases):
    l = margin + (box_w + gap) * i
    add_rect(s, l, top, box_w, box_h, colors[i])
    add_text(s, l, top + Inches(0.15), box_w, Inches(0.3), ph, size=12, color=WHITE,
              bold=True, align=PP_ALIGN.CENTER)
    add_text(s, l, top + Inches(0.5), box_w, Inches(0.55), name, size=15, color=WHITE,
              bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, l, top + Inches(1.08), box_w, Inches(0.35), dur, size=11, color=SLATE_300,
              align=PP_ALIGN.CENTER)
    if i < n - 1:
        arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, l + box_w - Inches(0.03),
                                     top + box_h / 2 - Inches(0.1), gap + Inches(0.06),
                                     Inches(0.2))
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = SLATE_500
        arrow.line.fill.background()
        arrow.shadow.inherit = False

deliverables = [
    "Phase 0-1：現状診断レポート／BIM導入基本方針書",
    "Phase 2-3：推進体制図・教育計画／社内BIM標準マニュアル（初版）",
    "Phase 4：パイロット実施レポート／効果測定結果",
    "Phase 5：全社標準マニュアル（正式版）／KPIモニタリング体制",
]
add_rect(s, Inches(0.6), Inches(3.45), SW - Inches(1.2), Inches(0.5), NAVY_DARK)
add_text(s, Inches(0.85), Inches(3.45), Inches(10), Inches(0.5), "各フェーズの主な成果物",
          size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
add_bullets(s, Inches(0.85), Inches(4.1), Inches(11.6), Inches(3.0), deliverables, size=14,
            gap=10)
add_text(s, Inches(0.85), Inches(6.7), Inches(11), Inches(0.4),
          "本提案の対象範囲：［Phase 0〜3を一括、Phase 4以降は継続契約で提案 等を明記］",
          size=11, color=SLATE_500, italic=True)
add_footer(s, 5)

# ============================================================
# Slide 6: 推進体制
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "4. 推進体制（案）")

# クライアント側
add_rect(s, Inches(0.9), Inches(1.6), Inches(5.3), Inches(0.55), NAVY_MID)
add_text(s, Inches(0.9), Inches(1.6), Inches(5.3), Inches(0.55), f"{CLIENT_NAME} 様（クライアント）",
          size=15, color=WHITE, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
client_roles = ["経営層（意思決定）", "BIM推進担当者（窓口・社内調整）"]
for i, r in enumerate(client_roles):
    l = Inches(0.9) + Inches(2.75) * i
    add_rect(s, l, Inches(2.35), Inches(2.55), Inches(0.9), BG_LIGHT)
    add_text(s, l, Inches(2.35), Inches(2.55), Inches(0.9), r, size=12, color=SLATE_800,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

# 弊社側
add_rect(s, Inches(7.1), Inches(1.6), Inches(5.3), Inches(0.55), TEAL)
add_text(s, Inches(7.1), Inches(1.6), Inches(5.3), Inches(0.55), f"{COMPANY_NAME}（弊社）",
          size=15, color=WHITE, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
own_roles = ["プロジェクトリード", "BIM導入コンサルタント", "技術研修講師（必要時）"]
for i, r in enumerate(own_roles):
    l = Inches(7.1) + Inches(1.8) * i
    add_rect(s, l, Inches(2.35), Inches(1.65), Inches(0.9), BG_LIGHT)
    add_text(s, l, Inches(2.35), Inches(1.65), Inches(0.9), r, size=11, color=SLATE_800,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)

add_rect(s, Inches(0.9), Inches(3.6), Inches(11.5), Pt(2), SLATE_300)
add_text(s, Inches(0.9), Inches(3.75), Inches(11.5), Inches(0.4), "＜連携のポイント＞", size=14,
          color=TEAL, bold=True)
coop = [
    "定例会：週次／隔週でのレビューミーティングを実施し、双方の課題認識をすり合わせる",
    "BIM推進担当者（窓口）を明確にし、社内調整のハブとして機能させる",
    "経営層への定期報告（KPI進捗）により、投資判断の継続的な合意形成を図る",
]
add_bullets(s, Inches(0.9), Inches(4.25), Inches(11.5), Inches(2.5), coop, size=14, gap=10)
add_footer(s, 6)

# ============================================================
# Slide 7: スケジュール
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "5. スケジュール（全体像）")

months = 10
gantt_l = Inches(2.3)
gantt_top = Inches(1.7)
gantt_w = Inches(10.2)
row_h = Inches(0.62)
col_w = gantt_w / months

# 月ヘッダー
for m in range(months):
    l = gantt_l + col_w * m
    add_text(s, l, gantt_top - Inches(0.4), col_w, Inches(0.35), f"{m+1}月", size=11,
              color=SLATE_500, align=PP_ALIGN.CENTER)
    add_rect(s, l, gantt_top, Pt(0.75), row_h * 6, SLATE_300)

rows = [
    ("Phase 0 現状診断", 0, 1, NAVY_MID),
    ("Phase 1 方針策定", 1, 1, NAVY_MID),
    ("Phase 2 体制構築", 2, 1, TEAL),
    ("Phase 3 環境整備", 3, 2, TEAL),
    ("Phase 4 パイロット", 5, 3, TEAL_LIGHT),
    ("Phase 5 定着化（継続）", 8, 2, AMBER),
]
for i, (label, start, dur, color) in enumerate(rows):
    t = gantt_top + row_h * i
    add_text(s, Inches(0.6), t, Inches(1.6), row_h, label, size=11, color=SLATE_800,
              anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    add_rect(s, gantt_l + col_w * start + Pt(2), t + Inches(0.12), col_w * dur - Pt(4),
              row_h - Inches(0.24), color)
add_text(s, Inches(0.6), gantt_top + row_h * 6 + Inches(0.3), Inches(11.5), Inches(0.4),
          "※実際の案件規模・体制に応じて調整してください", size=11, color=SLATE_500,
          italic=True)
add_footer(s, 7)

# ============================================================
# Slide 8: 費用概算
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "6. 費用概算")
rows_data = [
    ["項目", "内容", "金額目安"],
    ["Phase 0-1：診断・方針策定", "一括請負", "［　　　］円"],
    ["Phase 2-3：体制構築・環境整備", "一括請負", "［　　　］円"],
    ["Phase 4：パイロット伴走支援", "月額 ×［　］ヶ月", "［　　　］円"],
    ["Phase 5：定着化支援（継続）", "月額顧問契約", "［　　　］円／月"],
]
rows_n = len(rows_data)
cols_n = 3
tbl_shape = s.shapes.add_table(rows_n, cols_n, Inches(0.9), Inches(1.6), Inches(11.5),
                                 Inches(2.6))
table = tbl_shape.table
table.columns[0].width = Inches(4.5)
table.columns[1].width = Inches(3.5)
table.columns[2].width = Inches(3.5)
for r, row in enumerate(rows_data):
    for c, val in enumerate(row):
        table.cell(r, c).text = val
style_table(table, header_size=13, body_size=13)

add_rect(s, Inches(0.9), Inches(4.5), Inches(11.5), Inches(0.7), NAVY_DARK)
add_text(s, Inches(1.15), Inches(4.5), Inches(8), Inches(0.7), "合計（初年度目安）", size=15,
          color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(8.5), Inches(4.5), Inches(3.6), Inches(0.7), "［　　　　　　］円", size=18,
          color=TEAL_LIGHT, bold=True, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(0.9), Inches(5.45), Inches(11.5), Inches(0.6),
          "※ソフトウェアライセンス費、ハードウェア更新費は別途クライアント側でのご負担が一般的です\n"
          "（必要に応じ選定支援は本提案に含みます）",
          size=11, color=SLATE_500, italic=True)
add_footer(s, 8)

# ============================================================
# Slide 9: KPI
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "7. 想定される効果（KPI）")
kpi_data = [
    ["指標", "現状（想定）", "導入後目標"],
    ["干渉是正にかかる手戻り工数", "［　　］人日／案件", "XX％削減"],
    ["積算・数量拾いの作業時間", "［　　］時間／案件", "XX％削減"],
    ["BIM活用案件比率", "0％", "1年後 XX％"],
    ["若手技術者の図面理解到達期間", "［　　］ヶ月", "短縮目標"],
]
tbl_shape = s.shapes.add_table(len(kpi_data), 3, Inches(0.9), Inches(1.7), Inches(11.5),
                                 Inches(3.0))
table = tbl_shape.table
table.columns[0].width = Inches(5.0)
table.columns[1].width = Inches(3.25)
table.columns[2].width = Inches(3.25)
for r, row in enumerate(kpi_data):
    for c, val in enumerate(row):
        table.cell(r, c).text = val
style_table(table, header_size=13, body_size=13)
add_text(s, Inches(0.9), Inches(5.1), Inches(11.5), Inches(0.6),
          "※KPIはPhase 1（方針策定）で経営層と合意した目的に基づき設定します",
          size=11, color=SLATE_500, italic=True)
add_footer(s, 9)

# ============================================================
# Slide 10: 強み
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "8. 弊社の強み・選定理由")
strengths = [
    ("設備BIM・専門工事連携に強み",
     "電気工事・管工事の実務知見を持ち、意匠・構造だけでなく\n設備BIM・専門工事連携まで一気通貫でご支援可能"),
    ("BIM×AI・DXの伴走支援",
     "自社で施工管理DXツール（AIエージェント）を開発・運用してきた\n実績があり、BIMとAI・DXを組み合わせた伴走支援が可能"),
    ("身の丈導入の実践力",
     "大規模一括導入ではなく、貴社の規模に合わせた\n段階的な「身の丈導入」を得意とする"),
]
card_w = Inches(3.7)
card_h = Inches(3.6)
gx0 = Inches(0.9)
gap = Inches(0.35)
for i, (title, body) in enumerate(strengths):
    l = gx0 + (card_w + gap) * i
    t = Inches(1.6)
    add_rect(s, l, t, card_w, card_h, BG_LIGHT)
    add_rect(s, l, t, card_w, Inches(0.08), TEAL)
    add_text(s, l, t + Inches(0.3), card_w, Inches(0.3), f"0{i+1}", size=22, color=TEAL,
              bold=True, align=PP_ALIGN.CENTER)
    add_text(s, l + Inches(0.25), t + Inches(0.9), card_w - Inches(0.5), Inches(0.9), title,
              size=15, color=SLATE_800, bold=True, align=PP_ALIGN.CENTER, line_spacing=1.2)
    add_text(s, l + Inches(0.3), t + Inches(1.9), card_w - Inches(0.6), Inches(1.6), body,
              size=12, color=SLATE_500, align=PP_ALIGN.CENTER, line_spacing=1.35)
add_footer(s, 10)

# ============================================================
# Slide 11: 会社概要
# ============================================================
s = add_slide()
set_bg(s, WHITE)
add_header(s, "9. 会社概要")
info = [
    ("会社名", COMPANY_NAME),
    ("所在地", "［所在地］"),
    ("設立", "［設立年月］"),
    ("事業内容", "電気工事・管工事、施工管理DX（AIエージェント開発）、\nBIM導入コンサルティング"),
    ("許可・資格等", "［建設業許可番号／保有資格 等］"),
]
top = Inches(1.6)
for i, (k, v) in enumerate(info):
    t = top + Inches(0.85) * i
    add_rect(s, Inches(0.9), t, Inches(2.3), Inches(0.7), NAVY_MID)
    add_text(s, Inches(0.9), t, Inches(2.3), Inches(0.7), k, size=13, color=WHITE, bold=True,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(s, Inches(3.2), t, Inches(9.2), Inches(0.7), BG_LIGHT)
    add_text(s, Inches(3.45), t, Inches(8.8), Inches(0.7), v, size=13, color=SLATE_800,
              anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
add_footer(s, 11)

# ============================================================
# Slide 12: お問い合わせ（クロージング）
# ============================================================
s = add_slide()
set_bg(s, NAVY_DARK)
add_rect(s, 0, Inches(3.55), SW, Pt(3), TEAL_LIGHT)
add_text(s, Inches(0.9), Inches(2.5), Inches(11.5), Inches(0.8), "ご清聴ありがとうございました",
          size=32, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
add_text(s, Inches(0.9), Inches(3.8), Inches(11.5), Inches(0.5), "お問い合わせ", size=14,
          color=TEAL_LIGHT, align=PP_ALIGN.CENTER, bold=True)
add_text(s, Inches(0.9), Inches(4.3), Inches(11.5), Inches(0.8),
          f"{COMPANY_NAME}\n担当：［担当者名］　／　連絡先：［電話番号］　／　Email：［メールアドレス］",
          size=14, color=WHITE, align=PP_ALIGN.CENTER, line_spacing=1.4)

prs.save("bim-consulting/06_提案書スライド.pptx")
print("saved")
