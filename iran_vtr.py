from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.oxml.ns as nsmap
from lxml import etree

# Color palette - Middle East inspired dark theme
C_BG        = RGBColor(0x0D, 0x1B, 0x2A)   # dark navy
C_BG2       = RGBColor(0x1A, 0x2A, 0x3A)   # slightly lighter navy
C_ACCENT1   = RGBColor(0xE8, 0x6A, 0x2E)   # Iran flag orange-red
C_ACCENT2   = RGBColor(0x2E, 0xCC, 0x9A)   # teal green
C_ACCENT3   = RGBColor(0xF0, 0xC4, 0x30)   # gold/yellow
C_WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
C_LGRAY     = RGBColor(0xB0, 0xBE, 0xCC)
C_DGRAY     = RGBColor(0x3A, 0x4A, 0x5A)
C_RED       = RGBColor(0xE8, 0x3A, 0x3A)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]  # completely blank

# ── helpers ──────────────────────────────────────────────────────────────────

def add_rect(slide, x, y, w, h, fill_color=None, alpha=None, line_color=None, line_width=None):
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.line.fill.background()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width or 1)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, text, x, y, w, h, size=18, bold=False, color=None, align=PP_ALIGN.LEFT,
             italic=False, wrap=True):
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color or C_WHITE
    return txb

def add_multiline(slide, lines, x, y, w, h, size=14, color=None, bold_first=False,
                  line_spacing=1.2, align=PP_ALIGN.LEFT):
    """lines = list of (text, bold, color_override)"""
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(lines):
        if isinstance(item, str):
            txt, bld, col = item, False, color or C_WHITE
        else:
            txt = item[0]
            bld = item[1] if len(item) > 1 else False
            col = item[2] if len(item) > 2 else (color or C_WHITE)
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = txt
        run.font.size = Pt(size)
        run.font.bold = bld
        run.font.color.rgb = col

def bg(slide, color=None):
    add_rect(slide, 0, 0, 13.33, 7.5, fill_color=color or C_BG)

def accent_bar(slide, x, y, w=0.06, h=0.55, color=None):
    add_rect(slide, x, y, w, h, fill_color=color or C_ACCENT1)

def divider(slide, x, y, w, color=None, thickness=0.025):
    add_rect(slide, x, y, w, thickness, fill_color=color or C_ACCENT1)

def tag_box(slide, text, x, y, w=1.6, h=0.32, bg_color=None, text_color=None, size=11):
    add_rect(slide, x, y, w, h, fill_color=bg_color or C_ACCENT1)
    add_text(slide, text, x, y + 0.02, w, h, size=size, bold=True,
             color=text_color or C_WHITE, align=PP_ALIGN.CENTER)

def circle_number(slide, number, x, y, r=0.38, bg_color=None, text_color=None):
    from pptx.util import Inches, Pt
    sz = r * 2
    shape = slide.shapes.add_shape(
        9,  # oval
        Inches(x - r), Inches(y - r), Inches(sz), Inches(sz)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg_color or C_ACCENT1
    shape.line.fill.background()
    tf = shape.text_frame
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    run = tf.paragraphs[0].add_run()
    run.text = str(number)
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = text_color or C_WHITE

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — TITLE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
bg(slide)

# gradient-like dark overlay on left
add_rect(slide, 0, 0, 7.5, 7.5, fill_color=RGBColor(0x05, 0x10, 0x1A))

# decorative vertical stripes
for i, alpha in enumerate([0.03, 0.05, 0.04]):
    add_rect(slide, 7.5 + i*0.15, 0, 0.12, 7.5, fill_color=RGBColor(0x20, 0x35, 0x50))

# big accent bar left
add_rect(slide, 0.55, 1.8, 0.1, 3.5, fill_color=C_ACCENT1)

# top label
tag_box(slide, "NEWS VTR PLANNING", 0.85, 0.65, 2.6, 0.35, bg_color=C_ACCENT1, size=11)

# main title
add_text(slide, "イラン情勢", 0.85, 1.2, 7.0, 1.4, size=60, bold=True, color=C_WHITE)
add_text(slide, "徹底解説VTR", 0.85, 2.45, 7.0, 1.0, size=42, bold=True, color=C_ACCENT3)

divider(slide, 0.85, 3.55, 5.5, color=C_ACCENT1)

add_text(slide, "放送日：今週土曜日　夜　／　尺：約20分", 0.85, 3.75, 8.0, 0.5,
         size=15, color=C_LGRAY)
add_text(slide, "視聴者が最も関心を持つコンテンツ戦略", 0.85, 4.25, 8.5, 0.5,
         size=18, bold=True, color=C_ACCENT2)

# right side decorative element
add_rect(slide, 8.0, 0.5, 4.8, 6.5, fill_color=C_BG2)
add_rect(slide, 8.0, 0.5, 4.8, 0.06, fill_color=C_ACCENT1)
add_rect(slide, 8.0, 6.94, 4.8, 0.06, fill_color=C_ACCENT1)

# keywords on right
kws = ["核開発", "エネルギー", "女性の権利", "地政学リスク", "日本への影響"]
colors = [C_ACCENT1, C_ACCENT3, C_ACCENT2, C_LGRAY, C_WHITE]
for i, (kw, col) in enumerate(zip(kws, colors)):
    add_text(slide, kw, 8.4, 1.2 + i * 1.0, 4.0, 0.7, size=22, bold=True, color=col,
             align=PP_ALIGN.LEFT)
    if i < len(kws)-1:
        divider(slide, 8.4, 1.85 + i * 1.0, 3.8, color=C_DGRAY)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — 視聴者関心度マトリクス
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
bg(slide)

# header bar
add_rect(slide, 0, 0, 13.33, 1.0, fill_color=RGBColor(0x05, 0x10, 0x1A))
accent_bar(slide, 0.4, 0.2, h=0.6)
add_text(slide, "視聴者関心度マトリクス", 0.65, 0.18, 8.0, 0.65,
         size=28, bold=True, color=C_WHITE)
tag_box(slide, "AUDIENCE MATRIX", 10.5, 0.3, 2.5, 0.38, bg_color=C_DGRAY, size=10)

# column headers
cols = ["テーマ", "一般視聴者", "ニュース関心層", "若年層"]
col_x = [0.3, 3.8, 6.5, 9.3]
col_w = [3.3, 2.5, 2.5, 2.5]
for i, (label, cx) in enumerate(zip(cols, col_x)):
    col = C_ACCENT1 if i == 0 else C_ACCENT2
    add_rect(slide, cx, 1.15, col_w[i], 0.42, fill_color=C_DGRAY)
    add_text(slide, label, cx, 1.18, col_w[i], 0.38, size=13, bold=True,
             color=col, align=PP_ALIGN.CENTER)

# rows data
rows = [
    ("核問題・核開発",         "★★★",     "★★★★★",  "★★"),
    ("物価・エネルギー影響",   "★★★★★",  "★★★★",   "★★★★"),
    ("中東の火種・代理戦争",   "★★★★",   "★★★★★",  "★★★"),
    ("市民生活・人権・女性",   "★★★★",   "★★★",     "★★★★★"),
    ("米イラン外交の行方",     "★★★",     "★★★★★",  "★★★"),
]
star_colors = {5: C_ACCENT3, 4: C_ACCENT2, 3: C_LGRAY, 2: C_DGRAY}

for ri, (theme, g1, g2, g3) in enumerate(rows):
    row_y = 1.72 + ri * 0.95
    row_bg = C_BG2 if ri % 2 == 0 else C_BG
    # row background
    add_rect(slide, 0.3, row_y, 12.7, 0.82, fill_color=row_bg)
    # left accent for top row
    if ri == 0:
        add_rect(slide, 0.3, row_y, 0.06, 0.82, fill_color=C_ACCENT1)

    add_text(slide, theme, 0.5, row_y + 0.15, 3.1, 0.55, size=14, bold=True, color=C_WHITE)
    for gi, (stars, cx) in enumerate(zip([g1, g2, g3], [3.8, 6.5, 9.3])):
        n = stars.count("★")
        sc = star_colors.get(n, C_LGRAY)
        add_text(slide, stars, cx, row_y + 0.15, col_w[gi+1], 0.55,
                 size=18, bold=True, color=sc, align=PP_ALIGN.CENTER)

# bottom note
add_text(slide, "★★★★★ = 非常に高い関心　★★★ = 中程度　★★ = やや低い", 0.3, 6.95, 12.0, 0.4,
         size=10, color=C_LGRAY)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — VTR構成
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
bg(slide)

add_rect(slide, 0, 0, 13.33, 1.0, fill_color=RGBColor(0x05, 0x10, 0x1A))
accent_bar(slide, 0.4, 0.2, h=0.6)
add_text(slide, "20分VTR 推奨構成", 0.65, 0.18, 8.0, 0.65, size=28, bold=True, color=C_WHITE)
tag_box(slide, "VTR STRUCTURE", 10.5, 0.3, 2.5, 0.38, bg_color=C_DGRAY, size=10)

chapters = [
    ("1", "導入・背景", "なぜ今イランなのか", "約5分",
     ["・イランの地政学的位置づけ（中東の要衝）",
      "・日本との関係（石油輸入・外交史）",
      '・フック：「日本の電気代・ガソリン代に直結」'],
     C_ACCENT1),
    ("2", "核合意の攻防", "メインテーマ", "約7分",
     ["・JCPOA崩壊後の核開発進展",
      "・米国・欧州・イスラエルの思惑",
      '・「核保有まであと何日か」数字の可視化'],
     C_ACCENT3),
    ("3", "市民は今", "ヒューマンドキュメント", "約5分",
     ['・2022年「女性・命・自由」運動の現在',
      "・若者・女性の声（SNS映像活用）",
      "・経済制裁下での市民生活の実態"],
     C_ACCENT2),
    ("4", "日本はどうする", "まとめ・展望", "約3分",
     ["・エネルギー安全保障への影響",
      "・日本独自外交の可能性",
      "・視聴者への問いかけで締める"],
     RGBColor(0xA0, 0x70, 0xE0)),
]

for i, (num, title, subtitle, duration, bullets, color) in enumerate(chapters):
    cx = 0.25 + i * 3.22
    card_w = 3.05
    card_y = 1.1

    # card background
    add_rect(slide, cx, card_y, card_w, 5.9, fill_color=C_BG2)
    # top color bar
    add_rect(slide, cx, card_y, card_w, 0.1, fill_color=color)

    # chapter number circle
    circle_number(slide, num, cx + card_w/2, card_y + 0.7, r=0.38, bg_color=color)

    # duration tag
    tag_box(slide, duration, cx + card_w/2 - 0.7, card_y + 1.25, 1.4, 0.3,
            bg_color=color, size=11)

    # title
    add_text(slide, title, cx + 0.15, card_y + 1.7, card_w - 0.3, 0.55,
             size=16, bold=True, color=color, align=PP_ALIGN.CENTER)

    # subtitle
    add_text(slide, subtitle, cx + 0.15, card_y + 2.2, card_w - 0.3, 0.42,
             size=11, color=C_LGRAY, align=PP_ALIGN.CENTER)

    divider(slide, cx + 0.2, card_y + 2.68, card_w - 0.4, color=color, thickness=0.02)

    # bullets
    for bi, bullet in enumerate(bullets):
        add_text(slide, bullet, cx + 0.18, card_y + 2.85 + bi * 0.85, card_w - 0.3, 0.78,
                 size=11, color=C_WHITE)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — 視聴率UP！切り口 TOP5
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
bg(slide)

add_rect(slide, 0, 0, 13.33, 1.0, fill_color=RGBColor(0x05, 0x10, 0x1A))
accent_bar(slide, 0.4, 0.2, h=0.6)
add_text(slide, "視聴率UP！特に刺さる切り口 TOP 5", 0.65, 0.18, 9.0, 0.65,
         size=26, bold=True, color=C_WHITE)
tag_box(slide, "KEY ANGLES", 10.8, 0.3, 2.2, 0.38, bg_color=C_ACCENT1, size=10)

items = [
    ("01", "数字で見せる核開発タイムライン",
     "「濃縮度60%→兵器級90%まで◯◯日」という緊迫感を\nグラフィックで可視化。視聴者の危機感を喚起。",
     C_ACCENT1),
    ("02", "日本への直接影響",
     "「ホルムズ海峡が封鎖されたら日本の石油の◯◯%が止まる」\n身近な問題として伝えることで視聴継続率が上がる。",
     C_ACCENT3),
    ("03", "女性・若者の抵抗運動",
     "ヒジャブ問題、SNS検閲と戦う若い世代のリアルな声。\n土曜夜の視聴者層（特に女性・若年層）に最も刺さる。",
     C_ACCENT2),
    ("04", "イスラエルとの「影の戦争」",
     "代理勢力（ヒズボラ・ハマス・フーシ派）の\nネットワークを図解。複雑な関係を視覚化する。",
     RGBColor(0xA0, 0x70, 0xE0)),
    ("05", "米イラン関係の新局面",
     "「取引か、衝突か」という二択の分岐点を\nわかりやすく提示。次回への引きにもなる。",
     RGBColor(0x50, 0xB0, 0xE0)),
]

for i, (num, title, desc, color) in enumerate(items):
    row_y = 1.12 + i * 1.2
    row_h = 1.08

    # left color strip
    add_rect(slide, 0.3, row_y, 0.07, row_h, fill_color=color)
    # background
    add_rect(slide, 0.37, row_y, 12.6, row_h, fill_color=C_BG2)

    # number
    add_text(slide, num, 0.5, row_y + 0.15, 0.9, 0.75, size=26, bold=True,
             color=color, align=PP_ALIGN.CENTER)

    divider(slide, 1.4, row_y + 0.18, 0.02, color=color, thickness=row_h - 0.36)

    # title & desc
    add_text(slide, title, 1.58, row_y + 0.08, 7.5, 0.42, size=15, bold=True, color=C_WHITE)
    add_text(slide, desc,  1.58, row_y + 0.5,  11.0, 0.55, size=11, color=C_LGRAY)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — 演出・制作ガイド
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
bg(slide)

add_rect(slide, 0, 0, 13.33, 1.0, fill_color=RGBColor(0x05, 0x10, 0x1A))
accent_bar(slide, 0.4, 0.2, h=0.6)
add_text(slide, "演出・制作ガイド", 0.65, 0.18, 8.0, 0.65, size=28, bold=True, color=C_WHITE)
tag_box(slide, "PRODUCTION GUIDE", 10.3, 0.3, 2.7, 0.38, bg_color=C_DGRAY, size=10)

# 2 columns
sections_left = [
    ("VISUAL", C_ACCENT1, [
        "インフォグラフィック多用",
        "  → 中東地図・核施設位置・パイプライン図",
        "タイムライン図解",
        "  → 核合意交渉の経緯を時系列で",
        "SNS映像の倫理的活用",
        "  → クレジット明記・出典明示",
    ]),
    ("EXPERT", C_ACCENT2, [
        "出演専門家は2軸で構成",
        "  ① 中東政治専門家",
        "  ② エネルギー経済専門家",
        "コメントは「結論→根拠」の順で編集",
        "難解な用語には字幕スーパーを徹底",
    ]),
]
sections_right = [
    ("NARRATIVE", C_ACCENT3, [
        "視聴者への問いかけ構造",
        '  「日本はどうする？」で締める',
        "各章の冒頭に「驚きの数字」を配置",
        "  → 視聴継続率向上のフック",
        "土曜夜想定 → 感情に訴える語り口",
    ]),
    ("CAUTION", C_RED, [
        "情報の鮮度確認（2025年9月以降）",
        "  → 最新外交動向を必ず更新",
        "地名・人名のカタカナ表記統一",
        "現地映像使用時は安全確認",
        "  → 情報提供者の身元保護",
    ]),
]

for col_i, sections in enumerate([sections_left, sections_right]):
    base_x = 0.3 if col_i == 0 else 6.85
    for si, (label, color, bullets) in enumerate(sections):
        sy = 1.15 + si * 2.9
        add_rect(slide, base_x, sy, 6.3, 2.65, fill_color=C_BG2)
        add_rect(slide, base_x, sy, 6.3, 0.4, fill_color=color)
        add_text(slide, label, base_x + 0.15, sy + 0.05, 5.8, 0.32,
                 size=13, bold=True, color=C_BG, align=PP_ALIGN.LEFT)
        for bi, b in enumerate(bullets):
            add_text(slide, b, base_x + 0.2, sy + 0.5 + bi * 0.36, 5.9, 0.34,
                     size=11, color=C_WHITE if not b.startswith("  ") else C_LGRAY)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — まとめ
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
bg(slide)
add_rect(slide, 0, 0, 13.33, 7.5, fill_color=RGBColor(0x05, 0x10, 0x1A))

# large decorative BG text
add_text(slide, "IRAN", 1.5, 1.5, 10.0, 4.5, size=180, bold=True,
         color=RGBColor(0x15, 0x25, 0x38), align=PP_ALIGN.CENTER)

add_text(slide, "放送成功に向けて", 1.0, 1.0, 11.0, 1.0, size=36, bold=True,
         color=C_WHITE, align=PP_ALIGN.CENTER)
divider(slide, 3.5, 2.05, 6.3, color=C_ACCENT1)

points = [
    ("視聴者の「自分ごと化」", "日本への影響から入り、グローバルな問題を身近に"),
    ("数字とビジュアルで伝える", "複雑な中東情勢をグラフィックで直感的に理解させる"),
    ("感情移入できる人物を置く", "統計・政治だけでなく、市民のリアルな声が視聴を繋ぎ止める"),
    ("問いで終わる", "「日本はどうするべきか」視聴者に宿題を残して次週へ"),
]

for i, (title, desc) in enumerate(points):
    px = 0.8 + (i % 2) * 6.2
    py = 2.4 + (i // 2) * 2.0
    add_rect(slide, px, py, 5.8, 1.7, fill_color=C_BG2)
    add_rect(slide, px, py, 0.08, 1.7, fill_color=C_ACCENT1 if i % 2 == 0 else C_ACCENT2)
    add_text(slide, title, px + 0.25, py + 0.18, 5.3, 0.5, size=15, bold=True, color=C_WHITE)
    add_text(slide, desc,  px + 0.25, py + 0.65, 5.3, 0.9, size=12, color=C_LGRAY)

add_text(slide, "※ 2025年9月以降の最新情報は必ず反映してください", 1.0, 6.8, 11.0, 0.45,
         size=10, color=C_DGRAY, align=PP_ALIGN.CENTER)

# ── save ─────────────────────────────────────────────────────────────────────
out = "/home/user/my-task/iran_vtr_planning.pptx"
prs.save(out)
print(f"Saved: {out}")
