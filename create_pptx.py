from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# カラーパレット
COLOR_BG_DARK = RGBColor(0x1A, 0x1A, 0x2E)       # 濃紺
COLOR_BG_MID = RGBColor(0x16, 0x21, 0x3E)         # 中濃紺
COLOR_ACCENT = RGBColor(0xE0, 0x7B, 0x39)          # オレンジ
COLOR_GOLD = RGBColor(0xF5, 0xC5, 0x18)            # ゴールド
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
COLOR_LIGHT_GRAY = RGBColor(0xCC, 0xCC, 0xCC)
COLOR_RED = RGBColor(0xD9, 0x32, 0x32)
COLOR_BLUE = RGBColor(0x2E, 0x86, 0xC1)
COLOR_GREEN = RGBColor(0x27, 0xAE, 0x60)

SLIDE_WIDTH = Inches(13.33)
SLIDE_HEIGHT = Inches(7.5)

prs = Presentation()
prs.slide_width = SLIDE_WIDTH
prs.slide_height = SLIDE_HEIGHT


def add_bg(slide, color=COLOR_BG_DARK):
    """背景を塗りつぶす"""
    from pptx.util import Emu
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, fill_color, alpha=None):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


def add_text_box(slide, text, left, top, width, height, font_size=18,
                 bold=False, color=COLOR_WHITE, align=PP_ALIGN.LEFT,
                 font_name="Yu Gothic", wrap=True):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox


def add_multiline_textbox(slide, lines, left, top, width, height,
                           font_size=16, color=COLOR_WHITE,
                           font_name="Yu Gothic", line_spacing=None):
    """複数行のテキストボックス"""
    from pptx.util import Pt as PtU
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, (text, size, bold, clr) in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        run = p.add_run()
        run.text = text
        run.font.size = PtU(size)
        run.font.bold = bold
        run.font.color.rgb = clr
        run.font.name = font_name
    return txBox


# ========== スライド1: タイトルスライド ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide)

# 上部グラデーション風帯
add_rect(slide, 0, 0, 13.33, 0.15, COLOR_ACCENT)

# チャンネル名
add_text_box(slide, "大人の学び直しTV", 0.5, 0.3, 12, 0.5,
             font_size=16, color=COLOR_GOLD, align=PP_ALIGN.CENTER)

# 中央装飾ライン
add_rect(slide, 3, 1.0, 7.33, 0.04, COLOR_GOLD)

# メインタイトル
add_text_box(slide, "この1本でわかる", 0.5, 1.2, 12.33, 1.0,
             font_size=36, bold=True, color=COLOR_GOLD, align=PP_ALIGN.CENTER)
add_text_box(slide, "中東問題", 0.5, 2.1, 12.33, 1.2,
             font_size=60, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)

# サブタイトル
add_rect(slide, 1.5, 3.5, 10.33, 0.04, RGBColor(0x60, 0x60, 0x80))
add_text_box(slide,
             "イラン攻撃・石油利権・パレスチナ問題の全構造",
             0.5, 3.65, 12.33, 0.7,
             font_size=22, color=COLOR_LIGHT_GRAY, align=PP_ALIGN.CENTER)
add_text_box(slide,
             "なぜ中東の戦いは終わらないのか？",
             0.5, 4.35, 12.33, 0.6,
             font_size=24, bold=True, color=COLOR_ACCENT, align=PP_ALIGN.CENTER)

add_rect(slide, 1.5, 5.1, 10.33, 0.04, RGBColor(0x60, 0x60, 0x80))

# 日付・出典
add_text_box(slide, "2026年3月12日公開　YouTube「大人の学び直しTV」より",
             0.5, 5.3, 12.33, 0.5,
             font_size=14, color=RGBColor(0x99, 0x99, 0xAA), align=PP_ALIGN.CENTER)

# 下部アクセント
add_rect(slide, 0, 7.2, 13.33, 0.3, RGBColor(0x0D, 0x0D, 0x1A))


# ========== スライド2: 目次 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 13.33, 1.0, COLOR_BG_MID)
add_rect(slide, 0, 0, 0.15, 7.5, COLOR_ACCENT)

add_text_box(slide, "CONTENTS　目次", 0.4, 0.2, 12, 0.65,
             font_size=30, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 0.95, 12, 0.04, COLOR_GOLD)

topics = [
    ("01", "中東問題とは何か？　─ 世界が注目する理由"),
    ("02", "歴史的背景　─ 英国の「二枚舌外交」と領土紛争の起源"),
    ("03", "パレスチナ問題　─ ナクバからガザ侵攻まで"),
    ("04", "石油利権　─ 中東が世界の火薬庫である理由"),
    ("05", "イランの戦略　─「抵抗の枢軸」と代理勢力"),
    ("06", "2026年の大転換　─ 米・イスラエルのイラン攻撃"),
    ("07", "なぜ戦いは終わらないのか？　─ 6つの構造的要因"),
    ("08", "まとめと今後の展望"),
]

for i, (num, topic) in enumerate(topics):
    y = 1.1 + i * 0.73
    add_rect(slide, 0.5, y + 0.05, 0.6, 0.52, COLOR_ACCENT)
    add_text_box(slide, num, 0.5, y, 0.6, 0.6,
                 font_size=18, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, topic, 1.3, y + 0.08, 11.5, 0.5,
                 font_size=18, color=COLOR_WHITE)


# ========== スライド3: 中東問題とは ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 0.15, 7.5, COLOR_ACCENT)
add_rect(slide, 0.15, 0, 13.18, 1.0, COLOR_BG_MID)

add_text_box(slide, "01　中東問題とは何か？", 0.4, 0.15, 12, 0.7,
             font_size=28, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 1.0, 12.5, 0.04, COLOR_GOLD)

# 2つの柱
boxes = [
    {
        "title": "🌍 地理的重要性",
        "points": [
            "アジア・アフリカ・ヨーロッパの交差点",
            "ホルムズ海峡・スエズ運河など世界の要衝",
            "日本の原油輸入の約93%が中東依存（2024年）",
        ],
        "x": 0.5, "color": COLOR_BLUE
    },
    {
        "title": "⚡ 2つの核心問題",
        "points": [
            "① パレスチナ問題（アラブ vs イスラエル）",
            "② イラン問題（核開発と地域패権）",
            "→ この2つが連鎖して中東を不安定化させる",
        ],
        "x": 7.0, "color": COLOR_ACCENT
    }
]

for box in boxes:
    add_rect(slide, box["x"], 1.15, 5.7, 0.55, box["color"])
    add_text_box(slide, box["title"], box["x"] + 0.15, 1.2, 5.4, 0.5,
                 font_size=20, bold=True, color=COLOR_WHITE)
    for j, pt in enumerate(box["points"]):
        add_text_box(slide, "▶  " + pt, box["x"] + 0.15, 1.85 + j * 0.6, 5.5, 0.55,
                     font_size=16, color=COLOR_WHITE)

# 下部ポイント
add_rect(slide, 0.5, 5.1, 12.33, 1.8, RGBColor(0x0D, 0x20, 0x3A))
add_text_box(slide, "💡 KEY POINT", 0.7, 5.2, 4, 0.4,
             font_size=16, bold=True, color=COLOR_GOLD)
add_text_box(slide,
             "中東の戦いは「宗教対立」だけではなく、歴史・民族・石油・核・大国の覇権が\n複雑に絡み合った「多層的な構造問題」である。",
             0.7, 5.6, 12, 1.1,
             font_size=17, color=COLOR_WHITE)


# ========== スライド4: 歴史的背景 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 0.15, 7.5, COLOR_GOLD)
add_rect(slide, 0.15, 0, 13.18, 1.0, COLOR_BG_MID)

add_text_box(slide, "02　歴史的背景　─ 英国の「二枚舌外交」", 0.4, 0.15, 12, 0.7,
             font_size=26, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 1.0, 12.5, 0.04, COLOR_GOLD)

# タイムライン
events = [
    ("1882年〜", "第1次アリヤー（ユダヤ人のパレスチナ移住開始）", COLOR_BLUE),
    ("1916年", "フセイン＝マクマホン協定\n→ アラブ独立国家樹立を英国がアラブ人に約束", COLOR_ACCENT),
    ("1917年", "バルフォア宣言\n→ パレスチナにユダヤ人の「民族的郷土」設立を英国がユダヤ人に約束", COLOR_RED),
    ("1947年", "国連パレスチナ分割決議\n→ ユダヤ人57%・アラブ人43%の土地配分（アラブ側が猛反発）", COLOR_GREEN),
    ("1948年", "イスラエル建国宣言 → 第1次中東戦争勃発\n70万人以上のパレスチナ人が難民化（ナクバ＝大災厄）", COLOR_RED),
]

for i, (year, event, color) in enumerate(events):
    y = 1.1 + i * 1.1
    add_rect(slide, 0.5, y, 2.0, 0.85, color)
    add_text_box(slide, year, 0.55, y + 0.1, 1.9, 0.7,
                 font_size=15, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_rect(slide, 2.5, y + 0.37, 10.3, 0.04, RGBColor(0x40, 0x40, 0x60))
    add_text_box(slide, "▶  " + event, 2.7, y, 10, 0.85,
                 font_size=15, color=COLOR_WHITE)


# ========== スライド5: パレスチナ問題 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 0.15, 7.5, RGBColor(0x27, 0xAE, 0x60))
add_rect(slide, 0.15, 0, 13.18, 1.0, COLOR_BG_MID)

add_text_box(slide, "03　パレスチナ問題　─ ナクバからガザ侵攻まで", 0.4, 0.15, 12, 0.7,
             font_size=25, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 1.0, 12.5, 0.04, RGBColor(0x27, 0xAE, 0x60))

war_events = [
    ("第1次中東戦争\n(1948)", "イスラエル建国宣言。パレスチナ人70万人が難民化。「ナクバ（大災厄）」"),
    ("第3次中東戦争\n(1967)", "イスラエルがヨルダン川西岸・ガザ地区・ゴラン高原を占領"),
    ("第4次中東戦争\n(1973)", "オイルショック。産油国が石油を武器化し世界経済に衝撃"),
    ("ハマス台頭\n(2006〜)", "ハマスがガザを実効支配。PLO（ファタハ）との分裂"),
    ("2023年10月", "ハマスによる大規模越境攻撃 → イスラエルのガザ大規模侵攻開始"),
]

for i, (year, desc) in enumerate(war_events):
    y = 1.1 + i * 1.1
    col = [COLOR_BLUE, COLOR_ACCENT, COLOR_RED, RGBColor(0x8E, 0x44, 0xAD), COLOR_RED][i]
    add_rect(slide, 0.5, y, 2.3, 0.85, col)
    add_text_box(slide, year, 0.55, y + 0.05, 2.2, 0.8,
                 font_size=13, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, "▶  " + desc, 3.0, y + 0.12, 10, 0.7,
                 font_size=15, color=COLOR_WHITE)


# ========== スライド6: 石油利権 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 0.15, 7.5, COLOR_ACCENT)
add_rect(slide, 0.15, 0, 13.18, 1.0, COLOR_BG_MID)

add_text_box(slide, "04　石油利権　─ なぜ中東が世界の火薬庫なのか", 0.4, 0.15, 12, 0.7,
             font_size=25, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 1.0, 12.5, 0.04, COLOR_ACCENT)

# 統計ボックス
stats = [
    ("59.9%", "世界の石油\n埋蔵確認量", COLOR_RED),
    ("31.9%", "世界の原油\n年間生産量", COLOR_ACCENT),
    ("93%", "日本の原油\n中東依存度", COLOR_GOLD),
]

for i, (pct, label, color) in enumerate(stats):
    x = 0.5 + i * 4.2
    add_rect(slide, x, 1.15, 3.8, 2.2, color)
    add_text_box(slide, pct, x, 1.25, 3.8, 1.3,
                 font_size=48, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, label, x, 2.4, 3.8, 0.8,
                 font_size=16, color=COLOR_WHITE, align=PP_ALIGN.CENTER)

add_text_box(slide, "▶  石油が「戦略的武器」になる理由", 0.5, 3.55, 12, 0.45,
             font_size=20, bold=True, color=COLOR_GOLD)

oil_points = [
    "• 1973年 第4次中東戦争 → オイルショック：産油国が原油を禁輸し世界経済に大打撃",
    "• ホルムズ海峡：世界の原油輸送の約20%が通過。封鎖されれば日本も即座に危機",
    "• 石油収入 → 中東諸国の軍備増強・代理勢力への資金援助を可能にする",
    "• 大国（米・ロ・中）が介入する最大の動機のひとつが「石油利権の確保」",
]

for i, pt in enumerate(oil_points):
    add_text_box(slide, pt, 0.5, 4.05 + i * 0.73, 12.3, 0.65,
                 font_size=16, color=COLOR_WHITE)


# ========== スライド7: イランの戦略 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 0.15, 7.5, RGBColor(0x8E, 0x44, 0xAD))
add_rect(slide, 0.15, 0, 13.18, 1.0, COLOR_BG_MID)

add_text_box(slide, "05　イランの戦略　─「抵抗の枢軸」と代理勢力", 0.4, 0.15, 12, 0.7,
             font_size=25, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 1.0, 12.5, 0.04, RGBColor(0x8E, 0x44, 0xAD))

# 中央: イラン
add_rect(slide, 5.4, 1.2, 2.5, 0.8, RGBColor(0x8E, 0x44, 0xAD))
add_text_box(slide, "🇮🇷 イラン", 5.4, 1.3, 2.5, 0.65,
             font_size=22, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)

# 代理勢力
proxies = [
    ("🇱🇧 ヒズボラ\n（レバノン）", 0.5, 2.3),
    ("🇾🇪 フーシ派\n（イエメン）", 3.0, 3.2),
    ("🇵🇸 ハマス\n（ガザ）", 5.5, 4.2),
    ("🇮🇶 イラク民兵\n（シーア派）", 8.0, 3.2),
    ("🇸🇾 シリア\n（アサド政権）", 10.2, 2.3),
]

for label, x, y in proxies:
    add_rect(slide, x, y, 2.5, 0.85, RGBColor(0x2C, 0x2C, 0x4A))
    add_text_box(slide, label, x + 0.1, y + 0.05, 2.3, 0.75,
                 font_size=14, color=COLOR_WHITE, align=PP_ALIGN.CENTER)

add_text_box(slide, "＜ 抵抗の枢軸ネットワーク ＞", 3.5, 1.1, 6.3, 0.45,
             font_size=14, color=RGBColor(0xCC, 0xAA, 0xFF), align=PP_ALIGN.CENTER)

add_text_box(slide, "▶ イランの体制維持戦略", 0.5, 5.2, 8, 0.45,
             font_size=18, bold=True, color=COLOR_GOLD)

iran_points = [
    "• 核開発 → 対イスラエル・米国への最終抑止力",
    "• 代理勢力支援 → 直接衝突を避けながらイスラエルを「包囲」",
    "• 「パレスチナへの連帯」= イスラム革命の正統性を国内外に示す手段",
]

for i, pt in enumerate(iran_points):
    add_text_box(slide, pt, 0.5, 5.7 + i * 0.58, 12.3, 0.55,
                 font_size=16, color=COLOR_WHITE)


# ========== スライド8: 2026年の大転換 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 0.15, 7.5, COLOR_RED)
add_rect(slide, 0.15, 0, 13.18, 1.0, RGBColor(0x30, 0x10, 0x10))

add_text_box(slide, "06　2026年の大転換　─ 米・イスラエルのイラン攻撃", 0.4, 0.15, 12, 0.7,
             font_size=24, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 1.0, 12.5, 0.04, COLOR_RED)

# 経緯
timeline_2026 = [
    ("2026/2/28", "米国・イスラエルがイランへ大規模軍事攻撃を開始", COLOR_RED),
    ("2026/3/1〜", "ハメネイ最高指導者が死亡。イランが報復攻撃を開始", RGBColor(0xE8, 0x40, 0x40)),
    ("2026/3/6〜", "ホルムズ海峡が事実上封鎖。石油価格が急騰", COLOR_ACCENT),
    ("2026/3〜現在", "中東全域に戦火が拡大。核管理体制の崩壊懸念", RGBColor(0xFF, 0x80, 0x00)),
]

for i, (date, event, color) in enumerate(timeline_2026):
    y = 1.1 + i * 1.1
    add_rect(slide, 0.5, y, 2.5, 0.8, color)
    add_text_box(slide, date, 0.55, y + 0.12, 2.4, 0.6,
                 font_size=14, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, "▶  " + event, 3.2, y + 0.12, 9.8, 0.65,
                 font_size=16, color=COLOR_WHITE)

# 背景3要因
add_rect(slide, 0.5, 5.55, 12.33, 1.75, RGBColor(0x15, 0x10, 0x10))
add_text_box(slide, "攻撃の背景にある3つの構造的要因", 0.7, 5.6, 12, 0.4,
             font_size=16, bold=True, color=COLOR_GOLD)

factors = [
    "①  核開発問題 ── 外交交渉の決裂とイランの濃縮拡大",
    "②  代理勢力の脅威 ── ヒズボラ・ハマス・フーシ派による「包囲網」",
    "③  米国戦略の変化 ── トランプ政権「力による平和」の復活",
]
for i, f in enumerate(factors):
    add_text_box(slide, f, 0.7, 6.05 + i * 0.4, 12, 0.38,
                 font_size=15, color=COLOR_LIGHT_GRAY)


# ========== スライド9: なぜ終わらないのか ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 0.15, 7.5, COLOR_GOLD)
add_rect(slide, 0.15, 0, 13.18, 1.0, COLOR_BG_MID)

add_text_box(slide, "07　なぜ中東の戦いは終わらないのか？　─ 6つの構造的要因", 0.4, 0.1, 12.5, 0.75,
             font_size=23, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 1.0, 12.5, 0.04, COLOR_GOLD)

reasons = [
    ("🕌", "歴史的・領土的対立",
     "英国の二枚舌外交に端を発するユダヤ人とアラブ人の1948年以来の領土紛争", COLOR_BLUE),
    ("☢️", "核開発問題",
     "イランの核開発がイスラエル・米国との緊張を最大化。抑止vs先制攻撃の構図", RGBColor(0x8E, 0x44, 0xAD)),
    ("🛢️", "石油利権",
     "世界の石油埋蔵量の約60%。エネルギー安保をめぐる大国の介入が絶えない", COLOR_ACCENT),
    ("🕌", "宗教・イデオロギー",
     "スンニ派（サウジ等）vs シーア派（イラン）の宗派対立＋イスラム革命の正統性", COLOR_GOLD),
    ("🌐", "大国の代理戦争",
     "米国・ロシア・中国が自国利益のために中東に介入し続ける地政学的構図", COLOR_RED),
    ("🔫", "非国家主体の台頭",
     "ハマス・ヒズボラ・フーシ派 ── 国家ではなく武装組織が「戦争の主体」となる",
     COLOR_GREEN),
]

col_positions = [(0.4, 1.1), (6.8, 1.1), (0.4, 3.0), (6.8, 3.0), (0.4, 4.9), (6.8, 4.9)]

for i, (icon, title, desc, color) in enumerate(reasons):
    x, y = col_positions[i]
    add_rect(slide, x, y, 5.9, 1.65, RGBColor(0x0D, 0x20, 0x35))
    add_rect(slide, x, y, 5.9, 0.5, color)
    add_text_box(slide, f"{icon}  {title}", x + 0.1, y + 0.05, 5.7, 0.45,
                 font_size=17, bold=True, color=COLOR_WHITE)
    add_text_box(slide, desc, x + 0.1, y + 0.6, 5.7, 1.0,
                 font_size=14, color=COLOR_LIGHT_GRAY)


# ========== スライド10: まとめ・今後の展望 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, 0, 0, 13.33, 0.15, COLOR_GOLD)
add_rect(slide, 0, 0.15, 0.15, 7.35, COLOR_GOLD)

add_text_box(slide, "08　まとめと今後の展望", 0.4, 0.2, 12, 0.65,
             font_size=28, bold=True, color=COLOR_WHITE)
add_rect(slide, 0.4, 0.95, 12.5, 0.04, COLOR_GOLD)

# まとめボックス
add_rect(slide, 0.4, 1.1, 12.33, 2.5, RGBColor(0x0D, 0x20, 0x35))
add_text_box(slide, "📌 動画の核心メッセージ", 0.6, 1.15, 6, 0.4,
             font_size=16, bold=True, color=COLOR_GOLD)

summary_pts = [
    "中東問題は「宗教対立」だけでなく、歴史・石油・核・大国が絡む多層的な構造問題",
    "イスラエル建国（1948）以来のパレスチナ難民問題が根本にある",
    "イランの「抵抗の枢軸」戦略がイスラエル・湾岸諸国を脅かし続けている",
    "2026年の米・イスラエルによるイラン攻撃は中東秩序の大転換点になりうる",
]

for i, pt in enumerate(summary_pts):
    add_text_box(slide, f"✓  {pt}", 0.6, 1.6 + i * 0.5, 12, 0.45,
                 font_size=15, color=COLOR_WHITE)

# 今後の展望
add_text_box(slide, "🔮 今後の展望", 0.4, 3.75, 5, 0.4,
             font_size=18, bold=True, color=COLOR_GOLD)

outlooks = [
    ("短期的課題", "イラン停戦合意の可能性とガザ停戦交渉の行方", COLOR_BLUE),
    ("中長期的課題", "「二国家解決」に向けた国際的合意の再構築", COLOR_GREEN),
    ("日本への影響",
     "原油93%中東依存 → エネルギー安保・円安・物価への直撃を考慮した対策が急務",
     COLOR_RED),
]

for i, (title, body, color) in enumerate(outlooks):
    y = 4.25 + i * 0.9
    add_rect(slide, 0.4, y, 2.5, 0.7, color)
    add_text_box(slide, title, 0.4, y + 0.08, 2.5, 0.55,
                 font_size=15, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, body, 3.1, y + 0.08, 9.5, 0.6,
                 font_size=15, color=COLOR_WHITE)

# フッター
add_rect(slide, 0, 7.2, 13.33, 0.3, RGBColor(0x0D, 0x0D, 0x1A))
add_text_box(slide, "大人の学び直しTV「この1本でわかる中東問題」2026.3.12 より", 0.4, 7.21, 12.5, 0.28,
             font_size=12, color=RGBColor(0x77, 0x77, 0x88), align=PP_ALIGN.CENTER)


# ========== 保存 ==========
output_path = "/home/user/test/中東問題まとめ.pptx"
prs.save(output_path)
print(f"✅ PPTX作成完了: {output_path}")
