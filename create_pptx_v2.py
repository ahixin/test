from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ===== カラーパレット（明るいデザイン） =====
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
ALMOST_WHITE = RGBColor(0xF5, 0xF7, 0xFA)
DARK       = RGBColor(0x1A, 0x1A, 0x2A)
NAVY       = RGBColor(0x1A, 0x3C, 0x6B)
BLUE       = RGBColor(0x1E, 0x6B, 0xB8)
LIGHT_BLUE = RGBColor(0xD6, 0xE8, 0xF8)
AMBER      = RGBColor(0xF5, 0x7C, 0x00)
LIGHT_AMBER= RGBColor(0xFF, 0xF3, 0xD0)
GREEN      = RGBColor(0x2E, 0x7D, 0x32)
LIGHT_GREEN= RGBColor(0xD4, 0xED, 0xD4)
RED        = RGBColor(0xC6, 0x28, 0x28)
LIGHT_RED  = RGBColor(0xFB, 0xD8, 0xD8)
PURPLE     = RGBColor(0x6A, 0x1B, 0x9A)
LIGHT_PURPLE=RGBColor(0xEA, 0xD5, 0xF5)
GRAY       = RGBColor(0x55, 0x55, 0x66)
LIGHT_GRAY = RGBColor(0xEE, 0xEE, 0xF2)
MID_GRAY   = RGBColor(0xAA, 0xAA, 0xBB)

SW = 13.33
SH = 7.5

prs = Presentation()
prs.slide_width  = Inches(SW)
prs.slide_height = Inches(SH)

# ===== ヘルパー =====
def blank():
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = WHITE
    return s

def rect(s, l, t, w, h, fill, line_color=None, line_w=None):
    from pptx.util import Pt as Ptu
    shape = s.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.fill.solid(); shape.fill.fore_color.rgb = fill
    if line_color:
        shape.line.color.rgb = line_color
        if line_w: shape.line.width = Ptu(line_w)
    else:
        shape.line.fill.background()
    return shape

def tb(s, text, l, t, w, h, size=14, bold=False, color=DARK,
       align=PP_ALIGN.LEFT, wrap=True, italic=False):
    box = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    box.word_wrap = wrap
    tf = box.text_frame; tf.word_wrap = wrap
    p = tf.paragraphs[0]; p.alignment = align
    run = p.add_run(); run.text = text
    run.font.size = Pt(size); run.font.bold = bold
    run.font.color.rgb = color; run.font.name = "Yu Gothic"
    run.font.italic = italic
    return box

def header(s, title, accent=NAVY, num=""):
    rect(s, 0, 0, SW, 1.1, accent)
    rect(s, 0, 1.1, SW, 0.05, LIGHT_GRAY)
    if num:
        rect(s, 0.3, 0.15, 0.75, 0.75, WHITE)
        tb(s, num, 0.3, 0.18, 0.75, 0.65, size=24, bold=True, color=accent, align=PP_ALIGN.CENTER)
        tb(s, title, 1.2, 0.2, 11.8, 0.75, size=26, bold=True, color=WHITE)
    else:
        tb(s, title, 0.4, 0.2, 12.5, 0.75, size=26, bold=True, color=WHITE)

def chapter_slide(title, sub, color=NAVY):
    s = blank()
    rect(s, 0, 0, SW, SH, color)
    rect(s, 0.5, 2.8, 12.33, 0.06, WHITE)
    tb(s, title, 0.5, 1.5, 12.33, 1.4, size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    tb(s, sub,   0.5, 3.1, 12.33, 1.0, size=20, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)
    return s

def box_with_title(s, title, body_lines, l, t, w, h,
                   hdr_color=NAVY, bg_color=LIGHT_BLUE, text_size=13):
    rect(s, l, t, w, 0.42, hdr_color)
    rect(s, l, t+0.42, w, h-0.42, bg_color, line_color=hdr_color, line_w=0.5)
    tb(s, title, l+0.12, t+0.04, w-0.2, 0.38, size=14, bold=True, color=WHITE)
    body = "\n".join(body_lines)
    tb(s, body, l+0.12, t+0.5, w-0.2, h-0.58, size=text_size, color=DARK)

def arrow_right(s, l, t, w=0.5, color=GRAY):
    rect(s, l, t+0.13, w-0.1, 0.08, color)
    # arrowhead as small rect
    rect(s, l+w-0.14, t+0.04, 0.14, 0.26, color)

def timeline_event(s, x, y, year, text, dot_color=BLUE, text_size=12):
    rect(s, x-0.12, y-0.12, 0.24, 0.24, dot_color)
    tb(s, year, x+0.18, y-0.28, 1.8, 0.28, size=10, bold=True, color=dot_color)
    tb(s, text, x+0.18, y, 4.0, 0.5, size=text_size, color=DARK)


# =============================================
# SLIDE 1: タイトル
# =============================================
s = blank()
rect(s, 0, 0, SW, 2.0, NAVY)
rect(s, 0, 2.0, SW, 0.08, AMBER)
rect(s, 0, 5.8, SW, 1.7, LIGHT_GRAY)

tb(s, "大人の学び直しTV より", 0.5, 0.15, 12, 0.45, size=16, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)
tb(s, "ユダヤ・パレスチナの歴史と中東問題", 0.5, 0.65, 12.33, 1.1,
   size=34, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
tb(s, "古代イスラエル（BC1200年）から 2026年イラン戦争まで", 0.5, 2.35, 12.33, 0.65,
   size=22, color=DARK, align=PP_ALIGN.CENTER)

# 概要ボックス 3つ
for i,(label,val,c) in enumerate([
    ("スライド数","全 28 枚",BLUE),
    ("時間軸","約3,200年",GREEN),
    ("対象","現代の中東問題を\n根本から理解する",AMBER)]):
    x = 0.6 + i*4.2
    rect(s, x, 3.3, 3.8, 1.5, c)
    tb(s, label, x, 3.35, 3.8, 0.4, size=13, color=WHITE, align=PP_ALIGN.CENTER)
    tb(s, val,   x, 3.75, 3.8, 0.9, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

tb(s, "※ 大人の学び直しTV「この1本でわかる中東問題」（2026.3.12）および各種資料をもとに作成",
   0.4, 5.9, 12.5, 0.5, size=11, color=GRAY, italic=True)
tb(s, "2026年4月", 0.4, 6.5, 12.5, 0.4, size=12, color=GRAY, italic=True, align=PP_ALIGN.CENTER)

# =============================================
# SLIDE 2: 目次
# =============================================
s = blank()
header(s, "目　次　─　全8章・28スライド", accent=NAVY)

chapters = [
    ("第1章", "古代ユダヤ人の歴史", "BC1200〜AD135",   BLUE),
    ("第2章", "ディアスポラとホロコースト", "AD135〜1945",  RED),
    ("第3章", "シオニズムと英国の三枚舌外交", "1880〜1920年代", AMBER),
    ("第4章", "イスラエル建国とナクバ", "1947〜1949",   GREEN),
    ("第5章", "中東戦争の時代", "1956〜1979",   PURPLE),
    ("第6章", "和平交渉と崩壊", "1979〜2007",   RGBColor(0x00,0x7B,0x83)),
    ("第7章", "抵抗の枢軸とイランの戦略", "2007〜2022",   RGBColor(0xBF,0x36,0x0C)),
    ("第8章", "現代の戦争（2023〜2026）", "2023〜現在",   RGBColor(0x1B,0x5E,0x20)),
]

for i, (num, title, period, c) in enumerate(chapters):
    col = i % 2
    row = i // 2
    x = 0.4 + col * 6.5
    y = 1.3 + row * 1.45
    rect(s, x, y, 6.0, 1.2, c)
    rect(s, x+1.1, y, 4.9, 1.2, LIGHT_GRAY)
    tb(s, num, x, y+0.1, 1.1, 0.5, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    tb(s, period, x, y+0.65, 1.1, 0.45, size=10, color=WHITE, align=PP_ALIGN.CENTER)
    tb(s, title, x+1.2, y+0.28, 4.7, 0.65, size=17, bold=True, color=DARK)


# =============================================
# SLIDE 3: 第1章 章タイトル
# =============================================
chapter_slide("第1章：古代ユダヤ人の歴史", "BC1200年〜AD135年　─　出エジプトから「故郷なき民族」誕生まで", BLUE)

# =============================================
# SLIDE 4: 古代イスラエル王国
# =============================================
s = blank()
header(s, "古代イスラエル王国の栄枯盛衰", accent=BLUE, num="1-1")

# 垂直タイムライン
rect(s, 1.3, 1.3, 0.06, 5.8, BLUE)  # 縦線

events_l = [
    ("BC1200頃", "出エジプト・カナン定住", "モーセに導かれたヘブライ人がカナン（パレスチナ）の地に定住", GREEN),
    ("BC1000頃", "ダビデ王国・エルサレム首都に", "ダビデ王がイスラエル統一王国を樹立。エルサレムを都に定める", BLUE),
    ("BC960頃",  "ソロモン王・第一神殿建設", "神殿の丘（現在も聖地の中心）にヤハウェ神殿を建設", AMBER),
    ("BC922頃",  "王国分裂", "北：イスラエル王国 ／ 南：ユダ王国 に分裂", RED),
    ("BC722",   "北王国滅亡（アッシリア）", "北イスラエル王国が大国アッシリアに征服される", RED),
    ("BC586",   "南王国滅亡・バビロン捕囚", "新バビロニアが南ユダ王国を滅ぼす。ユダヤ人をバビロンへ強制移住",RED),
]

for i, (year, title, desc, c) in enumerate(events_l):
    y = 1.35 + i * 0.95
    rect(s, 1.18, y-0.1, 0.28, 0.28, c)   # ドット
    rect(s, 1.36, y+0.03, 0.85, 0.06, c)  # 横線
    rect(s, 2.25, y-0.22, 2.1, 0.28, c)
    tb(s, year,  2.27, y-0.2, 2.05, 0.26, size=12, bold=True, color=WHITE)
    tb(s, title, 4.5, y-0.22, 4.5, 0.28, size=13, bold=True, color=c)
    tb(s, desc,  4.5, y+0.1, 8.5, 0.5, size=11, color=GRAY)

# 右側ポイントボックス
rect(s, 10.05, 1.3, 2.9, 2.5, LIGHT_BLUE, line_color=BLUE, line_w=0.5)
tb(s, "💡 ポイント", 10.15, 1.35, 2.7, 0.35, size=12, bold=True, color=BLUE)
tb(s, "この時代に確立された\n「エルサレム＝ユダヤの聖地」\nという認識が\n現在の紛争の根本にある",
   10.15, 1.75, 2.7, 1.8, size=12, color=DARK)

# =============================================
# SLIDE 5: バビロン捕囚〜ローマによる追放
# =============================================
s = blank()
header(s, "バビロン捕囚からローマによる全土追放へ", accent=BLUE, num="1-2")

steps = [
    ("BC586\nバビロン捕囚",
     "新バビロニアがエルサレムを破壊\nユダヤ人をバビロンへ強制連行\n神殿は灰燼に帰す",
     RED, LIGHT_RED),
    ("BC539\nペルシアに解放",
     "アケメネス朝ペルシアが\nバビロニアを滅ぼし\nユダヤ人を解放・帰還許可",
     GREEN, LIGHT_GREEN),
    ("BC333〜\nギリシア・ローマ支配",
     "アレクサンドロス大王の征服後\nローマ帝国の属州「ユダヤ」に\nローマへの抵抗が続く",
     BLUE, LIGHT_BLUE),
    ("AD70\n第一次ユダヤ戦争",
     "ローマへの大規模反乱\nエルサレム＆第二神殿が破壊\n多くのユダヤ人が殺・奴隷化",
     RED, LIGHT_RED),
    ("AD135\n第二次ユダヤ戦争",
     "バル・コクバの反乱→鎮圧\n全ユダヤ人がパレスチナから追放\n「ディアスポラ（離散）」完成",
     RGBColor(0x6A,0x1B,0x9A), LIGHT_PURPLE),
]

for i, (year, desc, c, lc) in enumerate(steps):
    x = 0.35 + i * 2.58
    rect(s, x, 1.3, 2.3, 0.65, c)
    tb(s, year, x+0.1, 1.35, 2.1, 0.6, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, x, 1.95, 2.3, 2.8, lc, line_color=c, line_w=0.5)
    tb(s, desc, x+0.1, 2.05, 2.1, 2.6, size=12, color=DARK)
    if i < 4:
        tb(s, "▶", x+2.3, 2.4, 0.25, 0.5, size=18, bold=True, color=c)

# 下部まとめ
rect(s, 0.35, 4.95, 12.63, 1.85, LIGHT_AMBER, line_color=AMBER, line_w=0.5)
tb(s, "🔑 歴史の転換点：「故郷なき民族」誕生", 0.5, 5.0, 8, 0.4, size=15, bold=True, color=AMBER)
tb(s, "AD135年以降、ユダヤ人は約1800年間にわたって「故郷のない民族」として\n"
      "ヨーロッパ・中東・北アフリカに離散して生きることになる。\n"
      "この経験が後の「自分たちの国が必要だ」というシオニズムの原点となる。",
   0.5, 5.45, 12.5, 1.2, size=13, color=DARK)


# =============================================
# SLIDE 6: 第2章 章タイトル
# =============================================
chapter_slide("第2章：ディアスポラとホロコースト", "AD135年〜1945年　─　1800年の迫害とシオニズム誕生の背景", RED)

# =============================================
# SLIDE 7: 中世〜近代の迫害
# =============================================
s = blank()
header(s, "1800年の流浪と迫害の歴史", accent=RED, num="2-1")

rect(s, 0.35, 1.3, 12.63, 0.06, RED)  # 水平タイムライン

era = [
    ("中世ヨーロッパ\n（5〜15世紀）",
     ["• ゲットー（ユダヤ人隔離居住区）への強制移住",
      "• 十字軍遠征中にユダヤ人も虐殺",
      "• 「キリストを殺した民族」として差別",
      "• 1492年　スペインからユダヤ人を全員追放"],
     RED, LIGHT_RED),
    ("ロシア帝国\n（19世紀）",
     ["• ポグロム（組織的ユダヤ人迫害）が頻発",
      "• ロシア各地で暴徒がユダヤ人を虐殺・財産略奪",
      "• 数十万人がロシアを離れパレスチナへ移住開始",
      "• →これが第一次アリヤー（移住の波）の引き金に"],
     AMBER, LIGHT_AMBER),
    ("ナチスドイツ\n（1933〜45年）",
     ["• 1933年　ヒトラー政権成立・ユダヤ人迫害開始",
      "• 1935年　ニュルンベルク法（市民権剥奪）",
      "• 1938年　水晶の夜（全国規模のポグロム）",
      "• 1942年　ホロコースト組織化・600万人殺害"],
     RGBColor(0x6A,0x1B,0x9A), LIGHT_PURPLE),
]

for i, (era_name, points, c, lc) in enumerate(era):
    x = 0.35 + i*4.25
    y_top = 1.05
    rect(s, x+1.85, y_top+0.25, 0.06, 0.55, c)  # 縦線（タイムラインから）
    rect(s, x, y_top+0.8, 3.9, 0.5, c)
    tb(s, era_name, x+0.1, y_top+0.82, 3.7, 0.46, size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, x, y_top+1.3, 3.9, 4.5, lc, line_color=c, line_w=0.5)
    for j, pt in enumerate(points):
        tb(s, pt, x+0.12, y_top+1.42+j*0.88, 3.7, 0.75, size=12, color=DARK)

# =============================================
# SLIDE 8: ホロコーストとシオニズム
# =============================================
s = blank()
header(s, "ホロコーストがシオニズムを決定的に加速させた", accent=RED, num="2-2")

# 原因 → 結果 図解
rect(s, 0.4, 1.4, 5.5, 4.6, LIGHT_RED, line_color=RED, line_w=1)
tb(s, "ホロコーストの衝撃", 0.55, 1.45, 5.2, 0.45, size=16, bold=True, color=RED)
facts = [
    "ヨーロッパのユダヤ人 900万人のうち",
    "約 600万人（67%）が殺害された",
    "",
    "• ガス室・強制収容所での組織的虐殺",
    "• 「文明国」ドイツで起きた人類史上最大規模の",
    "  民族虐殺",
    "• 誰も助けてくれなかった。どの国も受け入れ",
    "  なかった",
    "",
    "「国家を持たない民族は守られない」",
]
for j, f in enumerate(facts):
    bold = "「" in f
    clr = RED if bold else DARK
    tb(s, f, 0.6, 1.95+j*0.37, 5.1, 0.38, size=12, bold=bold, color=clr)

# 矢印
tb(s, "▶▶▶", 6.1, 3.3, 1.1, 0.6, size=24, bold=True, color=RED, align=PP_ALIGN.CENTER)

rect(s, 7.3, 1.4, 5.6, 4.6, LIGHT_GREEN, line_color=GREEN, line_w=1)
tb(s, "シオニズム運動への影響", 7.45, 1.45, 5.3, 0.45, size=16, bold=True, color=GREEN)
effects = [
    "① アメリカのユダヤ人社会が決定的に動いた",
    "   →米政府へのロビー活動が本格化",
    "",
    "② 生き残ったユダヤ人がパレスチナへ大量移住",
    "   →1945〜48年で約10万人が移住",
    "",
    "③ 国際社会の「ユダヤ国家」への同情・支持",
    "   →1947年国連分割決議の可決へ",
    "",
    "④ 「二度とホロコーストを起こさせない」",
    "   →強力な自衛優先の国家観がイスラエルに根付く",
]
for j, e in enumerate(effects):
    bold = e.startswith("①") or e.startswith("②") or e.startswith("③") or e.startswith("④")
    tb(s, e, 7.45, 1.95+j*0.37, 5.3, 0.38, size=12, bold=bold, color=DARK)


# =============================================
# SLIDE 9: 第3章 章タイトル
# =============================================
chapter_slide("第3章：シオニズムと英国の三枚舌外交", "1880年代〜1920年代　─　現代の紛争を生んだ「矛盾した約束」", AMBER)

# =============================================
# SLIDE 10: オスマン帝国時代のパレスチナ
# =============================================
s = blank()
header(s, "オスマン帝国下のパレスチナ：多様な民族の共存（1517〜1917）", accent=AMBER, num="3-1")

rect(s, 0.4, 1.4, 12.53, 2.3, LIGHT_AMBER, line_color=AMBER, line_w=0.5)
tb(s, "オスマン帝国時代（約400年間）のパレスチナの状況",
   0.55, 1.45, 12, 0.4, size=15, bold=True, color=AMBER)
tb(s, "アジア・ヨーロッパ・アフリカが交差するパレスチナは、ユダヤ教徒・キリスト教徒・イスラム教徒が"
      "比較的平和的に共存していた地域だった。",
   0.55, 1.9, 12, 0.55, size=13, color=DARK)

# 人口構成 棒グラフ的表示
tb(s, "パレスチナの人口構成の変化", 0.55, 2.6, 4, 0.4, size=14, bold=True, color=DARK)

years_data = [
    ("1880年代", 95, 5),
    ("1910年代", 88, 12),
    ("1930年代", 72, 28),
    ("1947年",   67, 33),
]

for i, (yr, arab, jew) in enumerate(years_data):
    x = 0.6 + i * 3.1
    tb(s, yr, x, 3.05, 2.8, 0.35, size=13, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    bar_h = 2.0
    arab_h = bar_h * arab / 100
    jew_h  = bar_h * jew / 100
    rect(s, x+0.3, 3.4, 0.9, arab_h, GREEN)
    rect(s, x+1.3, 3.4 + arab_h - jew_h, 0.9, jew_h, BLUE)
    tb(s, f"アラブ人\n{arab}%", x+0.3, 3.42, 0.9, arab_h-0.05, size=10, color=WHITE, align=PP_ALIGN.CENTER)
    tb(s, f"ユダヤ人\n{jew}%", x+1.3, 3.4+arab_h-jew_h+0.05, 0.9, jew_h-0.1, size=10, color=WHITE, align=PP_ALIGN.CENTER)

# 凡例
rect(s, 0.6, 5.65, 0.35, 0.25, GREEN)
tb(s, "アラブ人（イスラム教徒・キリスト教徒）", 1.05, 5.65, 4.5, 0.28, size=12, color=DARK)
rect(s, 6.0, 5.65, 0.35, 0.25, BLUE)
tb(s, "ユダヤ人（移住者を含む）", 6.45, 5.65, 4.0, 0.28, size=12, color=DARK)

rect(s, 0.4, 6.05, 12.53, 1.2, LIGHT_BLUE, line_color=BLUE, line_w=0.5)
tb(s, "👉 なぜユダヤ人が増えたのか？", 0.6, 6.1, 5, 0.35, size=13, bold=True, color=BLUE)
tb(s, "ロシアのポグロム（迫害）から逃れたユダヤ人が「先祖の地」パレスチナへ移住開始（第一次アリヤー）。\n"
      "ユダヤ系資本がアラブ地主から土地を購入→アラブ農民が土地を失っていく", 0.6, 6.5, 12.3, 0.68, size=12, color=DARK)

# =============================================
# SLIDE 11: 英国の三枚舌外交
# =============================================
s = blank()
header(s, "英国の「三枚舌外交」─ 現代の紛争の根源", accent=AMBER, num="3-2")

tb(s, "第一次世界大戦中（1914〜1918年）、英国は中東で戦略的利益のため「矛盾する3つの約束」を同時に行った。",
   0.4, 1.2, 12.53, 0.55, size=13, color=DARK)

# 3ボックス
promises = [
    ("フセイン＝マクマホン協定\n（1915年）",
     "アラブ人への約束",
     ["「オスマン帝国に反乱を起こせば", "アラブ独立国家の樹立を支援する」", "",
      "→アラブ人はオスマンに反旗を翻し", "　英国に協力した"],
     GREEN, LIGHT_GREEN, "✅ アラブ人が受け取った約束"),
    ("バルフォア宣言\n（1917年）",
     "ユダヤ人への約束",
     ["「パレスチナにユダヤ人の", "民族的郷土の建設を支持する」", "",
      "→世界中のユダヤ人から歓迎", "→米国ユダヤ人の支持獲得が目的"],
     BLUE, LIGHT_BLUE, "✅ ユダヤ人が受け取った約束"),
    ("サイクス＝ピコ協定\n（1916年）",
     "英仏間の密約",
     ["「戦後、オスマン帝国の領土を", "英国とフランスで分割支配する」", "",
      "→英仏が中東を植民地として", "　管理する計画"],
     RED, LIGHT_RED, "⚠️ アラブ人には秘密にされた密約"),
]

for i, (title, sub, points, c, lc, note) in enumerate(promises):
    x = 0.4 + i * 4.28
    rect(s, x, 1.95, 3.95, 0.65, c)
    tb(s, title, x+0.1, 1.97, 3.75, 0.62, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    tb(s, sub,   x+0.1, 2.62, 3.75, 0.35, size=12, bold=True, color=c)
    rect(s, x, 2.97, 3.95, 2.45, lc, line_color=c, line_w=0.5)
    for j, pt in enumerate(points):
        tb(s, pt, x+0.12, 3.05+j*0.38, 3.72, 0.38, size=11, color=DARK)
    tb(s, note, x, 5.5, 3.95, 0.4, size=11, bold=True, color=c)

# 下部結論
rect(s, 0.4, 5.95, 12.53, 1.3, LIGHT_RED, line_color=RED, line_w=1)
tb(s, "🔴 問題の核心", 0.6, 6.0, 3, 0.38, size=14, bold=True, color=RED)
tb(s, "パレスチナ同一地域に対し、アラブ人とユダヤ人の両方に「あなたたちの土地だ」と約束した。\n"
      "この矛盾した二枚舌（実際は三枚舌）外交が、100年以上続く紛争の根本的原因になった。",
   0.6, 6.42, 12.3, 0.75, size=13, color=DARK)


# =============================================
# SLIDE 12: 第4章 章タイトル
# =============================================
chapter_slide("第4章：イスラエル建国とナクバ", "1947〜1949年　─　一方の「建国の夢」が他方の「大災厄」に", GREEN)

# =============================================
# SLIDE 13: 1947年国連分割決議
# =============================================
s = blank()
header(s, "1947年 国連パレスチナ分割決議（181号）", accent=GREEN, num="4-1")

tb(s, "第二次世界大戦後、英国は問題解決を国連に委託。1947年11月29日、国連総会で分割案が採決された。",
   0.4, 1.2, 12.53, 0.5, size=13, color=DARK)

# 採決結果
rect(s, 0.4, 1.85, 12.53, 0.5, LIGHT_GRAY)
tb(s, "📊 採決結果：", 0.6, 1.88, 2.5, 0.42, size=14, bold=True, color=DARK)
tb(s, "賛成 33", 3.2, 1.88, 1.8, 0.42, size=16, bold=True, color=GREEN)
tb(s, "反対 13", 5.2, 1.88, 1.8, 0.42, size=16, bold=True, color=RED)
tb(s, "棄権 10", 7.2, 1.88, 1.8, 0.42, size=16, bold=True, color=GRAY)
tb(s, "賛成：米・ソ・欧州各国　　反対：アラブ全国・イスラム諸国　　棄権：英国ほか",
   9.2, 1.93, 3.7, 0.38, size=10, color=GRAY)

# 土地配分の図（棒グラフ的）
tb(s, "土地配分の比較", 0.5, 2.5, 4, 0.4, size=15, bold=True, color=DARK)

# 人口
rect(s, 0.5, 3.0, 5.5, 0.38, DARK)
tb(s, "人口構成（1947年）", 0.6, 3.02, 5.3, 0.34, size=13, bold=True, color=WHITE)
rect(s, 0.5, 3.38, 3.69, 0.55, GREEN)
tb(s, "アラブ人 67%（約130万人）", 0.65, 3.42, 3.5, 0.45, size=12, color=WHITE)
rect(s, 4.19, 3.38, 1.81, 0.55, BLUE)
tb(s, "ユダヤ人 33%（約60万人）", 4.25, 3.42, 1.65, 0.45, size=11, color=WHITE)

# 土地配分
rect(s, 0.5, 4.1, 5.5, 0.38, DARK)
tb(s, "分割決議の土地配分", 0.6, 4.12, 5.3, 0.34, size=13, bold=True, color=WHITE)
rect(s, 0.5, 4.48, 2.365, 0.65, GREEN)
tb(s, "アラブ人国家 43%", 0.55, 4.55, 2.2, 0.52, size=11, color=WHITE, align=PP_ALIGN.CENTER)
rect(s, 2.865, 4.48, 3.085, 0.65, BLUE)
tb(s, "ユダヤ人国家 56%", 2.92, 4.55, 2.9, 0.52, size=12, color=WHITE, align=PP_ALIGN.CENTER)
rect(s, 5.95, 4.48, 0.055, 0.65, RED)

# 矛盾の指摘
rect(s, 0.5, 5.35, 5.5, 1.1, LIGHT_RED, line_color=RED, line_w=0.5)
tb(s, "⚠️ 分割案の矛盾点", 0.65, 5.38, 5.1, 0.38, size=13, bold=True, color=RED)
tb(s, "人口の33%しかいないユダヤ人に56%の土地を配分\n"
      "→ アラブ諸国が全員拒否・「受け入れられない」と反発",
   0.65, 5.8, 5.2, 0.58, size=12, color=DARK)

# 右側：エルサレム
rect(s, 6.4, 2.5, 6.5, 4.9, LIGHT_BLUE, line_color=BLUE, line_w=0.5)
tb(s, "🕌 エルサレムの特別な立場", 6.55, 2.55, 6.2, 0.4, size=14, bold=True, color=BLUE)
jerusalem_info = [
    "国連分割案では「エルサレム」は",
    "どちらの国家にも属さない",
    "「国際管理地区」として扱われた。",
    "",
    "なぜか？",
    "エルサレムは世界三大宗教すべての聖地：",
    "• ユダヤ教：嘆きの壁（第二神殿の遺跡）",
    "• キリスト教：イエスの受難の地",
    "• イスラム教：岩のドーム（昇天の聖地）",
    "",
    "この「聖地の分け合い」が",
    "今でも紛争の最大の火種になっている。",
]
for j, line in enumerate(jerusalem_info):
    bold = line.startswith("•") or line.startswith("な") or line.startswith("エル") or "聖地" in line
    tb(s, line, 6.55, 3.0+j*0.3, 6.2, 0.3, size=11, bold=False, color=DARK if not "聖地" in line else BLUE)


# =============================================
# SLIDE 14: イスラエル建国とナクバ
# =============================================
s = blank()
header(s, "1948年：イスラエル建国 ＝ パレスチナ人のナクバ（大災厄）", accent=GREEN, num="4-2")

# 左：イスラエル側
rect(s, 0.4, 1.3, 5.9, 0.45, GREEN)
tb(s, "🇮🇱 イスラエル側：「建国の日」", 0.55, 1.33, 5.6, 0.4, size=15, bold=True, color=WHITE)
israel_events = [
    "1948年5月14日　イスラエル独立宣言",
    "（分割案56%より広い土地を主張）",
    "→ 米国が11分後に承認",
    "→ ソ連も承認",
    "→ 翌日アラブ5か国が侵攻",
    "　（エジプト・ヨルダン・シリア・イラク・レバノン）",
    "第一次中東戦争（1948〜49年）",
    "→ イスラエルが勝利",
    "→ 最終的に全土の78%を支配",
]
rect(s, 0.4, 1.75, 5.9, 4.5, LIGHT_GREEN, line_color=GREEN, line_w=0.5)
for j, ev in enumerate(israel_events):
    bold = "独立宣言" in ev or "勝利" in ev or "78%" in ev
    tb(s, ev, 0.55, 1.85+j*0.46, 5.6, 0.44, size=12, bold=bold, color=DARK)

# 右：パレスチナ側
rect(s, 6.6, 1.3, 6.3, 0.45, RED)
tb(s, "🇵🇸 パレスチナ側：「ナクバ（大災厄）」", 6.75, 1.33, 6.0, 0.4, size=15, bold=True, color=WHITE)
nakba_events = [
    "同じ1948年に何が起きたか：",
    "",
    "• 約450か村が破壊・廃墟に",
    "• 70万人以上のパレスチナ人が",
    "　自宅・土地を追われ難民化",
    "• 多くは「すぐ帰れる」と信じて",
    "　鍵を持って逃げた",
    "→ 75年以上経た今も帰れていない",
    "",
    "「ナクバ（大災厄）」",
    "5月15日はパレスチナの",
    "「ナクバの日」として",
    "毎年追悼される",
]
rect(s, 6.6, 1.75, 6.3, 4.5, LIGHT_RED, line_color=RED, line_w=0.5)
for j, ev in enumerate(nakba_events):
    bold = "70万人" in ev or "ナクバ" in ev
    tb(s, ev, 6.75, 1.85+j*0.32, 6.0, 0.32, size=12, bold=bold, color=DARK)

# 下部
rect(s, 0.4, 6.4, 12.53, 0.85, LIGHT_AMBER, line_color=AMBER, line_w=0.5)
tb(s, "💡 二つの「物語」が今も対立している",
   0.6, 6.43, 6, 0.38, size=14, bold=True, color=AMBER)
tb(s, "イスラエルにとっては「待ち望んだ建国の日」、パレスチナ人にとっては「奪われた故郷の日」。\n"
      "この認識の根本的なズレが、和平を極めて困難にしている。",
   0.6, 6.85, 12.3, 0.3, size=12, color=DARK)


# =============================================
# SLIDE 15: 第5章 章タイトル
# =============================================
chapter_slide("第5章：中東戦争の時代", "1956〜1979年　─　4度の戦争と石油危機、そして和平の芽", PURPLE)

# =============================================
# SLIDE 16: 第2次・第3次中東戦争
# =============================================
s = blank()
header(s, "第2次・第3次中東戦争：石油危機と占領地の拡大", accent=PURPLE, num="5-1")

# 第2次
rect(s, 0.4, 1.3, 5.9, 0.5, PURPLE)
tb(s, "第2次中東戦争（1956年）スエズ危機", 0.55, 1.33, 5.65, 0.44, size=14, bold=True, color=WHITE)
rect(s, 0.4, 1.8, 5.9, 2.85, LIGHT_PURPLE, line_color=PURPLE, line_w=0.5)
suez = [
    "背景：ナセル大統領がエジプト民族主義を高揚",
    "→ スエズ運河（英仏資本）の国有化を宣言",
    "→ 英・仏・イスラエルがエジプトを攻撃",
    "→ 米ソが圧力をかけ英仏が撤退",
    "→ エジプトの「道義的勝利」",
    "→ ナセルが汎アラブ主義の英雄に",
    "→ 英国の中東覇権が終焉を迎えた",
]
for j, l in enumerate(suez):
    tb(s, l, 0.55, 1.9+j*0.38, 5.6, 0.37, size=12, color=DARK)

# 第3次
rect(s, 6.6, 1.3, 6.3, 0.5, BLUE)
tb(s, "第3次中東戦争（1967年）六日戦争", 6.75, 1.33, 6.05, 0.44, size=14, bold=True, color=WHITE)
rect(s, 6.6, 1.8, 6.3, 2.85, LIGHT_BLUE, line_color=BLUE, line_w=0.5)
sixday = [
    "背景：アラブ諸国がイスラエルへの圧力強化",
    "→ イスラエルが電撃的先制空爆を実施",
    "→ わずか6日間でアラブ空軍を壊滅",
    "→ イスラエルが占領した地域：",
    "   ・ガザ地区（エジプト管理）",
    "   ・ヨルダン川西岸（ヨルダン管理）",
    "   ・ゴラン高原（シリア）",
    "   ・シナイ半島（エジプト）",
    "→ 100万人以上の新たなパレスチナ難民",
]
for j, l in enumerate(sixday):
    bold = "・" in l
    tb(s, l, 6.75, 1.9+j*0.3, 6.05, 0.3, size=11.5, bold=bold, color=DARK)

# 占領地の影響
rect(s, 0.4, 4.8, 12.53, 2.0, LIGHT_AMBER, line_color=AMBER, line_w=0.5)
tb(s, "⚡ 六日戦争（第3次）の歴史的影響", 0.6, 4.85, 6, 0.4, size=15, bold=True, color=AMBER)
tb(s, "国連安保理決議242号「占領地からの撤退を求める」→ イスラエルは応じず",
   0.6, 5.3, 12.2, 0.38, size=13, color=DARK)
tb(s, "占領地に「入植地」の建設を開始→現在も拡大中→これが和平の大きな障壁になっている",
   0.6, 5.72, 12.2, 0.38, size=13, bold=True, color=RED)
tb(s, "パレスチナ人はイスラエル軍の支配下に置かれ、移動・生活を厳しく制限される「占領状態」が始まる",
   0.6, 6.15, 12.2, 0.38, size=13, color=DARK)

# =============================================
# SLIDE 17: 第4次中東戦争・オイルショック
# =============================================
s = blank()
header(s, "第4次中東戦争（1973年）とオイルショック：石油が武器になった日", accent=PURPLE, num="5-2")

# 経緯
steps4 = [
    ("① 奇襲攻撃\n(10月6日)",
     "ヨムキプール（ユダヤの贖罪の日）に\nエジプト・シリアが南北から奇襲\n→ イスラエルが初めて劣勢に立たされる",
     AMBER, LIGHT_AMBER),
    ("② イスラエル\n反撃・優位に",
     "米国がイスラエルへ武器緊急輸送\n→ イスラエルが徐々に反撃\n→ 最終的に占領地を維持",
     BLUE, LIGHT_BLUE),
    ("③ 石油禁輸\n(10月17日)",
     "OAPECがイスラエル支援国への\n原油輸出停止を決定\n→ 石油価格が約4倍に急騰",
     RED, LIGHT_RED),
    ("④ 世界への\n衝撃",
     "第1次オイルショック\n・日本でも「狂乱物価」トイレットペーパー買い占め\n・欧米で景気後退",
     PURPLE, LIGHT_PURPLE),
]
for i, (title, desc, c, lc) in enumerate(steps4):
    x = 0.4 + i*3.23
    rect(s, x, 1.35, 2.98, 0.6, c)
    tb(s, title, x+0.1, 1.38, 2.78, 0.56, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, x, 1.95, 2.98, 2.6, lc, line_color=c, line_w=0.5)
    tb(s, desc, x+0.12, 2.05, 2.74, 2.42, size=12, color=DARK)
    if i<3:
        tb(s, "▶", x+2.98, 2.6, 0.22, 0.5, size=16, bold=True, color=c, align=PP_ALIGN.CENTER)

# 日本への影響ボックス
rect(s, 0.4, 4.75, 5.9, 2.55, LIGHT_RED, line_color=RED, line_w=0.5)
tb(s, "🇯🇵 日本への影響", 0.6, 4.8, 5.5, 0.4, size=14, bold=True, color=RED)
jp = ["日本の中東石油依存度：当時約85%",
      "→ 「石油ショック」で日本経済が大混乱",
      "→ インフレ・物資不足・景気後退",
      "この教訓から日本は省エネ・エネルギー",
      "多様化政策を推進"]
for j, l in enumerate(jp):
    tb(s, l, 0.6, 5.27+j*0.38, 5.6, 0.37, size=12, color=DARK)

# 歴史的意義
rect(s, 6.6, 4.75, 6.3, 2.55, LIGHT_AMBER, line_color=AMBER, line_w=0.5)
tb(s, "📌 歴史的意義", 6.8, 4.8, 5.9, 0.4, size=14, bold=True, color=AMBER)
significance = [
    "「石油は経済の武器になる」という認識が世界に広まる",
    "→ 中東産油国の政治的影響力が急上昇",
    "→ 大国が中東の安定に必死になる理由",
    "イスラエルの「無敵神話」が崩れた",
    "→ 1979年にエジプトと平和条約（キャンプ・デービッド合意）",
]
for j, l in enumerate(significance):
    bold = "石油" in l or "無敵" in l or "1979年" in l
    tb(s, l, 6.8, 5.27+j*0.42, 5.9, 0.4, size=12, bold=bold, color=DARK)


# =============================================
# SLIDE 18: 第6章 章タイトル
# =============================================
chapter_slide("第6章：和平交渉と崩壊", "1979〜2007年　─　平和への希望と挫折の繰り返し", RGBColor(0x00,0x7B,0x83))

# =============================================
# SLIDE 19: イラン革命1979
# =============================================
s = blank()
TEAL = RGBColor(0x00,0x7B,0x83)
LIGHT_TEAL = RGBColor(0xD0,0xF0,0xF3)
header(s, "1979年：イラン革命が中東の構図を一変させた", accent=TEAL, num="6-1")

# Before/After 比較
rect(s, 0.4, 1.3, 5.9, 0.45, GREEN)
tb(s, "革命前のイラン（パフラヴィー朝）", 0.55, 1.33, 5.65, 0.4, size=14, bold=True, color=WHITE)
before = [
    "• 親米・親イスラエル路線",
    "• イスラエルと正式外交関係",
    "• 近代化（西洋化）政策を推進",
    "• 米国から大量の武器購入",
    "• 中東の「親米柱石」の一つ",
]
rect(s, 0.4, 1.75, 5.9, 2.7, LIGHT_GREEN, line_color=GREEN, line_w=0.5)
for j, l in enumerate(before):
    tb(s, l, 0.55, 1.85+j*0.52, 5.65, 0.48, size=13, color=DARK)

tb(s, "革命！\n▼▼▼", 6.1, 2.5, 1.1, 1.1, size=18, bold=True, color=RED, align=PP_ALIGN.CENTER)

rect(s, 7.3, 1.3, 5.9, 0.45, RED)
tb(s, "革命後のイラン（イスラム共和国）", 7.45, 1.33, 5.65, 0.4, size=14, bold=True, color=WHITE)
after = [
    "• 反米・反イスラエルを国是に",
    "• イスラエルとの国交断絶",
    "• 「シオニズムは消えるべき」",
    "• パレスチナ武装組織への支援開始",
    "• イスラム法（シャリア）による統治",
]
rect(s, 7.3, 1.75, 5.9, 2.7, LIGHT_RED, line_color=RED, line_w=0.5)
for j, l in enumerate(after):
    tb(s, l, 7.45, 1.85+j*0.52, 5.65, 0.48, size=13, color=DARK)

# 影響
rect(s, 0.4, 4.65, 12.53, 0.45, TEAL)
tb(s, "イラン革命が中東にもたらした構造的変化", 0.6, 4.68, 12, 0.4, size=15, bold=True, color=WHITE)
impacts = [
    ("シーア派対スンニ派\nの宗派対立が激化",
     "イランはシーア派の盟主として\n湾岸アラブ（スンニ派）と対立\nサウジアラビアとの対立深まる",
     RED),
    ("「抵抗の枢軸」\nの形成始まる",
     "ヒズボラ（レバノン）設立（1982）\nハマス支援開始（1990年代）\nイランの代理勢力戦略スタート",
     TEAL),
    ("イラク・イラン戦争\n（1980〜1988年）",
     "サダム・フセインのイラクが\nイランに侵攻→8年間の消耗戦\n→中東の不安定化が加速",
     AMBER),
]
for i, (title, desc, c) in enumerate(impacts):
    x = 0.4 + i*4.28
    rect(s, x, 5.25, 3.95, 0.5, c)
    tb(s, title, x+0.1, 5.28, 3.75, 0.46, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, x, 5.75, 3.95, 1.5, LIGHT_TEAL, line_color=c, line_w=0.5)
    tb(s, desc, x+0.12, 5.85, 3.72, 1.3, size=12, color=DARK)

# =============================================
# SLIDE 20: インティファーダとオスロ合意
# =============================================
s = blank()
header(s, "インティファーダ（民衆蜂起）とオスロ合意：和平への希望", accent=TEAL, num="6-2")

# 横タイムライン
rect(s, 0.4, 2.0, 12.53, 0.06, TEAL)

milestones = [
    (0.5, "1987年", "第1次インティファーダ", "ガザから始まった民衆蜂起\n石・火炎瓶でイスラエル軍に抵抗\n世界が占領の実態を知る", RED),
    (3.4, "1991年", "マドリード和平会議", "米・ソ主導の和平交渉スタート\nPLOが初めて交渉のテーブルへ", AMBER),
    (6.3, "1993年", "オスロ合意（最大の成果）", "ラビン×アラファト\n相互承認＋暫定自治\n「二国家解決」への道が開ける", GREEN),
    (9.3, "1994年", "パレスチナ自治政府\n発足・ノーベル平和賞", "ガザ・エリコで自治開始\nラビン・アラファト・ペレスが\nノーベル平和賞受賞", GREEN),
]

for x, year, title, desc, c in milestones:
    rect(s, x+0.6, 1.85, 0.2, 0.35, c)
    tb(s, year, x+0.25, 1.4, 2.5, 0.45, size=12, bold=True, color=c, align=PP_ALIGN.CENTER)
    rect(s, x+0.1, 2.15, 2.8, 0.42, c)
    tb(s, title, x+0.2, 2.18, 2.6, 0.38, size=12, bold=True, color=WHITE)
    rect(s, x+0.1, 2.57, 2.8, 1.85, LIGHT_TEAL, line_color=c, line_w=0.5)
    tb(s, desc, x+0.2, 2.67, 2.6, 1.65, size=11, color=DARK)

# オスロ合意詳細
rect(s, 0.4, 4.6, 12.53, 0.4, GREEN)
tb(s, "📜 オスロ合意（1993年）の内容", 0.6, 4.63, 12, 0.36, size=14, bold=True, color=WHITE)
rect(s, 0.4, 5.0, 12.53, 2.25, LIGHT_GREEN, line_color=GREEN, line_w=0.5)
oslo = [
    ("イスラエルが「PLO（パレスチナ解放機構）」を正式に交渉相手として承認",
     "PLOが「イスラエルの存在権」を認め、武力闘争を放棄"),
    ("ガザ・エリコでパレスチナ暫定自治を開始（5年間の計画）",
     "→ 最終的地位（エルサレム・難民・国境）は「後の交渉」に先送り"),
    ("⚠️ 「先送り」にされた問題が後の和平崩壊を招く",
     "  最も困難な問題（エルサレムの帰属・難民の帰還権）を先延ばしにした限界"),
]
for j, (l1, l2) in enumerate(oslo):
    tb(s, "• " + l1, 0.6, 5.1+j*0.68, 12.3, 0.32, size=12, color=DARK)
    tb(s, "  " + l2, 0.6, 5.44+j*0.68, 12.3, 0.28, size=11, color=GRAY)


# =============================================
# SLIDE 21: 和平の崩壊・ハマスの台頭
# =============================================
s = blank()
TEAL = RGBColor(0x00,0x7B,0x83)
LIGHT_TEAL = RGBColor(0xD0,0xF0,0xF3)
header(s, "和平の崩壊からハマスのガザ支配へ（2000〜2007年）", accent=TEAL, num="6-3")

cascade = [
    ("2000年\nキャンプ・デービッド\n会談決裂",
     "クリントン仲介の和平交渉\n→ エルサレムの帰属で合意できず\n→ 交渉は完全に決裂", RED),
    ("2000年9月\nシャロンの「神殿の丘」\n訪問",
     "イスラエル野党党首シャロンが\nイスラム教の聖地を訪問\n→ 挑発と受け取られ暴動勃発", RED),
    ("2000〜2005年\n第2次インティファーダ",
     "5年間で約5,000人死亡\n（パレスチナ人3,200人・イスラエル人1,100人）\n→ 和平ムード完全に崩壊", RED),
    ("2004年\nアラファト死去",
     "カリスマ指導者の死去\n→ パレスチナ指導部が分裂\n→ 和平交渉の求心力を失う", AMBER),
    ("2006年\nハマスが選挙勝利",
     "パレスチナ議会選でハマスが勝利\n→ 欧米がボイコット・経済制裁\n→ ファタハ（自治政府）と対立激化", RGBColor(0x6A,0x1B,0x9A)),
    ("2007年\nハマスがガザを\n武力制圧",
     "ガザ：ハマス支配\nヨルダン川西岸：ファタハ支配\n→ パレスチナが「2つの政体」に分断\n→ ガザ封鎖開始（出入りを厳しく制限）", RED),
]

for i, (year, desc, c) in enumerate(cascade):
    col = i % 3
    row = i // 3
    x = 0.4 + col * 4.28
    y = 1.3 + row * 2.85
    rect(s, x, y, 3.95, 0.65, c)
    tb(s, year, x+0.1, y+0.05, 3.75, 0.58, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, x, y+0.65, 3.95, 2.0, LIGHT_RED if c==RED else (LIGHT_AMBER if c==AMBER else LIGHT_PURPLE), line_color=c, line_w=0.5)
    tb(s, desc, x+0.12, y+0.75, 3.72, 1.8, size=11, color=DARK)

# =============================================
# SLIDE 22: 第7章 章タイトル
# =============================================
chapter_slide("第7章：抵抗の枢軸とイランの戦略", "2007〜2022年　─　イランがいかに「代理勢力」で中東を動かすか",
              RGBColor(0xBF,0x36,0x0C))


# =============================================
# SLIDE 23: 抵抗の枢軸 関係図
# =============================================
s = blank()
ORANGE = RGBColor(0xBF, 0x36, 0x0C)
LIGHT_ORANGE = RGBColor(0xFD, 0xE8, 0xE0)
header(s, "「抵抗の枢軸」─ イランを中心とした代理勢力ネットワーク", accent=ORANGE, num="7-1")

# 中心：イラン
rect(s, 5.4, 2.6, 2.5, 1.0, ORANGE)
tb(s, "🇮🇷 イラン\n（抵抗の枢軸 中心）", 5.4, 2.65, 2.5, 0.9, size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# 代理勢力 5つ（周囲に配置）
proxies = [
    (0.35, 1.3, "🇱🇧 ヒズボラ\n（レバノン）",
     "• 1982年イランが設立支援\n• レバノン南部を実効支配\n• ミサイル15万発保有\n• イスラエル北部への脅威", GREEN),
    (10.0, 1.3, "🇸🇾 シリア\n（アサド政権）",
     "• イランの武器輸送ルート\n• ヒズボラへの橋渡し役\n• 2011年内戦でイランが支援\n• アサドを守るためロシアも介入", BLUE),
    (0.35, 4.3, "🇵🇸 ハマス\n（ガザ）",
     "• 資金・武器・訓練を供与\n• イスラエルへのロケット攻撃\n• 「抵抗」のシンボルとして機能\n• ※一時関係悪化（シリア内戦）", RED),
    (10.0, 4.3, "🇮🇶 イラク民兵\n（PMF：人民動員隊）",
     "• イランの指導下にあるシーア派民兵\n• イラク駐留米軍を攻撃\n• イラク政府内でも影響力大\n• 2019年 司令官カセム・スレイマニ暗殺", AMBER),
    (5.0, 5.8, "🇾🇪 フーシ派\n（イエメン）",
     "• 2014年にイエメン首都制圧\n• イランから武器・資金供与\n• 2023年から紅海で船舶攻撃\n• ホルムズ・紅海航路を脅かす", PURPLE),
]

for px, py, title, desc, c in proxies:
    rect(s, px, py, 3.4, 0.55, c)
    tb(s, title, px+0.1, py+0.05, 3.2, 0.48, size=13, bold=True, color=WHITE)
    rect(s, px, py+0.55, 3.4, 1.65, RGBColor(0xF0,0xF4,0xFF) if c==BLUE else LIGHT_ORANGE, line_color=c, line_w=0.5)
    tb(s, desc, px+0.12, py+0.65, 3.18, 1.45, size=10.5, color=DARK)

# 矢印（線で代用）
rect(s, 3.75, 2.6, 1.65, 0.06, ORANGE)   # ヒズボラ→イラン
rect(s, 7.9, 2.6, 2.1, 0.06, ORANGE)    # イラン→シリア
rect(s, 3.75, 4.6, 1.65, 0.06, ORANGE)  # ハマス→イラン
rect(s, 7.9, 4.6, 2.1, 0.06, ORANGE)   # イラン→イラク
rect(s, 6.3, 3.55, 0.06, 2.35, ORANGE)  # イラン→フーシ

# 目的ボックス
rect(s, 4.2, 7.0, 5.0, 0.28, ORANGE)
tb(s, "目的：直接衝突を避けながらイスラエルと米国を「包囲」する", 4.2, 7.01, 5.0, 0.26, size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# =============================================
# SLIDE 24: イランの核戦略
# =============================================
s = blank()
header(s, "イランの核開発問題：なぜイスラエルが「存亡の危機」と叫ぶのか", accent=ORANGE, num="7-2")

# タイムライン
rect(s, 0.9, 1.3, 0.06, 5.5, ORANGE)  # 縦線

nuke_events = [
    ("1950年代", "米国支援のもと核研究を開始（「原子力の平和利用」）", BLUE),
    ("1979年", "イラン革命後、核開発を一時凍結。反米路線に転換", GREEN),
    ("1980年代", "イラン・イラク戦争でイラクの化学兵器に悩まされ核開発を再開", RED),
    ("2002年", "イラン国内に秘密の核施設が発覚→国際問題化（IAEA が査察要求）", RED),
    ("2006年", "ウラン濃縮に成功と発表→国連制裁開始", AMBER),
    ("2015年", "JCPOA（核合意）締結：濃縮制限と引き換えに制裁解除（オバマ政権）", GREEN),
    ("2018年", "トランプ大統領がJCPOAから一方的離脱→制裁再開→イランが濃縮再開", RED),
    ("2023年", "ウラン濃縮が兵器級（90%）に迫るレベルへ→核保有まで「数週間」とも", RED),
]

for i, (year, desc, c) in enumerate(nuke_events):
    y = 1.35 + i*0.66
    rect(s, 0.78, y-0.09, 0.28, 0.25, c)
    rect(s, 0.96, y+0.03, 0.65, 0.06, c)
    rect(s, 1.65, y-0.18, 1.85, 0.28, c)
    tb(s, year, 1.67, y-0.16, 1.82, 0.26, size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    tb(s, desc, 3.6, y-0.18, 9.5, 0.44, size=12, color=DARK)

# 右下解説
rect(s, 8.5, 5.5, 4.5, 1.8, LIGHT_RED, line_color=RED, line_w=0.5)
tb(s, "🔴 なぜイスラエルが「レッドライン」にするか",
   8.65, 5.55, 4.2, 0.4, size=12, bold=True, color=RED)
tb(s, "「イスラエルを地図から消す」と\n公言してきたイランが核を持てば、\nイスラエルの存在そのものへの\n最大の脅威になる。\n→ 核保有「阻止」がイスラエルの\n　 最優先の国家目標",
   8.65, 6.0, 4.2, 1.22, size=11, color=DARK)


# =============================================
# SLIDE 25: 第8章 章タイトル
# =============================================
chapter_slide("第8章：現代の戦争（2023〜2026年）",
              "2023年10月7日から2026年イラン戦争まで", RGBColor(0x1B,0x5E,0x20))

# =============================================
# SLIDE 26: 2023年10月7日
# =============================================
s = blank()
DKGREEN = RGBColor(0x1B,0x5E,0x20)
LTGREEN2 = RGBColor(0xD4,0xED,0xD4)
header(s, "2023年10月7日：ハマスの大規模越境攻撃", accent=RED, num="8-1")

# 事実ボックス
rect(s, 0.4, 1.3, 12.53, 0.5, RED)
tb(s, "📅 2023年10月7日 午前6時29分　─　中東の歴史が変わった日", 0.6, 1.34, 12, 0.44, size=16, bold=True, color=WHITE)

facts_left = [
    "ハマスが実行した攻撃：",
    "• ロケット弾 約3,000発をイスラエルへ一斉発射",
    "• 武装戦闘員が防護フェンスを突破し越境",
    "• 音楽フェスティバルの参加者を虐殺",
    "• 住宅地・キブツ（農業集落）を襲撃",
    "",
    "イスラエル側の被害：",
    "• 死者 約1,200人（過去最大の単日被害）",
    "• 人質 約250人がガザへ連行",
]
rect(s, 0.4, 1.95, 5.9, 4.5, LIGHT_RED, line_color=RED, line_w=0.5)
for j, l in enumerate(facts_left):
    bold = "：" in l and not "•" in l
    tb(s, l, 0.55, 2.05+j*0.46, 5.65, 0.44, size=12, bold=bold, color=DARK)

# 背景
rect(s, 6.6, 1.95, 6.3, 4.5, LIGHT_AMBER, line_color=AMBER, line_w=0.5)
tb(s, "📌 攻撃の背景・ハマスの主張", 6.75, 2.0, 6.05, 0.38, size=14, bold=True, color=AMBER)
bg = [
    "① ガザ封鎖16年間（人・物・食料の移動制限）",
    "② ヨルダン川西岸での入植地拡大の加速",
    "③ エルサレムのイスラム聖地へのユダヤ人侵入",
    "④ ネタニヤフ政権の右派化・強硬姿勢",
    "⑤ アラブ諸国（サウジ等）とイスラエルの",
    "　 国交正常化交渉（「パレスチナ置き去り」）",
    "",
    "イスラエルの反応：",
    "→ 「戦争状態」宣言",
    "→ ガザへの完全封鎖（電気・水・食料遮断）",
    "→ 大規模地上侵攻作戦を開始",
]
for j, l in enumerate(bg):
    bold = l.startswith("①") or l.startswith("②") or l.startswith("③") or l.startswith("④") or l.startswith("⑤") or "イスラエルの反応" in l
    tb(s, l, 6.75, 2.42+j*0.37, 6.05, 0.36, size=12, bold=bold, color=DARK)

# =============================================
# SLIDE 27: ガザ戦争の拡大と2026年イラン攻撃
# =============================================
s = blank()
header(s, "ガザ戦争の拡大から2026年イラン攻撃へ", accent=RED, num="8-2")

escalation = [
    ("2023年\n10〜12月",
     "ガザ地上侵攻\n→ 死者4万人超\n→ 病院・学校も被害\n→ 「ジェノサイド」論争",
     RED),
    ("2024年前半",
     "「連帯攻撃」開始\n→ ヒズボラが北から攻撃\n→ フーシが紅海の船舶を攻撃\n→ イラクPMFが米軍基地へ",
     AMBER),
    ("2024年4月",
     "イラン、初めて\nイスラエルを直接攻撃\n（ドローン・ミサイル300発）\n→ イスラエルも反撃",
     ORANGE),
    ("2024年秋",
     "イスラエル反撃強化\n→ ヒズボラ指導者ナスラッラー暗殺\n→ ハマス指導部を次々除去\n→ シリアでアサド政権崩壊",
     PURPLE),
    ("2025年",
     "イランの「枢軸」が\n壊滅的打撃を受ける\n→ ハマス・ヒズボラ弱体化\n→ イラン本体が標的に",
     RGBColor(0x6A,0x1B,0x9A)),
    ("2026年\n2月28日",
     "米・イスラエルが\nイランに大規模攻撃\n→ ハメネイ最高指導者暗殺\n→ 中東秩序の大転換",
     RED),
]

for i, (yr, desc, c) in enumerate(escalation):
    col = i % 3
    row = i // 3
    x = 0.4 + col * 4.28
    y = 1.3 + row * 2.8
    lc = LIGHT_RED if c in (RED, ORANGE) else (LIGHT_PURPLE if c == PURPLE or c == RGBColor(0x6A,0x1B,0x9A) else LIGHT_AMBER)
    rect(s, x, y, 3.95, 0.58, c)
    tb(s, yr, x+0.1, y+0.06, 3.75, 0.5, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, x, y+0.58, 3.95, 1.95, lc, line_color=c, line_w=0.5)
    tb(s, desc, x+0.12, y+0.7, 3.72, 1.75, size=12, color=DARK)


# =============================================
# SLIDE 28: なぜ終わらないのか（構造図）
# =============================================
s = blank()
header(s, "なぜ中東の戦いは終わらないのか？─ 6つの構造的要因", accent=NAVY, num="まとめ")

tb(s, "単純な「宗教対立」ではない。6つの要因が複雑に絡み合い、どれか1つを解決しても他が残る構造になっている。",
   0.4, 1.2, 12.53, 0.5, size=13, color=DARK)

reasons = [
    ("🏛️ 歴史的・領土的対立",
     "1948年以来続く「誰の土地か」問題。\n70万人の難民とその子孫（530万人以上）の帰還権。\n占領地への入植地建設が今も続く。",
     BLUE, LIGHT_BLUE),
    ("🕌 聖地・宗教問題",
     "エルサレムはユダヤ教・キリスト教・イスラム教\n3宗教すべての聖地。「神殿の丘」の帰属を\nどちらも譲れない。",
     AMBER, LIGHT_AMBER),
    ("☢️ 核開発問題",
     "イランの核保有は「イスラエルの存亡」に\n関わる問題。\n交渉→決裂→制裁→濃縮の繰り返しで\n解決の糸口が見えない。",
     RED, LIGHT_RED),
    ("🛢️ 石油利権",
     "世界の石油埋蔵量の約60%が集中。\n大国（米・ロ・中）が自国利益のために\n中東に介入し続ける最大の動機。",
     GREEN, LIGHT_GREEN),
    ("🌐 大国の代理戦争",
     "米国（イスラエル支持）vs イラン（ハマス等支援）。\nロシア・中国も利権をめぐり介入。\n中東は大国の代理戦場になっている。",
     PURPLE, LIGHT_PURPLE),
    ("🔫 非国家主体の台頭",
     "ハマス・ヒズボラ・フーシ派は「国家」ではなく\n国際法の枠組みでは制御しにくい。\n和平合意しても非国家組織は縛れない。",
     RGBColor(0x37,0x47,0x4F), LIGHT_GRAY),
]

for i, (title, desc, c, lc) in enumerate(reasons):
    col = i % 2
    row = i // 2
    x = 0.4 + col * 6.5
    y = 1.85 + row * 1.8
    rect(s, x, y, 6.0, 0.48, c)
    tb(s, title, x+0.12, y+0.06, 5.76, 0.4, size=15, bold=True, color=WHITE)
    rect(s, x, y+0.48, 6.0, 1.2, lc, line_color=c, line_w=0.5)
    tb(s, desc, x+0.12, y+0.58, 5.76, 1.02, size=12, color=DARK)

# =============================================
# SLIDE 29: まとめ・大年表
# =============================================
s = blank()
header(s, "3,200年の歴史を一枚で振り返る", accent=NAVY, num="まとめ")

# 水平タイムライン
rect(s, 0.4, 3.75, 12.53, 0.08, NAVY)

timeline_items = [
    (0.4, "BC\n1200", "出エジプト\n・定住", BLUE),
    (1.15, "BC\n586", "バビロン\n捕囚", RED),
    (1.9, "AD\n135", "ディアス\nポラ完成", RED),
    (2.9, "1880\n年代", "シオニズム\n第1次移住", GREEN),
    (3.9, "1917", "バルフォア\n宣言", AMBER),
    (4.7, "1939\n〜45", "ホロコ\nースト", RED),
    (5.5, "1948", "イスラエル\n建国・ナクバ", BLUE),
    (6.3, "1967", "六日戦争\n占領地拡大", PURPLE),
    (7.1, "1973", "第4次\nオイルショック", AMBER),
    (7.9, "1979", "イラン\n革命", RED),
    (8.7, "1993", "オスロ\n合意", GREEN),
    (9.5, "2007", "ハマス\nガザ支配", RED),
    (10.3,"2023", "10.7\nガザ侵攻", RED),
    (11.1,"2026", "イラン\n攻撃", RGBColor(0x6A,0x1B,0x9A)),
]

for i, (x, year, label, c) in enumerate(timeline_items):
    rect(s, x+0.3, 3.65, 0.18, 0.18, c)
    if i % 2 == 0:
        # 上
        tb(s, year,  x+0.1, 2.5, 0.85, 0.42, size=9, bold=True, color=c, align=PP_ALIGN.CENTER)
        rect(s, x+0.38, 2.95, 0.03, 0.7, c)
        tb(s, label, x+0.0, 1.6, 0.95, 0.85, size=9, color=DARK, align=PP_ALIGN.CENTER)
    else:
        # 下
        tb(s, year,  x+0.1, 4.0, 0.85, 0.42, size=9, bold=True, color=c, align=PP_ALIGN.CENTER)
        rect(s, x+0.38, 4.45, 0.03, 0.6, c)
        tb(s, label, x+0.0, 5.05, 0.95, 0.85, size=9, color=DARK, align=PP_ALIGN.CENTER)

# 下部メッセージ
rect(s, 0.4, 6.3, 12.53, 1.05, LIGHT_BLUE, line_color=NAVY, line_w=0.5)
tb(s, "この歴史を知ることが、現代の中東問題を「理解する」第一歩", 0.6, 6.35, 12, 0.42, size=16, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
tb(s, "領土・宗教・石油・核・大国の利権が絡み合う問題に「簡単な答え」はない。\n"
      "しかし歴史的背景を知れば、なぜこの問題が続くのかが見えてくる。",
   0.6, 6.8, 12.3, 0.48, size=12, color=DARK, align=PP_ALIGN.CENTER)

# =============================================
# 保存
# =============================================
output = "/home/user/test/中東問題まとめv2.pptx"
prs.save(output)
print(f"✅ 完成: {output}")
print(f"   スライド数: {len(prs.slides)}枚")
